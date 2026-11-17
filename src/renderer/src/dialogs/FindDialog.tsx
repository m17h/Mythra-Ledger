/**
 * Find & Replace (modeless).
 */
import { useState } from 'react'
import { formatAddress } from '@core/model/address'
import type { FindMatch, FindOptions } from '@core/commands/findReplace'
import { findCmd } from '../host/cmd'
const { findAll, findNext, replaceAll, replaceOne } = findCmd
import { after, docCall } from '../host/route'
import { useDoc } from '../state/doc'
import { Field, Modal } from './Modal'
import { selectCell } from '../commands/nav'

let lastQuery = ''

export function FindDialog({ replace: initialReplace }: { replace: boolean }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const [replace, setReplace] = useState(initialReplace)
  const [query, setQuery] = useState(lastQuery)
  const [repl, setRepl] = useState('')
  const [within, setWithin] = useState<'sheet' | 'workbook'>('sheet')
  const [matchCase, setMatchCase] = useState(false)
  const [entireCell, setEntireCell] = useState(false)
  const [lookIn, setLookIn] = useState<'formulas' | 'values'>('formulas')
  const [searchBy, setSearchBy] = useState<'rows' | 'columns'>('rows')
  const [results, setResults] = useState<FindMatch[] | null>(null)
  const [status, setStatus] = useState('')

  const opts = (): FindOptions => {
    const doc = useDoc.getState()
    const sel = doc.selection
    const multi = sel.ranges.length > 1 || sel.ranges.some((r) => r.start.row !== r.end.row || r.start.col !== r.end.col)
    return { within, sheetId: doc.activeSheetId, matchCase, entireCell, lookIn, searchBy, ranges: multi && within === 'sheet' ? sel.ranges : undefined }
  }
  const go = (m: FindMatch) => {
    const doc = useDoc.getState()
    if (doc.activeSheetId !== m.sheetId) doc.setActiveSheet(m.sheetId)
    selectCell({ row: m.row, col: m.col })
  }
  const next = (backwards = false) => {
    lastQuery = query
    const doc = useDoc.getState()
    // Matches come from the whole document (the replica only holds what is on screen).
    void after(docCall(wb, 'findReplace', 'findNext', findNext, [query, opts(), { ...doc.selection.active, sheetId: doc.activeSheetId }, backwards], true), (m) => {
      if (!m) {
        setStatus('Mythra Ledger cannot find the data you’re searching for.')
        return
      }
      setStatus('')
      go(m)
    })
  }
  const all = () => {
    lastQuery = query
    void after(docCall(wb, 'findReplace', 'findAll', findAll, [query, opts()], true), (r) => {
      setResults(r)
      setStatus(`${r.length} cell(s) found`)
    })
  }
  const doReplace = () => {
    const doc = useDoc.getState()
    const a = doc.selection.active
    const o = opts()
    void after(docCall(wb, 'findReplace', 'findAll', findAll, [query, { ...o, lookIn: 'formulas' }], true), (found) => {
      const here = found.find((m) => m.sheetId === doc.activeSheetId && m.row === a.row && m.col === a.col)
      return after(here ? docCall(wb, 'findReplace', 'replaceOne', replaceOne, [here, query, repl, o]) : false, () => next())
    })
  }
  const doReplaceAll = () => {
    void after(docCall(wb, 'findReplace', 'replaceAll', replaceAll, [query, repl, opts()]), (n) => {
      setStatus(n ? `All done. We made ${n} replacement${n === 1 ? '' : 's'}.` : 'We couldn’t find anything to replace.')
      setResults(null)
    })
  }

  return (
    <Modal title="Find and Replace" width={500} modeless cancelLabel="Close">
      <div className="tabs-row">
        <button className={`tab ${!replace ? 'active' : ''}`} onClick={() => setReplace(false)}>Find</button>
        <button className={`tab ${replace ? 'active' : ''}`} onClick={() => setReplace(true)}>Replace</button>
      </div>
      <Field label="Find what:">
        <input
          autoFocus
          value={query}
          onChange={(e) => setQuery(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault()
              e.stopPropagation()
              next(e.shiftKey)
            }
          }}
        />
      </Field>
      {replace && (
        <Field label="Replace with:">
          <input value={repl} onChange={(e) => setRepl(e.target.value)} />
        </Field>
      )}
      <div className="grid2">
        <Field label="Within:" inline>
          <select value={within} onChange={(e) => setWithin(e.target.value as 'sheet' | 'workbook')}>
            <option value="sheet">Sheet</option>
            <option value="workbook">Workbook</option>
          </select>
        </Field>
        <label className="check"><input type="checkbox" checked={matchCase} onChange={(e) => setMatchCase(e.target.checked)} /> Match case</label>
        <Field label="Search:" inline>
          <select value={searchBy} onChange={(e) => setSearchBy(e.target.value as 'rows' | 'columns')}>
            <option value="rows">By Rows</option>
            <option value="columns">By Columns</option>
          </select>
        </Field>
        <label className="check"><input type="checkbox" checked={entireCell} onChange={(e) => setEntireCell(e.target.checked)} /> Match entire cell contents</label>
        <Field label="Look in:" inline>
          <select value={lookIn} onChange={(e) => setLookIn(e.target.value as 'formulas' | 'values')} disabled={replace}>
            <option value="formulas">Formulas</option>
            <option value="values">Values</option>
          </select>
        </Field>
      </div>
      <div className="row gap wrap">
        {replace && <button className="btn" disabled={!query} onClick={doReplaceAll}>Replace All</button>}
        {replace && <button className="btn" disabled={!query} onClick={doReplace}>Replace</button>}
        <button className="btn" disabled={!query} onClick={all}>Find All</button>
        <button className="btn" disabled={!query} onClick={() => next(true)}>Find Previous</button>
        <button className="btn primary" disabled={!query} onClick={() => next()}>Find Next</button>
      </div>
      {status && <div className="muted small">{status}</div>}
      {results && results.length > 0 && (
        <div className="list-box" style={{ height: 150 }}>
          <table className="dlg-table selectable">
            <thead><tr><th>Sheet</th><th>Cell</th><th>Value</th></tr></thead>
            <tbody>
              {results.slice(0, 1000).map((m, i) => (
                <tr key={i} onClick={() => go(m)}>
                  <td>{wb.getSheet(m.sheetId)?.name}</td>
                  <td>{formatAddress(m, true, true)}</td>
                  <td>{m.text}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </Modal>
  )
}
