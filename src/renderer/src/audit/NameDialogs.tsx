/** Name Manager, New / Edit Name, Create from Selection and Paste Name. */
import { useState } from 'react'
import { showLinks } from '@core/links'
import type { CreateNamesFrom } from '@core/commands'
import type { DefinedName } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { region, US } from '@core/locale/region'
import { cmd } from '../host/cmd'
import { after, docOp, docQuery, isPromise } from '../host/route'
import { useDocValue } from '../host/useDocValue'
import { Field, Modal, closeDialog } from '../dialogs/Modal'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { insertIntoFormula } from './auditActions'
import { foreignSigns, localFormula } from '@core/locale/formulaText'
import { storedValue } from '@core/commands/boxText'
import { errorText, parsePlace, qualifyRefs, rangeText, useRangePicker } from './parts'

type NameId = { name: string; scopeSheetId?: string }
const idOf = (n: DefinedName): NameId => ({ name: n.name, scopeSheetId: n.scopeSheetId })
const same = (a: NameId, b: NameId | null) => !!b && a.name === b.name && a.scopeSheetId === b.scopeSheetId
const lastRange = () => { const { ranges } = useDoc.getState().selection; return ranges[ranges.length - 1] }

export function NamesDialog(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  const [sel, setSel] = useState<NameId | null>(null)
  const names = wb.names.filter((n) => !n.hidden).sort((a, b) => a.name.localeCompare(b.name))
  const picked = names.find((n) => same(idOf(n), sel))
  const [refers, setRefers] = useState('')
  const [err, setErr] = useState('')
  const pick = (n: DefinedName) => { setSel(idOf(n)); setRefers(shownRefers(wb, n)); setErr('') }
  const edit = (n?: DefinedName) => useUi.getState().openDialog({ type: 'defineName', ...(n ? { edit: idOf(n) } : {}) })
  const saveRef = () => {
    if (!picked) return
    const r = attemptDefine({ ...picked, formula: refers }, idOf(picked), setErr)
    if (r) setErr('')
  }
  const remove = async () => {
    if (!picked) return
    cmd.deleteNames(wb, [idOf(picked)])
    setSel(null)
    setRefers('')
  }
  return (
    <Modal title="Name Manager" width={680}>
      <div className="row gap">
        <button className="btn" onClick={() => edit()}>New…</button>
        <button className="btn" disabled={!picked} onClick={() => picked && edit(picked)}>Edit…</button>
        <button className="btn" disabled={!picked} onClick={() => void remove()}>Delete</button>
      </div>
      <div className="list-box nm-list">
        <table className="dlg-table selectable">
          <thead><tr><th>Name</th><th>Refers To</th><th>Scope</th><th>Comment</th></tr></thead>
          <tbody>
            {names.length === 0 && <tr><td colSpan={4} className="muted">No names defined yet.</td></tr>}
            {names.map((n) => (
              <tr key={n.name + (n.scopeSheetId ?? '')} className={same(idOf(n), sel) ? 'active' : ''} onClick={() => pick(n)} onDoubleClick={() => edit(n)}>
                <td>{n.name}</td>
                <td className="mono">{shownRefers(wb, n)}</td>
                <td>{n.scopeSheetId ? wb.getSheet(n.scopeSheetId)?.name ?? '?' : 'Workbook'}</td>
                <td>{n.comment}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <Field label="Refers to:">
        <span className="row gap">
          <input className="mono flex" disabled={!picked} value={refers} onChange={(e) => setRefers(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); saveRef() } }} />
          <button className="btn" disabled={!picked || refers === shownRefers(wb, picked)} onClick={saveRef}>Apply</button>
        </span>
      </Field>
      {err && <div className="error-text" role="alert">{err}</div>}
    </Modal>
  )
}

const shownRefers = (wb: Workbook, n: DefinedName) => localFormula('=' + showLinks(wb.links, n.formula))

/** Define through the document (its engine checks the formula), with the formula as it was typed. True when it worked at once; async refusals call `onError`. */
function attemptDefine(typed: DefinedName, replace: NameId | undefined, onError: (m: string) => void, onDone?: () => void): boolean {
  const foreign = foreignSigns(typed.formula)
  if (foreign) { onError(foreign); return false }
  const formula = qualifyRefs(typed.formula)
  const input = { ...typed, formula: region() === US ? formula : storedValue(formula) }
  try {
    const r = after(docOp('defineName', { input, replace }), () => { onDone?.() })
    if (isPromise(r)) r.catch((e: unknown) => onError(errorText(e)))
    return true
  } catch (e) {
    onError(errorText(e))
    return false
  }
}

export function DefineNameDialog({ edit }: { edit?: NameId }): React.JSX.Element {
  const wb = useDoc.getState().workbook
  const old = edit && wb.names.find((n) => same(idOf(n), edit))
  const [name, setName] = useState(old?.name ?? '')
  const [scope, setScope] = useState(old?.scopeSheetId ?? '')
  const [comment, setComment] = useState(old?.comment ?? '')
  const [refers, setRefers] = useState(() => (old ? shownRefers(wb, old) : qualifyRefs('=' + rangeText(lastRange()))))
  const [err, setErr] = useState('')
  const pick = useRangePicker()
  const back = () => { if (edit) useUi.getState().openDialog({ type: 'names' }); else closeDialog() }
  const box = pick(refers, (v) => { setRefers(/^[=']|^".*"$|^-?[\d.,]+$/.test(v) || !parsePlace(v) ? v : qualifyRefs('=' + v)); setErr('') })
  return (
    <Modal title={old ? 'Edit Name' : 'New Name'} width={420} modeless onOk={() => {
      attemptDefine({ name, formula: refers, scopeSheetId: scope || undefined, comment }, old && edit, setErr, back)
      return false
    }}>
      <Field label="Name:"><input autoFocus value={name} onChange={(e) => { setName(e.target.value); setErr('') }} spellCheck={false} /></Field>
      <Field label="Scope:">
        <select value={scope} disabled={!!old} onChange={(e) => setScope(e.target.value)}>
          <option value="">Workbook</option>
          {wb.sheets.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
        </select>
      </Field>
      <Field label="Comment:"><input value={comment} onChange={(e) => setComment(e.target.value)} /></Field>
      <Field label="Refers to:"><input {...box} /></Field>
      {err && <div className="error-text" role="alert">{err}</div>}
    </Modal>
  )
}

const EDGES: [keyof CreateNamesFrom, string][] = [['top', 'Top row'], ['left', 'Left column'], ['bottom', 'Bottom row'], ['right', 'Right column']]

export function CreateNamesDialog(): React.JSX.Element {
  const [range] = useState(lastRange)
  const { value: guess, pending } = useDocValue<CreateNamesFrom | null>(() => docQuery('nameEdges', range), [], null)
  if (pending || !guess) return <Modal title="Create Names from Selection"><p role="status">Loading…</p></Modal>
  return <CreateNamesBody range={range} guess={guess} />
}

function CreateNamesBody({ range, guess }: { range: ReturnType<typeof lastRange>; guess: CreateNamesFrom }): React.JSX.Element {
  const [from, setFrom] = useState<CreateNamesFrom>(guess)
  const [err, setErr] = useState('')
  const single = range.start.row === range.end.row && range.start.col === range.end.col
  const ok = async (): Promise<void> => {
    if (single) return setErr('Select the labels together with the cells they name.')
    if (!EDGES.some(([k]) => from[k])) return setErr('Choose where the labels are.')
    try {
      const { existing } = await docQuery<{ existing: string[] }>('namesFromSelection', { range, from })
      if (existing.length) {
        const list = existing.slice(0, 5).map((n) => `“${n}”`).join(', ') + (existing.length > 5 ? ', …' : '')
        const b = await useUi.getState().showMessage('Mythra Ledger', `Replace the existing definition of ${list}?`, ['Yes', 'Cancel'])
        if (b !== 'Yes') return
      }
      const r = await docOp('createNames', { range, from })
      if (r.message) setErr(r.message)
      else closeDialog()
    } catch (e) {
      setErr(errorText(e))
    }
  }
  return (
    <Modal title="Create Names from Selection" width={320} onOk={() => { void ok(); return false }}>
      <div>Create names from values in the:</div>
      {EDGES.map(([k, label]) => (
        <label key={k} className="check block"><input type="checkbox" checked={!!from[k]} onChange={(e) => { setFrom({ ...from, [k]: e.target.checked }); setErr('') }} /> {label}</label>
      ))}
      {err && <div className="error-text" role="alert">{err}</div>}
    </Modal>
  )
}

export function PasteNameDialog(): React.JSX.Element {
  const names = useDoc((s) => s.workbook.names)
  const sheetId = useDoc((s) => s.activeSheetId)
  const list = names.filter((n) => !n.hidden).filter((n) => !n.scopeSheetId || n.scopeSheetId === sheetId).sort((a, b) => a.name.localeCompare(b.name))
  const [sel, setSel] = useState(list[0]?.name ?? '')
  const insert = (name: string) => { closeDialog(); if (name) insertIntoFormula(name) }
  return (
    <Modal title="Paste Name" width={320} onOk={() => { insert(sel); return false }}>
      <div className="list-box" style={{ height: 180 }} role="listbox" aria-label="Paste name" tabIndex={0} data-autofocus
        onKeyDown={(e) => {
          const i = list.findIndex((n) => n.name === sel) + (e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0)
          if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && list[i]) { e.preventDefault(); setSel(list[i].name) }
        }}>
        {list.map((n) => (
          <div key={n.name + (n.scopeSheetId ?? '')} role="option" aria-selected={sel === n.name} className={`list-item ${sel === n.name ? 'active' : ''}`} onClick={() => setSel(n.name)} onDoubleClick={() => insert(n.name)}>{n.name}</div>
        ))}
        {!list.length && <div className="list-item muted">No defined names</div>}
      </div>
    </Modal>
  )
}
