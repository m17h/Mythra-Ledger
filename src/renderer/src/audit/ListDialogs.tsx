/** Data > Sort (levels by value, colour or icon, custom lists, options) and Advanced Filter. */
import { useState } from 'react'
import { countText } from '@core/format'
import { ArrowDown, ArrowUp } from 'lucide-react'
import { colToLetters, formatRange, type RangeAddress } from '@core/model/address'
import { CUSTOM_LISTS, type AdvancedFilterArg, type AdvancedFilterResult, type SortListArg } from '@core/commands'
import { isError, type CellValue, type SortKey } from '@core/model/types'
import type { AdvancedSetup, ListSetup } from '../host/auditOps'
import type { FilterChoices } from '@core/commands/filter'
import { sameColor } from '@core/commands/filterCriteria'
import { after, docOp, docQuery, isPromise } from '../host/route'
import { useDocValue } from '../host/useDocValue'
import { Field, Modal, closeDialog } from '../dialogs/Modal'
import { onDocChange, useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { activeSheetId, errorText, LookChip, parsePlace, rangeText, useRangePicker } from './parts'

const label = (v: CellValue | undefined): string => (v === null || v === undefined || v === '' ? '' : isError(v) ? v.code : String(v))

export function SortDialog(): React.JSX.Element {
  const { value: setup, pending } = useDocValue<ListSetup | null>(() => docQuery<ListSetup>('listSetup'), [], null)
  if (pending || !setup) return <Modal title="Sort"><p role="status">Loading…</p></Modal>
  if (!setup.region) return <Modal title="Sort"><p>Select a cell in the data you want to sort.</p></Modal>
  return <SortBody setup={setup} region={setup.region} />
}

const BY: [NonNullable<SortKey['by']>, string][] = [['value', 'Cell Values'], ['cellColor', 'Cell Color'], ['fontColor', 'Font Color'], ['icon', 'Conditional Formatting Icon']]

function SortBody({ setup, region }: { setup: ListSetup; region: RangeAddress }): React.JSX.Element {
  const active = useDoc.getState().selection.active
  const [hasHeader, setHasHeader] = useState(setup.header)
  const [leftToRight, setLeftToRight] = useState(setup.leftToRight)
  const [caseSensitive, setCase] = useState(setup.caseSensitive)
  const first = (ltr: boolean): SortKey => ({ col: ltr ? Math.max(region.start.row, Math.min(region.end.row, active.row)) : Math.max(region.start.col, Math.min(region.end.col, active.col)) })
  const [levels, setLevels] = useState<SortKey[]>(() => (setup.keys.length ? setup.keys : [first(setup.leftToRight)]))
  const [at, setAt] = useState(0)
  const [options, setOptions] = useState(false)
  const [err, setErr] = useState('')
  const lines: { at: number; text: string }[] = []
  if (leftToRight) for (let r = region.start.row; r <= Math.min(region.end.row, region.start.row + 199); r++) lines.push({ at: r, text: `Row ${r + 1}${label(setup.rowLabels[r - region.start.row]) ? ` (${label(setup.rowLabels[r - region.start.row])})` : ''}` })
  else for (let c = region.start.col; c <= region.end.col; c++) lines.push({ at: c, text: (hasHeader && label(setup.headers[c - region.start.col])) || `Column ${colToLetters(c)}` })
  const change = (i: number, k: SortKey) => { setLevels(levels.map((x, j) => (j === i ? k : x))); setErr('') }
  /** A colour or icon to start with, once the column's are known. */
  const chooseFirst = (i: number, col: number, by: SortKey['by']) => {
    const r = after(docQuery<Pick<FilterChoices, 'fills' | 'fonts' | 'icons'>>('sortLooks', { range: region, col, header: hasHeader && !leftToRight, leftToRight }), (f) => {
      const v = (by === 'cellColor' ? f.fills : by === 'fontColor' ? f.fonts : f.icons).find((x) => x !== null)
      if (v) setLevels((list) => list.map((x, j) => (j === i && x.col === col && x.by === by && !x.color && !x.icon ? { ...x, ...(typeof v === 'string' ? { color: v } : { icon: v }) } : x)))
    })
    if (isPromise(r)) r.catch(() => {})
  }
  const move = (d: number) => {
    const n = [...levels]
    ;[n[at], n[at + d]] = [n[at + d], n[at]]
    setLevels(n)
    setAt(at + d)
  }
  const ok = () => {
    const arg: SortListArg = { range: region, header: hasHeader && !leftToRight, keys: levels, ...(caseSensitive ? { caseSensitive } : {}), ...(leftToRight ? { leftToRight } : {}), ...(setup.tableId ? { tableId: setup.tableId } : {}) }
    try {
      const r = after(docOp('sortList', arg), () => closeDialog())
      if (isPromise(r)) r.catch((e: unknown) => setErr(errorText(e)))
    } catch (e) {
      setErr(errorText(e))
    }
    return false
  }
  return (
    <Modal title="Sort" width={680} onOk={ok}>
      <div className="row gap wrap">
        <button className="btn" onClick={() => { setLevels([...levels, { col: lines[0].at }]); setAt(levels.length) }}>Add Level</button>
        <button className="btn" disabled={levels.length < 2} onClick={() => { setLevels(levels.filter((_, i) => i !== at)); setAt(Math.max(0, at - 1)) }}>Delete Level</button>
        <button className="btn" onClick={() => { setLevels([...levels.slice(0, at + 1), { ...levels[at] }, ...levels.slice(at + 1)]); setAt(at + 1) }}>Copy Level</button>
        <button className="icon-btn" aria-label="Move level up" title="Move up" disabled={at === 0} onClick={() => move(-1)}><ArrowUp size={14} /></button>
        <button className="icon-btn" aria-label="Move level down" title="Move down" disabled={at >= levels.length - 1} onClick={() => move(1)}><ArrowDown size={14} /></button>
        <button className="btn" aria-expanded={options} onClick={() => setOptions(!options)}>Options…</button>
        <span className="flex" />
        <label className="check"><input type="checkbox" checked={hasHeader && !leftToRight} disabled={leftToRight || !!setup.tableId} onChange={(e) => setHasHeader(e.target.checked)} /> My data has headers</label>
      </div>
      {options && (
        <fieldset className="box">
          <legend>Sort options</legend>
          <label className="check"><input type="checkbox" checked={caseSensitive} onChange={(e) => setCase(e.target.checked)} /> Case sensitive</label>
          <div className="row gap">
            {[false, true].map((ltr) => (
              <label key={String(ltr)} className="check">
                <input type="radio" name="orient" checked={leftToRight === ltr} disabled={!!setup.tableId} onChange={() => { setLeftToRight(ltr); setLevels([first(ltr)]); setAt(0) }} /> {ltr ? 'Sort left to right' : 'Sort top to bottom'}
              </label>
            ))}
          </div>
        </fieldset>
      )}
      <div className="muted small">Range: {formatRange(region)}</div>
      <table className="dlg-table sort-table">
        <thead><tr><th></th><th>{leftToRight ? 'Row' : 'Column'}</th><th>Sort On</th><th>Order</th></tr></thead>
        <tbody>
          {levels.map((l, i) => (
            <tr key={i} className={i === at ? 'active' : ''} onClick={() => setAt(i)} onFocus={() => setAt(i)}>
              <td>{i === 0 ? 'Sort by' : 'Then by'}</td>
              <td><select value={l.col} onChange={(e) => change(i, { ...l, col: +e.target.value })} aria-label={leftToRight ? 'Sort row' : 'Sort column'}>{lines.map((c) => <option key={c.at} value={c.at}>{c.text}</option>)}</select></td>
              <td>
                <select value={l.by ?? 'value'} aria-label="Sort on" onChange={(e) => { const by = e.target.value as NonNullable<SortKey['by']>; change(i, by === 'value' ? { col: l.col } : { col: l.col, by }); if (by !== 'value') chooseFirst(i, l.col, by) }}>
                  {BY.map(([id, text]) => <option key={id} value={id}>{text}</option>)}
                </select>
              </td>
              <td><Order k={l} region={region} header={hasHeader && !leftToRight} leftToRight={leftToRight} onChange={(k) => change(i, k)} /></td>
            </tr>
          ))}
        </tbody>
      </table>
      {err && <div className="error-text" role="alert">{err}</div>}
    </Modal>
  )
}

function Order({ k, region, header, leftToRight, onChange }: { k: SortKey; region: RangeAddress; header: boolean; leftToRight: boolean; onChange: (k: SortKey) => void }): React.JSX.Element {
  const looks = k.by && k.by !== 'value'
  const [editing, setEditing] = useState(false)
  const { value: found, pending } = useDocValue<Pick<FilterChoices, 'fills' | 'fonts' | 'icons'> | null>(() => (looks ? docQuery('sortLooks', { range: region, col: k.col, header, leftToRight }) : null), [looks, k.col, header, leftToRight], null)
  if (!looks) {
    const lists: string[] = [...CUSTOM_LISTS]
    if (k.customList && !lists.includes(k.customList)) lists.push(k.customList)
    const value = k.customList ? `${k.descending ? 'd' : 'a'}:${k.customList}` : k.descending ? 'd' : 'a'
    if (editing) return (
      <input autoFocus className="sort-list" aria-label="Custom list" placeholder="High, Medium, Low" defaultValue={k.customList ?? ''}
        onKeyDown={(e) => { if (e.key === 'Enter' || e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); (e.target as HTMLInputElement).blur() } }}
        onBlur={(e) => {
          const list = e.target.value.split(',').map((x) => x.trim()).filter(Boolean).join(', ')
          setEditing(false)
          onChange({ col: k.col, ...(k.descending ? { descending: true } : {}), ...(list ? { customList: list } : {}) })
        }} />
    )
    return (
      <select value={value} aria-label="Sort order" onChange={(e) => {
        const v = e.target.value
        if (v === 'custom') return setEditing(true)
        onChange({ col: k.col, ...(v[0] === 'd' ? { descending: true } : {}), ...(v[1] === ':' ? { customList: v.slice(2) } : {}) })
      }}>
        <option value="a">A to Z / Smallest to Largest</option>
        <option value="d">Z to A / Largest to Smallest</option>
        {lists.flatMap((l) => ['a', 'd'].map((d) => <option key={d + l} value={`${d}:${l}`}>{listLabel(l, d === 'd')}</option>))}
        <option value="custom">Custom List…</option>
      </select>
    )
  }
  if (pending || !found) return <span role="status">Loading…</span>
  const by = k.by === 'cellColor' ? 'cell' : k.by === 'fontColor' ? 'font' : 'icon'
  const list = by === 'cell' ? found.fills : by === 'font' ? found.fonts : found.icons
  const isChosen = (v: (typeof list)[number]) => (v === null ? (by === 'icon' ? !!k.icon && k.icon.id === undefined : k.color === undefined) : typeof v === 'string' ? sameColor(v, useDoc.getState().workbook.color(k.color)) : v.set === k.icon?.set && v.id === k.icon?.id)
  const real = list.filter((v) => v !== null)
  if (!real.length) return <span className="muted">No {by === 'icon' ? 'icons' : 'colors'} in this {leftToRight ? 'row' : 'column'}</span>
  return (
    <span className="row gap wrap">
      {list.map((v, i) => (
        <LookChip key={i} by={by} value={v} active={isChosen(v)} onClick={() => onChange({ col: k.col, by: k.by, ...(k.descending ? { descending: true } : {}), ...(v === null ? (by === 'icon' ? { icon: { set: real.length ? (real[0] as { set: string }).set : '' } } : {}) : typeof v === 'string' ? { color: v } : { icon: v }) })} />
      ))}
      <select value={k.descending ? 'd' : 'a'} aria-label="Position" onChange={(e) => { const { descending: _d, ...rest } = k; onChange(e.target.value === 'd' ? { ...rest, descending: true } : rest) }}>
        <option value="a">On Top</option>
        <option value="d">On Bottom</option>
      </select>
    </span>
  )
}

function listLabel(list: string, reversed: boolean): string {
  const items = list.split(',').map((x) => x.trim())
  if (reversed) items.reverse()
  return items.length > 4 ? `${items.slice(0, 3).join(', ')}, …` : items.join(', ')
}

export function AdvancedFilterDialog(): React.JSX.Element {
  const { value: setup, pending } = useDocValue<AdvancedSetup | null>(() => docQuery<AdvancedSetup>('advancedSetup'), [], null)
  if (pending || !setup) return <Modal title="Advanced Filter"><p role="status">Loading…</p></Modal>
  return <AdvancedBody setup={setup} />
}

function AdvancedBody({ setup }: { setup: AdvancedSetup }): React.JSX.Element {
  const [home] = useState(activeSheetId)
  const [copy, setCopy] = useState(false)
  const [list, setList] = useState(setup.list ? rangeText(setup.list) : '')
  const [criteria, setCriteria] = useState(setup.criteria ? rangeText(setup.criteria) : '')
  const [to, setTo] = useState('')
  const [unique, setUnique] = useState(setup.unique)
  const [err, setErr] = useState('')
  const pick = useRangePicker()
  const box = (v: string, set: (s: string) => void) => pick(v, (s) => { set(s); setErr('') })
  const ok = (): boolean => {
    const place = (text: string, what: string) => { const p = parsePlace(text); if (!p) throw new Error(`Enter ${what}, such as $A$1:$D$20.`); return p }
    try {
      const l = place(list, 'the list range')
      const c = criteria.trim() ? place(criteria, 'the criteria range') : undefined
      const t = copy ? place(to, 'where to copy the rows to') : undefined
      if (t && t.sheetId !== home) throw new Error('You can only copy filtered data to the active sheet. Open the dialog on the sheet that gets the copy.')
      // Copying: the list may be on another sheet than the one the dialog was opened on.
      if (!t && l.sheetId !== home) throw new Error('The list range must be on the active sheet to filter it in place.')
      if (l.sheetId !== activeSheetId()) useDoc.getState().setActiveSheet(l.sheetId)
      const arg: AdvancedFilterArg = { range: l.range, ...(c ? { criteria: c } : {}), ...(t ? { copyTo: t } : {}), ...(unique ? { unique } : {}) }
      const done = after(docOp('advancedFilter', arg), (r) => {
        closeDialog()
        const { found, total } = r.value as AdvancedFilterResult
        if (r.activeSheetId) useDoc.getState().setActiveSheet(r.activeSheetId)
        if (r.selection) useDoc.getState().setSelection(r.selection)
        const status = `${countText(found)} of ${countText(total)} records found.`
        useUi.getState().set({ status })
        // It describes this filter: gone with the next change.
        const off = onDocChange(() => { off(); if (useUi.getState().status === status) useUi.getState().set({ status: null }) })
      })
      if (isPromise(done)) done.catch((e: unknown) => setErr(errorText(e)))
    } catch (e) {
      setErr(errorText(e))
    }
    return false
  }
  return (
    <Modal title="Advanced Filter" width={380} modeless onOk={ok}>
      <fieldset className="box">
        <legend>Action</legend>
        <label className="check"><input type="radio" name="af" checked={!copy} onChange={() => setCopy(false)} /> Filter the list, in-place</label>
        <label className="check"><input type="radio" name="af" checked={copy} onChange={() => setCopy(true)} /> Copy to another location</label>
      </fieldset>
      <Field label="List range:"><input {...box(list, setList)} /></Field>
      <Field label="Criteria range:"><input {...box(criteria, setCriteria)} placeholder="Optional" /></Field>
      <Field label="Copy to:"><input {...box(to, setTo)} disabled={!copy} /></Field>
      <label className="check"><input type="checkbox" checked={unique} onChange={(e) => setUnique(e.target.checked)} /> Unique records only</label>
      <p className="muted small">Rows of the criteria range are alternatives (OR); conditions in one row must all be met (AND). Click a box, then select cells on the sheet.</p>
      {err && <div className="error-text" role="alert">{err}</div>}
    </Modal>
  )
}
