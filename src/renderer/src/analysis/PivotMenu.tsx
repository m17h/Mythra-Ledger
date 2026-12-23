/**
 * Drop-down of a PivotTable caption or report filter: sorting, filters, and the list of items to
 * show. Every choice is one undo step.
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import type { PivotFieldInfo } from '@core/commands'
import type { PivotAxisField, PivotFilterField } from '@core/pivot/types'
import { valueFieldName } from '@core/pivot/items'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { focusGrid } from '../grid/controller'
import { trapTabKey } from '../dialogs/focus'
import { useDocValue } from '../host/useDocValue'
import { MOTION, motionState, usePresentValue } from '../motion/presence'
import { editPivot, fieldsOf, pivotOf, usePivotMenu, type PivotMenuState } from './pivotCalls'
import './analysis.css'

export function PivotMenu(): React.JSX.Element | null {
  const live = usePivotMenu((s) => s.open)
  const { value: m, closing } = usePresentValue(live, MOTION.fast)
  if (!m) return null
  return <Body key={`${m.pivotId}:${m.area}:${m.fields.join()}:${m.x},${m.y}`} m={m} closing={closing} />
}

const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase()

function Body({ m, closing }: { m: PivotMenuState; closing: boolean }): React.JSX.Element | null {
  useDoc((s) => s.version)
  const ref = useRef<HTMLDivElement>(null)
  const [which, setWhich] = useState(m.fields[0])
  const hit = pivotOf(m.sheetId, m.pivotId)
  const close = () => {
    usePivotMenu.setState({ open: null })
    focusGrid()
  }
  useEffect(() => {
    if (closing) return
    const down = (e: MouseEvent) => { if (!ref.current?.contains(e.target as Node)) usePivotMenu.setState({ open: null }) }
    window.addEventListener('mousedown', down)
    return () => window.removeEventListener('mousedown', down)
  }, [closing])
  const f = hit?.pivot[m.area][which] as (PivotAxisField & PivotFilterField) | undefined
  if (!hit || !f) return null
  const left = Math.max(4, Math.min(m.x, window.innerWidth - 270))
  const top = Math.max(4, Math.min(m.y, window.innerHeight - 440))
  return (
    <div className="filter-menu pv-menu" ref={ref} style={{ left, top }} role="dialog" aria-label={`${f.name ?? f.field}`} data-motion="pop" data-state={motionState(closing)} inert={closing}
      onKeyDown={(e) => {
        e.stopPropagation()
        trapTabKey(e, e.currentTarget)
        if (e.key === 'Escape') { e.preventDefault(); close() }
      }}>
      {m.fields.length > 1 && (
        <label className="pv-menu-field">Select field:
          <select value={which} onChange={(e) => setWhich(Number(e.target.value))}>
            {m.fields.map((i) => <option key={i} value={i}>{(hit.pivot[m.area][i] as PivotAxisField)?.name ?? hit.pivot[m.area][i]?.field}</option>)}
          </select>
        </label>
      )}
      <FieldMenu key={which} m={m} f={f} close={close} />
    </div>
  )
}

function FieldMenu({ m, f, close }: { m: PivotMenuState; f: PivotAxisField & PivotFilterField; close: () => void }): React.JSX.Element {
  const hit = pivotOf(m.sheetId, m.pivotId)!
  const p = hit.pivot
  const filterArea = m.area === 'filters'
  const { value: fields, pending } = useDocValue(() => {
    try {
      const r = fieldsOf(p, [f.field])
      return r instanceof Promise ? r.catch(() => []) : r
    } catch {
      return []
    }
  }, [p, f.field], [] as PivotFieldInfo[])
  const info = fields.find((x) => same(x.name, f.field))
  const items = info?.items ?? []
  const [search, setSearch] = useState('')
  const [mode, setMode] = useState<'list' | 'sort'>('list')
  const [many, setMany] = useState(() => !filterArea || (f.selected?.length ?? 0) > 1)
  const now = useMemo(() => {
    if (filterArea) return new Set(items.filter((x) => !f.selected || f.selected.some((s) => same(s, x.label))).map((x) => x.label))
    return new Set(items.filter((x) => !f.hidden?.some((h) => same(h, x.label))).map((x) => x.label))
  }, [items]) // eslint-disable-line react-hooks/exhaustive-deps
  const [picked, setPicked] = useState<Set<string> | null>(null)
  const on = picked ?? now
  const caption = (label: string, text: string) => f.captions?.[label] ?? text
  const shown = items.filter((x) => !search || caption(x.label, x.text).toLowerCase().includes(search.toLowerCase()))
  const edit = (edits: Parameters<typeof editPivot>[0], label: string) => { close(); void editPivot(edits, label, hit) }
  const ok = () => {
    const chosen = search ? shown.filter((x) => on.has(x.label)) : items.filter((x) => on.has(x.label))
    if (!chosen.length) return
    const all = chosen.length === items.length
    if (filterArea) edit([{ op: 'set', patch: { filters: p.filters.map((x) => (same(x.field, f.field) ? { ...x, selected: all ? undefined : chosen.map((c) => c.label) } : x)) } }], 'Filter')
    // Without “multiple filters per field” this list replaces the other filters.
    else edit([{ op: 'field', field: f.field, patch: { ...(p.options?.multipleFilters ? {} : { labelFilter: undefined, valueFilter: undefined }), hidden: all ? undefined : items.filter((x) => !chosen.includes(x)).map((x) => x.label) } }], 'Filter')
  }
  const flip = (l: string) => {
    if (filterArea && !many) return setPicked(new Set([l]))
    const n = new Set(on)
    if (n.has(l)) n.delete(l)
    else n.add(l)
    setPicked(n)
  }
  const allShown = shown.length > 0 && shown.every((x) => on.has(x.label))
  const dialog = (what: 'labelFilter' | 'valueFilter' | 'top10') => { close(); useUi.getState().openDialog({ type: 'pivot', what, sheetId: m.sheetId, pivotId: m.pivotId, field: f.field }) }
  const filtered = filterArea ? !!f.selected : !!(f.hidden?.length || f.labelFilter || f.valueFilter)
  const words = info?.type === 'date' ? ['Sort Oldest to Newest', 'Sort Newest to Oldest'] : info?.type === 'number' ? ['Sort Smallest to Largest', 'Sort Largest to Smallest'] : ['Sort A to Z', 'Sort Z to A']
  const sort = (order: 'asc' | 'desc', value?: number) => edit([{ op: 'field', field: f.field, patch: value === undefined ? { sort: order, sortByValue: undefined, order: undefined } : { sortByValue: { value, order }, sort: undefined, order: undefined } }], 'Sort')
  if (mode === 'sort') return <SortOptions f={f} values={p.values.map(valueFieldName)} back={() => setMode('list')} apply={sort} manual={() => edit([{ op: 'field', field: f.field, patch: { sort: undefined, sortByValue: undefined, order: items.map((x) => x.label) } }], 'Sort')} />
  return (
    <>
      {!filterArea && (
        <>
          <button className={`fm-item ${f.sort === 'asc' && !f.sortByValue ? 'active' : ''}`} onClick={() => sort('asc')}>{words[0]}</button>
          <button className={`fm-item ${f.sort === 'desc' && !f.sortByValue ? 'active' : ''}`} onClick={() => sort('desc')}>{words[1]}</button>
          <button className="fm-item" onClick={() => setMode('sort')}>More Sort Options…</button>
          <div className="fm-sep" />
        </>
      )}
      <button className="fm-item" disabled={!filtered} onClick={() => edit([{ op: 'clearFilters', field: f.field }], 'Clear Filter')}>Clear Filter From “{f.name ?? f.field}”</button>
      {!filterArea && (
        <>
          <button className={`fm-item ${f.labelFilter ? 'active' : ''}`} onClick={() => dialog('labelFilter')}>{info?.type === 'date' ? 'Date Filters…' : 'Label Filters…'}</button>
          <button className={`fm-item ${f.valueFilter && 'value2' in f.valueFilter ? 'active' : ''}`} disabled={!p.values.length} onClick={() => dialog('valueFilter')}>Value Filters…</button>
          <button className="fm-item" disabled={!p.values.length} onClick={() => dialog('top10')}>Top 10…</button>
        </>
      )}
      <div className="fm-sep" />
      <input className="fm-search" placeholder="Search" aria-label="Search items" value={search} onChange={(e) => setSearch(e.target.value)} autoFocus onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); ok() } }} />
      <div className="fm-list" aria-busy={pending}>
        {(many || !filterArea) ? (
          <label className="fm-check">
            <input type="checkbox" checked={allShown} onChange={() => { const n = new Set(on); for (const x of shown) if (allShown) n.delete(x.label); else n.add(x.label); setPicked(n) }} />
            {search ? '(Select All Search Results)' : '(Select All)'}
          </label>
        ) : (
          <button className={`fm-item ${!f.selected && !picked ? 'active' : ''}`} onClick={() => edit([{ op: 'clearFilters', field: f.field }], 'Filter')}>(All)</button>
        )}
        {shown.slice(0, 2000).map((x) => (many || !filterArea) ? (
          <label key={x.label} className="fm-check"><input type="checkbox" checked={on.has(x.label)} onChange={() => flip(x.label)} />{caption(x.label, x.text)}</label>
        ) : (
          <button key={x.label} className={`fm-item ${(picked ? picked.has(x.label) : f.selected?.some((s) => same(s, x.label))) ? 'active' : ''}`} onClick={() => flip(x.label)} onDoubleClick={() => { setPicked(new Set([x.label])); edit([{ op: 'set', patch: { filters: p.filters.map((y) => (same(y.field, f.field) ? { ...y, selected: [x.label] } : y)) } }], 'Filter') }}>{caption(x.label, x.text)}</button>
        ))}
        {!pending && !items.length && <div className="error-text small">The source data can’t be read.</div>}
        {shown.length > 2000 && <div className="small muted">Showing the first 2,000 items. Search to find others.</div>}
      </div>
      {filterArea && <label className="fm-check pv-many"><input type="checkbox" checked={many} onChange={(e) => { setMany(e.target.checked); setPicked(null) }} />Select Multiple Items</label>}
      <div className="fm-buttons">
        <button className="btn primary" onClick={ok} disabled={!(search ? shown : items).some((x) => on.has(x.label))}>OK</button>
        <button className="btn" onClick={close}>Cancel</button>
      </div>
    </>
  )
}

function SortOptions({ f, values, back, apply, manual }: { f: PivotAxisField; values: string[]; back: () => void; apply: (order: 'asc' | 'desc', value?: number) => void; manual: () => void }): React.JSX.Element {
  const [kind, setKind] = useState<'manual' | 'asc' | 'desc'>(f.sortByValue?.order ?? f.sort ?? (f.order ? 'manual' : 'asc'))
  const [by, setBy] = useState(f.sortByValue ? f.sortByValue.value : -1)
  return (
    <div className="fm-custom">
      <div className="fm-title">Sort ({f.name ?? f.field})</div>
      <label className="fm-check"><input type="radio" name="pv-sort" checked={kind === 'manual'} onChange={() => setKind('manual')} />Manual (drag items to rearrange them)</label>
      <label className="fm-check"><input type="radio" name="pv-sort" checked={kind === 'asc'} onChange={() => setKind('asc')} />Ascending (A to Z) by:</label>
      <label className="fm-check"><input type="radio" name="pv-sort" checked={kind === 'desc'} onChange={() => setKind('desc')} />Descending (Z to A) by:</label>
      <select value={by} disabled={kind === 'manual'} onChange={(e) => setBy(Number(e.target.value))} aria-label="Sort by">
        <option value={-1}>{f.name ?? f.field}</option>
        {values.map((v, i) => <option key={i} value={i}>{v}</option>)}
      </select>
      <div className="fm-buttons">
        <button className="btn primary" onClick={() => (kind === 'manual' ? manual() : apply(kind, by < 0 ? undefined : by))}>OK</button>
        <button className="btn" onClick={back}>Back</button>
      </div>
    </div>
  )
}
