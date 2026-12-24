/**
 * AutoFilter dropdown: sort (also by colour and icon), filter by colour, conditions and relative dates,
 * top 10, and the value checklist with search and a year / month / day tree.
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import { ChevronDown, ChevronRight } from 'lucide-react'
import { colToLetters } from '@core/model/address'
import { parseInput } from '@core/commands'
import { formatCellValue } from '@core/format'
import { region, US } from '@core/locale/region'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { AVERAGE_FILTERS, CUSTOM_OPS, DATE_FILTERS, PERIOD_FILTERS, type ColumnFilter, type FilterChoices } from './logic'
import type { CellValue, IconRef, SortKey } from '@core/model/types'
import { useDocValue } from '../host/useDocValue'
import { after, docOp, docQuery, isPromise } from '../host/route'
import { filterCmd } from '../host/cmd'
const { applyAutoFilter } = filterCmd
import { focusGrid } from '../grid/controller'
import { findTable, tableAutoFilter } from '@core/model/tables'
import { trapTabKey } from '../dialogs/focus'
import { MOTION, motionState, usePresentValue } from '../motion/presence'
import type { FilterMenuState } from '../state/ui'
import { LookChip } from '../audit/parts'
import { allKeys, checkedFrom, dateTree, filterFrom, searchChoices, textKey, type TreeNode } from './filterModel'

/** More items than this are not drawn; searching narrows the list (Excel stops at 10,000). */
const MAX_SHOWN = 2000
const NOTHING: FilterChoices = { values: [], days: [], kind: 'text', fills: [], fonts: [], icons: [] }

export function FilterMenu(): React.JSX.Element | null {
  const live = useUi((s) => s.filterMenu)
  // Keep the last menu on screen while it animates out; a menu for another column remounts.
  const { value: fm, closing } = usePresentValue(live, MOTION.fast)
  if (!fm) return null
  return <FilterMenuBody key={`${fm.sheetId}:${fm.tableId ?? ''}:${fm.col}:${fm.x},${fm.y}`} fm={fm} closing={closing} />
}

const DATE_OPS: Record<string, string> = { greaterThan: 'is after', greaterThanOrEqual: 'is after or equal to', lessThan: 'is before', lessThanOrEqual: 'is before or equal to' }
const plainOp = (op: string | undefined) => op?.replace(/^or:/, '')

const isPlainNumber = (t: string) => /^-?\d*\.\d+$/.test(t)

type Mode = 'list' | 'conditions' | 'custom' | 'top10' | 'color' | 'sortColor'

function FilterMenuBody({ fm, closing }: { fm: FilterMenuState; closing: boolean }): React.JSX.Element | null {
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  const ref = useRef<HTMLDivElement>(null)
  const sheet = wb.getSheet(fm.sheetId)
  const table = fm.tableId ? findTable(wb, fm.tableId)?.table : undefined
  // A table's filter looks like a sheet filter over the table (without its total row).
  const af = useMemo(() => (fm.tableId ? table && tableAutoFilter(table) : sheet?.props.autoFilter), [fm.tableId, table, sheet?.props.autoFilter])
  const current: ColumnFilter | undefined = af?.columns[fm.col]
  // Read from the whole column (the replica only holds the visible rows).
  const { value: found, pending } = useDocValue<FilterChoices | null>(() => (af ? docQuery('filterMenuChoices', { tableId: fm.tableId, col: fm.col }) : null), [fm, af, wb], null)
  const choices = found ?? NOTHING
  const { value: headerCell } = useDocValue(() => (af ? docQuery<CellValue[]>('rowValues', { row: af.range.start.row, c1: fm.col, c2: fm.col }) : [null]), [fm, af], [null] as CellValue[])
  const [search, setSearch] = useState('')
  /** Ticked items; while searching, `hits` holds the ticks among what the search finds. */
  const [checked, setChecked] = useState<Set<string>>(new Set())
  const [hits, setHits] = useState<Set<string>>(new Set())
  const [addTo, setAddTo] = useState(false)
  const [open, setOpen] = useState<Set<string>>(new Set())
  const [mode, setMode] = useState<Mode>('list')
  const [periods, setPeriods] = useState(false)
  const [op1, setOp1] = useState('equals')
  const [v1, setV1] = useState('')
  const [join, setJoin] = useState<'and' | 'or'>('and')
  const [op2, setOp2] = useState('')
  const [v2, setV2] = useState('')
  const [top, setTop] = useState({ top: true, value: 10, percent: false })
  const isDate = choices.kind === 'date'

  useEffect(() => {
    // While closing, keep showing what the user saw rather than resetting to the new filter.
    if (closing) return
    setSearch('')
    setMode('list')
    setChecked(checkedFrom(choices, current))
    const c = current?.custom ?? []
    const show = (v: string | undefined) => (isDate && v && isFinite(+v) ? formatCellValue(+v, 'm/d/yyyy').text : v && isPlainNumber(v) ? v.replace('.', region().decimal) : v ?? '')
    setOp1(plainOp(c[0]?.operator) ?? 'equals')
    setV1(show(c[0]?.value))
    setOp2(plainOp(c[1]?.operator) ?? '')
    setV2(show(c[1]?.value))
    setJoin(c.some((x) => x.operator.startsWith('or:')) ? 'or' : 'and')
    if (current?.top10) setTop(current.top10)
  }, [fm, found]) // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    if (closing) return
    const h = (e: MouseEvent) => {
      if (!ref.current?.contains(e.target as Node)) close()
    }
    window.addEventListener('mousedown', h)
    return () => window.removeEventListener('mousedown', h)
  }, [fm, closing])

  const searching = search.trim() !== ''
  const visible = useMemo(() => searchChoices(choices, search), [choices, search])
  const tree = useMemo(() => dateTree(visible.days), [visible])
  if (!sheet || !af) return null
  const close = () => {
    useUi.getState().set({ filterMenu: null })
    focusGrid()
  }
  const ticks = searching ? hits : checked
  const setTicks = searching ? setHits : setChecked
  const shownKeys = allKeys(visible)
  const allChecked = shownKeys.length > 0 && shownKeys.every((k) => ticks.has(k))
  const header = headerCell[0] ?? null
  const colName = typeof header === 'string' && header ? `"${header}"` : `Column ${colToLetters(fm.col)}`
  const { kind } = choices
  const kindName = kind === 'date' ? 'Date' : kind === 'number' ? 'Number' : 'Text'

  const setCol = (f: ColumnFilter | undefined) => {
    const columns = { ...af.columns }
    if (f) columns[fm.col] = f
    else delete columns[fm.col]
    applyAutoFilter(wb, sheet.id, { ...af, columns }, 'Filter', fm.tableId)
    close()
  }
  const sort = (key: Omit<SortKey, 'col'>) => {
    close()
    const say = (e: unknown) => void useUi.getState().showMessage('Mythra Ledger', e instanceof Error ? e.message : String(e))
    try {
      const r = after(docOp('sortList', { range: af.range, header: true, keys: [{ col: fm.col, ...key }], tableId: fm.tableId }), () => {})
      if (isPromise(r)) r.catch(say)
    } catch (e) { say(e) }
  }
  const okList = () => {
    if (!searching) return setCol(filterFrom(choices, checked))
    setCol(filterFrom(choices, addTo ? new Set([...(current ? checked : []), ...hits]) : hits))
  }
  const okCustom = () => {
    const pre = join === 'or' ? 'or:' : ''
    // Dates (and numbers in the region's form) are compared by their number, as files store them.
    const crit = (t: string) => { const p = isDate || (kind === 'number' && region() !== US) ? parseInput(t) : null; return p && typeof p.value === 'number' ? String(p.value) : t }
    const c: { operator: string; value: string }[] = []
    if (op1) c.push({ operator: pre + op1, value: crit(v1) })
    if (op2) c.push({ operator: pre + op2, value: crit(v2) })
    setCol(c.length ? { custom: c } : undefined)
  }
  const condition = (op: string, second = '') => { setOp1(op); setOp2(second); setJoin('and'); setMode('custom') }
  const toggle = (keys: string[]) => {
    const n = new Set(ticks)
    const on = keys.every((k) => n.has(k))
    for (const k of keys) if (on) n.delete(k); else n.add(k)
    setTicks(n)
  }
  const onSearch = (text: string) => {
    setSearch(text)
    setHits(new Set(allKeys(searchChoices(choices, text))))
  }

  const colors = [['cell', 'Cell Color', choices.fills], ['font', 'Font Color', choices.fonts], ['icon', 'Cell Icon', choices.icons]] as const
  const usable = colors.filter(([, , list]) => list.length > 1)
  const node = (n: TreeNode, depth: number): React.JSX.Element => {
    const count = n.keys.reduce((c, k) => c + (ticks.has(k) ? 1 : 0), 0)
    const expanded = searching || open.has(n.id)
    return (
      <div key={n.id} role="treeitem" aria-expanded={n.children.length ? expanded : undefined}>
        <div className="fm-check" style={{ paddingLeft: 6 + depth * 16 }}>
          {n.children.length ? (
            <button type="button" className="fm-twist" aria-label={`${expanded ? 'Collapse' : 'Expand'} ${n.label}`} onClick={() => { const o = new Set(open); if (!o.delete(n.id)) o.add(n.id); setOpen(o) }}>
              {expanded ? <ChevronDown size={12} /> : <ChevronRight size={12} />}
            </button>
          ) : <span className="fm-twist" />}
          <label className="fm-check">
            <input type="checkbox" checked={count === n.keys.length} ref={(el) => { if (el) el.indeterminate = count > 0 && count < n.keys.length }} onChange={() => toggle(n.keys)} />
            {n.label}
          </label>
        </div>
        {expanded && n.children.map((c) => node(c, depth + 1))}
      </div>
    )
  }

  const left = Math.min(fm.x, window.innerWidth - 270)
  const topPos = Math.min(fm.y, window.innerHeight - 480)
  const item = (label: string, on: boolean, onClick: () => void, more = false) => (
    <button key={label} className={`fm-item ${on ? 'active' : ''}`} onClick={onClick}>{label}{more ? ' ▸' : ''}</button>
  )
  const swap = (m: Mode) => setMode(mode === m ? 'list' : m)
  const dynamicLabel = current?.dynamic && [...DATE_FILTERS, ...PERIOD_FILTERS, ...AVERAGE_FILTERS].find(([t]) => t === current.dynamic!.type)?.[1]
  return (
    <div className="filter-menu" ref={ref} style={{ left: Math.max(4, left), top: Math.max(4, topPos) }} role="dialog" aria-label="Filter"
      data-motion="pop" data-state={motionState(closing)} inert={closing}
      onKeyDown={(e) => {
        e.stopPropagation()
        trapTabKey(e, e.currentTarget)
        if (e.key === 'Escape') {
          e.preventDefault()
          close()
        } else if (e.key === 'Enter' && !(e.target instanceof HTMLButtonElement) && !(e.target instanceof HTMLSelectElement)) {
          e.preventDefault()
          if (mode === 'custom') okCustom()
          else if (mode === 'top10') setCol({ top10: top })
          else if (mode === 'list' && ticks.size > 0) okList()
        }
      }}>
      <button className="fm-item" onClick={() => sort({ descending: false })}>{kind === 'date' ? 'Sort Oldest to Newest' : kind === 'number' ? 'Sort Smallest to Largest' : 'Sort A to Z'}</button>
      <button className="fm-item" onClick={() => sort({ descending: true })}>{kind === 'date' ? 'Sort Newest to Oldest' : kind === 'number' ? 'Sort Largest to Smallest' : 'Sort Z to A'}</button>
      <button className={`fm-item ${mode === 'sortColor' ? 'active' : ''}`} disabled={!usable.length} onClick={() => swap('sortColor')}>Sort by Color ▸</button>
      <div className="fm-sep" />
      <button className="fm-item" disabled={!current} onClick={() => setCol(undefined)}>Clear Filter From {colName}</button>
      <button className={`fm-item ${mode === 'color' || current?.color || current?.icon ? 'active' : ''}`} disabled={!usable.length} onClick={() => swap('color')}>Filter by Color ▸</button>
      <button className={`fm-item ${mode === 'conditions' || mode === 'custom' || mode === 'top10' || current?.custom || current?.top10 || current?.dynamic ? 'active' : ''}`} onClick={() => swap('conditions')}>{kindName} Filters{dynamicLabel ? ` (${dynamicLabel})` : ''} ▸</button>
      <div className="fm-sep" />
      {(mode === 'color' || mode === 'sortColor') && (
        <div className="fm-custom">
          {usable.map(([by, title, list]) => (
            <div key={by}>
              <div className="fm-title">{mode === 'color' ? 'Filter' : 'Sort'} by {title}</div>
              <div className="fm-looks">
                {(list as readonly (string | IconRef | null)[]).filter((v) => mode === 'color' || v !== null).map((v, i) => {
                  const active = mode === 'color' && (by === 'icon' ? !!current?.icon && (v === null ? current.icon.id === undefined : (v as IconRef).set === current.icon.set && (v as IconRef).id === current.icon.id)
                    : current?.color?.by === by && (wb.color(current.color.color) ?? null) === v)
                  return <LookChip key={i} by={by} value={v} active={active} onClick={() => {
                    if (mode === 'sortColor') return sort(by === 'icon' ? { by: 'icon', icon: v as IconRef } : { by: by === 'cell' ? 'cellColor' : 'fontColor', color: v as string })
                    setCol(by === 'icon' ? { icon: (v as IconRef | null) ?? { set: (list.find((x) => x !== null) as IconRef).set } } : { color: { by, ...(v ? { color: v as string } : {}) } })
                  }} />
                })}
              </div>
            </div>
          ))}
          <div className="fm-buttons"><button className="btn" onClick={() => setMode('list')}>Back</button></div>
        </div>
      )}
      {mode === 'conditions' && (
        <div className="fm-list fm-conditions">
          {item('Equals…', false, () => condition('equals'))}
          {kind === 'text' && <>
            {item('Does Not Equal…', false, () => condition('notEqual'))}
            {item('Begins With…', false, () => condition('beginsWith'))}
            {item('Ends With…', false, () => condition('endsWith'))}
            {item('Contains…', false, () => condition('contains'))}
            {item('Does Not Contain…', false, () => condition('notContains'))}
          </>}
          {kind === 'number' && <>
            {item('Does Not Equal…', false, () => condition('notEqual'))}
            {item('Greater Than…', false, () => condition('greaterThan'))}
            {item('Greater Than Or Equal To…', false, () => condition('greaterThanOrEqual'))}
            {item('Less Than…', false, () => condition('lessThan'))}
            {item('Less Than Or Equal To…', false, () => condition('lessThanOrEqual'))}
            {item('Between…', false, () => condition('greaterThanOrEqual', 'lessThanOrEqual'))}
            {item('Top 10…', !!current?.top10, () => setMode('top10'))}
            {AVERAGE_FILTERS.map(([t, l]) => item(l, current?.dynamic?.type === t, () => setCol({ dynamic: { type: t } })))}
          </>}
          {kind === 'date' && <>
            {item('Before…', false, () => condition('lessThan'))}
            {item('After…', false, () => condition('greaterThan'))}
            {item('Between…', false, () => condition('greaterThanOrEqual', 'lessThanOrEqual'))}
            {DATE_FILTERS.map(([t, l]) => item(l, current?.dynamic?.type === t, () => setCol({ dynamic: { type: t } })))}
            {item('All Dates in the Period', periods, () => setPeriods(!periods), true)}
            {periods && PERIOD_FILTERS.map(([t, l]) => <div key={t} className="fm-indent">{item(l, current?.dynamic?.type === t, () => setCol({ dynamic: { type: t } }))}</div>)}
          </>}
          {item('Custom Filter…', !!current?.custom, () => setMode('custom'))}
        </div>
      )}
      {mode === 'list' && (
        <>
          <input className="fm-search" placeholder="Search" aria-label="Search values" value={search} onChange={(e) => onSearch(e.target.value)} autoFocus />
          <div className="fm-list" aria-busy={pending}>
            {shownKeys.length > 0 ? (
              <label className="fm-check">
                <input type="checkbox" checked={allChecked} ref={(el) => { if (el) el.indeterminate = !allChecked && shownKeys.some((k) => ticks.has(k)) }} onChange={() => toggle(shownKeys)} />
                {searching ? '(Select All Search Results)' : '(Select All)'}
              </label>
            ) : <div className="fm-check muted">{pending || !found ? 'Loading…' : 'No matches'}</div>}
            {searching && shownKeys.length > 0 && (
              <label className="fm-check"><input type="checkbox" checked={addTo} onChange={(e) => setAddTo(e.target.checked)} />Add current selection to filter</label>
            )}
            {tree.length > 0 && <div role="tree" aria-label="Dates">{tree.map((y) => node(y, 0))}</div>}
            {visible.values.slice(0, MAX_SHOWN).map((v) => (
              <label key={v.text} className="fm-check">
                <input type="checkbox" checked={ticks.has(textKey(v.text))} onChange={() => toggle([textKey(v.text)])} />
                {v.text === '' ? '(Blanks)' : v.shown ?? v.text}
              </label>
            ))}
            {visible.values.length > MAX_SHOWN && <div className="fm-check muted">Not all items are shown. Search to find more.</div>}
          </div>
          <div className="fm-buttons">
            <button className="btn primary" onClick={okList} disabled={ticks.size === 0}>OK</button>
            <button className="btn" onClick={close}>Cancel</button>
          </div>
        </>
      )}
      {mode === 'custom' && (
        <div className="fm-custom">
          <div className="fm-title">Show rows where {colName}:</div>
          <div className="fm-cond">
            <select value={op1} onChange={(e) => setOp1(e.target.value)} aria-label="Condition 1">
              {CUSTOM_OPS.map(([id, label]) => <option key={id} value={id}>{(isDate && DATE_OPS[id]) || label}</option>)}
            </select>
            <input value={v1} onChange={(e) => setV1(e.target.value)} aria-label="Value 1" autoFocus />
          </div>
          <div className="fm-join">
            <label><input type="radio" checked={join === 'and'} onChange={() => setJoin('and')} /> And</label>
            <label><input type="radio" checked={join === 'or'} onChange={() => setJoin('or')} /> Or</label>
          </div>
          <div className="fm-cond">
            <select value={op2} onChange={(e) => setOp2(e.target.value)} aria-label="Condition 2">
              <option value="">(none)</option>
              {CUSTOM_OPS.map(([id, label]) => <option key={id} value={id}>{(isDate && DATE_OPS[id]) || label}</option>)}
            </select>
            <input value={v2} onChange={(e) => setV2(e.target.value)} aria-label="Value 2" disabled={!op2} />
          </div>
          <div className="fm-buttons">
            <button className="btn primary" onClick={okCustom}>OK</button>
            <button className="btn" onClick={() => setMode('list')}>Back</button>
          </div>
        </div>
      )}
      {mode === 'top10' && (
        <div className="fm-custom">
          <div className="fm-cond">
            <select value={top.top ? 'top' : 'bottom'} onChange={(e) => setTop({ ...top, top: e.target.value === 'top' })} aria-label="Top or bottom">
              <option value="top">Top</option>
              <option value="bottom">Bottom</option>
            </select>
            <input type="number" min={1} max={500} value={top.value} onChange={(e) => setTop({ ...top, value: Math.max(1, Math.min(500, Number(e.target.value) || 1)) })} aria-label="Count" style={{ width: 60 }} />
            <select value={top.percent ? 'percent' : 'items'} onChange={(e) => setTop({ ...top, percent: e.target.value === 'percent' })} aria-label="Items or percent">
              <option value="items">Items</option>
              <option value="percent">Percent</option>
            </select>
          </div>
          <div className="fm-buttons">
            <button className="btn primary" onClick={() => setCol({ top10: top })}>OK</button>
            <button className="btn" onClick={() => setMode('list')}>Back</button>
          </div>
        </div>
      )}
    </div>
  )
}
