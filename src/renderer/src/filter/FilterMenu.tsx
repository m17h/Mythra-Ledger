/**
 * AutoFilter dropdown: sort, value checklist with search, text/number conditions, top 10.
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import { colToLetters } from '@core/model/address'
import { cmd } from '../host/cmd'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { CUSTOM_OPS, distinctValues, type ColumnFilter } from './logic'
import type { CellValue } from '@core/model/types'
import { useDocValue } from '../host/useDocValue'
import { docCall, docQuery } from '../host/route'
import { filterCmd } from '../host/cmd'
const { applyAutoFilter } = filterCmd
import { focusGrid } from '../grid/controller'
import { findTable, tableAutoFilter } from '@core/model/tables'
import { trapTabKey } from '../dialogs/focus'
import { MOTION, motionState, usePresentValue } from '../motion/presence'
import type { FilterMenuState } from '../state/ui'

export function FilterMenu(): React.JSX.Element | null {
  const live = useUi((s) => s.filterMenu)
  // Keep the last menu on screen while it animates out; a menu for another column remounts.
  const { value: fm, closing } = usePresentValue(live, MOTION.fast)
  if (!fm) return null
  return <FilterMenuBody key={`${fm.sheetId}:${fm.tableId ?? ''}:${fm.col}:${fm.x},${fm.y}`} fm={fm} closing={closing} />
}

function FilterMenuBody({ fm, closing }: { fm: FilterMenuState; closing: boolean }): React.JSX.Element | null {
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  const ref = useRef<HTMLDivElement>(null)
  const sheet = fm ? wb.getSheet(fm.sheetId) : undefined
  const table = fm.tableId ? findTable(wb, fm.tableId)?.table : undefined
  // A table's filter looks like a sheet filter over the table (without its total row).
  const af = useMemo(() => (fm.tableId ? table && tableAutoFilter(table) : sheet?.props.autoFilter), [fm.tableId, table, sheet?.props.autoFilter])
  const current: ColumnFilter | undefined = fm && af ? af.columns[fm.col] : undefined
  // Distinct values of the whole filter column (the replica only holds the visible rows).
  const { value: values } = useDocValue(() => (fm && sheet && af ? docCall(wb, 'filter', 'distinctValues', distinctValues, [sheet, af.range, fm.col], true) : []), [fm, sheet, af, wb], [] as ReturnType<typeof distinctValues>)
  const { value: headerCell } = useDocValue(() => (fm && af ? docQuery<CellValue[]>('rowValues', { row: af.range.start.row, c1: fm.col, c2: fm.col }) : [null]), [fm, af], [null] as CellValue[])
  const [search, setSearch] = useState('')
  const [checked, setChecked] = useState<Set<string>>(new Set())
  const [mode, setMode] = useState<'list' | 'custom' | 'top10'>('list')
  const [op1, setOp1] = useState('equals')
  const [v1, setV1] = useState('')
  const [join, setJoin] = useState<'and' | 'or'>('and')
  const [op2, setOp2] = useState('')
  const [v2, setV2] = useState('')
  const [top, setTop] = useState({ top: true, value: 10, percent: false })

  useEffect(() => {
    // While closing, keep showing what the user saw rather than resetting to the new filter.
    if (closing) return
    setSearch('')
    setMode('list')
    const allowed = current?.values ? new Set(current.values.map((v) => String(v ?? ''))) : new Set(values.map((v) => v.text))
    setChecked(allowed)
    const c = current?.custom ?? []
    setOp1(c[0]?.operator.replace(/^or:/, '') ?? 'equals')
    setV1(c[0]?.value ?? '')
    setOp2(c[1]?.operator.replace(/^or:/, '') ?? '')
    setV2(c[1]?.value ?? '')
    setJoin(c.some((x) => x.operator.startsWith('or:')) ? 'or' : 'and')
    if (current?.top10) setTop(current.top10)
  }, [fm, values])

  useEffect(() => {
    if (closing) return
    const h = (e: MouseEvent) => {
      if (!ref.current?.contains(e.target as Node)) close()
    }
    window.addEventListener('mousedown', h)
    return () => window.removeEventListener('mousedown', h)
  }, [fm, closing])

  if (!sheet || !af) return null
  const close = () => {
    useUi.getState().set({ filterMenu: null })
    focusGrid()
  }
  const numeric = values.filter((v) => v.text !== '').every((v) => v.numeric) && values.some((v) => v.numeric)
  const visible = values.filter((v) => (v.text || '(Blanks)').toLowerCase().includes(search.toLowerCase()))
  const allChecked = visible.every((v) => checked.has(v.text))
  const header = headerCell[0] ?? null
  const colName = typeof header === 'string' && header ? `"${header}"` : `Column ${colToLetters(fm.col)}`

  const setCol = (f: ColumnFilter | undefined) => {
    const columns = { ...af.columns }
    if (f) columns[fm.col] = f
    else delete columns[fm.col]
    applyAutoFilter(wb, sheet.id, { ...af, columns }, 'Filter', fm.tableId)
    close()
  }
  const sort = (descending: boolean) => {
    wb.transact('Sort', () => {
      cmd.sortRange(wb, sheet.id, af.range, [{ col: fm.col, descending }], true)
      // Rows moved: the filter hides by row, so it is applied again with the sort noted in it.
      applyAutoFilter(wb, sheet.id, { ...af, sort: [{ col: fm.col, descending }] }, 'Sort', fm.tableId)
    })
    close()
  }
  const okList = () => {
    if (values.every((v) => checked.has(v.text))) return setCol(undefined)
    setCol({ values: values.filter((v) => checked.has(v.text)).map((v) => v.text) })
  }
  const okCustom = () => {
    const c: { operator: string; value: string }[] = []
    const pre = join === 'or' ? 'or:' : ''
    if (op1) c.push({ operator: pre + op1, value: v1 })
    if (op2) c.push({ operator: pre + op2, value: v2 })
    setCol(c.length ? { custom: c } : undefined)
  }

  const left = Math.min(fm.x, window.innerWidth - 270)
  const topPos = Math.min(fm.y, window.innerHeight - 440)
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
          else if (checked.size > 0) okList()
        }
      }}>
      <button className="fm-item" onClick={() => sort(false)}>{numeric ? 'Sort Smallest to Largest' : 'Sort A to Z'}</button>
      <button className="fm-item" onClick={() => sort(true)}>{numeric ? 'Sort Largest to Smallest' : 'Sort Z to A'}</button>
      <div className="fm-sep" />
      <button className="fm-item" disabled={!current} onClick={() => setCol(undefined)}>Clear Filter From {colName}</button>
      <button className={`fm-item ${mode === 'custom' ? 'active' : ''}`} onClick={() => setMode(mode === 'custom' ? 'list' : 'custom')}>{numeric ? 'Number Filters' : 'Text Filters'} ▸</button>
      {numeric && <button className={`fm-item ${mode === 'top10' ? 'active' : ''}`} onClick={() => setMode(mode === 'top10' ? 'list' : 'top10')}>Top 10… ▸</button>}
      <div className="fm-sep" />
      {mode === 'list' && (
        <>
          <input className="fm-search" placeholder="Search" aria-label="Search values" value={search} onChange={(e) => setSearch(e.target.value)} autoFocus />
          <div className="fm-list">
            <label className="fm-check">
              <input
                type="checkbox"
                checked={allChecked}
                onChange={() => {
                  const n = new Set(checked)
                  for (const v of visible) allChecked ? n.delete(v.text) : n.add(v.text)
                  setChecked(n)
                }}
              />
              (Select All)
            </label>
            {visible.map((v) => (
              <label key={v.text} className="fm-check">
                <input
                  type="checkbox"
                  checked={checked.has(v.text)}
                  onChange={() => {
                    const n = new Set(checked)
                    n.has(v.text) ? n.delete(v.text) : n.add(v.text)
                    setChecked(n)
                  }}
                />
                {v.text === '' ? '(Blanks)' : v.text}
              </label>
            ))}
          </div>
          <div className="fm-buttons">
            <button className="btn primary" onClick={okList} disabled={checked.size === 0}>OK</button>
            <button className="btn" onClick={close}>Cancel</button>
          </div>
        </>
      )}
      {mode === 'custom' && (
        <div className="fm-custom">
          <div className="fm-title">Show rows where {colName}:</div>
          <div className="fm-cond">
            <select value={op1} onChange={(e) => setOp1(e.target.value)} aria-label="Condition 1">
              {CUSTOM_OPS.map(([id, label]) => <option key={id} value={id}>{label}</option>)}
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
              {CUSTOM_OPS.map(([id, label]) => <option key={id} value={id}>{label}</option>)}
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
            <input type="number" min={1} value={top.value} onChange={(e) => setTop({ ...top, value: Math.max(1, Number(e.target.value) || 1) })} aria-label="Count" style={{ width: 60 }} />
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
