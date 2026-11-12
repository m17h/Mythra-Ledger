/**
 * PivotTable Fields pane. Opens on the right while a cell of a PivotTable is active (unless the
 * user closed it — PivotTable Analyze › Field List reopens it). Check fields to add them (numbers
 * go to Values, text to Rows), drag them between Filters / Columns / Rows / Values, and use a
 * field's menu to reorder, move, remove, sort, filter items or open Value Field Settings.
 * Every change is one undo step.
 */
import { useEffect, useMemo, useState } from 'react'
import { ChevronDown, Filter, GripVertical, Search, X } from 'lucide-react'
import { cmd } from '../host/cmd'
import { after, docCall, isPromise } from '../host/route'
import { useDocValue } from '../host/useDocValue'
import { valueFieldName } from '@core/pivot/compute'
import type { PivotAxisField, PivotDef, PivotFilterField, PivotValueField } from '@core/pivot/types'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem } from '../state/ui'
import { MOTION, motionState, usePresentValue } from '../motion/presence'
import { changePivot, rememberPivot, useAnalysis } from './analysisActions'
import './analysis.css'
import { placeField, removeFrom, type Area } from './logic'

const AREA_LABEL: Record<Area, string> = { filters: 'Filters', cols: 'Columns', rows: 'Rows', values: 'Values' }
const DRAG_TYPE = 'application/x-cellar-pivot-field'

interface DragData {
  field: string
  from: Area | null
  index: number
}

function usePivotForPane(): { sheetId: string; pivot: PivotDef } | null {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const sel = useDoc((s) => s.selection)
  useDoc((s) => s.version)
  const p = cmd.pivotAt(wb, sheetId, sel.active.row, sel.active.col)
  return p ? { sheetId, pivot: p } : null
}

export function PivotFieldsPane(): React.JSX.Element | null {
  const hit = usePivotForPane()
  const hidden = useAnalysis((s) => s.fieldListHidden)
  useEffect(() => {
    if (hit) rememberPivot(hit.sheetId, hit.pivot.id)
  }, [hit?.sheetId, hit?.pivot.id])
  const shown = usePresentValue(hit && !hidden ? hit : null, MOTION.base)
  if (!shown.value) return null
  return (
    <aside className="pv-pane" data-motion="slide-right" data-state={motionState(shown.closing)} inert={shown.closing} aria-label="PivotTable Fields">
      <PaneBody sheetId={shown.value.sheetId} pivot={hit?.pivot ?? shown.value.pivot} />
    </aside>
  )
}

function PaneBody({ sheetId, pivot }: { sheetId: string; pivot: PivotDef }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const version = useDoc((s) => s.version)
  const [q, setQ] = useState('')
  const [over, setOver] = useState<Area | null>(null)
  const [filterFor, setFilterFor] = useState<{ area: Area; index: number } | null>(null)
  const { value: preview } = useDocValue(() => {
    try {
      const r = docCall(wb, 'cmd', 'previewPivot', cmd.previewPivot, [pivot], true)
      return isPromise(r) ? r.catch(() => null) : r
    } catch {
      return null
    }
  }, [wb, pivot, version], null as ReturnType<typeof cmd.previewPivot> | null)
  const headers = preview?.source.headers ?? []
  /** Suggested aggregation for a field (it scans the source column). */
  const suggest = (field: string) => after(docCall(wb, 'cmd', 'suggestValueField', cmd.suggestValueField, [pivot, field], true), (s) => s.agg)
  const used = (f: string) => {
    const k = f.toLowerCase()
    return [...pivot.rows, ...pivot.cols, ...pivot.filters, ...pivot.values].some((x) => x.field.toLowerCase() === k)
  }
  const apply = (patch: Partial<PivotDef>, label?: string) => {
    rememberPivot(sheetId, pivot.id)
    void changePivot(patch, label)
  }
  const toggle = (field: string) => {
    const k = field.toLowerCase()
    if (used(field)) {
      const not = (x: { field: string }) => x.field.toLowerCase() !== k
      apply({ rows: pivot.rows.filter(not), cols: pivot.cols.filter(not), filters: pivot.filters.filter(not), values: pivot.values.filter(not) }, 'Remove Field')
      return
    }
    void after(suggest(field), (agg) => {
      const numeric = agg === 'sum'
      apply(numeric ? placeField(pivot, field, 'values', pivot.values.length, null, 0, 'sum') : placeField(pivot, field, 'rows', pivot.rows.length, null, 0), 'Add Field')
    })
  }
  const drop = (to: Area, at: number, e: React.DragEvent) => {
    e.preventDefault()
    setOver(null)
    let d: DragData
    try {
      d = JSON.parse(e.dataTransfer.getData(DRAG_TYPE))
    } catch {
      return
    }
    if (d.from === to && (d.index === at || d.index + 1 === at)) return
    void after(to === 'values' && d.from !== 'values' ? suggest(d.field) : undefined, (agg) => apply(placeField(pivot, d.field, to, at, d.from, d.index, agg), 'Move Field'))
  }
  const startDrag = (e: React.DragEvent, data: DragData) => {
    e.dataTransfer.setData(DRAG_TYPE, JSON.stringify(data))
    e.dataTransfer.effectAllowed = 'move'
  }
  const chipMenu = (area: Area, index: number, e: React.MouseEvent) => {
    const item = pivot[area][index] as { field: string }
    const n = (pivot[area] as unknown[]).length
    const move = (to: Area, at: number) => () => void after(to === 'values' ? suggest(item.field) : undefined, (agg) => apply(placeField(pivot, item.field, to, at, area, index, agg), 'Move Field'))
    const items: MenuItem[] = [
      { label: 'Move Up', disabled: index === 0, action: move(area, index - 1) },
      { label: 'Move Down', disabled: index >= n - 1, action: move(area, index + 2) },
      { label: 'Move to Beginning', disabled: index === 0, action: move(area, 0) },
      { label: 'Move to End', disabled: index >= n - 1, action: move(area, n) },
      { separator: true },
      ...(['filters', 'rows', 'cols', 'values'] as Area[]).filter((a) => a !== area).map((a) => ({ label: `Move to ${a === 'filters' ? 'Report Filter' : a === 'rows' ? 'Row Labels' : a === 'cols' ? 'Column Labels' : 'Values'}`, action: move(a, (pivot[a] as unknown[]).length) })),
      { separator: true },
      { label: 'Remove Field', action: () => apply(removeFrom(pivot, area, index), 'Remove Field') }
    ]
    if (area === 'values') items.push({ separator: true }, { label: 'Value Field Settings…', action: () => useUi.getState().openDialog({ type: 'pivotValueField', sheetId, pivotId: pivot.id, index }) })
    if (area === 'rows' || area === 'cols') {
      const f = pivot[area][index]
      const setField = (patch: Partial<PivotAxisField>) => apply({ [area]: pivot[area].map((x, i) => (i === index ? { ...x, ...patch } : x)) } as Partial<PivotDef>, 'Sort')
      items.push(
        { separator: true },
        { label: 'Sort A to Z', checked: f.sort !== 'desc' && !f.sortByValue, action: () => setField({ sort: 'asc', sortByValue: undefined }) },
        { label: 'Sort Z to A', checked: f.sort === 'desc' && !f.sortByValue, action: () => setField({ sort: 'desc', sortByValue: undefined }) },
        ...(pivot.values.length ? [{ label: `Sort by ${valueFieldName(pivot.values[0])} (Largest to Smallest)`, checked: f.sortByValue?.order === 'desc', action: () => setField({ sortByValue: { value: 0, order: 'desc' } }) }] : []),
        { label: 'Filter Items…', action: () => setFilterFor({ area, index }) }
      )
    }
    if (area === 'filters') items.push({ separator: true }, { label: 'Select Items…', action: () => setFilterFor({ area, index }) })
    const r = (e.currentTarget as HTMLElement).getBoundingClientRect()
    useUi.getState().set({ menu: { x: r.left, y: r.bottom + 2, items } })
  }
  const visible = headers.filter((h) => !q || h.toLowerCase().includes(q.toLowerCase()))
  return (
    <>
      <div className="pv-pane-head">
        <span>PivotTable Fields</span>
        <button className="icon-btn" aria-label="Close PivotTable Fields" title="Close" onClick={() => useAnalysis.setState({ fieldListHidden: true })}>
          <X size={14} />
        </button>
      </div>
      <div className="pv-pane-body">
        <div className="pv-hint">Choose fields to add to report:</div>
        <div className="pv-search">
          <Search size={13} />
          <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="Search" aria-label="Search fields" />
        </div>
        <div className="pv-fields" role="list">
          {!preview && <div className="error-text small">The source data can’t be read. Use Change Data Source.</div>}
          {visible.map((h) => (
            <div key={h} className="pv-field" role="listitem" draggable onDragStart={(e) => startDrag(e, { field: h, from: null, index: -1 })}>
              <label className="check">
                <input type="checkbox" checked={used(h)} onChange={() => toggle(h)} /> {h}
              </label>
              {(pivot.filters.some((f) => f.field.toLowerCase() === h.toLowerCase() && f.selected) || [...pivot.rows, ...pivot.cols].some((f) => f.field.toLowerCase() === h.toLowerCase() && f.hidden?.length)) && <Filter size={12} aria-label="Filtered" />}
            </div>
          ))}
        </div>
        <div className="pv-hint">Drag fields between areas below:</div>
        <div className="pv-areas">
          {(['filters', 'cols', 'rows', 'values'] as Area[]).map((area) => (
            <div
              key={area}
              className={`pv-area ${over === area ? 'over' : ''}`}
              onDragOver={(e) => {
                if (e.dataTransfer.types.includes(DRAG_TYPE)) {
                  e.preventDefault()
                  setOver(area)
                }
              }}
              onDragLeave={() => setOver((o) => (o === area ? null : o))}
              onDrop={(e) => drop(area, (pivot[area] as unknown[]).length, e)}
              aria-label={AREA_LABEL[area]}
            >
              <div className="pv-area-title">{area === 'values' ? 'Σ ' : ''}{AREA_LABEL[area]}</div>
              {(pivot[area] as { field: string }[]).map((f, i) => (
                <div
                  key={`${f.field}-${i}`}
                  className="pv-chip"
                  draggable
                  onDragStart={(e) => startDrag(e, { field: f.field, from: area, index: i })}
                  onDragOver={(e) => e.dataTransfer.types.includes(DRAG_TYPE) && e.preventDefault()}
                  onDrop={(e) => {
                    e.stopPropagation()
                    drop(area, i, e)
                  }}
                >
                  <GripVertical size={12} className="pv-grip" />
                  <span className="pv-chip-name">{area === 'values' ? valueFieldName(f as PivotValueField) : f.field}</span>
                  <button className="icon-btn pv-chip-menu" aria-label={`${f.field} options`} onClick={(e) => chipMenu(area, i, e)}>
                    <ChevronDown size={12} />
                  </button>
                </div>
              ))}
            </div>
          ))}
        </div>
        {filterFor && <ItemFilter pivot={pivot} items={preview?.result.items ?? {}} area={filterFor.area} index={filterFor.index} onDone={(patch) => { setFilterFor(null); if (patch) apply(patch, 'Filter') }} />}
      </div>
    </>
  )
}

function ItemFilter(props: { pivot: PivotDef; items: Record<string, string[]>; area: Area; index: number; onDone: (patch: Partial<PivotDef> | null) => void }): React.JSX.Element | null {
  const { pivot, area, index } = props
  const field = (pivot[area][index] as { field: string } | undefined)?.field
  const key = Object.keys(props.items).find((k) => k.toLowerCase() === field?.toLowerCase())
  const all = key ? props.items[key] : []
  const initial = useMemo(() => {
    if (area === 'filters') {
      const sel = (pivot.filters[index]?.selected ?? all).map((x) => x.toLowerCase())
      return new Set(all.filter((x) => sel.includes(x.toLowerCase())))
    }
    const hid = ((pivot[area] as PivotAxisField[])[index]?.hidden ?? []).map((x) => x.toLowerCase())
    return new Set(all.filter((x) => !hid.includes(x.toLowerCase())))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])
  const [on, setOn] = useState<Set<string>>(initial)
  if (!field) return null
  const flip = (x: string) => setOn((s) => {
    const n = new Set(s)
    if (n.has(x)) n.delete(x)
    else n.add(x)
    return n
  })
  const ok = () => {
    if (!on.size) return
    if (area === 'filters') {
      const selected = on.size === all.length ? undefined : all.filter((x) => on.has(x))
      props.onDone({ filters: pivot.filters.map((f, i) => (i === index ? { field: f.field, ...(selected ? { selected } : {}) } : f)) })
    } else {
      const hidden = all.filter((x) => !on.has(x))
      props.onDone({ [area]: (pivot[area] as PivotAxisField[]).map((f, i) => (i === index ? { ...f, hidden: hidden.length ? hidden : undefined } : f)) } as Partial<PivotDef>)
    }
  }
  return (
    <div className="pv-itemfilter" role="group" aria-label={`Filter ${field}`}>
      <div className="pv-area-title">{area === 'filters' ? 'Select items' : 'Show items'}: {field}</div>
      <label className="check">
        <input type="checkbox" checked={on.size === all.length} onChange={() => setOn(on.size === all.length ? new Set() : new Set(all))} /> (Select All)
      </label>
      <div className="pv-itemlist">
        {all.map((x) => (
          <label key={x} className="check">
            <input type="checkbox" checked={on.has(x)} onChange={() => flip(x)} /> {x}
          </label>
        ))}
      </div>
      <div className="row gap pv-itemfilter-buttons">
        <button className="btn primary" disabled={!on.size} onClick={ok}>OK</button>
        <button className="btn" onClick={() => props.onDone(null)}>Cancel</button>
      </div>
    </div>
  )
}
