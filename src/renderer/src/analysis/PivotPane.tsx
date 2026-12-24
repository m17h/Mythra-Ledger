/**
 * PivotTable Fields pane. Opens on the right while a cell of a PivotTable is active (unless the
 * user closed it — PivotTable Analyze › Field List reopens it). Check fields to add them (numbers
 * go to Values, text and dates to Rows), drag them between Filters / Columns / Rows / Values, and use
 * a field's menu to reorder, move, remove, sort, filter or open its settings.
 * Every change is one undo step.
 */
import { useEffect, useState } from 'react'
import { ChevronDown, Filter, GripVertical, Search, X } from 'lucide-react'
import type { PivotFieldInfo } from '@core/commands'
import { cmd } from '../host/cmd'
import { after, docCall } from '../host/route'
import { useDocValue } from '../host/useDocValue'
import { valueFieldName } from '@core/pivot/compute'
import { DATE_UNIT_LABELS } from '@core/pivot/groups'
import type { PivotAxisField, PivotDateUnit, PivotDef, PivotFilterField, PivotValueField } from '@core/pivot/types'
import { useDoc } from '../state/doc'
import { addSlicer } from '../slicers/slicerActions'
import { useUi, type MenuItem } from '../state/ui'
import { MOTION, motionState, usePresentValue } from '../motion/presence'
import { useCharts } from '../charts/state'
import { useObjects } from '../objects/state'
import { useAnalysis } from './analysisActions'
import { changePivot, editPivot, fieldsOf, inTurn, pivotOf, rememberPivot, useActivePivot, usePivotMenu } from './pivotCalls'
import './analysis.css'
import { placeChip, removeFrom, VALUES_CHIP, valuesChipAt, type Area } from './logic'

const AREA_LABEL: Record<Area, string> = { filters: 'Filters', cols: 'Columns', rows: 'Rows', values: 'Values' }
const DRAG_TYPE = 'application/x-cellar-pivot-field'

interface DragData {
  field: string
  from: Area | null
  index: number
}

export function PivotFieldsPane(): React.JSX.Element | null {
  const active = useActivePivot()
  // One pane at a time: the Format pane of the pivot's chart takes its place.
  const format = useCharts((s) => s.pane), selected = useObjects((s) => s.selected)
  const hit = format && selected?.kind === 'chart' ? null : active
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

const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase()
const FIELD_AREAS = ['filters', 'cols', 'rows', 'values'] as const

function PaneBody({ sheetId, pivot: shown }: { sheetId: string; pivot: PivotDef }): React.JSX.Element {
  const pivot = shown
  const wb = useDoc((s) => s.workbook)
  const version = useDoc((s) => s.version)
  const [q, setQ] = useState('')
  const [over, setOver] = useState<Area | null>(null)
  /** Changes start from the definition as it is by then (see inTurn). */
  const latest = () => pivotOf(sheetId, shown.id)?.pivot ?? shown
  const { value: fields } = useDocValue(() => {
    if (pivot.readOnly) return []
    try {
      const r = fieldsOf(pivot)
      return r instanceof Promise ? r.catch(() => null) : r
    } catch {
      return null
    }
  }, [wb, pivot, version], [] as PivotFieldInfo[] | null)
  /** Suggested aggregation for a field (it scans the source column). */
  const suggest = (field: string) => after(docCall(wb, 'cmd', 'suggestValueField', cmd.suggestValueField, [pivot, field], true), (s) => s.agg)
  const info = (field: string) => fields?.find((x) => same(x.name, field))
  const used = (f: string, p = pivot) => FIELD_AREAS.some((a) => p[a].some((x) => same(x.field, f)))
  const apply = (patch: Partial<PivotDef> | null, label?: string, group?: string) => {
    if (!patch) return undefined
    rememberPivot(sheetId, pivot.id)
    // Dates dropped into Rows or Columns are grouped by their span, as Excel does.
    const fresh = group !== undefined && !used(group, latest()) && info(group)?.type === 'date' && info(group)?.kind === 'source' && !fields?.some((x) => x.base && same(x.base, group))
    return changePivot(patch, label, fresh ? [{ op: 'autoGroup', field: group! }] : [])
  }
  const size = (a: Area, p = pivot) => p[a].length + (valuesChipAt(p, a) >= 0 ? 1 : 0)
  const toggle = (field: string) => inTurn(() => {
    const pivot = latest()
    if (used(field, pivot)) {
      const not = (x: { field: string }) => !same(x.field, field)
      return apply({ rows: pivot.rows.filter(not), cols: pivot.cols.filter(not), filters: pivot.filters.filter(not), values: pivot.values.filter(not) }, 'Remove Field')
    }
    if (info(field)?.type === 'number' && info(field)?.kind !== 'group') return apply(placeChip(pivot, field, 'values', pivot.values.length, null, 0, 'sum'), 'Add Field')
    return apply(placeChip(pivot, field, 'rows', pivot.valuesOn === 'rows' && pivot.valuesAt === undefined ? pivot.rows.length : size('rows', pivot), null, 0), 'Add Field', field)
  })
  /** Move a chip; calculated fields can only be values. */
  const move = (field: string, to: Area, at: number, from: Area | null, index: number) => {
    if (to !== 'values' && info(field)?.kind === 'calc') return void useUi.getState().showMessage('Mythra Ledger', 'A calculated field can only be placed in Values.')
    void inTurn(() => after(to === 'values' && from !== 'values' && field !== VALUES_CHIP ? suggest(field) : undefined, (agg) => apply(placeChip(latest(), field, to, at, from, index, agg), 'Move Field', to === 'rows' || to === 'cols' ? field : undefined)))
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
    if (d.from === to && d.field !== VALUES_CHIP) {
      const chip = valuesChipAt(pivot, to)
      const shown = chip >= 0 && d.index >= chip ? d.index + 1 : d.index
      if (shown === at || shown + 1 === at) return
    }
    move(d.field, to, at, d.from, d.index)
  }
  const startDrag = (e: React.DragEvent, data: DragData) => {
    e.dataTransfer.setData(DRAG_TYPE, JSON.stringify(data))
    e.dataTransfer.effectAllowed = 'move'
  }
  const openMenu = (e: React.MouseEvent, items: MenuItem[]) => {
    const r = (e.currentTarget as HTMLElement).getBoundingClientRect()
    useUi.getState().set({ menu: { x: r.left, y: r.bottom + 2, items } })
  }
  /** `at`: place among the chips of the area, `index` among its fields. */
  const chipMenu = (area: Area, at: number, index: number, e: React.MouseEvent) => {
    const n = size(area)
    const values = index < 0
    const field = values ? VALUES_CHIP : pivot[area][index].field
    const go = (to: Area, place: number) => () => move(field, to, place, area, index)
    const items: MenuItem[] = [
      { label: 'Move Up', disabled: at === 0, action: go(area, at - 1) },
      { label: 'Move Down', disabled: at >= n - 1, action: go(area, at + 2) },
      { label: 'Move to Beginning', disabled: at === 0, action: go(area, 0) },
      { label: 'Move to End', disabled: at >= n - 1, action: go(area, n) },
      { separator: true },
      ...(values ? (['rows', 'cols'] as Area[]) : (['filters', 'rows', 'cols', 'values'] as Area[])).filter((a) => a !== area && (a === 'values' || info(field)?.kind !== 'calc')).map((a) => ({ label: `Move to ${a === 'filters' ? 'Report Filter' : a === 'rows' ? 'Row Labels' : a === 'cols' ? 'Column Labels' : 'Values'}`, action: go(a, size(a)) }))
    ]
    if (values) return openMenu(e, items)
    items.push({ separator: true }, { label: 'Remove Field', action: () => void apply(removeFrom(pivot, area, index), 'Remove Field') }, { separator: true })
    const dialog = (what: 'field' | 'group') => () => useUi.getState().openDialog({ type: 'pivot', what, sheetId, pivotId: pivot.id, field })
    if (area === 'values') items.push({ label: 'Value Field Settings…', action: () => useUi.getState().openDialog({ type: 'pivotValueField', sheetId, pivotId: pivot.id, index }) })
    else {
      const grouped = info(field)?.by
      const r = (e.currentTarget as HTMLElement).getBoundingClientRect()
      items.push({ label: area === 'filters' ? 'Select Items…' : 'Sort and Filter…', action: () => usePivotMenu.setState({ open: { sheetId, pivotId: pivot.id, area, fields: [index], x: r.left - 180, y: r.bottom + 2 } }) })
      if (info(field)?.type !== 'text') items.push({ label: 'Group Field…', action: dialog('group') })
      if (grouped) items.push({ label: 'Ungroup', action: () => void editPivot([{ op: 'ungroup', field }], 'Ungroup', { sheetId, pivot }) })
      items.push({ label: 'Add as Slicer', action: () => void addSlicer({ pivot: pivot.id, sheetId }, [field], false) }, ...(info(field)?.type === 'date' && !grouped ? [{ label: 'Add as Timeline', action: () => void addSlicer({ pivot: pivot.id, sheetId }, [field], true) }] : []))
      items.push({ label: 'Field Settings…', action: dialog('field') })
    }
    openMenu(e, items)
  }
  const fieldMenu = (field: string, calc: boolean, date: boolean, e: React.MouseEvent) => {
    e.preventDefault()
    const to = (label: string, a: Area): MenuItem => ({ label, action: () => move(field, a, size(a), null, 0) }), target = { pivot: pivot.id, sheetId }
    const items: MenuItem[] = [...(calc ? [] : [to('Add to Report Filter', 'filters'), to('Add to Row Labels', 'rows'), to('Add to Column Labels', 'cols')]), to('Add to Values', 'values'),
      ...(calc ? [] : [{ separator: true }, { label: 'Add as Slicer', action: () => void addSlicer(target, [field], false) }, { label: 'Add as Timeline', disabled: !date, action: () => void addSlicer(target, [field], true) }])]
    const r = (e.currentTarget as HTMLElement).getBoundingClientRect()
    useUi.getState().set({ menu: { x: e.clientX || r.left + 20, y: e.clientY || r.bottom, items } })
  }
  const isFiltered = (h: string) => pivot.filters.some((f) => same(f.field, h) && f.selected) || [...pivot.rows, ...pivot.cols, ...(pivot.offReport ?? [])].some((f) => same(f.field, h) && (f.hidden?.length || f.labelFilter || f.valueFilter))
  const visible = (fields ?? []).filter((h) => !q || h.name.toLowerCase().includes(q.toLowerCase()))
  const head = (
    <div className="pv-pane-head">
      <span>PivotTable Fields</span>
      <button className="icon-btn" aria-label="Close PivotTable Fields" title="Close" onClick={() => useAnalysis.setState({ fieldListHidden: true })}>
        <X size={14} />
      </button>
    </div>
  )
  if (pivot.readOnly) {
    return (
      <>
        {head}
        <div className="pv-pane-body">
          <b>{pivot.name} can’t be changed here</b>
          <div>{pivot.readOnly}</div>
          <div className="pv-hint">The report shows its last saved values. It is kept exactly as it is and written back to the file unchanged, so it stays live in Excel.</div>
        </div>
      </>
    )
  }
  return (
    <>
      {head}
      <div className="pv-pane-body">
        <div className="pv-hint">Choose fields to add to report:</div>
        <div className="pv-search">
          <Search size={13} />
          <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="Search" aria-label="Search fields" />
        </div>
        <div className="pv-fields" role="list">
          {!fields && <div className="error-text small">The source data can’t be read. Use Change Data Source.</div>}
          {visible.map(({ name: h, kind, type, by, base, formula }) => (
            <div key={h} className="pv-field" role="listitem" draggable onContextMenu={(e) => fieldMenu(h, kind === 'calc', type === 'date', e)} title={kind === 'calc' ? `${h} = ${formula}` : kind === 'group' ? `${base} by ${by === 'items' ? 'groups' : DATE_UNIT_LABELS[by as PivotDateUnit]?.toLowerCase() ?? by}` : h} onDragStart={(e) => startDrag(e, { field: h, from: null, index: -1 })}>
              <label className="check">
                <input type="checkbox" checked={used(h)} onChange={() => void toggle(h)} /> <span>{h}</span>
              </label>
              {kind === 'calc' && <span className="pv-tag" aria-label="Calculated field">fx</span>}
              {isFiltered(h) && <Filter size={12} aria-label="Filtered" />}
            </div>
          ))}
        </div>
        <div className="pv-hint">Drag fields between areas below:</div>
        <div className="pv-areas">
          {FIELD_AREAS.map((area) => {
            const chip = valuesChipAt(pivot, area)
            const chips = pivot[area].map((_, i) => i)
            if (chip >= 0) chips.splice(chip, 0, -1)
            return (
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
                onDrop={(e) => drop(area, chips.length, e)}
                aria-label={AREA_LABEL[area]}
              >
                <div className="pv-area-title">{area === 'values' ? 'Σ ' : ''}{AREA_LABEL[area]}</div>
                {chips.map((i, at) => {
                  const f = pivot[area][i] as (PivotAxisField & PivotFilterField) | undefined
                  const text = !f ? VALUES_CHIP : area === 'values' ? valueFieldName(pivot.values[i] as PivotValueField) : f.name ?? f.field
                  return (
                    <div
                      key={`${f?.field}-${i}`}
                      className="pv-chip"
                      title={text}
                      draggable
                      onDragStart={(e) => startDrag(e, { field: f?.field ?? VALUES_CHIP, from: area, index: i })}
                      onDragOver={(e) => e.dataTransfer.types.includes(DRAG_TYPE) && e.preventDefault()}
                      onDrop={(e) => {
                        e.stopPropagation()
                        drop(area, at, e)
                      }}
                    >
                      <GripVertical size={12} className="pv-grip" />
                      <span className="pv-chip-name">{text}</span>
                      <button className="icon-btn pv-chip-menu" aria-label={`${text} options`} title={`${text} options`} onClick={(e) => chipMenu(area, at, i, e)}>
                        <ChevronDown size={12} />
                      </button>
                    </div>
                  )
                })}
              </div>
            )
          })}
        </div>
      </div>
    </>
  )
}
