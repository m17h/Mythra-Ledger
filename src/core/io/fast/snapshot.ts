/** Comparable snapshot of everything user-visible in a workbook (ids -> names, style ids -> styles). */
import type { Workbook } from '../../model/workbook'
import { keyToAddress } from '../../model/address'
import type { SlicerCache } from '../../slicers/types'

type Json = any
const stripIds = (v: Json): Json => {
  if (Array.isArray(v)) return v.map(stripIds)
  if (v && typeof v === 'object') return Object.fromEntries(Object.entries(v).filter(([k]) => k !== 'id' && k !== 'sheetId' && k !== 'scopeSheetId').map(([k, x]) => [k, stripIds(x)]))
  return v
}

/** PivotTables on a table hold its (new) id: compare the table they mean. */
function namedTables(wb: Workbook, props: Json): Json {
  for (const p of props.pivots ?? []) if (p.source.table) p.source.table = wb.sheets.flatMap(s => s.props.tables).find(t => t.id === p.source.table)?.name
  return props
}

/** Groups and connectors name shapes by their (new) id: compare their place in the list. */
function placedShapes(props: Json): Json {
  const all: Json[] = [...(props.shapes ?? []), ...(props.images ?? []), ...(props.charts ?? [])], at = (id: string) => all.findIndex((o) => o.id === id)
  for (const o of all) { if (o.group) o.group = at(o.group); for (const e of Object.values(o.ends ?? {}) as Json[]) e.shape = at(e.id) }
  return props
}

/** What a slicer filters by name: ids differ from one import to the next. */
function slicer(wb: Workbook, { id: _id, table, column, pivots, ...rest }: SlicerCache): Json {
  const t = wb.sheets.flatMap(s => s.props.tables).find(x => x.id === table)
  return { ...rest, table: t?.name, column: t?.columns.find(c => c.id === column)?.name, pivots: pivots?.map(p => wb.sheets.flatMap(s => s.props.pivots ?? []).find(x => x.id === p)?.name) }
}
function namedSlicers(wb: Workbook, p: Json): Json {
  for (const s of p.shapes ?? []) if (s.slicer) s.slicer.cache = wb.props.slicers?.find(c => c.id === s.slicer.cache)?.name
  for (const t of p.tables ?? []) for (const c of t.columns) delete c.id
  return p
}

export function workbookSnapshot(wb: Workbook): Json {
  const style = (id: number | undefined) => JSON.stringify(wb.styles.get(id ?? 0))
  return {
    props: { ...wb.props, ...(wb.props.slicers ? { slicers: wb.props.slicers.map(c => slicer(wb, c)) } : {}), ...(wb.props.customViews ? { customViews: wb.props.customViews.map(v => ({ ...v, sheetId: wb.getSheet(v.sheetId ?? '')?.name, sheets: Object.fromEntries(Object.entries(v.sheets).map(([id, s]) => [wb.getSheet(id)?.name, s])) })) } : {}),
      ...(wb.props.windows ? { windows: wb.props.windows.map(w => ({ ...w, sheet: wb.getSheet(w.sheet ?? '')?.name, sheets: Object.fromEntries(Object.entries(w.sheets).map(([id, s]) => [wb.getSheet(id)?.name, s])) })) } : {}) },
    names: wb.names.map(n => ({ ...n, scopeSheetId: n.scopeSheetId ? wb.getSheet(n.scopeSheetId)?.name : undefined })),
    sheets: wb.sheets.map(s => ({
      name: s.name,
      props: stripIds(placedShapes(namedTables(wb, namedSlicers(wb, JSON.parse(JSON.stringify(s.props)))))),
      cells: Object.fromEntries([...s.cells].sort((a, b) => a[0] - b[0]).map(([k, c]) => {
        const a = keyToAddress(k)
        return [`${a.row},${a.col}`, { value: c.value, formula: c.formula, arrayRange: c.arrayRange, spillParent: c.spillParent, style: style(c.styleId) }]
      })),
      rowHeights: [...s.rowHeights].sort((a, b) => a[0] - b[0]), colWidths: [...s.colWidths].sort((a, b) => a[0] - b[0]),
      hiddenRows: [...s.hiddenRows].sort((a, b) => a - b), hiddenCols: [...s.hiddenCols].sort((a, b) => a - b), bestFit: [...s.bestFit].sort((a, b) => a - b),
      rowStyles: [...s.rowStyles].map(([i, id]) => [i, style(id)]).sort((a, b) => (a[0] as number) - (b[0] as number)),
      colStyles: [...s.colStyles].map(([i, id]) => [i, style(id)]).sort((a, b) => (a[0] as number) - (b[0] as number)),
      comments: [...s.comments].sort((a, b) => a[0] - b[0]).map(([k, c]) => [k, c]),
      hyperlinks: [...s.hyperlinks].sort((a, b) => a[0] - b[0])
    }))
  }
}

/** First differing path between two JSON values, or null. */
export function firstDifference(a: Json, b: Json, path = ''): string | null {
  if (Object.is(a, b)) return null
  if (typeof a !== typeof b || a === null || b === null || typeof a !== 'object') {
    if (typeof a === 'number' && typeof b === 'number' && Number.isNaN(a) && Number.isNaN(b)) return null
    return `${path}: ${JSON.stringify(a)?.slice(0, 200)} !== ${JSON.stringify(b)?.slice(0, 200)}`
  }
  const keys = new Set([...Object.keys(a), ...Object.keys(b)])
  for (const k of keys) {
    if (a[k] === undefined && b[k] === undefined) continue
    const d = firstDifference(a[k], b[k], `${path}.${k}`)
    if (d) return d
  }
  return null
}
