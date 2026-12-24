/** Comparable snapshot of everything user-visible in a workbook (ids -> names, style ids -> styles). */
import type { Workbook } from '../../model/workbook'
import { keyToAddress } from '../../model/address'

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

export function workbookSnapshot(wb: Workbook): Json {
  const style = (id: number | undefined) => JSON.stringify(wb.styles.get(id ?? 0))
  return {
    props: wb.props,
    names: wb.names.map(n => ({ ...n, scopeSheetId: n.scopeSheetId ? wb.getSheet(n.scopeSheetId)?.name : undefined })),
    sheets: wb.sheets.map(s => ({
      name: s.name,
      props: stripIds(placedShapes(namedTables(wb, JSON.parse(JSON.stringify(s.props))))),
      cells: Object.fromEntries([...s.cells].sort((a, b) => a[0] - b[0]).map(([k, c]) => {
        const a = keyToAddress(k)
        return [`${a.row},${a.col}`, { value: c.value, formula: c.formula, arrayRange: c.arrayRange, spillParent: c.spillParent, style: style(c.styleId) }]
      })),
      rowHeights: [...s.rowHeights].sort((a, b) => a[0] - b[0]), colWidths: [...s.colWidths].sort((a, b) => a[0] - b[0]),
      hiddenRows: [...s.hiddenRows].sort((a, b) => a - b), hiddenCols: [...s.hiddenCols].sort((a, b) => a - b),
      rowStyles: [...s.rowStyles].map(([i, id]) => [i, style(id)]).sort((a, b) => (a[0] as number) - (b[0] as number)),
      colStyles: [...s.colStyles].map(([i, id]) => [i, style(id)]).sort((a, b) => (a[0] as number) - (b[0] as number)),
      comments: [...s.comments].sort((a, b) => a[0] - b[0]).map(([k, c]) => [k, c.text]),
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
