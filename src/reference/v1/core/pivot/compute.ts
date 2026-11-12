/**
 * Pure PivotTable computation: source grid + definition -> report cells (values + roles).
 * No workbook access; commands/pivot.ts reads the source and writes the report.
 *
 * Layout follows Excel:
 *  - report filters first ("Region | (All)"), a blank row, then the body
 *  - compact form: one "Row Labels" column, nested items indented, subtotals on the group row
 *  - tabular form: one column per row field, "East Total" subtotal rows below each group
 *  - column fields add a "Column Labels" caption row and one header row per level;
 *    several value fields add a row of value names; grand totals on the right / at the bottom
 */
import type { CellValue } from '../model/types'
import { numberToText } from '../engine/values'
import type { PivotAggregation, PivotAxisField, PivotDef, PivotShowAs, PivotValueField } from './types'

export class PivotError extends Error {}

export interface PivotSource {
  /** Field names (unique, from the header row). */
  headers: string[]
  /** Data rows (without the header). */
  rows: CellValue[][]
}

export type PivotRole =
  | 'filterLabel'
  | 'filterValue'
  | 'caption'
  | 'header'
  | 'colLabel'
  | 'rowLabel'
  | 'value'
  | 'subtotalLabel'
  | 'subtotal'
  | 'grandLabel'
  | 'grand'

export interface PivotCellInfo {
  role: PivotRole
  /** Indent level for compact row labels. */
  indent?: number
  /** Value-field index for value cells. */
  value?: number
  /** Value cell is in a grand-total column. */
  grandCol?: boolean
  numberFormat?: string
  /** Value cells: typed path keys of the row and column items ('' = grand total). */
  rowKey?: string
  colKey?: string
}

export interface PivotResult {
  cells: CellValue[][]
  info: (PivotCellInfo | null)[][]
  rows: number
  cols: number
  /** Row offset of the first body row (after filters and headers). */
  bodyRow: number
  /** Distinct item labels per source field (in sorted order), for the Fields pane and filters. */
  items: Record<string, string[]>
  /** Value-cell positions (see PivotDef.cellIndex). */
  index: Record<string, [number, number]>
}

// ---------------------------------------------------------------------------
// Items, labels and aggregation
// ---------------------------------------------------------------------------

/** How a source value is shown as a pivot item (display only; grouping uses pivotItemKey). */
export function pivotItemLabel(v: CellValue): string {
  if (v === null || v === '') return '(blank)'
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  if (typeof v === 'object') return v.code
  if (typeof v === 'number') return numberToText(v)
  return v
}

/**
 * Lossless, typed grouping identity: 0 and 1E-13 are different items, the number 1 and the text
 * "1" are different, and a blank differs from the text "(blank)". Text is case-insensitive (Excel).
 */
export function pivotItemKey(v: CellValue): string {
  if (v === null || v === '') return 'z'
  if (typeof v === 'number') return 'n:' + String(v)
  if (typeof v === 'boolean') return 'b:' + v
  if (typeof v === 'object') return 'e:' + v.code
  return 's:' + v.toLowerCase()
}
const itemKey = pivotItemKey

/** Filters (hidden / selected items) are stored as labels; compare those case-insensitively. */
function labelKey(v: CellValue): string {
  return pivotItemLabel(v).toLowerCase()
}

/** Key of a path of items (outermost first); '' is the grand total. */
export function pivotPathKey(keys: string[]): string {
  return keys.join('\u0001')
}

/** Key of a value cell in PivotResult.index / PivotDef.cellIndex. */
export function pivotCellKey(value: number, rowKey: string, colKey: string): string {
  return `${value}|${rowKey}|${colKey}`
}

function rank(v: CellValue): number {
  if (typeof v === 'number') return 0
  if (typeof v === 'string' && v !== '') return 1
  if (typeof v === 'boolean') return 2
  if (v !== null && typeof v === 'object') return 3
  return 4 // (blank) sorts last
}

export function compareItems(a: CellValue, b: CellValue): number {
  const ra = rank(a)
  const rb = rank(b)
  if (ra !== rb) return ra - rb
  if (typeof a === 'number' && typeof b === 'number') return a - b
  if (typeof a === 'string' && typeof b === 'string') return a.localeCompare(b, undefined, { sensitivity: 'base', numeric: false })
  if (typeof a === 'boolean' && typeof b === 'boolean') return Number(a) - Number(b)
  return 0
}

export const AGG_LABELS: Record<PivotAggregation, string> = {
  sum: 'Sum',
  count: 'Count',
  average: 'Average',
  max: 'Max',
  min: 'Min',
  product: 'Product',
  countNumbers: 'Count',
  stdev: 'StdDev',
  stdevp: 'StdDevp',
  var: 'Var',
  varp: 'Varp'
}

export function valueFieldName(v: PivotValueField): string {
  return v.name || `${AGG_LABELS[v.agg]} of ${v.field}`
}

const DIV0 = { type: 'error', code: '#DIV/0!' } as const
const NA = { type: 'error', code: '#N/A' } as const

/** Aggregate source values the way a PivotTable does (text is ignored by numeric aggregations). */
export function aggregate(values: CellValue[], agg: PivotAggregation): CellValue {
  if (agg === 'count') return values.filter((v) => v !== null && v !== '').length
  const nums: number[] = []
  for (const v of values) {
    if (v !== null && typeof v === 'object') return v
    if (typeof v === 'number') nums.push(v)
  }
  const n = nums.length
  switch (agg) {
    case 'countNumbers':
      return n
    case 'sum':
      return nums.reduce((a, b) => a + b, 0)
    case 'average':
      return n ? nums.reduce((a, b) => a + b, 0) / n : DIV0
    case 'max': {
      // A loop, not Math.max(...nums): spreading 150k+ arguments overflows the stack.
      if (!n) return 0
      let m = nums[0]
      for (let i = 1; i < n; i++) if (nums[i] > m) m = nums[i]
      return m
    }
    case 'min': {
      if (!n) return 0
      let m = nums[0]
      for (let i = 1; i < n; i++) if (nums[i] < m) m = nums[i]
      return m
    }
    case 'product':
      return n ? nums.reduce((a, b) => a * b, 1) : 0
    default: {
      const sample = agg === 'stdev' || agg === 'var'
      if (n < (sample ? 2 : 1)) return DIV0
      const mean = nums.reduce((a, b) => a + b, 0) / n
      const ss = nums.reduce((a, b) => a + (b - mean) ** 2, 0)
      const variance = ss / (sample ? n - 1 : n)
      return agg === 'stdev' || agg === 'stdevp' ? Math.sqrt(variance) : variance
    }
  }
}

/** Default aggregation for a newly added value field: Sum for numeric columns, Count otherwise. */
export function defaultAggregation(source: PivotSource, field: string): PivotAggregation {
  const i = fieldIndex(source, field)
  let any = false
  for (const r of source.rows) {
    const v = r[i]
    if (v === null || v === '') continue
    if (typeof v !== 'number') return 'count'
    any = true
  }
  return any ? 'sum' : 'count'
}

export function fieldIndex(source: PivotSource, field: string): number {
  const up = field.toLowerCase()
  const i = source.headers.findIndex((h) => h.toLowerCase() === up)
  if (i < 0) throw new PivotError(`The field "${field}" is not in the PivotTable source data.`)
  return i
}

// ---------------------------------------------------------------------------
// Trees
// ---------------------------------------------------------------------------

interface Node {
  value: CellValue
  /** Typed path key from the top level down to this node ('' for the root). */
  pathKey: string
  label: string
  rows: number[]
  children: Node[]
  map: Map<string, Node>
  parent: Node | null
  depth: number
}

function node(value: CellValue, parent: Node | null, key = ''): Node {
  const pathKey = !parent ? '' : parent.pathKey === '' && parent.depth === 0 ? key : pivotPathKey([parent.pathKey, key])
  return { value, pathKey, label: parent ? pivotItemLabel(value) : '', rows: [], children: [], map: new Map(), parent, depth: parent ? parent.depth + 1 : 0 }
}

function buildTree(rows: number[], cols: number[], source: PivotSource): Node {
  const root = node(null, null)
  for (const r of rows) {
    root.rows.push(r)
    let cur = root
    for (const c of cols) {
      const v = source.rows[r][c] ?? null
      const k = itemKey(v)
      let child = cur.map.get(k)
      if (!child) {
        child = node(v === '' ? null : v, cur, k)
        cur.map.set(k, child)
        cur.children.push(child)
      }
      child.rows.push(r)
      cur = child
    }
  }
  return root
}

function sortTree(root: Node, fields: PivotAxisField[], total: (n: Node, value: number) => CellValue): void {
  const visit = (n: Node, level: number) => {
    const f = fields[level]
    if (!f || !n.children.length) return
    const byValue = f.sortByValue
    n.children.sort((a, b) => {
      if (byValue) {
        const c = compareItems(total(a, byValue.value), total(b, byValue.value))
        if (c) return byValue.order === 'desc' ? -c : c
      }
      const c = compareItems(a.value, b.value)
      return f.sort === 'desc' ? -c : c
    })
    for (const c of n.children) visit(c, level + 1)
  }
  visit(root, 0)
}

type LineKind = 'item' | 'group' | 'subtotal' | 'grand'
interface Line {
  node: Node
  kind: LineKind
  /** Group lines: whether this group row carries its subtotal values (subtotals at top, field subtotals on). */
  totals?: boolean
}

/**
 * Row/column lines. `group` = compact group header (carries subtotals when placement is 'top');
 * `subtotal` = "East Total" line after the group.
 */
function lines(root: Node, fields: PivotAxisField[], placement: 'top' | 'bottom' | 'none', compactGroups: boolean, grand: boolean): Line[] {
  const out: Line[] = []
  const levels = fields.length
  const emit = (n: Node, level: number) => {
    for (const child of n.children) {
      if (level === levels - 1) {
        out.push({ node: child, kind: 'item' })
        continue
      }
      const subs = placement !== 'none' && fields[level].subtotals !== false
      if (compactGroups) out.push({ node: child, kind: 'group', totals: subs && placement === 'top' })
      else if (subs && placement === 'top') out.push({ node: child, kind: 'group', totals: true })
      emit(child, level + 1)
      if (subs && placement === 'bottom') out.push({ node: child, kind: 'subtotal' })
    }
  }
  if (levels) emit(root, 0)
  if (grand || !levels) out.push({ node: root, kind: 'grand' })
  return out
}

// ---------------------------------------------------------------------------
// Report
// ---------------------------------------------------------------------------

export function computePivot(def: PivotDef, source: PivotSource): PivotResult {
  const rowIdx = def.rows.map((f) => fieldIndex(source, f.field))
  const colIdx = def.cols.map((f) => fieldIndex(source, f.field))
  const valIdx = def.values.map((v) => fieldIndex(source, v.field))
  const filterIdx = def.filters.map((f) => fieldIndex(source, f.field))
  const tabular = def.layout === 'tabular'
  const placement = def.subtotals ?? (tabular ? 'bottom' : 'top')
  const rowGrand = def.rowGrandTotals !== false
  const colGrand = def.colGrandTotals !== false

  // Distinct items per field (before filtering), for the pane.
  const items: Record<string, string[]> = {}
  source.headers.forEach((h, c) => {
    const seen = new Map<string, CellValue>()
    for (const r of source.rows) {
      const v = r[c] ?? null
      const k = itemKey(v)
      if (!seen.has(k)) seen.set(k, v === '' ? null : v)
    }
    items[h] = [...new Set([...seen.values()].sort(compareItems).map(pivotItemLabel))]
  })

  // Rows that pass the report filters and the row/column item filters.
  const lower = (xs: string[] | undefined) => (xs ? new Set(xs.map((x) => x.toLowerCase())) : null)
  const filterSets = def.filters.map((f) => lower(f.selected))
  const hiddenRow = def.rows.map((f) => lower(f.hidden))
  const hiddenCol = def.cols.map((f) => lower(f.hidden))
  const data: number[] = []
  source.rows.forEach((r, i) => {
    for (let k = 0; k < filterIdx.length; k++) {
      const set = filterSets[k]
      if (set && !set.has(labelKey(r[filterIdx[k]] ?? null))) return
    }
    for (let k = 0; k < rowIdx.length; k++) if (hiddenRow[k]?.has(labelKey(r[rowIdx[k]] ?? null))) return
    for (let k = 0; k < colIdx.length; k++) if (hiddenCol[k]?.has(labelKey(r[colIdx[k]] ?? null))) return
    data.push(i)
  })

  const rowRoot = buildTree(data, rowIdx, source)
  const colRoot = buildTree(data, colIdx, source)
  const valuesOf = (rows: number[], v: number) => rows.map((r) => source.rows[r][valIdx[v]] ?? null)
  const memo = new Map<Node, CellValue[]>()
  const total = (n: Node, v: number): CellValue => {
    let t = memo.get(n)
    if (!t) memo.set(n, (t = []))
    if (t[v] === undefined) t[v] = def.values[v] ? aggregate(valuesOf(n.rows, v), def.values[v].agg) : null
    return t[v]
  }
  sortTree(rowRoot, def.rows, total)
  sortTree(colRoot, def.cols, total)

  const rowLines = lines(rowRoot, def.rows, placement, !tabular, rowGrand)
  const colLines = def.cols.length ? lines(colRoot, def.cols, def.subtotals === 'none' ? 'none' : 'bottom', false, colGrand) : [{ node: colRoot, kind: 'grand' as LineKind }]
  const m = Math.max(1, def.values.length)
  const k = def.rows.length
  const c = def.cols.length
  // Label columns: none for a values-only report, one in compact form, one per row field in tabular form.
  const L = k === 0 && c === 0 ? 0 : tabular ? Math.max(1, k) : 1
  const width = L + colLines.length * m
  const out: CellValue[][] = []
  const info: (PivotCellInfo | null)[][] = []
  const newRow = () => {
    out.push(new Array<CellValue>(width).fill(null))
    info.push(new Array<PivotCellInfo | null>(width).fill(null))
    return out.length - 1
  }
  const set = (r: number, col: number, v: CellValue, i: PivotCellInfo) => {
    out[r][col] = v
    info[r][col] = i
  }

  // Report filters
  def.filters.forEach((f, i) => {
    const r = newRow()
    const sel = f.selected
    set(r, 0, source.headers[filterIdx[i]], { role: 'filterLabel' })
    set(r, 1 < width ? 1 : 0, !sel ? '(All)' : sel.length === 1 ? sel[0] : '(Multiple Items)', { role: 'filterValue' })
  })
  if (def.filters.length) newRow()

  const vName = (v: number) => (def.values[v] ? valueFieldName(def.values[v]) : '')
  const fmtOf = (v: number) => {
    const vf = def.values[v]
    if (!vf) return undefined
    if (vf.numberFormat) return vf.numberFormat
    return vf.showAs && vf.showAs !== 'normal' ? '0.00%' : undefined
  }

  const labelOf = (n: Node): CellValue => (n.value === null ? '(blank)' : n.value)

  // Header block
  if (c === 0) {
    const r = newRow()
    if (tabular) def.rows.forEach((_, i) => set(r, i, source.headers[rowIdx[i]], { role: 'header' }))
    else if (L) set(r, 0, 'Row Labels', { role: 'header' })
    for (let v = 0; v < m; v++) set(r, L + v, vName(v), { role: 'header' })
  } else {
    const cap = newRow()
    for (let col = 0; col < width; col++) set(cap, col, null, { role: 'caption' })
    set(cap, 0, m === 1 ? vName(0) : '', { role: 'caption' })
    set(cap, L, 'Column Labels', { role: 'caption' })
    const levelRows = Array.from({ length: c }, () => newRow())
    const valueRow = m > 1 ? newRow() : -1
    const last = out.length - 1
    colLines.forEach((cl, ci) => {
      const at = L + ci * m
      for (const r of [...levelRows, ...(valueRow >= 0 ? [valueRow] : [])]) for (let v = 0; v < m; v++) set(r, at + v, null, { role: 'colLabel' })
      if (cl.kind === 'grand') {
        if (m === 1) set(levelRows[0], at, 'Grand Total', { role: 'colLabel' })
        else for (let v = 0; v < m; v++) set(levelRows[0], at + v, `Total ${vName(v)}`, { role: 'colLabel' })
        return
      }
      const depth = cl.node.depth // 1-based level of the node
      if (cl.kind === 'subtotal') {
        if (m === 1) set(levelRows[depth - 1], at, `${cl.node.label} Total`, { role: 'colLabel' })
        else for (let v = 0; v < m; v++) set(levelRows[depth - 1], at + v, `${cl.node.label} ${vName(v)}`, { role: 'colLabel' })
      } else {
        // Item column: each ancestor's label sits above the first column of its group.
        let n: Node | null = cl.node
        const prev = colLines[ci - 1]
        while (n && n.parent) {
          if (!prev || prev.kind !== 'item' || !isDescendant(prev.node, n)) set(levelRows[n.depth - 1], at, labelOf(n), { role: 'colLabel' })
          n = n.parent
        }
        if (valueRow >= 0) for (let v = 0; v < m; v++) set(valueRow, at + v, vName(v), { role: 'header' })
      }
    })
    if (tabular) def.rows.forEach((_, i) => set(last, i, source.headers[rowIdx[i]], { role: 'header' }))
    else set(last, 0, k ? 'Row Labels' : '', { role: 'header' })
  }
  const bodyRow = out.length

  // Body
  const masks = colLines.map((cl) => {
    const mask = new Uint8Array(source.rows.length)
    for (const r of cl.node.rows) mask[r] = 1
    return mask
  })
  // Show-values-as denominators are shared by many cells: compute each once.
  const denoms = new Map<string, CellValue>()
  const denom = (k: string, f: () => CellValue): CellValue => {
    let d = denoms.get(k)
    if (d === undefined && !denoms.has(k)) denoms.set(k, (d = f()))
    return d as CellValue
  }
  const nodeIds = new Map<Node, number>()
  const idOf = (n: Node) => {
    let i = nodeIds.get(n)
    if (i === undefined) nodeIds.set(n, (i = nodeIds.size))
    return i
  }
  const intersect = (a: number[], mask: Uint8Array) => a.filter((r) => mask[r])
  const cellValue = (rowNode: Node, subset: number[], ci: number, v: number): CellValue => {
    const vf = def.values[v]
    if (!vf || !subset.length) return null
    const val = aggregate(valuesOf(subset, v), vf.agg)
    return showAs(val, vf.showAs ?? 'normal', () => {
      const cl = colLines[ci].node
      switch (vf.showAs) {
        case 'percentOfGrandTotal': return denom(`g|${v}`, () => aggregate(valuesOf(data, v), vf.agg))
        case 'percentOfColumnTotal': return denom(`c|${ci}|${v}`, () => aggregate(valuesOf(cl.rows, v), vf.agg))
        case 'percentOfRowTotal': return total(rowNode, v)
        case 'percentOfParentRowTotal': {
          const p = rowNode.parent ?? rowNode
          return denom(`pr|${idOf(p)}|${ci}|${v}`, () => aggregate(valuesOf(intersect(p.rows, masks[ci]), v), vf.agg))
        }
        default: {
          const p = cl.parent ?? cl
          const pi = colLines.findIndex((x) => x.node === p)
          return denom(`pc|${idOf(rowNode)}|${idOf(p)}|${v}`, () => {
            if (pi >= 0) return aggregate(valuesOf(intersect(rowNode.rows, masks[pi]), v), vf.agg)
            const pm = new Uint8Array(source.rows.length)
            for (const r of p.rows) pm[r] = 1
            return aggregate(valuesOf(intersect(rowNode.rows, pm), v), vf.agg)
          })
        }
      }
    })
  }
  const index: Record<string, [number, number]> = {}
  for (const rl of rowLines) {
    const r = newRow()
    const n = rl.node
    const grand = rl.kind === 'grand'
    const sub = rl.kind === 'subtotal' || (rl.kind === 'group' && !!rl.totals)
    const valuesShown = rl.kind !== 'group' || !!rl.totals
    if (grand) {
      if (L) set(r, 0, k ? 'Grand Total' : m === 1 ? vName(0) : '', { role: 'grandLabel' })
    } else if (tabular) {
      const col = n.depth - 1
      if (rl.kind === 'subtotal') set(r, col, `${n.label} Total`, { role: 'subtotalLabel' })
      else if (rl.kind === 'group') set(r, col, labelOf(n), { role: 'subtotalLabel' })
      else {
        // Outer labels appear once, on the first line of their group.
        let x: Node | null = n
        while (x && x.parent) {
          if (x === n || (placement !== 'top' && isFirstLine(rowLines, rl, x))) set(r, x.depth - 1, labelOf(x), { role: 'rowLabel' })
          x = x.parent
        }
      }
    } else {
      const label: CellValue = rl.kind === 'subtotal' ? `${n.label} Total` : labelOf(n)
      set(r, 0, label, { role: rl.kind === 'item' ? 'rowLabel' : 'subtotalLabel', indent: n.depth - 1 })
    }
    colLines.forEach((cl, ci) => {
      const subset = valuesShown ? intersect(n.rows, masks[ci]) : []
      for (let v = 0; v < m; v++) {
        const at = L + ci * m + v
        const role: PivotRole = grand ? 'grand' : sub ? 'subtotal' : 'value'
        const value = valuesShown ? cellValue(n, subset, ci, v) : null
        const rowKey = n.pathKey
        const colKey = cl.node.pathKey
        set(r, at, value, { role, value: v, grandCol: cl.kind === 'grand' && c > 0, numberFormat: fmtOf(v), ...(valuesShown && def.values[v] ? { rowKey, colKey } : {}) })
        if (valuesShown && def.values[v]) index[pivotCellKey(v, rowKey, colKey)] = [r, at]
      }
    })
  }
  return { cells: out, info, rows: out.length, cols: width, bodyRow, items, index }
}

function isDescendant(n: Node, ancestor: Node): boolean {
  let x: Node | null = n
  while (x) {
    if (x === ancestor) return true
    x = x.parent
  }
  return false
}

/** Whether `line` is the first item line inside `group` (tabular labels are shown once per group). */
function isFirstLine(all: Line[], line: Line, group: Node): boolean {
  for (const l of all) {
    if (l.kind !== 'item') continue
    if (isDescendant(l.node, group)) return l === line
  }
  return false
}

function showAs(val: CellValue, mode: PivotShowAs, base: () => CellValue): CellValue {
  if (mode === 'normal' || typeof val !== 'number') return val
  const b = base()
  if (typeof b !== 'number') return typeof b === 'object' && b ? b : NA
  if (b === 0) return DIV0
  return val / b
}

/** Typed keys an item argument of GETPIVOTDATA may stand for ("2024" also matches the number 2024). */
function candidateKeys(item: CellValue): string[] {
  const out = [itemKey(item)]
  if (typeof item === 'string') {
    const t = item.trim()
    if (t !== '' && !isNaN(Number(t))) out.push('n:' + String(Number(t)))
    if (t.toLowerCase() === '(blank)') out.push('z')
    if (t.toUpperCase() === 'TRUE' || t.toUpperCase() === 'FALSE') out.push('b:' + (t.toUpperCase() === 'TRUE'))
  }
  return out
}

/**
 * GETPIVOTDATA against the last refreshed report: returns the [row, col] offset (from the pivot's
 * location) of the requested value cell, or null (#REF!) when the field/item combination isn't
 * shown — hidden items, collapsed subtotals, unknown fields or filter items not selected.
 * Show Values As, filters and totals therefore match the report exactly.
 */
export function pivotLookup(def: PivotDef, dataField: string, pairs: [string, CellValue][]): [number, number] | null {
  const index = def.cellIndex
  if (!index) return null
  const want = dataField.trim().toLowerCase()
  let v = def.values.findIndex((x) => valueFieldName(x).toLowerCase() === want)
  if (v < 0) v = def.values.findIndex((x) => x.field.toLowerCase() === want)
  if (v < 0) return null
  const rowItems: (CellValue | undefined)[] = def.rows.map(() => undefined)
  const colItems: (CellValue | undefined)[] = def.cols.map(() => undefined)
  for (const [field, item] of pairs) {
    const f = field.trim().toLowerCase()
    const ri = def.rows.findIndex((x) => x.field.toLowerCase() === f)
    const ci = def.cols.findIndex((x) => x.field.toLowerCase() === f)
    if (ri >= 0) rowItems[ri] = item
    else if (ci >= 0) colItems[ci] = item
    else {
      // A report filter can be named only with its (single) selected item.
      const flt = def.filters.find((x) => x.field.toLowerCase() === f)
      if (!flt || !flt.selected || flt.selected.length !== 1 || flt.selected[0].toLowerCase() !== pivotItemLabel(item).toLowerCase()) return null
    }
  }
  // Items must name an outer-to-inner prefix of each axis (a subtotal or an item line).
  const prefix = (items: (CellValue | undefined)[]): string[][] | null => {
    const out: string[][] = []
    let ended = false
    for (const it of items) {
      if (it === undefined) {
        ended = true
        continue
      }
      if (ended) return null
      out.push(candidateKeys(it))
    }
    return out
  }
  const rp = prefix(rowItems)
  const cp = prefix(colItems)
  if (!rp || !cp) return null
  const combos = (parts: string[][]): string[] => parts.reduce<string[][]>((acc, opts) => acc.flatMap((a) => opts.map((o) => [...a, o])), [[]]).map(pivotPathKey)
  for (const rk of combos(rp)) {
    for (const ck of combos(cp)) {
      const hit = index[pivotCellKey(v, rk, ck)]
      if (hit) return hit
    }
  }
  return null
}
