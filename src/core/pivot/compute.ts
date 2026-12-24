/**
 * Pure PivotTable computation: source grid + definition -> report cells (values + roles).
 * No workbook access; commands/pivot.ts reads the source and writes the report.
 *
 * Layout follows Excel:
 *  - report filters first ("Region | (All)"), a blank row, then the body
 *  - compact form: one "Row Labels" column, nested items indented, subtotals on the group row
 *  - outline form: a column per row field, groups on a row of their own
 *  - tabular form: a column per row field, groups on their first item's row, "East Total" rows below
 *  - column fields add a caption row and one header row per level; several value fields add the
 *    Values level, by default the innermost column level; grand totals at the right / at the bottom
 *
 * Definitions without `style` come from older versions of the app and keep that version's small
 * differences (see `modern`).
 */
import type { CellValue } from '../model/types'
import { compilePivotFormula, type PivotFormula } from './formula'
import { valueFilterKeeps } from './filters'
import { offReportMasks } from './fieldFilter'
import { fieldIndex, itemText, orderedItems, PivotFields, sameName, selectedItems, visibleItems, type PivotFieldData, type PivotSource } from './fields'
import { AGG_LABELS, compareItems, PivotError, pivotCellKey, pivotItemLabel, pivotPathKey, valueFieldName } from './items'
import { isModern } from './getPivotData'
import type { PivotAggregation, PivotAxisField, PivotDef, PivotLayout, PivotReportMap, PivotShowAs } from './types'

export { AGG_LABELS, PivotError, pivotCellKey, pivotItemKey, pivotItemLabel, pivotPathKey, compareItems, valueFieldName } from './items'
export { fieldIndex, type PivotSource } from './fields'
export { isModern, pivotLookup } from './getPivotData'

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
  /** A field caption or filter (Excel draws a button on it). */
  button?: boolean
  /** Labels and captions: the field, and the item (its label) a label stands for. */
  field?: string
  item?: string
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
  report: PivotReportMap
}

/** One row or column of the report body. */
export interface PivotLine {
  kind: 'item' | 'group' | 'closed' | 'subtotal' | 'blank' | 'grand' | 'only'
  /** Item codes from the outermost level; the Values level is left out. */
  path: number[]
  /** Value field of the line, -1 = not on this axis or not reached yet. */
  value: number
  /** Axis levels labelled on this line. */
  from: number
  to: number
  /** Custom subtotal function. */
  fn?: PivotAggregation
  node: number
  /** A group line that carries its totals. */
  totals: boolean
}

export interface PivotAxisInfo {
  /** Per axis level: the field, or null for Values. */
  levels: { field: PivotAxisField | null; data: PivotFieldData | null; form: PivotLayout }[]
  lines: PivotLine[]
}

/** The report's structure, for writing the file format and for finding what a cell stands for. */
export interface PivotDetail {
  rows: PivotAxisInfo
  cols: PivotAxisInfo
  fields: PivotFields
  /** Source rows behind a value cell. */
  records: (row: PivotLine, col: PivotLine) => number[]
  labelCols: number
  headerRows: number
}

// ---------------------------------------------------------------------------
// Aggregation
// ---------------------------------------------------------------------------

const DIV0 = { type: 'error', code: '#DIV/0!' } as const
const NA = { type: 'error', code: '#N/A' } as const
const NULL = { type: 'error', code: '#NULL!' } as const

/** Running aggregates of one source column for many cells. */
class Totals {
  readonly count: Float64Array
  readonly nums: Float64Array
  readonly sum: Float64Array
  readonly min: Float64Array
  readonly max: Float64Array
  readonly product: Float64Array
  readonly errors = new Map<number, CellValue>()
  /** Squared distances from the mean, filled by a second pass (variances only). */
  squares: Float64Array | null = null

  constructor(size: number) {
    this.count = new Float64Array(size)
    this.nums = new Float64Array(size)
    this.sum = new Float64Array(size)
    this.min = new Float64Array(size)
    this.max = new Float64Array(size)
    this.product = new Float64Array(size)
  }

  add(i: number, v: CellValue): void {
    if (v === null || v === '') return
    this.count[i]++
    if (typeof v === 'number') {
      if (this.nums[i]++ === 0) {
        this.min[i] = this.max[i] = v
        this.product[i] = 1
      } else if (v < this.min[i]) this.min[i] = v
      else if (v > this.max[i]) this.max[i] = v
      this.sum[i] += v
      this.product[i] *= v
    } else if (typeof v === 'object' && !this.errors.has(i)) this.errors.set(i, v)
  }

  addSquare(i: number, v: CellValue): void {
    if (typeof v === 'number') this.squares![i] += (v - this.sum[i] / this.nums[i]) ** 2
  }

  get(i: number, agg: PivotAggregation): CellValue {
    if (agg === 'count') return this.count[i]
    const err = this.errors.size ? this.errors.get(i) : undefined
    if (err) return err
    const n = this.nums[i]
    switch (agg) {
      case 'countNumbers': return n
      case 'sum': return this.sum[i]
      case 'average': return n ? this.sum[i] / n : DIV0
      case 'max': return n ? this.max[i] : 0
      case 'min': return n ? this.min[i] : 0
      case 'product': return n ? this.product[i] : 0
      default: {
        const sample = agg === 'stdev' || agg === 'var'
        if (n < (sample ? 2 : 1)) return DIV0
        const variance = this.squares![i] / (sample ? n - 1 : n)
        return agg === 'stdev' || agg === 'stdevp' ? Math.sqrt(variance) : variance
      }
    }
  }
}

const needsSquares = (agg: PivotAggregation) => agg === 'stdev' || agg === 'stdevp' || agg === 'var' || agg === 'varp'

/** Aggregate source values the way a PivotTable does (text is ignored by numeric aggregations). */
export function aggregate(values: CellValue[], agg: PivotAggregation): CellValue {
  const t = new Totals(1)
  for (const v of values) t.add(0, v)
  if (needsSquares(agg)) {
    t.squares = new Float64Array(1)
    for (const v of values) t.addSquare(0, v)
  }
  return t.get(0, agg)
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

// ---------------------------------------------------------------------------
// Trees
// ---------------------------------------------------------------------------

interface FieldLevel {
  field: PivotAxisField
  data: PivotFieldData
  visible: Uint8Array
  /** Position of each item. */
  pos: number[]
  closed: Uint8Array
}

class Tree {
  readonly parent = [-1]
  readonly code = [-1]
  readonly depth = [0]
  readonly kids: number[][] = [[]]
  private readonly map = new Map<number, number>()
  private readonly width: number
  private readonly keys = new Map<number, string>()

  constructor(readonly levels: FieldLevel[]) {
    this.width = Math.max(1, ...levels.map((l) => l.data.items.length)) + 1
  }

  child(n: number, code: number): number {
    return this.map.get(n * this.width + code) ?? -1
  }

  ensure(n: number, code: number): number {
    const k = n * this.width + code
    let c = this.map.get(k)
    if (c === undefined) {
      c = this.parent.push(n) - 1
      this.code.push(code)
      this.depth.push(this.depth[n] + 1)
      this.kids.push([])
      this.kids[n].push(c)
      this.map.set(k, c)
    }
    return c
  }

  path(n: number): number[] {
    const out: number[] = []
    for (; n > 0; n = this.parent[n]) out.push(this.code[n])
    return out.reverse()
  }

  find(path: number[]): number {
    let n = 0
    for (const c of path) if ((n = this.child(n, c)) < 0) return -1
    return n
  }

  /** The ancestor of `n` (or itself) at field level `level`; -1 when n sits above it. */
  at(n: number, level: number): number {
    if (this.depth[n] <= level) return -1
    while (this.depth[n] > level + 1) n = this.parent[n]
    return n
  }

  /** The node reached by replacing the item of one level. */
  swap(n: number, level: number, code: number): number {
    const p = this.path(n)
    p[level] = code
    return this.find(p)
  }

  item(n: number) {
    return this.levels[this.depth[n] - 1].data.items[this.code[n]]
  }

  /** Typed path key ('' for the root). */
  key(n: number): string {
    if (n === 0) return ''
    let k = this.keys.get(n)
    if (k === undefined) {
      const own = this.item(n).key
      k = this.parent[n] === 0 ? own : pivotPathKey([this.key(this.parent[n]), own])
      this.keys.set(n, k)
    }
    return k
  }
}

// ---------------------------------------------------------------------------
// Report
// ---------------------------------------------------------------------------

export function computePivot(def: PivotDef, source: PivotSource): PivotResult {
  return computeReport(def, source).result
}

const letter = (n: number) => (n < 10 ? String(n) : String.fromCharCode(87 + n))
const KIND: Record<PivotLine['kind'], string> = { item: 'i', group: 'g', closed: 'c', subtotal: 's', blank: 'b', grand: 't', only: 't' }

/** Names a calculated field's formula may use. */
export function calcFieldNames(def: Pick<PivotDef, 'calcFields'>, source: PivotSource, self?: string): string[] {
  return [...source.headers, ...(def.calcFields ?? []).map((c) => c.name)].filter((n) => !self || !sameName(n, self))
}

export function computeReport(def: PivotDef, source: PivotSource): { result: PivotResult; detail: PivotDetail } {
  const modern = isModern(def)
  const opt = def.options ?? {}
  const fields = new PivotFields(def, source)
  const layout: PivotLayout = def.layout ?? 'compact'
  const placement = def.subtotals ?? (layout === 'tabular' ? 'bottom' : 'top')
  const sets = source.rows

  const level = (field: PivotAxisField): FieldLevel => {
    const data = fields.get(field.field)
    const pos: number[] = []
    orderedItems(data, field, modern).forEach((code, i) => (pos[code] = i))
    const closed = new Uint8Array(data.items.length)
    for (const label of field.collapsed ?? []) {
      const code = data.byLabel.get(label.toLowerCase())
      if (code !== undefined) closed[code] = 1
    }
    return { field, data, visible: visibleItems(data, field), pos, closed }
  }
  const rowFields = def.rows.map(level)
  const colFields = def.cols.map(level)

  // -- Measures ------------------------------------------------------------
  type Measure = { column: number } | { calc: PivotFormula; parts: Measure[] }
  const measures = new Map<string, Measure>()
  const measure = (name: string, seen: string[] = []): Measure => {
    const key = name.toLowerCase()
    const hit = measures.get(key)
    if (hit) return hit
    const calc = def.calcFields?.find((c) => sameName(c.name, name))
    let m: Measure
    if (calc) {
      if (seen.includes(key)) throw new PivotError(`The formula of the calculated field “${calc.name}” refers to itself.`)
      const formula = compilePivotFormula(calc.formula, calcFieldNames(def, source, calc.name))
      m = { calc: formula, parts: formula.names.map((n) => measure(n, [...seen, key])) }
    } else {
      const g = def.groups?.find((x) => sameName(x.name, name))
      m = { column: g ? fields.get(name).column : fieldIndex(source, name) }
    }
    measures.set(key, m)
    return m
  }
  const valueMeasures = def.values.map((v) => measure(v.field))
  const columns = new Set<number>()
  const squares = new Set<number>()
  const need = (m: Measure, aggs: PivotAggregation[]) => {
    if ('column' in m) {
      columns.add(m.column)
      if (aggs.some(needsSquares)) squares.add(m.column)
    } else m.parts.forEach((p) => need(p, ['sum']))
  }
  const customFns = [...def.rows, ...def.cols].flatMap((f) => f.subtotalFns ?? [])
  valueMeasures.forEach((m, v) => need(m, [def.values[v].agg, ...customFns]))
  if (def.calcItems?.length && def.values.some((v) => v.agg === 'average' || needsSquares(v.agg))) throw new PivotError('Averages, standard deviations, and variances are not supported when a PivotTable report has calculated items.')

  // -- Records that pass the filters ---------------------------------------
  const masks: { codes: Int32Array; pass: Uint8Array }[] = []
  const mask = (data: PivotFieldData, pass: Uint8Array | null) => {
    if (pass && pass.includes(0)) masks.push({ codes: data.codes, pass })
  }
  const filterFields = def.filters.map((f) => fields.get(f.field))
  def.filters.forEach((f, i) => mask(filterFields[i], selectedItems(filterFields[i], f.selected)))
  for (const l of [...rowFields, ...colFields]) mask(l.data, l.visible)
  for (const f of def.offReport ?? []) for (const m of offReportMasks(def, fields, f)) mask(m.data, m.pass)
  let data: number[] = []
  records: for (let r = 0; r < sets.length; r++) {
    for (const m of masks) if (!m.pass[m.codes[r]]) continue records
    data.push(r)
  }

  const evaluate = (m: Measure, totals: Map<number, Totals>, i: number, agg: PivotAggregation): CellValue =>
    'column' in m ? totals.get(m.column)!.get(i, agg) : m.calc.run(m.parts.map((p) => evaluate(p, totals, i, 'sum')))
  const collect = (size: number, each: (visit: (record: number, cell: number) => void) => void, cols: Iterable<number>, sq: (col: number) => boolean) => {
    const totals = new Map<number, Totals>()
    for (const c of cols) totals.set(c, new Totals(size))
    const list = [...totals]
    each((r, cell) => {
      for (const [c, t] of list) t.add(cell, sets[r][c] ?? null)
    })
    const again = list.filter(([c]) => sq(c))
    if (again.length) {
      for (const [, t] of again) t.squares = new Float64Array(size)
      each((r, cell) => {
        for (const [c, t] of again) t.addSquare(cell, sets[r][c] ?? null)
      })
    }
    return totals
  }

  // Value filters, outer to inner, each on what the previous ones left.
  for (const axis of [rowFields, colFields]) {
    axis.forEach((l, k) => {
      const vf = l.field.valueFilter
      if (!vf || !valueMeasures[vf.by]) return
      const tree = new Tree(axis.slice(0, k + 1))
      const node = new Int32Array(data.length)
      data.forEach((r, i) => {
        let n = 0
        for (let j = 0; j <= k; j++) n = tree.ensure(n, axis[j].data.codes[r])
        node[i] = n
      })
      const agg = def.values[vf.by].agg
      const totals = collect(tree.parent.length, (visit) => data.forEach((r, i) => visit(r, node[i])), columns, () => needsSquares(agg))
      const keep = new Uint8Array(tree.parent.length)
      tree.kids.forEach((kids, n) => {
        if (tree.depth[n] !== k) return
        const pass = valueFilterKeeps(vf, kids.map((c) => evaluate(valueMeasures[vf.by], totals, c, agg)))
        kids.forEach((c, i) => (keep[c] = pass[i] ? 1 : 0))
      })
      data = data.filter((_, i) => keep[node[i]])
    })
  }

  // -- Trees and totals of every (row item, column item) pair --------------
  const rowTree = new Tree(rowFields)
  const colTree = new Tree(colFields)
  // Nothing below a closed group is shown (calculated items there still count in its total).
  const stops = [rowTree, colTree].map((t) => (def.calcItems?.length ? [] : t.levels.map((l, k) => (k < t.levels.length - 1 && l.closed.includes(1) ? l.closed : null))))
  const place = (tree: Tree, r: number) => {
    const stop = stops[tree === rowTree ? 0 : 1]
    let n = 0
    for (let k = 0; k < tree.levels.length; k++) {
      const code = tree.levels[k].data.codes[r]
      n = tree.ensure(n, code)
      if (stop[k]?.[code]) break
    }
    return n
  }
  const rowLeaf = new Int32Array(sets.length).fill(-1)
  const colLeaf = new Int32Array(sets.length).fill(-1)
  for (const r of data) {
    rowLeaf[r] = place(rowTree, r)
    colLeaf[r] = place(colTree, r)
  }
  const real = { rows: rowTree.parent.length, cols: colTree.parent.length }
  const NC = real.cols
  const pairs = new Map<number, number>()
  const leaves = new Map<number, number[]>()
  const leafOf: number[][] = new Array(data.length)
  data.forEach((r, i) => {
    const key = rowLeaf[r] * NC + colLeaf[r]
    let cells = leaves.get(key)
    if (!cells) {
      cells = []
      for (let a = rowLeaf[r]; a >= 0; a = rowTree.parent[a]) {
        for (let b = colLeaf[r]; b >= 0; b = colTree.parent[b]) {
          const k = a * NC + b
          let p = pairs.get(k)
          if (p === undefined) pairs.set(k, (p = pairs.size))
          cells.push(p)
        }
      }
      leaves.set(key, cells)
    }
    leafOf[i] = cells
  })
  const totals = collect(pairs.size, (visit) => data.forEach((r, i) => { for (const p of leafOf[i]) visit(r, p) }), columns, (c) => squares.has(c))

  // -- Calculated items -----------------------------------------------------
  const itemFormulas = (def.calcItems ?? []).map((c) => {
    const f = fields.get(c.field)
    return { formula: compilePivotFormula(c.formula, f.items.filter((x) => !sameName(x.label, c.name)).map((x) => x.label), c.field), code: f.byLabel.get(c.name.toLowerCase())!, data: f }
  })
  const calcAt = (tree: Tree, n: number): { level: number; calc: number } | null => {
    let best: { level: number; calc: number } | null = null
    for (; n > 0; n = tree.parent[n]) {
      const c = tree.item(n).calc
      if (c !== undefined && (!best || c > best.calc)) best = { level: tree.depth[n] - 1, calc: c }
    }
    return best
  }
  const calcBelow = (tree: Tree) => {
    const has = new Uint8Array(tree.parent.length)
    for (let n = tree.parent.length - 1; n > 0; n--) if (has[n] || tree.item(n).calc !== undefined) has[tree.parent[n]] = 1
    return has
  }
  for (const tree of [rowTree, colTree]) {
    tree.levels.forEach((l, k) => {
      const calcs = l.data.items.map((x, i) => (x.calc !== undefined && l.visible[i] ? i : -1)).filter((i) => i >= 0)
      const empties = l.field.showEmpty ? l.data.items.map((x, i) => (x.calc === undefined && l.visible[i] && (l.data.group === undefined || l.data.group.by === 'items' || (i > 0 && i < l.data.items.length - 1)) ? i : -1)).filter((i) => i >= 0) : []
      if (!calcs.length && !empties.length) return
      const parents = tree.parent.map((_, n) => n).filter((n) => tree.depth[n] === k)
      for (const n of parents) {
        const siblings = tree.kids[n].slice()
        for (const c of empties) tree.ensure(n, c)
        for (const c of calcs) {
          const made = tree.ensure(n, c)
          // The groups under a calculated item are those of its siblings.
          const copy = (from: number, to: number) => { for (const kid of tree.kids[from].slice()) copy(kid, tree.ensure(to, tree.code[kid])) }
          for (const s of siblings) copy(s, made)
        }
      }
    })
  }
  const hasCalc = itemFormulas.length > 0
  const rowCalc = hasCalc ? calcBelow(rowTree) : null
  const colCalc = hasCalc ? calcBelow(colTree) : null

  /** Without records a calculated field works with zeros, a field of the source has no value. */
  const nothing = (m: Measure): CellValue => (modern && 'calc' in m ? m.calc.run(m.parts.map((p) => nothing(p) ?? 0)) : null)
  const base = (r: number, c: number, v: number, agg: PivotAggregation): CellValue => {
    const m = valueMeasures[v]
    const p = r >= real.rows || c >= real.cols ? undefined : pairs.get(r * NC + c)
    if (p === undefined) return nothing(m)
    // Records whose values are all blank count as no data.
    return modern && 'column' in m && !totals.get(m.column)!.count[p] ? null : evaluate(m, totals, p, agg)
  }
  const memo = new Map<string, CellValue>()
  const running = new Set<string>()
  /** The summarised value of a cell, null when there is no data. */
  const raw = (r: number, c: number, v: number, fn?: PivotAggregation): CellValue => {
    const agg = fn ?? def.values[v].agg
    if (!hasCalc) return base(r, c, v, agg)
    const key = `${r}|${c}|${v}|${agg}`
    const hit = memo.get(key)
    if (hit !== undefined) return hit
    if (running.has(key)) throw new PivotError('The formula of a calculated item refers to itself.')
    running.add(key)
    const a = calcAt(rowTree, r)
    const b = calcAt(colTree, c)
    let out: CellValue
    if (a || b) {
      const onRow = !!a && (!b || a.calc > b.calc)
      const at = onRow ? a! : b!
      const tree = onRow ? rowTree : colTree
      const { formula, data: f } = itemFormulas[at.calc]
      const values = formula.names.map((name) => {
        let code = f.byLabel.get(name.toLowerCase()) ?? -1
        if (name.startsWith('#')) {
          // Field[2] is the second item, Field[-1] the one before this one.
          const pos = tree.levels[at.level].pos
          const own = pos[itemFormulas[at.calc].code]
          const want = /^#[+-]/.test(name) ? own + Number(name.slice(1)) : Number(name.slice(1)) - 1
          code = pos.indexOf(want)
        }
        const n = tree.swap(onRow ? r : c, at.level, code)
        return n < 0 ? 0 : ((onRow ? raw(n, c, v, fn) : raw(r, n, v, fn)) ?? 0)
      })
      out = formula.run(values)
    } else if (rowCalc![r] || colCalc![c]) {
      const kids = rowCalc![r] ? rowTree.kids[r].map((n) => raw(n, c, v, fn)) : colTree.kids[c].map((n) => raw(r, n, v, fn))
      out = combine(kids, agg)
    } else out = base(r, c, v, agg)
    running.delete(key)
    memo.set(key, out)
    return out
  }

  // -- Order of the items ----------------------------------------------------
  for (const tree of [rowTree, colTree]) {
    tree.kids.forEach((kids, n) => {
      const l = tree.levels[tree.depth[n]]
      if (!l || kids.length < 2) return
      const byValue = l.field.sortByValue && !l.field.order && valueMeasures[l.field.sortByValue.value] ? l.field.sortByValue : undefined
      if (!byValue) {
        kids.sort((a, b) => l.pos[tree.code[a]] - l.pos[tree.code[b]])
        return
      }
      const other = tree === rowTree ? colTree : rowTree
      const at = byValue.at?.length ? other.find(byValue.at.map((x, i) => other.levels[i]?.data.byLabel.get(x.toLowerCase()) ?? -1)) : 0
      const total = new Map(kids.map((k) => [k, at < 0 ? null : tree === rowTree ? raw(k, at, byValue.value) : raw(at, k, byValue.value)]))
      kids.sort((a, b) => {
        const c = compareItems(total.get(a)!, total.get(b)!)
        return (byValue.order === 'desc' ? -c : c) || l.pos[tree.code[a]] - l.pos[tree.code[b]]
      })
    })
  }

  // -- Lines -----------------------------------------------------------------
  const nv = def.values.length
  const valuesOnRows = nv > 1 && def.valuesOn === 'rows'
  const axisLevels = (axis: FieldLevel[], own: boolean): (FieldLevel | null)[] => {
    const out: (FieldLevel | null)[] = axis.slice()
    if (own && nv > 1) out.splice(Math.min(axis.length, Math.max(0, def.valuesAt ?? axis.length)), 0, null)
    return out
  }
  const rowLevels = axisLevels(rowFields, valuesOnRows)
  const colLevels = axisLevels(colFields, !valuesOnRows)
  const legacyForm: PivotLayout = layout === 'tabular' && placement === 'top' ? 'outline' : layout
  const formOf = (l: FieldLevel | null): PivotLayout => (l ? (modern ? (l.field.layout ?? layout) : legacyForm) : (def.valuesLayout ?? layout))
  const rowForms = rowLevels.map(formOf)
  const colForms = colLevels.map((): PivotLayout => 'tabular')
  const rowLines = axisLines(rowTree, rowLevels, rowForms, placement, nv, def.rowGrandTotals !== false)
  const colLines = axisLines(colTree, colLevels, colForms, def.subtotals === 'none' ? 'none' : 'bottom', nv, def.colGrandTotals !== false)
  if (modern && !nv && !colFields.length) colLines.length = 0

  // -- Columns of the row labels -------------------------------------------
  const levelCols: number[] = []
  const indents: number[] = []
  let labelCols = 0
  rowLevels.forEach((_, i) => {
    if (i === 0) labelCols = 1
    const shares = i > 0 && rowForms[i - 1] === 'compact'
    if (i > 0 && !shares) labelCols++
    levelCols.push(labelCols - 1)
    indents.push(shares ? indents[i - 1] + 1 : 0)
  })
  if (!labelCols && (colFields.length || (modern && !nv))) labelCols = 1
  const L = labelCols

  // -- Cells -------------------------------------------------------------------
  const vName = (v: number) => (def.values[v] ? valueFieldName(def.values[v]) : '')
  const filters = filterArea(def, modern)
  const width = Math.max(1, L + colLines.length, modern ? filters.cols : 0)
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
  const nameOf = (l: FieldLevel | null) => (l ? (l.field.name ?? l.data.name) : 'Values')
  const labelText = (l: FieldLevel, code: number) => {
    const item = l.data.items[code]
    return l.field.captions?.[item.label] ?? itemText(item, l.data.format)
  }
  const label = (l: FieldLevel, code: number): CellValue => {
    const item = l.data.items[code]
    const caption = l.field.captions?.[item.label]
    if (caption !== undefined) return caption
    if (item.value === null) return '(blank)'
    if (item.by) return itemText(item, undefined)
    return modern && typeof item.value === 'boolean' ? item.label : item.value
  }
  const labelInfo = (l: FieldLevel | null, code: number): { numberFormat?: string; field?: string; item?: string } => {
    if (!l) return {}
    const f = modern ? l.data.format : undefined
    const item = l.data.items[code]
    const own = { field: l.field.field, item: item.label }
    return f && typeof item.value === 'number' ? { ...own, numberFormat: f } : own
  }

  // Report filters
  for (let r = 0; r < filters.rows; r++) newRow()
  def.filters.forEach((f, i) => {
    const [r, c] = filters.cells[i]
    const data = filterFields[i]
    const sel = f.selected
    const one = sel?.length === 1 ? data.items[data.byLabel.get(sel[0].toLowerCase()) ?? -1] : undefined
    set(r, c, f.name && modern ? f.name : data.name, { role: 'filterLabel', button: modern || undefined, field: f.field })
    const text = !sel ? '(All)' : sel.length === 1 ? (one && modern ? itemText(one, data.format) : sel[0]) : '(Multiple Items)'
    set(r, c + 1 < width ? c + 1 : c, text, { role: 'filterValue', field: f.field })
  })
  if (def.filters.length) newRow()

  // Header block
  const captions = opt.showHeaders !== false
  const rowHeader = (col: number): CellValue => {
    if (!captions) return null
    if (col === 0 && layout === 'compact' && !(rowLevels.length === 1 && !rowLevels[0])) return rowLevels.length ? (opt.rowCaption ?? 'Row Labels') : modern ? null : ''
    const i = levelCols.indexOf(col)
    return i < 0 ? (modern ? null : '') : nameOf(rowLevels[i])
  }
  const button = modern && captions ? true : undefined
  const headerRow = out.length
  if (!colFields.length) {
    if (modern && opt.valuesRow && nv > 1 && !valuesOnRows) {
      const r = newRow()
      for (let col = 0; col < L + colLines.length; col++) set(r, col, null, { role: 'caption' })
      set(r, L, 'Values', { role: 'caption', button })
    }
    const r = newRow()
    for (let col = 0; col < L; col++) set(r, col, rowHeader(col), { role: 'header', button: rowLevels.length ? button : undefined })
    colLines.forEach((cl, i) => set(r, L + i, cl.value >= 0 ? vName(cl.value) : valuesOnRows ? null : vName(0), { role: 'header' }))
  } else {
    const cap = newRow()
    for (let col = 0; col < L + colLines.length; col++) set(cap, col, null, { role: 'caption' })
    // Without row fields the name stands at the values, not here.
    const named = nv === 1 && (!modern || rowLevels.length > 0)
    set(cap, 0, named || (!nv && !modern) ? vName(0) : modern ? null : '', { role: 'caption', button: named ? button : undefined })
    if (captions) {
      if (layout === 'compact' || !modern) set(cap, L, opt.colCaption ?? 'Column Labels', { role: 'caption', button })
      else colLevels.forEach((l, i) => { if (L + i < width) set(cap, L + i, nameOf(l), { role: 'caption', button }) })
    }
    const levelRows = colLevels.map(() => newRow())
    const last = out.length - 1
    colLines.forEach((cl, i) => {
      const at = L + i
      for (const r of levelRows) set(r, at, null, { role: 'colLabel' })
      if (cl.kind === 'only' || cl.kind === 'blank') return
      if (cl.kind === 'grand') {
        set(levelRows[0], at, grandText(cl.value), { role: 'colLabel' })
        return
      }
      if (cl.kind === 'subtotal') {
        set(levelRows[cl.to], at, subtotalText(colLevels, cl), { role: 'colLabel', field: colLevels[cl.to]!.field.field, item: colLevels[cl.to]!.data.items[cl.path[cl.path.length - 1]].label })
        return
      }
      for (let k = 0; k <= cl.to; k++) {
        const l = colLevels[k]
        if (k < cl.from && !(l?.field.repeatLabels && modern)) continue
        if (!l) set(levelRows[k], at, vName(cl.value), { role: k === colLevels.length - 1 ? 'header' : 'colLabel' })
        else {
          const code = cl.path[fieldLevel(colLevels, k)]
          if (code === undefined) continue // left out by a collapsed group
          set(levelRows[k], at, label(l, code), { role: 'colLabel', ...labelInfo(l, code) })
        }
      }
    })
    for (let col = 0; col < L; col++) set(last, col, rowHeader(col), { role: 'header', button: rowLevels.length ? button : undefined })
  }
  const bodyRow = out.length

  function grandText(v: number): string {
    return v >= 0 ? `Total ${vName(v)}` : (opt.grandTotalCaption ?? 'Grand Total')
  }
  function subtotalText(levels: (FieldLevel | null)[], line: PivotLine): string {
    const l = levels[line.to]!
    const text = labelText(l, line.path[line.path.length - 1])
    const fn = line.fn ? AGG_LABELS[line.fn] : ''
    if (line.value >= 0 && levels.indexOf(null) > line.to) return fn ? `${text} ${fn} of ${vName(line.value)}` : `${text} ${vName(line.value)}`
    return `${text} ${fn || 'Total'}`
  }

  // Body
  const shown = showValuesAs({ def, rowTree, colTree, raw, modern })
  const fmtOf = def.values.map((vf) => vf.numberFormat ?? (vf.showAs && !PLAIN.has(vf.showAs) ? '0.00%' : undefined))
  const index: Record<string, [number, number]> = {}
  const tabularLabels = !modern && layout === 'tabular'
  for (const rl of rowLines) {
    const r = newRow()
    const grand = rl.kind === 'grand' || rl.kind === 'only'
    const blank = rl.kind === 'blank'
    const sub = rl.kind === 'subtotal' || (rl.totals && (rl.kind === 'group' || rl.kind === 'closed'))
    const hasValues = !blank && (rl.kind !== 'group' || rl.totals)
    if (rl.kind === 'only') {
      if (L) set(r, 0, nv === 1 || (!nv && !modern) ? vName(0) : modern ? null : '', { role: 'grandLabel' })
    } else if (grand) set(r, 0, grandText(rl.value), { role: 'grandLabel' })
    else if (blank) void 0
    else if (rl.kind === 'subtotal') {
      if (modern) repeated(r, rl, rl.to)
      const indent = indents[rl.to]
      set(r, levelCols[rl.to], subtotalText(rowLevels, rl), { role: 'subtotalLabel', ...(tabularLabels ? {} : { indent: indent * (opt.indent ?? 1) }), field: rowLevels[rl.to]!.field.field, item: rowLevels[rl.to]!.data.items[rl.path[rl.path.length - 1]].label })
    } else {
      if (modern) repeated(r, rl, rl.from)
      for (let k = rl.from; k <= rl.to; k++) {
        const l = rowLevels[k]
        const role: PivotRole = rl.kind === 'item' || k < rl.to ? 'rowLabel' : 'subtotalLabel'
        const code = l ? rl.path[fieldLevel(rowLevels, k)] : -1
        if (code === undefined) continue
        const indent = tabularLabels ? undefined : indents[k] * (opt.indent ?? 1)
        set(r, levelCols[k], l ? label(l, code) : vName(rl.value), { role, ...(indent === undefined ? {} : { indent }), ...labelInfo(l, code) })
      }
    }
    colLines.forEach((cl, i) => {
      const v = Math.max(0, rl.value, cl.value)
      const at = L + i
      const role: PivotRole = grand ? 'grand' : sub ? 'subtotal' : 'value'
      const real = hasValues && !!def.values[v] && cl.kind !== 'blank'
      let value: CellValue = null
      if (real) {
        value = shown(rl.node, cl.node, v, rl.fn ?? cl.fn)
        if (value === null) value = opt.emptyText || null
        else if (typeof value === 'object' && opt.errorText !== undefined) value = opt.errorText || null
      }
      if (blank && !modern) return
      const cell: PivotCellInfo = { role, value: v, grandCol: (cl.kind === 'grand' && colFields.length > 0), numberFormat: fmtOf[v] }
      if (real) {
        cell.rowKey = rowTree.key(rl.node)
        cell.colKey = colTree.key(cl.node)
        const key = pivotCellKey(v, cell.rowKey, cell.colKey)
        if (!(rl.fn || cl.fn) || !index[key]) index[key] = [r, at]
      }
      set(r, at, value, cell)
    })
  }

  /** Labels repeated on the rows below the first one of their group. */
  function repeated(r: number, rl: PivotLine, before: number): void {
    for (let k = 0; k < before; k++) {
      const l = rowLevels[k]
      if (!l || !l.field.repeatLabels || rowForms[k] === 'compact') continue
      const code = rl.path[fieldLevel(rowLevels, k)]
      set(r, levelCols[k], label(l, code), { role: 'rowLabel', ...labelInfo(l, code) })
    }
  }

  const levelIds = (levels: (FieldLevel | null)[], axis: FieldLevel[]) => levels.map((l) => (l ? axis.indexOf(l) : -1))
  const codes = (lines: PivotLine[]) => lines.map((l) => KIND[l.kind] + letter(Math.max(0, l.from)) + letter(Math.max(0, l.to))).join('')
  const result: PivotResult = {
    cells: out, info, rows: out.length, cols: width, bodyRow, items: lazyItems(source, fields), index,
    report: {
      filterRows: def.filters.length ? filters.rows + 1 : 0,
      filterCells: filters.cells.map(([r, c], i) => [r, c, i]),
      filterCols: filters.cols,
      headerRows: bodyRow - headerRow,
      labelCols: L,
      levelCols,
      rows: codes(rowLines),
      cols: codes(colLines),
      rowLevels: levelIds(rowLevels, rowFields),
      colLevels: levelIds(colLevels, colFields)
    }
  }
  const axisInfo = (levels: (FieldLevel | null)[], forms: PivotLayout[], lines: PivotLine[]): PivotAxisInfo => ({ levels: levels.map((l, i) => ({ field: l?.field ?? null, data: l?.data ?? null, form: forms[i] })), lines })
  return {
    result,
    detail: {
      rows: axisInfo(rowLevels, rowForms, rowLines),
      cols: axisInfo(colLevels, colForms, colLines),
      fields,
      labelCols: L,
      headerRows: bodyRow - headerRow,
      records: (row, col) => {
        const under = (tree: Tree, leaf: number, n: number) => { while (leaf > n) leaf = tree.parent[leaf]; return leaf === n }
        return data.filter((r) => under(rowTree, rowLeaf[r], row.node) && under(colTree, colLeaf[r], col.node))
      }
    }
  }
}

const fieldLevel = (levels: (FieldLevel | null)[], k: number) => {
  const v = levels.indexOf(null)
  return v >= 0 && v < k ? k - 1 : k
}

/** Where the report filters go: one column by default, or wrapped (PivotTable Options). */
export function filterArea(def: Pick<PivotDef, 'filters' | 'options'>, modern = true): { rows: number; cols: number; cells: [number, number][] } {
  const n = def.filters.length
  if (!n) return { rows: 0, cols: 0, cells: [] }
  const wrap = modern ? (def.options?.filterWrap ?? 0) : 0
  const over = modern && !!def.options?.filtersOver
  const size = wrap > 0 ? wrap : over ? n : n
  const at = (i: number): [number, number] => (over ? [Math.floor(i / size), (i % size) * 3] : [i % size, Math.floor(i / size) * 3])
  const cells = def.filters.map((_, i) => at(i))
  return { rows: Math.max(...cells.map((c) => c[0])) + 1, cols: Math.max(...cells.map((c) => c[1])) + 2, cells }
}

/** Row or column lines in report order (see PivotLine). */
function axisLines(tree: Tree, levels: (FieldLevel | null)[], forms: PivotLayout[], placement: 'top' | 'bottom' | 'none', nv: number, grand: boolean): PivotLine[] {
  const out: PivotLine[] = []
  if (!levels.length) return [{ kind: 'only', path: [], value: -1, from: 0, to: 0, node: 0, totals: false }]
  const valuesLevel = levels.indexOf(null)
  let lastField = levels.length - 1
  while (lastField >= 0 && !levels[lastField]) lastField--
  const paths = new Map<number, number[]>()
  const pathOf = (n: number) => {
    let p = paths.get(n)
    if (!p) paths.set(n, (p = tree.path(n)))
    return p
  }
  /** `open`: first level whose label waits for the next line; `cut`: only the Values level is left. */
  const visit = (k: number, node: number, value: number, open: number, cut: boolean): void => {
    const l = levels[k]
    const kids = l ? tree.kids[node] : Array.from({ length: nv }, (_, i) => i)
    kids.forEach((kid, i) => {
      const n = l ? kid : node
      const v = l ? value : kid
      const from = i === 0 && open >= 0 ? open : k
      const push = (kind: PivotLine['kind'], x: Partial<PivotLine> = {}) => out.push({ kind, path: pathOf(n), value: v, from, to: k, node: n, totals: false, ...x })
      const pending = v < 0 && valuesLevel > k
      if (k === levels.length - 1 || cut) return void push('item')
      const closed = !!l && k < lastField && !!l.closed[tree.code[n]]
      const empty = !!l && k < lastField && !tree.kids[n].length
      if ((closed || empty) && !pending) return void push(closed ? 'closed' : 'item', { totals: closed })
      const subs = !!l && k < lastField && placement !== 'none' && l.field.subtotals !== false && !closed && !empty
      const top = subs && forms[k] !== 'tabular' && (l.field.subtotalAt ?? placement) === 'top' && !l.field.subtotalFns?.length && !pending
      let next = from
      if (forms[k] !== 'tabular') {
        push(closed ? 'closed' : 'group', { totals: top })
        next = -1
      }
      if (closed || empty) visit(valuesLevel, n, v, next, true)
      else visit(k + 1, n, v, next, false)
      if (subs && !top) {
        for (const fn of l.field.subtotalFns?.length ? l.field.subtotalFns : [undefined]) {
          for (const w of pending ? Array.from({ length: nv }, (_, j) => j) : [v]) push('subtotal', { from: k, value: w, fn, totals: true })
        }
      }
      if (l?.field.blankRow && k < lastField) push('blank', { from: k })
    })
  }
  visit(0, 0, -1, -1, false)
  if (grand && lastField >= 0) {
    for (const w of valuesLevel >= 0 ? Array.from({ length: nv }, (_, j) => j) : [-1]) out.push({ kind: 'grand', path: [], value: w, from: 0, to: 0, node: 0, totals: true })
  }
  return out
}

function lazyItems(source: PivotSource, fields: PivotFields): Record<string, string[]> {
  const out: Record<string, string[]> = {}
  source.headers.forEach((h, i) => {
    let list: string[] | undefined
    Object.defineProperty(out, h, {
      enumerable: true,
      configurable: true,
      get: () => (list ??= [...new Set(fields.column(i).items.map((x) => x.value).sort(compareItems).map(pivotItemLabel))])
    })
  })
  return out
}

function combine(values: CellValue[], agg: PivotAggregation): CellValue {
  const nums: number[] = []
  for (const v of values) {
    if (v !== null && typeof v === 'object') return v
    if (typeof v === 'number') nums.push(v)
  }
  if (!nums.length) return null
  if (agg === 'max' || agg === 'min') return nums.reduce((a, b) => (agg === 'max' ? Math.max(a, b) : Math.min(a, b)))
  return agg === 'product' ? nums.reduce((a, b) => a * b, 1) : nums.reduce((a, b) => a + b, 0)
}

// ---------------------------------------------------------------------------
// Show Values As
// ---------------------------------------------------------------------------

/** Modes whose result is not a percentage. */
const PLAIN = new Set<PivotShowAs>(['normal', 'difference', 'runningTotal', 'rankAscending', 'rankDescending', 'index'])
export const isPercentShowAs = (m: PivotShowAs | undefined) => !!m && !PLAIN.has(m)

interface ShowContext {
  def: PivotDef
  rowTree: Tree
  colTree: Tree
  raw: (r: number, c: number, v: number, fn?: PivotAggregation) => CellValue
  modern: boolean
}

function showValuesAs({ def, rowTree, colTree, raw, modern }: ShowContext) {
  // Totals of whole rows / columns are asked for by every cell in them.
  const cache = new Map<string, CellValue[]>()
  const bases = def.values.map((vf) => {
    const find = (list: PivotAxisField[]) => list.findIndex((f) => vf.baseField !== undefined && sameName(f.field, vf.baseField))
    const row = find(def.rows)
    if (row >= 0) return { onRow: true, level: row, tree: rowTree }
    const col = find(def.cols)
    return col >= 0 ? { onRow: false, level: col, tree: colTree } : null
  })
  return (r: number, c: number, v: number, fn?: PivotAggregation): CellValue => {
    const vf = def.values[v]
    const mode = vf.showAs ?? 'normal'
    const val = raw(r, c, v, fn)
    if (mode === 'normal' || fn) return val
    if (val !== null && typeof val !== 'number') return val
    if (val === null && !modern) return null
    const num = (x: CellValue) => (typeof x === 'number' ? x : 0)
    const share = (whole: CellValue): CellValue => {
      if (whole === null) return null
      if (typeof whole !== 'number') return typeof whole === 'object' ? whole : NA
      return whole === 0 ? DIV0 : num(val) / whole
    }
    switch (mode) {
      case 'percentOfGrandTotal': return share(raw(0, 0, v))
      case 'percentOfColumnTotal': return share(raw(0, c, v))
      case 'percentOfRowTotal': return share(raw(r, 0, v))
      case 'percentOfParentRowTotal': return share(raw(Math.max(0, rowTree.parent[r]), c, v))
      case 'percentOfParentColumnTotal': return share(raw(r, Math.max(0, colTree.parent[c]), v))
      case 'index': {
        const [all, row, col] = [raw(0, 0, v), raw(r, 0, v), raw(0, c, v)]
        if (row === null || col === null) return null
        const below = num(row) * num(col)
        return below === 0 ? DIV0 : (num(val) * num(all)) / below
      }
    }
    const b = bases[v]
    if (!b) return NA
    const { tree, level, onRow } = b
    const node = onRow ? r : c
    const own = tree.at(node, level)
    if (own < 0) return null
    const get = (n: number) => (n < 0 ? null : onRow ? raw(n, c, v) : raw(r, n, v))
    if (mode === 'percentOfParentTotal') {
      const whole = get(own)
      return own === node && !tree.kids[node].length ? (val === null && level > 0 ? null : 1) : share(whole)
    }
    const siblings = tree.kids[tree.parent[own]]
    if (mode === 'difference' || mode === 'percentOf' || mode === 'percentDifference') {
      const want = vf.baseItem
      let other: number
      if (want && 'item' in want) {
        const code = tree.levels[level].data.byLabel.get(want.item.toLowerCase())
        if (code === undefined) return NA
        other = tree.child(tree.parent[own], code)
        if (other === own) return mode === 'percentOf' && val !== null ? 1 : null
        if (other >= 0) other = tree.swap(node, level, code)
        if (other < 0) return NA
      } else {
        const at = siblings.indexOf(own) + (want?.rel === 'next' ? 1 : -1)
        if (at < 0 || at >= siblings.length) return mode === 'percentOf' && val !== null ? 1 : null
        other = tree.swap(node, level, tree.code[siblings[at]])
        if (other < 0) return null
      }
      const base = get(other)
      if (base !== null && typeof base !== 'number') return base
      if (mode === 'difference') return num(val) - num(base)
      if (val === null) return NULL
      if (base === null) return null
      if (base === 0) return DIV0
      return mode === 'percentOf' ? val / base : (val - base) / base
    }
    // Along all items of the base field: running totals and ranks.
    const path = tree.path(node)
    path[level] = -1
    const key = `${v}|${tree.parent[own]}|${path.join(',')}|${onRow ? c : r}`
    let along = cache.get(key)
    if (!along) {
      along = siblings.map((s) => get(node === own ? s : tree.swap(node, level, tree.code[s])))
      if (mode === 'runningTotal' || mode === 'percentRunningTotal') {
        let sum = 0
        along = along.map((x) => (sum += num(x)))
      } else along = [...new Set(along.filter((x): x is number => typeof x === 'number'))].sort((x, y) => (mode === 'rankAscending' ? x - y : y - x))
      cache.set(key, along)
    }
    if (mode === 'runningTotal') return along[siblings.indexOf(own)]
    if (mode === 'percentRunningTotal') {
      const whole = along[along.length - 1] as number
      return whole === 0 ? DIV0 : (along[siblings.indexOf(own)] as number) / whole
    }
    return val === null ? null : along.indexOf(val) + 1
  }
}
