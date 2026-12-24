/**
 * GROUPBY, PIVOTBY and TRIMRANGE (Excel 365 data-summary functions).
 *
 * GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship])
 * PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order],
 *         [col_total_depth], [col_sort_order], [filter_array], [relative_to])
 *
 * `function` is a LAMBDA or an eta-reduced built-in (SUM, AVERAGE, COUNTA, PERCENTOF, ...), or a
 * vector of them: HSTACK(SUM,AVERAGE) lays the aggregations out side by side (one column each),
 * VSTACK(SUM,AVERAGE) one row each with the function name in a column. Functions taking two
 * parameters (PERCENTOF, LAMBDA(x, all, ...)) also receive the comparison set: the whole value
 * column for GROUPBY, or the set chosen by `relative_to` for PIVOTBY (built only when needed).
 */
import type { Ctx } from '../evaluator'
import type { Node } from '../parser'
import { trimArea } from '../evaluator'
import { compareText } from '../values'
import { define, getFunction } from './registry'
import { ERR, isErr, LambdaValue, Matrix, RefValue, num, type Scalar, type Value } from './helpers'

const C = 'Lookup & Reference'

// ---------------------------------------------------------------------------
// Argument helpers
// ---------------------------------------------------------------------------

/** An optional whole number (a blank cell is 0). */
function optWhole(v: Scalar | undefined): number | undefined {
  if (v === undefined) return undefined
  const n = num(v)
  if (n !== Math.trunc(n)) throw ERR.VALUE
  return n
}

/** An array argument that may be left out. */
function optMatrix(v: Value | undefined, ctx: Ctx): Matrix | undefined {
  if (v === undefined) return undefined
  if (isErr(v)) throw v
  return ctx.matrix(v)
}

interface Agg {
  fn: LambdaValue
  /** Pass the comparison set as a second argument. */
  two: boolean
}

function aggOf(v: LambdaValue): Agg {
  if (v.builtin) {
    const d = getFunction(v.builtin)
    return { fn: v, two: !!d && d.min >= 2 }
  }
  if (v.params.length < 1 || v.params.length > 2) throw ERR.VALUE
  return { fn: v, two: v.params.length === 2 }
}

/** The `function` argument: one aggregation, or an array of several, with their names. */
interface Aggs {
  list: Agg[]
  /** Names, when they are shown. */
  names: Scalar[] | null
  /** One row per function (VSTACK) instead of one column (HSTACK). */
  vertical: boolean
}

/** Functions (and names) in rows and columns, as HSTACK and VSTACK put them together. */
function functionTable(node: Node, ctx: Ctx): (Scalar | LambdaValue)[][] {
  if (node.type === 'func' && (node.name === 'HSTACK' || node.name === 'VSTACK') && node.args.length) {
    const parts = node.args.map((a) => functionTable(a, ctx))
    if (node.name === 'VSTACK') return parts.flat()
    return parts[0].map((_, r) => parts.flatMap((p) => p[r] ?? []))
  }
  const v = ctx.eval(node)
  if (v instanceof LambdaValue) return [[v]]
  if (isErr(v)) throw v
  const m = ctx.matrix(v)
  return Array.from({ length: m.rows }, (_, r) => m.rowAt(r))
}

function aggsOf(node: Node, ctx: Ctx): Aggs {
  const t = functionTable(node, ctx)
  const isFn = (v: Scalar | LambdaValue): v is LambdaValue => v instanceof LambdaValue
  const cols = t[0].length
  if (t.some((r) => r.length !== cols)) throw ERR.VALUE
  // Functions in the first row (names below them) or in the first column (names beside them).
  const across = t[0].every(isFn) && !(cols === 1 && t.length > 1 && t.every((r) => isFn(r[0])))
  const fns = across ? t[0] : t.map((r) => r[0])
  const given = across ? t[1] : cols > 1 ? t.map((r) => r[1]) : undefined
  if (!fns.every(isFn) || (across ? t.length : cols) > 2 || given?.some(isFn)) throw ERR.VALUE
  const custom = fns.filter((f) => !f.builtin).length
  let k = 0
  const names = given ?? fns.map((f) => f.builtin ?? (custom > 1 ? `CUSTOM${++k}` : 'CUSTOM'))
  return { list: fns.map(aggOf), names: given || fns.length > 1 ? (names as Scalar[]) : null, vertical: !across }
}

/**
 * The columns (or with a vertical list the rows) of a result: value column j with function f. One
 * function takes every value column and one value column every function; several of both go in pairs.
 */
function measuresOf(aggs: Aggs, m: number): { j: number; f: number }[] {
  const F = aggs.list.length
  if (F === 1) return Array.from({ length: m }, (_, j) => ({ j, f: 0 }))
  if (m > 1 && m !== F) throw ERR.VALUE
  return aggs.list.map((_, f) => ({ j: m > 1 ? f : 0, f }))
}

/** `all` is the comparison set, produced only for two-argument functions (PERCENTOF, ...). */
function runAgg(a: Agg, subset: Scalar[], all: () => Scalar[], ctx: Ctx): Scalar {
  // Empty cells arrive as "": COUNTA counts them.
  const column = (xs: Scalar[]) => Matrix.col(xs.map((x) => x ?? ''))
  const args: Value[] = [column(subset)]
  if (a.two) args.push(column(all()))
  const r = ctx.callLambda(a.fn, args)
  if (r instanceof Matrix || r instanceof LambdaValue) return ERR.VALUE
  return ctx.scalar(r)
}

/** Group key: text is case-insensitive (like UNIQUE). */
function keyOf(v: Scalar): string {
  if (typeof v === 'string') return 's:' + v.toLowerCase()
  if (typeof v === 'number') return 'n:' + v
  if (typeof v === 'boolean') return 'b:' + v
  if (v === null) return 'z'
  return 'e:' + v.code
}

/** Sort order: numbers < text < logicals < errors < blanks. */
function cmp(a: Scalar, b: Scalar): number {
  const rank = (v: Scalar) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : v === null ? 4 : 3)
  const ra = rank(a)
  const rb = rank(b)
  if (ra !== rb) return ra - rb
  if (typeof a === 'number') return a - (b as number)
  if (typeof a === 'string') return compareText(a, b as string)
  if (typeof a === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0)
  return 0
}

/** Rows -> Matrix keeping blanks blank (Matrix.fromRows turns null into #N/A padding). */
function gridMatrix(rows: Scalar[][]): Matrix {
  const cols = rows.reduce((w, r) => Math.max(w, r.length), 0)
  return Matrix.build(rows.length, cols, (r, c) => (c < rows[r].length ? rows[r][c] : null))
}

/**
 * field_headers. Omitted = automatic: there are headers when the first value is text and the
 * second a number; they are not shown.
 */
function headerMode(fh: number | undefined, vals: Matrix | undefined): { has: boolean; show: boolean } {
  switch (fh) {
    case undefined: return { has: !!vals && vals.rows >= 2 && typeof vals.get(0, 0) === 'string' && typeof vals.get(1, 0) === 'number', show: false }
    case 0: return { has: false, show: false }
    case 1: return { has: true, show: false }
    case 2: return { has: false, show: true }
    case 3: return { has: true, show: true }
    default: throw ERR.VALUE
  }
}

// ---------------------------------------------------------------------------
// Group trees
// ---------------------------------------------------------------------------

interface GNode {
  value: Scalar
  /** Data rows (indices into the field matrices) in this group. */
  rows: number[]
  children: GNode[]
  map: Map<string, GNode>
  parent: GNode | null
  /** Path of key values from the top level down to this node. */
  path: Scalar[]
}

function newNode(value: Scalar, parent: GNode | null): GNode {
  return { value, rows: [], children: [], map: new Map(), parent, path: parent ? [...parent.path, value] : [] }
}

function buildTree(rows: number[], fields: Matrix): GNode {
  const root = newNode(null, null)
  for (const r of rows) {
    root.rows.push(r)
    let node = root
    for (let l = 0; l < fields.cols; l++) {
      const v = fields.get(r, l)
      const k = keyOf(v)
      let child = node.map.get(k)
      if (!child) {
        child = newNode(v, node)
        node.map.set(k, child)
        node.children.push(child)
      }
      child.rows.push(r)
      node = child
    }
  }
  return root
}

/** Sort key: index into fields (0-based, < nFields) or into values (>= nFields), and direction. */
interface SortKey {
  idx: number
  dir: 1 | -1
}

/** sort_order: a field or value column (negative: descending), or several different fields. */
function sortKeys(v: Value | undefined, nFields: number, nValues: number, ctx: Ctx): SortKey[] {
  const spec = optMatrix(v, ctx)?.data
  if (!spec) return []
  const seen = new Set<number>()
  return spec.map((s) => {
    if (isErr(s)) throw s
    if (typeof s !== 'number' || s === 0 || s !== Math.trunc(s)) throw ERR.VALUE
    const idx = Math.abs(s) - 1
    if (idx >= nFields + (spec.length > 1 ? 0 : nValues) || seen.has(idx)) throw ERR.VALUE
    seen.add(idx)
    return { idx, dir: s < 0 ? -1 : 1 }
  })
}

/** Sort every sibling list in a hierarchy. `total(node, j)` gives the node's aggregate for value j. */
function sortTree(root: GNode, keys: SortKey[], nFields: number, total: (n: GNode, j: number) => Scalar): void {
  const visit = (node: GNode, level: number) => {
    if (!node.children.length) return
    node.children.sort((a, b) => {
      for (const k of keys) {
        let c: number
        if (k.idx < nFields) {
          if (k.idx !== level) continue
          c = cmp(a.value, b.value)
        } else c = cmp(total(a, k.idx - nFields), total(b, k.idx - nFields))
        if (c) return c * k.dir
      }
      return cmp(a.value, b.value)
    })
    for (const c of node.children) visit(c, level + 1)
  }
  visit(root, 0)
}

/** A row (or column) of the output: a leaf group, a subtotal of a group, or the grand total. */
interface Line {
  node: GNode
  kind: 'leaf' | 'sub' | 'grand'
}

/**
 * Lay out a sorted tree as lines. `depth`: |total_depth| (subtotals for levels < depth-1);
 * `top`: totals before their groups (negative total_depth).
 */
function layout(root: GNode, levels: number, depth: number, top: boolean): Line[] {
  const out: Line[] = []
  const subLevels = Math.min(levels - 1, Math.max(0, depth - 1))
  const emit = (node: GNode, level: number) => {
    for (const child of node.children) {
      if (level === levels - 1) {
        out.push({ node: child, kind: 'leaf' })
        continue
      }
      const sub = level < subLevels
      if (sub && top) out.push({ node: child, kind: 'sub' })
      emit(child, level + 1)
      if (sub && !top) out.push({ node: child, kind: 'sub' })
    }
  }
  emit(root, 0)
  if (depth >= 1) {
    if (top) out.unshift({ node: root, kind: 'grand' })
    else out.push({ node: root, kind: 'grand' })
  }
  return out
}

/** Empty output cells. A real blank would spill as 0, so (like Excel's display) they hold "". */
const PAD = ''

/** total_depth: 1 (the grand total) when left out; not more than there are fields. */
function depthOf(v: Scalar | undefined, levels: number): number {
  const d = optWhole(v) ?? 1
  if (Math.abs(d) > Math.max(1, levels)) throw ERR.VALUE
  return d
}

/** Key cells for a line: the group path padded with empty cells; the grand total has a name of its own. */
function lineKeys(line: Line, levels: number, depth: number): Scalar[] {
  if (line.kind === 'grand') return levels ? [Math.abs(depth) > 1 ? 'Grand Total' : 'Total', ...new Array<Scalar>(levels - 1).fill(PAD)] : []
  const p = line.node.path
  return [...p, ...new Array<Scalar>(levels - p.length).fill(PAD)]
}

/** Names of the columns of an array argument: its first row, or generated ones. */
function headersOf(m: Matrix | undefined, has: boolean, prefix: string): Scalar[] {
  if (!m) return []
  return has ? m.rowAt(0) : Array.from({ length: m.cols }, (_, i) => `${prefix} ${i + 1}`)
}

const pads = (n: number): Scalar[] => new Array<Scalar>(n).fill(PAD)

interface Prepared {
  /** The rows that count. */
  data: number[]
  has: boolean
  show: boolean
}

/** Shared validation: equal heights, header handling and the optional filter. */
function prepare(mats: (Matrix | undefined)[], vals: Matrix | undefined, fh: Scalar | undefined, filter: Value | undefined, ctx: Ctx): Prepared {
  const all = [...mats, vals].filter((m) => m !== undefined)
  if (!all.length) throw ERR.VALUE
  const n = all[0].rows
  if (all.some((m) => m.rows !== n)) throw ERR.VALUE
  const { has, show } = headerMode(optWhole(fh), vals)
  const first = has ? 1 : 0
  const keep = optMatrix(filter, ctx)
  // With headers the filter may have a row for them or not.
  if (keep && (keep.cols !== 1 || !(keep.rows === n || keep.rows === n - first || keep.rows === 1))) throw ERR.VALUE
  const at = keep?.rows === n ? 0 : first
  const data: number[] = []
  for (let r = first; r < n; r++) {
    if (keep) {
      const k = keep.get(keep.rows === 1 ? 0 : r - at, 0)
      if (isErr(k)) throw k
      if (typeof k === 'string') throw ERR.VALUE
      if (!k) continue
    }
    data.push(r)
  }
  if (!data.length) throw ERR.VALUE
  return { data, has, show }
}

/** Lines without fields: only the total. */
function linesOf(root: GNode, levels: number, depth: number): Line[] {
  const lines = levels ? layout(root, levels, Math.abs(depth), depth < 0) : depth ? [{ node: root, kind: 'grand' as const }] : []
  if (!lines.length) throw ERR.VALUE
  return lines
}

// ---------------------------------------------------------------------------
// GROUPBY
// ---------------------------------------------------------------------------

function groupBy(args: unknown[], ctx: Ctx): Value {
  const [rfV, valsV, fnV, fhV, depthV, sortV, filterV, relV] = args as [Value, Value, Node, Scalar, Scalar, Value, Value, Scalar]
  const rf = optMatrix(rfV, ctx)
  const vals = optMatrix(valsV, ctx)
  const aggs = aggsOf(fnV, ctx)
  const k = rf?.cols ?? 0
  const { data, has, show } = prepare([rf], vals, fhV, filterV, ctx)
  const rel = optWhole(relV) ?? 0
  if (rel !== 0 && rel !== 1) throw ERR.VALUE
  const depth = depthOf(depthV, rel === 1 ? 1 : k)
  const measures = vals ? measuresOf(aggs, vals.cols) : []
  const keys = sortKeys(sortV, k, vals ? measures.length : 1, ctx)
  const allCols: Scalar[][] = []
  const allOf = (j: number) => () => (allCols[j] ??= data.map((r) => vals!.get(r, j)))
  const memo = new Map<GNode, Scalar[]>()
  /** Measure i for a group (memoised). */
  const agg = (node: GNode, i: number): Scalar => {
    if (!vals) return null
    let t = memo.get(node)
    if (!t) memo.set(node, (t = []))
    const { j, f } = measures[i]
    if (t[i] === undefined) t[i] = runAgg(aggs.list[f], node.rows.map((r) => vals.get(r, j)), allOf(j), ctx)
    return t[i]
  }
  let lines: Line[]
  const root = rf ? buildTree(data, rf) : { ...newNode(null, null), rows: data }
  if (rel === 1 && k > 1) {
    // Table relationship: flat list of distinct tuples, no subtotals.
    const leaves: GNode[] = []
    const collect = (n: GNode, level: number) => {
      if (level === k) leaves.push(n)
      else for (const c of n.children) collect(c, level + 1)
    }
    collect(root, 0)
    leaves.sort((a, b) => {
      for (const s of keys) {
        const c = s.idx < k ? cmp(a.path[s.idx], b.path[s.idx]) : cmp(agg(a, s.idx - k), agg(b, s.idx - k))
        if (c) return c * s.dir
      }
      for (let l = 0; l < k; l++) {
        const c = cmp(a.path[l], b.path[l])
        if (c) return c
      }
      return 0
    })
    lines = leaves.map((node) => ({ node, kind: 'leaf' as const }))
    if (depth < 0) lines.unshift({ node: root, kind: 'grand' })
    else if (depth) lines.push({ node: root, kind: 'grand' })
  } else {
    sortTree(root, keys, k, agg)
    lines = linesOf(root, k, depth)
  }
  const out: Scalar[][] = []
  const rh = headersOf(rf, has, 'Row Field')
  const vh = headersOf(vals, has, 'Value')
  if (aggs.vertical && vals) {
    // A row per function: the row fields, its name, the name of the value column when several are shown, the value.
    const named = show && vals.cols > 1
    if (show) out.push([...rh, PAD, ...(named ? pads(2) : [vh[0]])])
    for (const line of lines) measures.forEach(({ j }, i) => out.push([...lineKeys(line, k, depth), aggs.names![i], ...(named ? [vh[j]] : []), agg(line.node, i)]))
    return gridMatrix(out)
  }
  if (aggs.names && vals) out.push([...pads(k), ...measures.map(({ f }) => aggs.names![f])])
  if (show) out.push([...rh, ...measures.map(({ j }) => vh[j])])
  for (const line of lines) out.push([...lineKeys(line, k, depth), ...measures.map((_, i) => agg(line.node, i))])
  return gridMatrix(out)
}

// ---------------------------------------------------------------------------
// PIVOTBY
// ---------------------------------------------------------------------------

function pivotBy(args: unknown[], ctx: Ctx): Value {
  const [rfV, cfV, valsV, fnV, fhV, rDepthV, rSortV, cDepthV, cSortV, filterV, relV] = args as [Value, Value, Value, Node, Scalar, Scalar, Value, Scalar, Value, Value, Scalar]
  if (cfV === undefined && cDepthV === 0) throw ERR.VALUE
  if (cfV === undefined) return groupBy([rfV, valsV, fnV, fhV, rDepthV, rSortV, filterV], ctx)
  const rf = optMatrix(rfV, ctx)
  const cf = optMatrix(cfV, ctx)!
  const vals = optMatrix(valsV, ctx)
  const aggs = aggsOf(fnV, ctx)
  const k = rf?.cols ?? 0
  const c = cf.cols
  const { data, has, show } = prepare([rf, cf], vals, fhV, filterV, ctx)
  const n = cf.rows
  const measures = vals ? measuresOf(aggs, vals.cols) : [{ j: 0, f: 0 }]
  // Columns of the output for each column line.
  const across = aggs.vertical ? [0] : measures.map((_, i) => i)
  const m = across.length
  const rel = optWhole(relV) ?? 0
  if (rel < 0 || rel > 4) throw ERR.VALUE
  const rDepth = depthOf(rDepthV, k)
  const cDepth = depthOf(cDepthV, c)
  const rKeys = sortKeys(rSortV, k, measures.length, ctx)
  const cKeys = sortKeys(cSortV, c, measures.length, ctx)

  const rowRoot = rf ? buildTree(data, rf) : { ...newNode(null, null), rows: data }
  const colRoot = buildTree(data, cf)
  const memo = new Map<GNode, Scalar[]>()
  const nodeTotal = (node: GNode, i: number): Scalar => {
    if (!vals) return null
    let t = memo.get(node)
    if (!t) memo.set(node, (t = []))
    const { j, f } = measures[i]
    if (t[i] === undefined) t[i] = runAgg(aggs.list[f], node.rows.map((r) => vals.get(r, j)), () => data.map((r) => vals.get(r, j)), ctx)
    return t[i]
  }
  // Rows are sorted by the values of the total column: without one they stay in the order of their fields.
  sortTree(rowRoot, cDepth ? rKeys : rKeys.filter((x) => x.idx < k), k, nodeTotal)
  sortTree(colRoot, cKeys, c, nodeTotal)
  const rowLines = linesOf(rowRoot, k, rDepth)
  const colLines = linesOf(colRoot, c, cDepth)

  // Row membership masks per column line.
  const masks = colLines.map((cl) => {
    const mask = new Uint8Array(n)
    for (const r of cl.node.rows) mask[r] = 1
    return mask
  })
  const out: Scalar[][] = []
  const rh = headersOf(rf, has, 'Row Field')
  const vh = headersOf(vals, has, 'Value')
  /** With a function per row and several value columns, these are named in a column of their own. */
  const named = aggs.vertical && show && !!vals && vals.cols > 1
  const lead = k + (aggs.vertical ? (named ? 2 : 1) : 0)
  const perColumn = (f: (line: Line, i: number) => Scalar) => colLines.flatMap((cl) => across.map((i) => f(cl, i)))
  // Above the columns: the names of their fields, their values, the functions, the names of the values.
  if (show) out.push([...pads(lead), headersOf(cf, has, 'Column Field').map((h) => (isErr(h) ? h.code : h ?? '')).join(', '), ...pads(colLines.length * m - 1)])
  for (let h = 0; h < c; h++) {
    const left = named && h === c - 1 ? [...rh, ...pads(lead - k)] : pads(lead)
    out.push([...left, ...perColumn((cl) => lineKeys(cl, c, cDepth)[h])])
  }
  if (aggs.names && !aggs.vertical && vals) out.push([...pads(lead), ...perColumn((_, i) => aggs.names![measures[i].f])])
  if (show && !named && vals) out.push([...rh, ...pads(lead - k), ...perColumn((_, i) => vh[measures[i].j])])
  // Comparison sets for two-argument functions, built only when used and shared between cells.
  const valCache = new Map<string, Scalar[]>()
  const ids = new Map<GNode, number>()
  const idOf = (g: GNode) => {
    let i = ids.get(g)
    if (i === undefined) ids.set(g, (i = ids.size))
    return i
  }
  const valuesOf = (row: GNode, col: GNode, j: number) => () => {
    const key = `${idOf(row)}|${idOf(col)}|${j}`
    let v = valCache.get(key)
    if (!v) {
      let rows = row.rows
      if (row === rowRoot) rows = col.rows
      else if (col !== colRoot) {
        const inCol = new Set(col.rows)
        rows = rows.filter((r) => inCol.has(r))
      }
      valCache.set(key, (v = rows.map((r) => vals!.get(r, j))))
    }
    return v
  }
  for (const rl of rowLines) {
    const subsets = masks.map((mask) => rl.node.rows.filter((r) => mask[r]))
    const cell = (ci: number, i: number): Scalar => {
      const subset = subsets[ci]
      if (!subset.length || !vals) return PAD
      const { j, f } = measures[i]
      const col = colLines[ci].node
      const row = rl.node
      // What a part is compared with: the total of the column, of the row, of all, or of the group above in the columns or rows.
      const base = [[rowRoot, col], [row, colRoot], [rowRoot, colRoot], [row, col.parent ?? col], [row.parent ?? row, col]][rel]
      return runAgg(aggs.list[f], subset.map((r) => vals.get(r, j)), valuesOf(base[0], base[1], j), ctx)
    }
    const key = lineKeys(rl, k, rDepth)
    if (aggs.vertical) measures.forEach(({ j }, i) => out.push([...key, aggs.names![i], ...(named ? [vh[j]] : []), ...colLines.map((_, ci) => cell(ci, i))]))
    else out.push([...key, ...colLines.flatMap((_, ci) => across.map((i) => cell(ci, i)))])
  }
  return gridMatrix(out)
}

// ---------------------------------------------------------------------------
// TRIMRANGE
// ---------------------------------------------------------------------------

function trimMode(v: Scalar | undefined): number {
  const n = optWhole(v) ?? 3
  if (n < 0 || n > 3) throw ERR.VALUE
  return n
}

function trimMatrix(m: Matrix, rowMode: number, colMode: number): Matrix {
  let minR = Infinity
  let maxR = -1
  let minC = Infinity
  let maxC = -1
  for (let r = 0; r < m.rows; r++) {
    for (let c = 0; c < m.cols; c++) {
      if (m.get(r, c) === null) continue
      minR = Math.min(minR, r)
      maxR = Math.max(maxR, r)
      minC = Math.min(minC, c)
      maxC = Math.max(maxC, c)
    }
  }
  if (maxR < 0) throw ERR.REF
  const r1 = rowMode & 1 ? minR : 0
  const r2 = rowMode & 2 ? maxR : m.rows - 1
  const c1 = colMode & 1 ? minC : 0
  const c2 = colMode & 2 ? maxC : m.cols - 1
  return Matrix.build(r2 - r1 + 1, c2 - c1 + 1, (r, c) => m.get(r1 + r, c1 + c))
}

define(C, [
  {
    name: 'GROUPBY',
    sig: 'GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship])',
    desc: 'Groups rows by the values in one or more fields and aggregates the related values, with optional totals, sorting and filtering.',
    // `function` is lazy so HSTACK(SUM,AVERAGE) can be read as a vector of functions.
    kinds: 'bbloobbo',
    fn: (args, ctx) => groupBy(args, ctx)
  },
  {
    name: 'PIVOTBY',
    sig: 'PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to])',
    desc: 'Summarizes data by row and column fields, aggregating the values at each intersection (a formula PivotTable).',
    kinds: 'bbbloobobbo',
    fn: (args, ctx) => pivotBy(args, ctx)
  },
  {
    name: 'TRIMRANGE',
    sig: 'TRIMRANGE(range, [trim_rows], [trim_cols])',
    desc: 'Removes empty rows and columns from the outer edges of a range or array.',
    kinds: 'boo',
    fn: ([range, tr, tc], ctx) => {
      if (range === undefined) throw ERR.VALUE
      const rows = trimMode(tr)
      const cols = trimMode(tc)
      // Nothing to trim: the range comes back unchanged (even when it is entirely blank).
      if (rows === 0 && cols === 0) {
        if (isErr(range)) throw range
        return range instanceof RefValue ? range : ctx.matrix(range)
      }
      if (range instanceof RefValue) {
        const a = range.single
        if (!a) throw ERR.VALUE
        const t = trimArea(a, rows, cols, ctx.host)
        if (isErr(t)) throw t
        return new RefValue([t])
      }
      if (isErr(range)) throw range
      return trimMatrix(ctx.matrix(range), rows, cols)
    }
  }
])
