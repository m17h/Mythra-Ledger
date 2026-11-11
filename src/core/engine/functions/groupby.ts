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

function optScalar(v: Value | undefined, ctx: Ctx): Scalar | undefined {
  if (v === undefined || v === null) return undefined
  const s = ctx.scalar(v)
  if (isErr(s)) throw s
  return s === null ? undefined : s
}

function optInt(v: Value | undefined, ctx: Ctx): number | undefined {
  const s = optScalar(v, ctx)
  return s === undefined ? undefined : Math.trunc(num(s))
}

function optInts(v: Value | undefined, ctx: Ctx): number[] | undefined {
  if (v === undefined || v === null) return undefined
  if (v instanceof Matrix || v instanceof RefValue) {
    const m = ctx.matrix(v)
    const out: number[] = []
    for (const x of m.data) {
      if (isErr(x)) throw x
      if (x !== null) out.push(Math.trunc(num(x)))
    }
    return out.length ? out : undefined
  }
  const n = optInt(v, ctx)
  return n === undefined ? undefined : [n]
}

interface Agg {
  fn: LambdaValue
  /** Pass the comparison set as a second argument. */
  two: boolean
}

function aggOf(v: Value): Agg & { name: string } {
  if (!(v instanceof LambdaValue)) throw isErr(v) ? v : ERR.VALUE
  if (v.builtin) {
    const d = getFunction(v.builtin)
    return { fn: v, two: !!d && d.min >= 2, name: v.builtin }
  }
  return { fn: v, two: v.params.length >= 2, name: 'LAMBDA' }
}

/** The `function` argument: one aggregation, or HSTACK/VSTACK of several. */
interface Aggs {
  list: (Agg & { name: string })[]
  vertical: boolean
}

function aggsOf(node: Node | Value, ctx: Ctx): Aggs {
  if (node && typeof node === 'object' && 'type' in node && 's' in node) {
    const n = node as Node
    if (n.type === 'func' && (n.name === 'HSTACK' || n.name === 'VSTACK') && n.args.length) {
      return { list: n.args.map((a) => aggOf(ctx.eval(a))), vertical: n.name === 'VSTACK' }
    }
    return { list: [aggOf(ctx.eval(n))], vertical: false }
  }
  return { list: [aggOf(node as Value)], vertical: false }
}

/** `all` is the comparison set, produced only for two-argument functions (PERCENTOF, ...). */
function runAgg(a: Agg, subset: Scalar[], all: () => Scalar[], ctx: Ctx): Scalar {
  const args: Value[] = [Matrix.col(subset)]
  if (a.two) args.push(Matrix.col(all()))
  const r = ctx.callLambda(a.fn, args)
  if (r instanceof Matrix) return r.rows === 1 && r.cols === 1 ? r.data[0] : ERR.CALC
  if (r instanceof RefValue) return r.isCell ? ctx.scalar(r) : ERR.CALC
  if (r instanceof LambdaValue) return ERR.CALC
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
 * field_headers. Omitted = automatic (Microsoft docs): headers are assumed when the first value is
 * text and the second a number, and they are shown only when there are multiple row or column
 * group levels.
 */
function headerMode(fh: number | undefined, vals: Matrix, multiLevel: boolean): { has: boolean; show: boolean } {
  switch (fh) {
    case undefined: {
      const has = vals.rows >= 2 && typeof vals.get(0, 0) === 'string' && typeof vals.get(1, 0) === 'number'
      return { has, show: has && multiLevel }
    }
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

function sortKeys(spec: number[] | undefined, nFields: number, nValues: number): SortKey[] {
  if (!spec) return []
  return spec.map((s) => {
    if (s === 0 || Math.abs(s) > nFields + nValues) throw ERR.VALUE
    return { idx: Math.abs(s) - 1, dir: s < 0 ? -1 : 1 }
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

/** Key cells for a line: the group path padded with empty cells; "Total" for the grand total. */
function lineKeys(line: Line, levels: number): Scalar[] {
  if (line.kind === 'grand') return ['Total', ...new Array<Scalar>(Math.max(0, levels - 1)).fill(PAD)]
  const p = line.node.path
  return [...p, ...new Array<Scalar>(levels - p.length).fill(PAD)]
}

function generatedHeaders(prefix: string, n: number, single?: string): Scalar[] {
  if (n === 1 && single) return [single]
  return Array.from({ length: n }, (_, i) => `${prefix} ${i + 1}`)
}

interface Prepared {
  data: number[]
  has: boolean
  show: boolean
}

/** Shared validation: equal heights, header handling and the optional filter. */
function prepare(mats: Matrix[], vals: Matrix, fh: number | undefined, filter: Value | undefined, ctx: Ctx): Prepared {
  const n = vals.rows
  for (const m of mats) if (m.rows !== n) throw ERR.VALUE
  const { has, show } = headerMode(fh, vals, mats.some((m) => m.cols > 1))
  let keep: Scalar[] | null = null
  if (filter !== undefined && filter !== null) {
    const f = ctx.matrix(filter)
    if (f.cols !== 1 || f.rows !== n) throw ERR.VALUE
    keep = f.data
  }
  const data: number[] = []
  for (let r = has ? 1 : 0; r < n; r++) {
    if (keep) {
      const k = keep[r]
      if (isErr(k)) throw k
      if (!(k === true || (typeof k === 'number' && k !== 0))) continue
    }
    data.push(r)
  }
  if (!data.length) throw ERR.CALC
  return { data, has, show }
}

// ---------------------------------------------------------------------------
// GROUPBY
// ---------------------------------------------------------------------------

function groupBy(args: Value[], ctx: Ctx): Value {
  const [rfV, valsV, fnV, fhV, depthV, sortV, filterV, relV] = args
  const rf = ctx.matrix(rfV)
  const vals = ctx.matrix(valsV)
  const aggs = aggsOf(fnV as unknown as Node, ctx)
  const k = rf.cols
  const m = vals.cols
  const F = aggs.list.length
  const { data, has, show } = prepare([rf], vals, optInt(fhV, ctx), filterV, ctx)
  const rel = optInt(relV, ctx) ?? 0
  if (rel !== 0 && rel !== 1) throw ERR.VALUE
  const depthArg = optInt(depthV, ctx)
  const keys = sortKeys(optInts(sortV, ctx), k, m)
  // Columns of output: value j aggregated with function f (horizontal vectors multiply them).
  const measures = aggs.vertical ? Array.from({ length: m }, (_, j) => ({ j, f: -1 })) : Array.from({ length: m * F }, (_, i) => ({ j: Math.floor(i / F), f: i % F }))
  const allCols: Scalar[][] = []
  const allOf = (j: number) => () => (allCols[j] ??= data.map((r) => vals.get(r, j)))
  const memo = new Map<GNode, Scalar[]>()
  /** Aggregate value column j with function f for a group (memoised). */
  const agg = (node: GNode, j: number, f: number): Scalar => {
    let t = memo.get(node)
    if (!t) memo.set(node, (t = []))
    const slot = j * F + f
    if (t[slot] === undefined) t[slot] = runAgg(aggs.list[f], node.rows.map((r) => vals.get(r, j)), allOf(j), ctx)
    return t[slot]
  }
  // Sorting by a value column uses its first function.
  const total = (node: GNode, j: number): Scalar => agg(node, j, 0)
  let lines: Line[]
  const root = buildTree(data, rf)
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
        const c = s.idx < k ? cmp(a.path[s.idx], b.path[s.idx]) : cmp(total(a, s.idx - k), total(b, s.idx - k))
        if (c) return c * s.dir
      }
      for (let l = 0; l < k; l++) {
        const c = cmp(a.path[l], b.path[l])
        if (c) return c
      }
      return 0
    })
    const depth = depthArg === undefined ? 1 : Math.min(1, Math.abs(depthArg))
    lines = leaves.map((node) => ({ node, kind: 'leaf' as const }))
    if (depth >= 1) {
      if (depthArg !== undefined && depthArg < 0) lines.unshift({ node: root, kind: 'grand' })
      else lines.push({ node: root, kind: 'grand' })
    }
  } else {
    sortTree(root, keys, k, total)
    const depth = depthArg === undefined ? k : Math.abs(depthArg)
    lines = layout(root, k, depth, depthArg !== undefined && depthArg < 0)
  }
  const out: Scalar[][] = []
  const vh = has ? vals.rowAt(0) : generatedHeaders('Value', m, 'Value')
  const fnHeader = F > 1 && !aggs.vertical
  if (show || fnHeader) {
    const rh = show ? (has ? rf.rowAt(0) : generatedHeaders('Row Field', k)) : new Array<Scalar>(k).fill(PAD)
    const labels = measures.map(({ j, f }) => (f < 0 ? (show ? vh[j] : PAD) : !fnHeader ? vh[j] : m === 1 ? aggs.list[f].name : `${vh[j]} ${aggs.list[f].name}`))
    out.push(aggs.vertical ? [...rh, show ? '' : PAD, ...labels] : [...rh, ...labels])
  }
  for (const line of lines) {
    if (aggs.vertical) {
      // One row per function, named in the column after the row fields.
      aggs.list.forEach((a, f) => {
        const row = lineKeys(line, k)
        row.push(a.name)
        for (let j = 0; j < m; j++) row.push(agg(line.node, j, f))
        out.push(row)
      })
      continue
    }
    const row = lineKeys(line, k)
    for (const { j, f } of measures) row.push(agg(line.node, j, f))
    out.push(row)
  }
  return gridMatrix(out)
}

// ---------------------------------------------------------------------------
// PIVOTBY
// ---------------------------------------------------------------------------

function pivotBy(args: Value[], ctx: Ctx): Value {
  const [rfV, cfV, valsV, fnV, fhV, rDepthV, rSortV, cDepthV, cSortV, filterV, relV] = args
  const rf = ctx.matrix(rfV)
  const cf = ctx.matrix(cfV)
  const vals = ctx.matrix(valsV)
  const aggs = aggsOf(fnV as unknown as Node, ctx)
  const agg = aggs.list[0]
  const F = aggs.list.length
  const k = rf.cols
  const c = cf.cols
  const vm = vals.cols
  const n = vals.rows
  // Value columns of the output per column line: value j with function f (HSTACK multiplies them).
  const measures = aggs.vertical ? Array.from({ length: vm }, (_, j) => ({ j, f: 0 })) : Array.from({ length: vm * F }, (_, i) => ({ j: Math.floor(i / F), f: i % F }))
  const m = measures.length
  const { data, has, show } = prepare([rf, cf], vals, optInt(fhV, ctx), filterV, ctx)
  const rel = optInt(relV, ctx) ?? 0
  if (rel < 0 || rel > 4) throw ERR.VALUE
  const rDepthArg = optInt(rDepthV, ctx)
  const cDepthArg = optInt(cDepthV, ctx)
  const rKeys = sortKeys(optInts(rSortV, ctx), k, vm)
  const cKeys = sortKeys(optInts(cSortV, ctx), c, vm)

  const rowRoot = buildTree(data, rf)
  const colRoot = buildTree(data, cf)
  const memo = new Map<GNode, Scalar[]>()
  const nodeTotal = (node: GNode, j: number): Scalar => {
    let t = memo.get(node)
    if (!t) memo.set(node, (t = []))
    if (t[j] === undefined) {
      const xs = node.rows.map((r) => vals.get(r, j))
      t[j] = runAgg(agg, xs, () => data.map((r) => vals.get(r, j)), ctx)
    }
    return t[j]
  }
  sortTree(rowRoot, rKeys, k, nodeTotal)
  sortTree(colRoot, cKeys, c, nodeTotal)
  const rowLines = layout(rowRoot, k, rDepthArg === undefined ? k : Math.abs(rDepthArg), rDepthArg !== undefined && rDepthArg < 0)
  const colLines = layout(colRoot, c, cDepthArg === undefined ? c : Math.abs(cDepthArg), cDepthArg !== undefined && cDepthArg < 0)

  // Row membership masks per column line.
  const masks = colLines.map((cl) => {
    const mask = new Uint8Array(n)
    for (const r of cl.node.rows) mask[r] = 1
    return mask
  })
  const out: Scalar[][] = []
  const lead = k + (aggs.vertical ? 1 : 0)
  const width = lead + colLines.length * m
  const vh = has ? vals.rowAt(0) : generatedHeaders('Value', vm, 'Value')
  const measureName = ({ j, f }: { j: number; f: number }) => (aggs.vertical || F === 1 ? vh[j] : vm === 1 ? aggs.list[f].name : `${vh[j]} ${aggs.list[f].name}`)
  // Column header block: one row per column-field level, plus a name row when several measures.
  const headerRows = c + (m > 1 ? 1 : 0)
  for (let h = 0; h < headerRows; h++) {
    const row: Scalar[] = new Array(width).fill(PAD)
    if (show && h === headerRows - 1) {
      const rh = has ? rf.rowAt(0) : generatedHeaders('Row Field', k)
      for (let i = 0; i < k; i++) row[i] = rh[i]
    }
    colLines.forEach((cl, ci) => {
      measures.forEach((ms, mi) => {
        const at = lead + ci * m + mi
        // Measure names appear on their own row; the column key repeats over each measure.
        row[at] = h < c ? lineKeys(cl, c)[h] : measureName(ms)
      })
    })
    out.push(row)
  }
  // Comparison sets for two-argument functions, built only when used and shared between cells.
  const valCache = new Map<string, Scalar[]>()
  const valuesOf = (key: string, rows: number[], j: number) => () => {
    let v = valCache.get(key + '|' + j)
    if (!v) valCache.set(key + '|' + j, (v = rows.map((r) => vals.get(r, j))))
    return v
  }
  const ids = new Map<GNode, number>()
  const idOf = (g: GNode) => {
    let i = ids.get(g)
    if (i === undefined) ids.set(g, (i = ids.size))
    return i
  }
  const fnsPerRow = aggs.vertical ? aggs.list.map((_, f) => f) : [-1]
  for (const rl of rowLines) {
    const rowSet = rl.node.rows
    for (const vf of fnsPerRow) {
      const row = lineKeys(rl, k)
      if (aggs.vertical) row.push(aggs.list[vf].name)
      colLines.forEach((cl, ci) => {
        const mask = masks[ci]
        const subset = rowSet.filter((r) => mask[r])
        for (const ms of measures) {
          if (!subset.length) {
            row.push(PAD)
            continue
          }
          const a = aggs.list[vf >= 0 ? vf : ms.f]
          let base: () => Scalar[] = () => []
          if (a.two) {
            const cp = cl.node.parent ?? cl.node
            const rp = rl.node.parent ?? rl.node
            switch (rel) {
              case 1: base = valuesOf(`r${idOf(rl.node)}`, rowSet, ms.j); break
              case 2: base = valuesOf('all', data, ms.j); break
              case 3: base = cl.node.parent ? valuesOf(`c${idOf(cp)}`, cp.rows, ms.j) : valuesOf('all', data, ms.j); break
              case 4: base = rl.node.parent ? valuesOf(`r${idOf(rp)}`, rp.rows, ms.j) : valuesOf('all', data, ms.j); break
              default: base = valuesOf(`c${idOf(cl.node)}`, cl.node.rows, ms.j)
            }
          }
          row.push(runAgg(a, subset.map((r) => vals.get(r, ms.j)), base, ctx))
        }
      })
      out.push(row)
    }
  }
  return gridMatrix(out)
}

// ---------------------------------------------------------------------------
// TRIMRANGE
// ---------------------------------------------------------------------------

function trimMode(v: Value | undefined, ctx: Ctx): number {
  const n = optInt(v, ctx)
  if (n === undefined) return 3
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
    kinds: 'aala',
    fn: (args, ctx) => groupBy(args, ctx)
  },
  {
    name: 'PIVOTBY',
    sig: 'PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to])',
    desc: 'Summarizes data by row and column fields, aggregating the values at each intersection (a formula PivotTable).',
    kinds: 'aaala',
    fn: (args, ctx) => pivotBy(args, ctx)
  },
  {
    name: 'TRIMRANGE',
    sig: 'TRIMRANGE(range, [trim_rows], [trim_cols])',
    desc: 'Removes empty rows and columns from the outer edges of a range or array.',
    kinds: 'a',
    fn: ([range, tr, tc], ctx) => {
      const rows = trimMode(tr, ctx)
      const cols = trimMode(tc, ctx)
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
