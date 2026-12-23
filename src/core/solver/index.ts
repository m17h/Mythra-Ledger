/** Solver: takes a problem apart, picks the method, does branch and bound. */
import { evolve } from './evolve'
import { Simplex, type LinearProgram } from './lp'
import { minimize, type NlpResult, type SmoothProblem } from './nlp'
import { Context, DEFAULT_OPTIONS, EQ, Halt, randomSource, violation, type Problem, type Rel, type Run, type Solution, type SolverCode, type SolverOptions } from './types'

export * from './types'

/** Excel's own limit is 200 changing cells; the methods here take more, but a dense matrix has to end somewhere. */
export const MAX_VARIABLES = 1000
export const MAX_CONSTRAINTS = 2000

export function solver(p: Problem, options: Partial<SolverOptions> = {}, now: () => number = () => performance.now()): { ctx: Context; run: Run<Solution> } {
  const ctx = new Context({ ...DEFAULT_OPTIONS, ...options }, now)
  return { ctx, run: solve(p, ctx) }
}

/** Run a solver to its end. */
export function runToEnd<T>(run: Run<T>): T {
  for (;;) {
    const s = run.next()
    if (s.done) return s.value
  }
}

function* solve(input: Problem, ctx: Context): Run<Solution> {
  const p = tidy(input, ctx.options)
  const start = p.start
  const fail = (code: SolverCode): Solution => { const e = p.evaluate(start); return { code, x: start, f: e?.f ?? NaN, g: e?.g ?? [], feasible: false, iterations: ctx.iterations, subproblems: ctx.subproblems } }
  if (p.n > MAX_VARIABLES || p.rel.length > MAX_CONSTRAINTS) return fail(8)
  if (p.lower.some((l, j) => l > p.upper[j])) return fail(p.conflict ? 19 : 20)
  if (!p.n) return fail(13)
  let r: { code: SolverCode; x: number[]; feasible: boolean; sensitivity?: Solution['sensitivity'] }
  try {
    r = ctx.options.engine === 'lp' ? yield* linear(p, ctx) : ctx.options.engine === 'evolutionary' ? yield* evolutionary(p, ctx) : yield* smooth(p, ctx)
  } catch (e) {
    if (!(e instanceof Halt)) throw e
    r = { code: e.code, x: start, feasible: false }
  }
  // 1.4999999999999998 comes out of the arithmetic of the simplex method; 1.5 is the answer.
  const x = r.x.map((v, j) => (p.integer[j] ? Math.round(v) : ctx.options.engine === 'lp' && r.feasible ? Number(v.toPrecision(14)) : v))
  const e = p.evaluate(x)
  return { code: r.code, x, f: e?.f ?? NaN, g: e?.g ?? [], feasible: r.feasible, iterations: ctx.iterations, subproblems: ctx.subproblems, ...(r.sensitivity ? { sensitivity: r.sensitivity } : {}) }
}

interface Tidy extends Problem {
  conflict: boolean
}

/** Integer bounds are whole numbers, permutations run from 1 to their size. */
function tidy(p: Problem, o: SolverOptions): Tidy {
  const lower = p.lower.slice(), upper = p.upper.slice()
  const integer = p.integer.map((v) => v && !o.ignoreIntegers), different = o.ignoreIntegers ? [] : p.different
  let conflict = false
  for (const g of p.different) for (const j of g) { lower[j] = Math.max(lower[j], 1); upper[j] = Math.min(upper[j], g.length); if (!o.ignoreIntegers) integer[j] = true }
  for (const g of different) for (const j of g) if (lower[j] > 1 || upper[j] < g.length) conflict = true
  integer.forEach((v, j) => {
    if (!v) return
    if (Number.isFinite(lower[j])) lower[j] = Math.ceil(lower[j] - 1e-9)
    if (Number.isFinite(upper[j])) upper[j] = Math.floor(upper[j] + 1e-9)
    if (lower[j] > upper[j]) conflict = true
  })
  return { ...p, lower, upper, integer, different, conflict }
}

/** Extra variables that say which place of a permutation each variable takes: x_i = sum k z_ik, one z per row and column. */
function permutationRows(p: Problem): { extra: number; rows: { a: Map<number, number>; b: number }[]; startOf(x: readonly number[]): number[] } {
  const rows: { a: Map<number, number>; b: number }[] = []
  let at = p.n
  const starts: ((x: readonly number[]) => number[])[] = []
  for (const g of p.different) {
    const k = g.length, z = (i: number, v: number) => at0 + i * k + v, at0 = at
    for (let i = 0; i < k; i++) {
      rows.push({ a: new Map([[g[i], -1], ...Array.from({ length: k }, (_, v) => [z(i, v), v + 1] as [number, number])]), b: 0 })
      rows.push({ a: new Map(Array.from({ length: k }, (_, v) => [z(i, v), 1])), b: 1 })
      rows.push({ a: new Map(Array.from({ length: k }, (_, v) => [z(v, i), 1])), b: 1 })
    }
    at += k * k
    starts.push((x) => g.flatMap((j) => Array.from({ length: k }, (_, v) => (Math.round(x[j]) === v + 1 ? 1 : 0))))
  }
  return { extra: at - p.n, rows, startOf: (x) => starts.flatMap((f) => f(x)) }
}

// ----- branch and bound ------------------------------------------------------------

interface Relaxed<W> {
  status: 'ok' | 'infeasible' | 'unbounded' | 'error'
  x: number[]
  f: number
  code: SolverCode
  warm: W | null
}

function* branch<W>(lower: number[], upper: number[], whole: number[], ctx: Context, relax: (lo: number[], up: number[], warm: W | null) => Run<Relaxed<W>>): Run<{ code: SolverCode; best: Relaxed<W> | null }> {
  const { integerTolerance, maxSubproblems, maxSolutions } = ctx.options
  interface Node { lo: number[]; up: number[]; bound: number; warm: W | null }
  const open: Node[] = [{ lo: lower, up: upper, bound: -Infinity, warm: null }]
  let best: Relaxed<W> | null = null, solutions = 0, gap = false, code: SolverCode = 5
  const beaten = (bound: number) => {
    if (!best) return false
    const room = best.f - bound
    if (room <= 1e-9 * Math.max(1, Math.abs(best.f))) return true
    if (room <= integerTolerance * Math.abs(best.f)) { gap = true; return true }
    return false
  }
  try {
    for (let node = open.pop(); node; node = open.pop()) {
      if (beaten(node.bound)) continue
      if (ctx.subproblems >= maxSubproblems) throw new Halt(16)
      ctx.subproblems++
      const r = yield* relax(node.lo, node.up, node.warm)
      if (r.status === 'error') return { code: r.code, best }
      if (r.status === 'unbounded') return { code: 4, best }
      if (r.status === 'infeasible' || beaten(r.f)) continue
      let at = -1, far = 1e-6
      for (const j of whole) { const f = Math.abs(r.x[j] - Math.round(r.x[j])); if (f > far) { far = f; at = j } }
      if (at < 0) {
        if (best && r.f >= best.f) continue
        best = r
        ctx.best = r.f
        if (++solutions >= maxSolutions && open.length) throw new Halt(15)
        continue
      }
      const v = r.x[at], down = { lo: node.lo, up: node.up.slice(), bound: r.f, warm: r.warm }, up = { lo: node.lo.slice(), up: node.up, bound: r.f, warm: r.warm }
      down.up[at] = Math.floor(v)
      up.lo[at] = Math.ceil(v)
      // The nearer whole number first.
      if (v - Math.floor(v) > 0.5) open.push(down, up)
      else open.push(up, down)
    }
    code = best ? (gap ? 14 : 0) : 5
  } catch (e) {
    if (!(e instanceof Halt)) throw e
    code = e.code
  }
  return { code, best }
}

// ----- Simplex LP ----------------------------------------------------------------------

function* linear(p: Tidy, ctx: Context): Run<{ code: SolverCode; x: number[]; feasible: boolean; sensitivity?: Solution['sensitivity'] }> {
  const { n } = p, m = p.rel.length, sign = p.sense === 'max' ? -1 : 1
  const none = (code: SolverCode) => ({ code, x: p.start, feasible: false })
  // Coefficients: the value at 0 and with a 1 in each cell in turn, then a check that the sums hold elsewhere.
  ctx.phase = 'Checking the linearity'
  const zero = new Array<number>(n).fill(0)
  const base = p.evaluate(zero)
  if (!base) return none(p.evaluate(p.start) ? 7 : 9)
  const c = new Array<number>(n), a = Array.from({ length: m }, () => new Array<number>(n))
  const round = (v: number, size: number) => (Math.abs(v) < 1e-13 * Math.max(1, size) ? 0 : v)
  for (let j = 0; j < n; j++) {
    const x = zero.slice()
    x[j] = 1
    const e = p.evaluate(x)
    if (!e) return none(7)
    c[j] = round(e.f - base.f, Math.abs(base.f))
    for (let i = 0; i < m; i++) a[i][j] = round(e.g[i] - base.g[i], Math.abs(base.g[i]))
    ctx.check()
    yield
  }
  const random = randomSource(12345)
  const probes = [p.start, ...[1, 10, 100].map((w) => p.start.map((_, j) => {
    const lo = Number.isFinite(p.lower[j]) ? p.lower[j] : -w, hi = Number.isFinite(p.upper[j]) ? p.upper[j] : Math.max(lo, 0) + w
    return lo + random() * (hi - lo)
  }))]
  for (const x of probes) {
    const e = p.evaluate(x)
    if (!e) return none(7)
    const ok = (got: number, b: number, row: number[]) => {
      let want = b, size = Math.max(1, Math.abs(b))
      for (let j = 0; j < n; j++) { want += row[j] * x[j]; size = Math.max(size, Math.abs(row[j] * x[j])) }
      return Math.abs(got - want) <= 1e-6 * size
    }
    if (!ok(e.f, base.f, c) || a.some((row, i) => !ok(e.g[i], base.g[i], row))) return none(7)
    yield
  }
  const perm = permutationRows(p), total = n + perm.extra
  const pad = (row: number[]) => [...row, ...new Array<number>(perm.extra).fill(0)]
  const lp: LinearProgram = { c: pad(c.map((v) => (p.sense === 'value' ? 0 : sign * v))), a: a.map(pad), b: base.g.map((v) => -v || 0), rel: p.rel.slice() }
  if (p.sense === 'value') { lp.a.push(pad(c)); lp.b.push(p.target - base.f); lp.rel.push(EQ) }
  for (const r of perm.rows) { lp.a.push(Array.from({ length: total }, (_, j) => r.a.get(j) ?? 0)); lp.b.push(r.b); lp.rel.push(EQ) }
  const lower = [...p.lower, ...new Array<number>(perm.extra).fill(0)], upper = [...p.upper, ...new Array<number>(perm.extra).fill(1)]
  const whole = [...p.integer.flatMap((v, j) => (v ? [j] : [])), ...Array.from({ length: perm.extra }, (_, j) => n + j)]
  ctx.phase = 'Solving'
  function* relax(lo: number[], up: number[], warm: Simplex | null): Run<Relaxed<Simplex>> {
    const s = new Simplex(lp, lo, up, warm ?? undefined)
    const status = yield* s.solve(ctx)
    if (status !== 'optimal') return { status, x: [], f: Infinity, code: 0, warm: null }
    const x = s.point()
    return { status: 'ok', x, f: x.reduce((t, v, j) => t + v * lp.c[j], 0), code: 0, warm: s }
  }
  const { code, best } = yield* branch(lower, upper, whole, ctx, relax)
  if (!best) return { code: code === 4 && p.sense === 'value' ? 5 : code, x: p.start, feasible: false }
  let { x } = best
  if (whole.length && !ctx.stopped) {
    // The whole numbers exactly, and the others computed for them.
    const lo = lower.slice(), up = upper.slice()
    for (const j of whole) lo[j] = up[j] = Math.round(x[j])
    try { const r = yield* relax(lo, up, null); if (r.status === 'ok') x = r.x } catch (e) { if (!(e instanceof Halt)) throw e }
  }
  const out = { code, x: x.slice(0, n), feasible: true }
  if (whole.length || p.sense === 'value' || !best.warm) return out
  return { ...out, sensitivity: best.warm.sensitivity(sign) }
}

// ----- GRG Nonlinear -----------------------------------------------------------------

function smoothProblem(p: Problem, sign: number): { q: SmoothProblem; start(x: readonly number[]): number[]; whole: number[] } {
  const perm = permutationRows(p), n = p.n + perm.extra, value = p.sense === 'value'
  const rel: Rel[] = [...p.rel, ...(value ? [EQ as Rel] : []), ...perm.rows.map(() => EQ as Rel)]
  const known: (number[] | null)[] = [...p.rel.map(() => null), ...(value ? [null] : []), ...perm.rows.map((r) => Array.from({ length: n }, (_, j) => r.a.get(j) ?? 0))]
  const q: SmoothProblem = {
    n, rel, linear: known,
    lower: [...p.lower, ...new Array<number>(perm.extra).fill(0)], upper: [...p.upper, ...new Array<number>(perm.extra).fill(1)],
    evaluate(x) {
      const e = p.evaluate(perm.extra ? x.slice(0, p.n) : x)
      if (!e) return null
      const g = [...e.g, ...(value ? [e.f - p.target] : []), ...perm.rows.map((r) => { let s = -r.b; for (const [j, c] of r.a) s += c * x[j]; return s })]
      return { f: value ? 0 : sign * e.f, g, ...(e.size ? { size: [...e.size, ...(value ? [Math.abs(p.target)] : []), ...perm.rows.map(() => 1)] } : {}) }
    }
  }
  return { q, start: (x) => [...x, ...perm.startOf(x)], whole: [...p.integer.flatMap((v, j) => (v ? [j] : [])), ...Array.from({ length: perm.extra }, (_, j) => p.n + j)] }
}

function* smooth(p: Tidy, ctx: Context): Run<{ code: SolverCode; x: number[]; feasible: boolean; sensitivity?: Solution['sensitivity'] }> {
  const sign = p.sense === 'max' ? -1 : 1
  const { q, start, whole } = smoothProblem(p, sign)
  if (!p.evaluate(p.start)) return { code: 9, x: p.start, feasible: false }
  ctx.phase = 'Solving'
  /** From one point, or with Multistart from many. */
  function* local(s: SmoothProblem, from: readonly number[]): Run<NlpResult> {
    const one = yield* minimize(s, from, ctx)
    if (!ctx.options.multistart || [3, 6, 10].includes(one.code)) return one
    const random = randomSource(ctx.options.seed || Math.floor(ctx.now() * 1000) + 1)
    const box = s.lower.map((lo, j) => {
      const at = from[j], w = 10 * Math.max(1, Math.abs(at)), hi = s.upper[j]
      return [Number.isFinite(lo) ? lo : Math.min(at, hi) - w, Number.isFinite(hi) ? hi : Math.max(at, lo) + w]
    })
    const points = Math.max(10, Math.min(500, Math.round(ctx.options.population)))
    let top = one
    const seen: number[][] = [one.x]
    try {
      const pool: { x: number[]; v: number; f: number }[] = []
      for (let i = 0; i < points; i++) {
        const x = box.map(([lo, hi]) => lo + random() * (hi - lo)), e = s.evaluate(x)
        yield
        ctx.check()
        if (e) pool.push({ x, v: violation(e.g, s.rel), f: e.f })
      }
      pool.sort((a, b) => (a.v !== b.v ? a.v - b.v : a.f - b.f))
      const far = (a: number[], b: number[]) => Math.sqrt(a.reduce((t, v, j) => t + ((v - b[j]) / Math.max(1e-9, box[j][1] - box[j][0])) ** 2, 0) / a.length)
      let runs = 0
      for (const c of pool) {
        if (runs >= Math.max(5, points / 4)) break
        if (seen.some((x) => far(x, c.x) < 0.05)) continue
        runs++
        const r = yield* minimize(s, c.x, ctx)
        if ([3, 6, 10].includes(r.code)) { if (r.feasible && (!top.feasible || r.f < top.f)) top = r; return { ...top, code: r.code } }
        seen.push(c.x, r.x)
        if (r.feasible && (!top.feasible || r.f < top.f - 1e-12 * Math.abs(top.f))) top = r
      }
    } catch (e) {
      if (!(e instanceof Halt)) throw e
      return { ...top, code: e.code }
    }
    return { ...top, code: top.feasible && top.code !== 4 ? 17 : top.code }
  }
  if (ctx.options.multistart && ctx.options.requireBounds && (p.lower.some((v) => !Number.isFinite(v)) || p.upper.some((v) => !Number.isFinite(v)))) return { code: 18, x: p.start, feasible: false }
  if (!whole.length) {
    const r = yield* local(q, start(p.start))
    const s = r.sensitivity
    return { code: r.code, x: r.feasible ? r.x : p.start, feasible: r.feasible, ...(s && p.sense !== 'value' ? { sensitivity: { kind: 'nonlinear' as const, multiplier: s.multiplier.map((v) => sign * v || 0), reducedGradient: s.reducedGradient.map((v) => sign * v || 0) } } : {}) }
  }
  let halted: SolverCode | null = null
  function* relax(lo: number[], up: number[], warm: number[] | null): Run<Relaxed<number[]>> {
    const s = { ...q, lower: lo, upper: up }
    if (lo.some((l, j) => l > up[j])) return { status: 'infeasible', x: [], f: Infinity, code: 5, warm: null }
    let r = yield* local(s, warm ?? start(p.start))
    // A bad point to start from is not a proof that there is nothing: try the middle, too.
    if (!r.feasible && r.code === 5) r = yield* local(s, lo.map((l, j) => (Number.isFinite(l) && Number.isFinite(up[j]) ? (l + up[j]) / 2 : Math.max(l, Math.min(up[j], warm?.[j] ?? 0)))))
    if ([3, 6, 10].includes(r.code)) { halted = r.code; throw new Halt(r.code) }
    if (r.code === 4) return { status: 'unbounded', x: r.x, f: r.f, code: 4, warm: null }
    if (!r.feasible) return { status: 'infeasible', x: [], f: Infinity, code: 5, warm: null }
    return { status: 'ok', x: r.x, f: r.f, code: r.code, warm: r.x }
  }
  const { code, best } = yield* branch([...q.lower], [...q.upper], whole, ctx, relax)
  if (!best) return { code: halted ?? code, x: p.start, feasible: false }
  let { x } = best
  const lo = q.lower.slice(), up = q.upper.slice()
  for (const j of whole) lo[j] = up[j] = Math.round(x[j])
  if (code !== 6 && code !== 10 && code !== 3) try { const r = yield* minimize({ ...q, lower: lo, upper: up }, x.map((v, j) => Math.max(lo[j], Math.min(up[j], v))), ctx); if (r.feasible) x = r.x } catch (e) { if (!(e instanceof Halt)) throw e }
  return { code, x: x.slice(0, p.n), feasible: true }
}

// ----- Evolutionary --------------------------------------------------------------------

function* evolutionary(p: Tidy, ctx: Context): Run<{ code: SolverCode; x: number[]; feasible: boolean }> {
  if (ctx.options.requireBounds && (p.lower.some((v) => !Number.isFinite(v)) || p.upper.some((v) => !Number.isFinite(v)))) return { code: 18, x: p.start, feasible: false }
  const objective = p.sense === 'max' ? (f: number) => -f : p.sense === 'min' ? (f: number) => f : (f: number) => Math.abs(f - p.target)
  ctx.phase = 'Searching'
  const r = yield* evolve(p, objective, ctx, randomSource(ctx.options.seed || Math.floor(ctx.now() * 1000) + 1))
  if (!r.feasible || ![1, 2].includes(r.code) || p.different.length || p.integer.every(Boolean)) return r
  // Polish the numbers with the local method, the whole ones held.
  const lower = p.lower.slice(), upper = p.upper.slice()
  p.integer.forEach((v, j) => { if (v) lower[j] = upper[j] = r.x[j] })
  const sign = p.sense === 'max' ? -1 : 1
  const { q } = smoothProblem({ ...p, lower, upper, sense: p.sense === 'value' ? 'min' : p.sense, evaluate: p.sense === 'value' ? (x) => { const e = p.evaluate(x); return e && { f: (e.f - p.target) ** 2, g: e.g } } : p.evaluate }, sign)
  const was = p.evaluate(r.x)
  try {
    const better = yield* minimize(q, r.x, ctx), e = better.feasible ? p.evaluate(better.x) : null
    if (e && was && objective(e.f) < objective(was.f)) return { ...r, x: better.x }
  } catch (e) { if (!(e instanceof Halt)) throw e }
  return r
}
