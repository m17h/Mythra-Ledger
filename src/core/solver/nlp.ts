/**
 * The method behind "GRG Nonlinear". The name is Excel's, so that models and files agree; what runs is
 * sequential quadratic programming (a quadratic model of the Lagrangian, linearised constraints, a line
 * search on an exact penalty function). Like GRG it needs smooth formulas, uses finite difference derivatives and
 * finds a local optimum.
 */
import { solveQp, type QpRow } from './qp'
import { EQ, GE, Halt, LE, violation, type Context, type NonlinearSensitivity, type Rel, type Run, type SolverCode } from './types'

export interface SmoothProblem {
  n: number
  rel: Rel[]
  lower: readonly number[]
  upper: readonly number[]
  evaluate(x: readonly number[]): { f: number; g: number[]; size?: number[] } | null
  /** Coefficients of constraints known to be linear. */
  linear?: (number[] | null)[]
}

export interface NlpResult {
  code: SolverCode
  x: number[]
  f: number
  g: number[]
  feasible: boolean
  sensitivity?: NonlinearSensitivity
}

const clip = (v: number, lo: number, hi: number) => (v < lo ? lo : v > hi ? hi : v)

export function* minimize(p: SmoothProblem, start: readonly number[], ctx: Context): Run<NlpResult> {
  const { n } = p, m = p.rel.length, { precision, convergence, scaling } = ctx.options
  let x = start.map((v, j) => clip(Number.isFinite(v) ? v : 0, p.lower[j], p.upper[j]))
  const first = p.evaluate(x)
  if (!first) return { code: 9, x, f: NaN, g: [], feasible: false }
  let cur = first
  const unit = x.map((v) => (scaling ? 2 ** Math.round(Math.log2(Math.max(1, Math.abs(v)))) : 1))
  let central = ctx.options.derivatives === 'central'
  let best = { x, f: cur.f, g: cur.g, v: violation(cur.g, p.rel, cur.size) }
  const consider = (y: number[], e: { f: number; g: number[]; size?: number[] }) => {
    const v = violation(e.g, p.rel, e.size)
    if (v <= precision ? best.v > precision || e.f < best.f : v < best.v) {
      best = { x: y, f: e.f, g: e.g, v }
      if (v <= precision) ctx.best = e.f
    }
  }
  consider(x, cur)

  /** Gradients in scaled variables. */
  function* gradients(at: number[], e: { f: number; g: number[] }): Run<{ df: Float64Array; dg: Float64Array[] }> {
    const df = new Float64Array(n), dg = Array.from({ length: m }, (_, i) => { const l = p.linear?.[i]; return l ? Float64Array.from(l, (v, j) => v * unit[j]) : new Float64Array(n) })
    for (let j = 0; j < n; j++) {
      const size = Math.max(Math.abs(at[j]), unit[j])
      let h = size * (central ? 6e-6 : 1.5e-8)
      const lo = p.lower[j], hi = p.upper[j]
      if (hi - lo < 1e-300) continue
      if (hi - lo < 2 * h) h = (hi - lo) / 4
      const y = at.slice()
      const probe = (v: number) => { y[j] = v; return p.evaluate(y) }
      let a: ReturnType<typeof probe>, b: ReturnType<typeof probe> = e, xa: number, xb = at[j]
      if (central && at[j] + h <= hi && at[j] - h >= lo) {
        a = probe((xa = at[j] + h)); yield
        b = probe((xb = at[j] - h)); yield
        if (!a) { a = e; xa = at[j] } else if (!b) { b = e; xb = at[j] }
      } else {
        a = probe((xa = at[j] + h <= hi ? at[j] + h : at[j] - h)); yield
        if (!a) { a = probe((xa = 2 * at[j] - xa)); yield }
      }
      ctx.check()
      const w = xa! - xb
      if (!a || !b || !w) continue
      df[j] = ((a.f - b.f) / w) * unit[j]
      for (let i = 0; i < m; i++) if (!p.linear?.[i]) dg[i][j] = ((a.g[i] - b.g[i]) / w) * unit[j]
    }
    return { df, dg }
  }

  let B = identity(n)
  let grad = yield* gradients(x, cur)
  const norm = (v: Float64Array) => v.reduce((s, c) => Math.max(s, Math.abs(c)), 0)
  // Units in which gradients are about 1.
  const fUnit = scaling ? Math.max(1, norm(grad.df)) : 1
  const gUnit = grad.dg.map((r) => (scaling ? Math.max(1e-3, Math.min(1e6, norm(r) || 1)) : 1))
  const mu = new Float64Array(m)
  let lambda: Float64Array = new Float64Array(m), fresh = true, calm = 0, code: SolverCode = 2
  let slack: Float64Array | null = null // multipliers of the last quadratic program

  const viol = (g: readonly number[], i: number) => { const v = g[i] / gUnit[i]; return p.rel[i] === LE ? Math.max(0, v) : p.rel[i] === GE ? Math.max(0, -v) : Math.abs(v) }
  const merit = (e: { f: number; g: number[] }) => { let s = e.f / fUnit; for (let i = 0; i < m; i++) s += mu[i] * viol(e.g, i); return s }
  const rows = (g: readonly number[]): { eq: QpRow[]; ineq: QpRow[] } => {
    const eq: QpRow[] = [], ineq: QpRow[] = []
    for (let i = 0; i < m; i++) {
      const s = p.rel[i] === LE ? -1 : 1
      ;(p.rel[i] === EQ ? eq : ineq).push({ a: grad.dg[i].map((v) => (s * v) / gUnit[i]), b: (s * g[i]) / gUnit[i] })
    }
    for (let j = 0; j < n; j++) {
      if (Number.isFinite(p.lower[j])) ineq.push({ a: axis(n, j, 1), b: (x[j] - p.lower[j]) / unit[j] })
      if (Number.isFinite(p.upper[j])) ineq.push({ a: axis(n, j, -1), b: (p.upper[j] - x[j]) / unit[j] })
    }
    return { eq, ineq }
  }
  /** Multipliers in the order of the constraints, as d f / d rhs. */
  const spread = (u: Float64Array): Float64Array => {
    const out = new Float64Array(m)
    let e = 0, k = p.rel.filter((r) => r === EQ).length
    for (let i = 0; i < m; i++) out[i] = p.rel[i] === EQ ? u[e++] : (p.rel[i] === LE ? -1 : 1) * u[k++]
    return out
  }
  /** The quadratic program with all constraints loosened by one shared variable, for points where they contradict each other. */
  const elastic = (df: Float64Array, g: readonly number[]) => {
    const { eq, ineq } = rows(g), wide = (r: QpRow, t: number, s = 1): QpRow => { const a = new Float64Array(n + 1); r.a.forEach((v, j) => (a[j] = s * v)); a[n] = t; return { a, b: s * r.b } }
    const general = m - eq.length
    const list = [...eq.flatMap((r) => [wide(r, 1), wide(r, 1, -1)]), ...ineq.map((r, i) => wide(r, i < general ? 1 : 0)), { a: axis(n + 1, n, 1), b: 0 }]
    const H = [...B.map((r) => { const w = new Float64Array(n + 1); w.set(r); return w }), axis(n + 1, n, 1e-6)]
    const c = new Float64Array(n + 1)
    c.set(df)
    c[n] = 1e3 * Math.max(1, norm(df))
    const r = solveQp(H, c, [], list)
    if (!r) return null
    const u = new Float64Array(m + 2 * n)
    eq.forEach((_, i) => (u[i] = r.u[2 * i] - r.u[2 * i + 1]))
    for (let i = 0; i < ineq.length; i++) u[eq.length + i] = r.u[2 * eq.length + i]
    return { x: r.x.slice(0, n), u }
  }

  try {
    for (;;) {
      ctx.iterate()
      const df = grad.df.map((v) => v / fUnit)
      let { eq, ineq } = rows(cur.g)
      let qp = solveQp(B, df, eq, ineq)
      const loose = !qp
      if (!qp) qp = elastic(df, cur.g)
      if (!qp) { if (fresh) break; B = identity(n); fresh = true; continue }
      const d = qp.x
      lambda = spread(qp.u)
      slack = qp.u
      for (let i = 0; i < m; i++) mu[i] = Math.max(Math.abs(lambda[i]) * 1.05 + 1e-8, (mu[i] + Math.abs(lambda[i])) / 2)
      let slope = 0, dual = 0, off = 0
      for (let j = 0; j < n; j++) slope += df[j] * d[j]
      for (let i = 0; i < m; i++) { const v = viol(cur.g, i); off += mu[i] * v; dual += Math.abs(lambda[i] * cur.g[i]) / gUnit[i] }
      const v = violation(cur.g, p.rel, cur.size), scale = 1 + Math.abs(cur.f) / fUnit
      const step = d.reduce((s, c, j) => Math.max(s, Math.abs(c) / Math.max(1, Math.abs(x[j]) / unit[j])), 0)
      if (v <= precision && Math.abs(slope) + dual < 1e-11 * scale + (central ? 0 : 1e-9 * scale) || (v <= precision && step < 1e-10)) {
        if (central) { code = 0; break }
        // Close: look again with better derivatives before saying so.
        central = true
        grad = yield* gradients(x, cur)
        continue
      }
      if (v > precision && step < 1e-9 && loose) {
        if (central) { code = 5; break }
        central = true
        grad = yield* gradients(x, cur)
        continue
      }
      const phi = merit(cur), drop = slope - off
      let alpha = 1, next: number[] | null = null, got: ReturnType<SmoothProblem['evaluate']> = null
      const at = (dir: Float64Array, a: number) => x.map((c, j) => clip(c + a * dir[j] * unit[j], p.lower[j], p.upper[j]))
      for (let tries = 0; tries < 40; tries++) {
        const y = at(d, alpha), e = p.evaluate(y)
        yield
        ctx.check()
        if (e) consider(y, e)
        if (e && merit(e) <= phi + 1e-4 * alpha * Math.min(drop, 0) + 1e-15 * Math.abs(phi)) { next = y; got = e; break }
        if (tries === 0 && e && m && !loose) {
          // Second order correction: curved constraints can turn a good full step down.
          const bent = cur.g.map((_, i) => { let s = e.g[i]; for (let j = 0; j < n; j++) s -= grad.dg[i][j] * d[j]; return s })
          ;({ eq, ineq } = rows(bent))
          const fix = solveQp(B, df, eq, ineq)
          if (fix) {
            const y2 = at(fix.x, 1), e2 = p.evaluate(y2)
            yield
            if (e2) consider(y2, e2)
            if (e2 && merit(e2) <= phi + 1e-4 * Math.min(drop, 0)) { next = y2; got = e2; break }
          }
        }
        const quad = e ? (-0.5 * alpha * alpha * drop) / (merit(e) - phi - alpha * drop) : 0
        alpha = Number.isFinite(quad) ? clip(quad, 0.1 * alpha, 0.5 * alpha) : 0.1 * alpha
        if (alpha < 1e-12) break
      }
      if (!next || !got) {
        if (!fresh || !central) {
          central = true
          fresh = true
          B = identity(n)
          grad = yield* gradients(x, cur)
          continue
        }
        code = v <= precision ? (Math.abs(slope) + dual < 1e-6 * scale ? 0 : 2) : 5
        break
      }
      const before = cur, was = grad
      const s = Float64Array.from(next, (c, j) => (c - x[j]) / unit[j])
      x = next
      cur = got
      if (cur.f < -1e25 && violation(cur.g, p.rel, cur.size) <= precision) { code = 4; break }
      grad = yield* gradients(x, cur)
      // Damped BFGS update with the gradient of the Lagrangian.
      const y = new Float64Array(n)
      for (let j = 0; j < n; j++) {
        y[j] = (grad.df[j] - was.df[j]) / fUnit
        for (let i = 0; i < m; i++) if (lambda[i]) y[j] -= (lambda[i] * (grad.dg[i][j] - was.dg[i][j])) / gUnit[i]
      }
      update(B, s, y, fresh)
      fresh = false
      const moved = Math.abs(cur.f - before.f)
      calm = violation(cur.g, p.rel, cur.size) <= precision && moved <= convergence * Math.abs(cur.f) && moved > 0 ? calm + 1 : 0
      // Excel's rule: five iterations in a row with a smaller relative change than Convergence. Here with a margin, as the steps are few.
      if (calm >= 5 && moved <= 1e-4 * convergence * Math.abs(cur.f)) { code = 1; break }
    }
  } catch (e) {
    if (!(e instanceof Halt)) throw e
    code = e.code
  }
  // 3.000000002 is 3 plus what the finite differences leave behind: take the short number when it is as good.
  const short = best.x.map((v) => { const r = Math.round(v * 1e6) / 1e6; return Math.abs(v - r) <= 1e-7 * Math.max(1, Math.abs(v)) ? r : v })
  if (short.some((v, j) => v !== best.x[j]) && short.every((v, j) => v >= p.lower[j] && v <= p.upper[j])) {
    const e = p.evaluate(short), v = e ? violation(e.g, p.rel, e.size) : Infinity
    if (e && (v <= best.v || v < 1e-12) && e.f <= best.f + 1e-7 * Math.max(1, Math.abs(best.f))) best = { x: short, f: e.f, g: e.g, v }
  }
  const feasible = best.v <= precision
  if (!feasible && (code === 0 || code === 1 || code === 2)) code = 5
  const out: NlpResult = { code, x: best.x, f: best.f, g: best.g, feasible }
  if (slack && feasible) {
    const multiplier = Array.from(lambda, (v, i) => (v * fUnit) / gUnit[i])
    out.sensitivity = {
      kind: 'nonlinear', multiplier,
      reducedGradient: best.x.map((v, j) => {
        let r = grad.df[j]
        for (let i = 0; i < m; i++) r -= multiplier[i] * grad.dg[i][j]
        r /= unit[j]
        const edge = v <= p.lower[j] || v >= p.upper[j]
        return !edge || Math.abs(r) < 1e-7 * Math.max(1, Math.abs(grad.df[j] / unit[j])) ? 0 : r
      })
    }
  }
  return out
}

function axis(n: number, j: number, v: number): Float64Array {
  const a = new Float64Array(n)
  a[j] = v
  return a
}
const identity = (n: number): Float64Array[] => Array.from({ length: n }, (_, i) => axis(n, i, 1))

function update(B: Float64Array[], s: Float64Array, y: Float64Array, first: boolean): void {
  const n = s.length
  let ss = 0, sy = 0, yy = 0
  for (let j = 0; j < n; j++) { ss += s[j] * s[j]; sy += s[j] * y[j]; yy += y[j] * y[j] }
  if (ss < 1e-300) return
  if (first && sy > 1e-12 * ss) {
    const g = Math.max(1e-6, Math.min(1e6, yy / sy))
    for (let i = 0; i < n; i++) B[i][i] = g
  }
  const Bs = new Float64Array(n)
  let sBs = 0
  for (let i = 0; i < n; i++) { for (let j = 0; j < n; j++) Bs[i] += B[i][j] * s[j]; sBs += s[i] * Bs[i] }
  const theta = sy >= 0.2 * sBs ? 1 : (0.8 * sBs) / (sBs - sy)
  let sr = 0
  const r = y.map((v, j) => theta * v + (1 - theta) * Bs[j])
  for (let j = 0; j < n; j++) sr += s[j] * r[j]
  if (!(sr > 1e-300) || !(sBs > 0)) return
  for (let i = 0; i < n; i++) for (let j = 0; j < n; j++) B[i][j] += (r[i] * r[j]) / sr - (Bs[i] * Bs[j]) / sBs
}
