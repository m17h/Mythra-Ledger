/**
 * Simplex method for linear problems with bounds on the variables:
 *   minimise c·x  subject to  A x (<= | = | >=) b,  lower <= x <= upper.
 * A dense tableau; the two phases share one iteration, and a solved problem can be continued with other
 * bounds, which is what branch and bound does. The final point is computed again from the original
 * numbers, so rounding in the tableau does not show in the answer.
 */
import { GE, LE, type Context, type LinearSensitivity, type Rel, type Run } from './types'

export interface LinearProgram {
  c: number[]
  a: number[][]
  b: number[]
  rel: Rel[]
}

export type LpStatus = 'optimal' | 'infeasible' | 'unbounded'

const TINY = 1e-9
const COST = 1e-9
const FEAS = 1e-9

export class Simplex {
  readonly m: number
  readonly n: number
  /** Structural variables, then one slack per row. */
  readonly total: number
  private t: Float64Array[]
  private beta: Float64Array
  private basis: Int32Array
  private where: Int32Array // row of a basic variable, -1 for the others
  private value: Float64Array // of the variables that are not in the basis
  private lo: Float64Array
  private up: Float64Array
  /** Row and column scales: the tableau holds row[i] * a[i][j] * col[j]. */
  private row: Float64Array
  private col: Float64Array
  private cost: Float64Array

  constructor(readonly lp: LinearProgram, lower: readonly number[], upper: readonly number[], from?: Simplex) {
    this.m = lp.b.length
    this.n = lp.c.length
    this.total = this.n + this.m
    if (from) {
      this.t = from.t.map((r) => r.slice())
      this.beta = from.beta.slice()
      this.basis = from.basis.slice()
      this.where = from.where.slice()
      this.value = from.value.slice()
      this.row = from.row
      this.col = from.col
      this.cost = from.cost
      this.lo = from.lo.slice()
      this.up = from.up.slice()
    } else {
      this.row = new Float64Array(this.m).fill(1)
      this.col = new Float64Array(this.n).fill(1)
      this.scale()
      this.t = lp.a.map((r, i) => {
        const line = new Float64Array(this.total)
        for (let j = 0; j < this.n; j++) line[j] = r[j] * this.row[i] * this.col[j]
        line[this.n + i] = 1
        return line
      })
      this.beta = Float64Array.from(lp.b, (v, i) => v * this.row[i])
      this.basis = Int32Array.from({ length: this.m }, (_, i) => this.n + i)
      this.where = new Int32Array(this.total).fill(-1)
      for (let i = 0; i < this.m; i++) this.where[this.n + i] = i
      this.value = new Float64Array(this.total)
      this.cost = new Float64Array(this.total)
      for (let j = 0; j < this.n; j++) this.cost[j] = lp.c[j] * this.col[j]
      this.lo = new Float64Array(this.total)
      this.up = new Float64Array(this.total)
      for (let i = 0; i < this.m; i++) {
        this.lo[this.n + i] = lp.rel[i] === GE ? -Infinity : 0
        this.up[this.n + i] = lp.rel[i] === LE ? Infinity : 0
      }
    }
    for (let j = 0; j < this.n; j++) {
      this.lo[j] = lower[j] / this.col[j]
      this.up[j] = upper[j] / this.col[j]
    }
    for (let j = 0; j < this.total; j++) {
      if (this.where[j] >= 0) continue
      const { lo, up } = this, v = this.value[j]
      if (v <= lo[j] || !Number.isFinite(up[j])) this.value[j] = Number.isFinite(lo[j]) ? lo[j] : Number.isFinite(up[j]) ? up[j] : 0
      else if (v >= up[j] || !Number.isFinite(lo[j])) this.value[j] = up[j]
      else this.value[j] = v - lo[j] <= up[j] - v ? lo[j] : up[j]
    }
  }

  /** Powers of two that bring the numbers of rows and columns near 1; exact, so nothing is rounded. */
  private scale(): void {
    const { a } = this.lp
    for (let pass = 0; pass < 3; pass++) {
      for (let i = 0; i < this.m; i++) {
        let lo = Infinity, hi = 0
        for (let j = 0; j < this.n; j++) { const v = Math.abs(a[i][j]) * this.col[j]; if (v) { lo = Math.min(lo, v); hi = Math.max(hi, v) } }
        if (hi) this.row[i] = 2 ** -Math.round(Math.log2(Math.sqrt(lo * hi)))
      }
      for (let j = 0; j < this.n; j++) {
        let lo = Infinity, hi = 0
        for (let i = 0; i < this.m; i++) { const v = Math.abs(a[i][j]) * this.row[i]; if (v) { lo = Math.min(lo, v); hi = Math.max(hi, v) } }
        if (hi) this.col[j] = 2 ** -Math.round(Math.log2(Math.sqrt(lo * hi)))
      }
    }
  }

  private basics(): Float64Array {
    const x = this.beta.slice()
    for (let j = 0; j < this.total; j++) {
      const v = this.where[j] < 0 ? this.value[j] : 0
      if (v) for (let i = 0; i < this.m; i++) x[i] -= this.t[i][j] * v
    }
    return x
  }

  private pivot(r: number, j: number): void {
    const line = this.t[r], p = line[j]
    for (let k = 0; k < this.total; k++) line[k] /= p
    line[j] = 1
    this.beta[r] /= p
    for (let i = 0; i < this.m; i++) {
      if (i === r) continue
      const row = this.t[i], f = row[j]
      if (!f) continue
      for (let k = 0; k < this.total; k++) row[k] -= f * line[k]
      row[j] = 0
      this.beta[i] -= f * this.beta[r]
    }
    this.where[this.basis[r]] = -1
    this.where[j] = r
    this.basis[r] = j
  }

  *solve(ctx: Context): Run<LpStatus> {
    const { lo, up, m, total } = this
    for (let j = 0; j < total; j++) if (lo[j] > up[j] + FEAS) return 'infeasible'
    const d = new Float64Array(total), cb = new Float64Array(m)
    let stuck = 0
    for (;;) {
      const x = this.basics()
      // Phase 1 while something is outside its bounds: the cost is how far outside.
      let outside = false
      for (let i = 0; i < m; i++) {
        const b = this.basis[i], tol = FEAS * Math.max(1, Math.abs(x[i]))
        cb[i] = x[i] < lo[b] - tol ? -1 : x[i] > up[b] + tol ? 1 : 0
        if (cb[i]) outside = true
      }
      if (!outside) for (let i = 0; i < m; i++) cb[i] = this.cost[this.basis[i]]
      for (let j = 0; j < total; j++) d[j] = outside ? 0 : this.cost[j]
      for (let i = 0; i < m; i++) {
        const c = cb[i], row = this.t[i]
        if (c) for (let j = 0; j < total; j++) d[j] -= c * row[j]
      }
      // Entering variable: largest gain; the lowest index when nothing has moved for a while (no cycling).
      let enter = -1, dir = 0, gain = COST
      for (let j = 0; j < total; j++) {
        if (this.where[j] >= 0 || lo[j] === up[j]) continue
        const v = this.value[j], rise = v < up[j], fall = v > lo[j]
        const g = d[j] < 0 && rise ? -d[j] : d[j] > 0 && fall ? d[j] : 0
        if (g <= gain) continue
        enter = j
        dir = d[j] < 0 ? 1 : -1
        if (stuck > 50) break
        gain = g
      }
      if (enter < 0) return outside ? 'infeasible' : 'optimal'
      // How far it can go.
      let step = up[enter] - lo[enter], leave = -1, size = 0, to = 0
      for (let i = 0; i < m; i++) {
        const a = this.t[i][enter] * dir
        if (Math.abs(a) < TINY) continue
        const b = this.basis[i]
        // x[i] moves by -a per unit
        let limit: number
        if (a > 0) limit = cb[i] === 1 && outside ? up[b] : cb[i] === -1 && outside ? -Infinity : lo[b]
        else limit = cb[i] === -1 && outside ? lo[b] : cb[i] === 1 && outside ? Infinity : up[b]
        if (!Number.isFinite(limit)) continue
        const s = Math.max(0, (x[i] - limit) / a)
        if (s < step - 1e-12 || (s <= step + 1e-12 && leave >= 0 && (stuck > 50 ? b < this.basis[leave] : Math.abs(a) > size))) {
          step = Math.min(s, step)
          leave = i
          size = Math.abs(a)
          to = limit
        }
      }
      if (step === Infinity) return outside ? 'infeasible' : 'unbounded'
      stuck = step > 1e-12 ? 0 : stuck + 1
      if (leave < 0) this.value[enter] = dir > 0 ? up[enter] : lo[enter]
      else {
        const out = this.basis[leave]
        this.pivot(leave, enter)
        this.value[out] = to
        this.value[enter] = 0
      }
      ctx.iterate()
      yield
    }
  }

  /** The solution, from the original numbers. */
  point(): number[] {
    const { n, m, lp } = this
    const x = new Array<number>(n).fill(0)
    for (let j = 0; j < n; j++) if (this.where[j] < 0) x[j] = this.value[j] * this.col[j]
    // Unknown: the structural variables in the basis; equations: the rows whose slack is not.
    const vars = [...this.basis].filter((j) => j < n).sort((p, q) => p - q)
    const rows = Array.from({ length: m }, (_, i) => i).filter((i) => this.where[n + i] < 0)
    if (vars.length) {
      const mat = rows.map((i) => vars.map((j) => lp.a[i][j]))
      const rhs = rows.map((i) => lp.b[i] - this.value[n + i] / this.row[i] - lp.a[i].reduce((s, v, j) => (this.where[j] < 0 ? s + v * x[j] : s), 0))
      const got = solveSquare(mat, rhs)
      const rough = this.basics()
      vars.forEach((j, k) => { x[j] = got ? got[k] : rough[this.where[j]] * this.col[j] })
    }
    // A basic variable sits a rounding error outside its bound at most.
    for (let j = 0; j < n; j++) {
      const l = this.lo[j] * this.col[j], u = this.up[j] * this.col[j]
      if (Math.abs(x[j] - l) < 1e-11 * Math.max(1, Math.abs(l)) || x[j] < l) x[j] = l
      else if (Math.abs(x[j] - u) < 1e-11 * Math.max(1, Math.abs(u)) || x[j] > u) x[j] = u
      if (Math.abs(x[j] - Math.round(x[j])) < 1e-11 * Math.max(1, Math.abs(x[j]))) x[j] = Math.round(x[j])
      if (x[j] === 0) x[j] = 0
    }
    return x
  }

  /** Shadow prices, reduced costs and the ranges they hold in. `sign` -1: the objective was negated (max). */
  sensitivity(sign: 1 | -1): LinearSensitivity {
    const { n, m, total } = this
    const d = this.cost.slice()
    for (let i = 0; i < m; i++) { const c = this.cost[this.basis[i]]; if (c) for (let j = 0; j < total; j++) d[j] -= c * this.t[i][j] }
    const clean = (v: number) => { const r = Number(v.toPrecision(14)); return Math.abs(r) < 1e-12 ? 0 : r }
    const x = this.basics()
    const out: LinearSensitivity = { kind: 'linear', reducedCost: [], coefficient: [], coefUp: [], coefDown: [], shadow: [], rhsUp: [], rhsDown: [] }
    for (let j = 0; j < n; j++) {
      const unit = this.col[j]
      let up = Infinity, down = Infinity // of the minimised cost
      const r = this.where[j]
      if (r < 0) {
        if (this.lo[j] !== this.up[j]) {
          if (this.value[j] === this.lo[j]) down = Math.max(0, d[j])
          else up = Math.max(0, -d[j])
        }
      } else {
        for (let k = 0; k < total; k++) {
          if (this.where[k] >= 0 || this.lo[k] === this.up[k]) continue
          const a = this.t[r][k]
          if (Math.abs(a) < TINY) continue
          // d[k] - delta * a must keep the sign that suits the bound k is at
          const atLow = this.value[k] === this.lo[k]
          const limit = Math.abs(d[k] / a)
          if ((a > 0) === atLow) up = Math.min(up, limit)
          else down = Math.min(down, limit)
        }
      }
      out.reducedCost.push(r < 0 ? clean((sign * d[j]) / unit) : 0)
      out.coefficient.push(clean(sign * this.lp.c[j]))
      const [u, w] = sign === 1 ? [up, down] : [down, up]
      out.coefUp.push(clean(u / unit))
      out.coefDown.push(clean(w / unit))
    }
    for (let i = 0; i < m; i++) {
      const s = n + i, scale = this.row[i]
      let up = Infinity, down = Infinity
      const r = this.where[s]
      if (r >= 0) {
        const room = Math.abs(x[r])
        if (this.lp.rel[i] === LE) down = room
        else up = room
      } else {
        // x_B moves by t[.][s] for each unit of the right hand side
        for (let k = 0; k < m; k++) {
          const a = this.t[k][s], b = this.basis[k]
          if (Math.abs(a) < TINY) continue
          const toLow = Math.max(0, x[k] - this.lo[b]), toUp = Math.max(0, this.up[b] - x[k])
          up = Math.min(up, (a > 0 ? toUp : toLow) / Math.abs(a))
          down = Math.min(down, (a > 0 ? toLow : toUp) / Math.abs(a))
        }
      }
      out.shadow.push(r >= 0 ? 0 : clean(-sign * d[s] * scale))
      out.rhsUp.push(clean(up / scale))
      out.rhsDown.push(clean(down / scale))
    }
    return out
  }
}

/** Gaussian elimination with full pivoting and one round of refinement; null when singular. */
export function solveSquare(a: number[][], b: number[]): number[] | null {
  const n = b.length, m = a.map((r) => Float64Array.from(r))
  const cols = Array.from({ length: n }, (_, i) => i), swaps: number[] = []
  for (let k = 0; k < n; k++) {
    let pr = k, pc = k, best = 0
    for (let i = k; i < n; i++) for (let j = k; j < n; j++) if (Math.abs(m[i][j]) > best) { best = Math.abs(m[i][j]); pr = i; pc = j }
    if (best < 1e-13) return null
    ;[m[k], m[pr]] = [m[pr], m[k]]
    swaps.push(pr)
    if (pc !== k) {
      for (const row of m) [row[k], row[pc]] = [row[pc], row[k]]
      ;[cols[k], cols[pc]] = [cols[pc], cols[k]]
    }
    for (let i = k + 1; i < n; i++) {
      const f = (m[i][k] /= m[k][k])
      if (f) for (let j = k + 1; j < n; j++) m[i][j] -= f * m[k][j]
    }
  }
  const solve = (v: ArrayLike<number>): number[] => {
    const y = Float64Array.from(v)
    swaps.forEach((r, k) => { const t = y[k]; y[k] = y[r]; y[r] = t })
    for (let i = 0; i < n; i++) for (let j = 0; j < i; j++) y[i] -= m[i][j] * y[j]
    for (let i = n - 1; i >= 0; i--) { for (let j = i + 1; j < n; j++) y[i] -= m[i][j] * y[j]; y[i] /= m[i][i] }
    const x = new Array<number>(n)
    cols.forEach((c, i) => { x[c] = y[i] })
    return x
  }
  const x = solve(b)
  const fix = solve(b.map((v, i) => v - a[i].reduce((s, c, j) => s + c * x[j], 0)))
  return x.map((v, i) => v + fix[i])
}
