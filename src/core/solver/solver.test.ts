/** Problems with published optima: textbook LPs, the Hock-Schittkowski collection, standard global test functions. */
import { describe, expect, it } from 'vitest'
import { runToEnd, solver, type Problem, type Rel, type SolverOptions } from '.'

type Con = [Rel, (x: readonly number[]) => number]
const inf = Infinity
const LE = 1, EQ = 2, GE = 3
function problem(sense: Problem['sense'], start: number[], f: (x: readonly number[]) => number, cons: Con[] = [], more: Partial<Problem> = {}): Problem {
  const n = start.length
  return {
    n, start, sense, target: 0, rel: cons.map((c) => c[0]), lower: new Array(n).fill(-inf), upper: new Array(n).fill(inf), integer: new Array(n).fill(false), different: [],
    evaluate: (x) => { const v = f(x), g = cons.map((c) => c[1](x)); return Number.isFinite(v) && g.every(Number.isFinite) ? { f: v, g } : null }, ...more
  }
}
const run = (p: Problem, o: Partial<SolverOptions> = {}) => runToEnd(solver(p, { seed: 7, ...o }).run)
const pos = (n: number) => ({ lower: new Array<number>(n).fill(0) })
const all = (n: number, v: number) => new Array<number>(n).fill(v)
const dot = (a: number[], x: readonly number[]) => a.reduce((s, v, j) => s + v * x[j], 0)

describe('Simplex LP', () => {
  const wyndor = (more: Partial<Problem> = {}) => problem('max', [0, 0], (x) => 3 * x[0] + 5 * x[1], [[LE, (x) => x[0] - 4], [LE, (x) => 2 * x[1] - 12], [LE, (x) => 3 * x[0] + 2 * x[1] - 18]], { ...pos(2), ...more })

  it('Wyndor Glass, with the sensitivity report of Excel', () => {
    const r = run(wyndor(), { engine: 'lp' })
    expect(r).toMatchObject({ code: 0, x: [2, 6], f: 36 })
    expect(r.sensitivity).toEqual({
      kind: 'linear', reducedCost: [0, 0], coefficient: [3, 5], coefUp: [4.5, inf], coefDown: [3, 3],
      shadow: [0, 1.5, 1], rhsUp: [inf, 6, 6], rhsDown: [2, 6, 6]
    })
  })

  it('reduced costs and duals of a minimum with >= rows', () => {
    // Diet problem: min 0.6a + 0.35b + 0.9c; duals checked by strong duality.
    const need = [8, 10]
    const r = run(problem('min', [1, 1, 1], (x) => dot([0.6, 0.35, 0.9], x), [[GE, (x) => dot([5, 7, 2], x) - need[0]], [GE, (x) => dot([4, 2, 1], x) - need[1]]], pos(3)), { engine: 'lp' })
    const s = r.sensitivity!
    if (s.kind !== 'linear') throw new Error()
    expect(r.f).toBeCloseTo(1.5, 10)
    expect(dot(s.shadow, need)).toBeCloseTo(r.f, 10)
    expect(s.reducedCost.map((c, j) => c * r.x[j]).every((v) => Math.abs(v) < 1e-12)).toBe(true)
    expect(s.reducedCost[2]).toBeCloseTo(0.9 - 0.15, 10)
    expect(s.coefDown[2]).toBeCloseTo(0.75, 10)
  })

  it('Beale cycling example, Klee-Minty, unbounded, infeasible, not linear', () => {
    const beale = run(problem('min', all(4, 0), (x) => dot([-0.75, 150, -0.02, 6], x), [[LE, (x) => dot([0.25, -60, -0.04, 9], x)], [LE, (x) => dot([0.5, -90, -0.02, 3], x)], [LE, (x) => x[2] - 1]], pos(4)), { engine: 'lp' })
    expect(beale.code).toBe(0)
    expect(beale.f).toBeCloseTo(-0.05, 10)
    const km = run(problem('max', all(3, 0), (x) => dot([100, 10, 1], x), [[LE, (x) => x[0] - 1], [LE, (x) => 20 * x[0] + x[1] - 100], [LE, (x) => 200 * x[0] + 20 * x[1] + x[2] - 10000]], pos(3)), { engine: 'lp' })
    expect(km.f).toBe(10000)
    expect(run(problem('max', [0, 0], (x) => x[0] + x[1], [[GE, (x) => x[0] - x[1]]], pos(2)), { engine: 'lp' }).code).toBe(4)
    expect(run(problem('max', [0], (x) => x[0], [[LE, (x) => x[0] - 1], [GE, (x) => x[0] - 2]], pos(1)), { engine: 'lp' }).code).toBe(5)
    expect(run(problem('max', [1], (x) => x[0] * x[0], [], { lower: [0], upper: [3] }), { engine: 'lp' }).code).toBe(7)
    expect(run(problem('max', [1], (x) => (x[0] > 2 ? 5 : x[0]), [], { lower: [0], upper: [30] }), { engine: 'lp' }).code).toBe(7)
  })

  it('transportation with equalities, free variables, variable bounds', () => {
    // Supply 300/400/500, demand 250/350/400/200; cost matrix; optimum 2850 (Winston, Powerco-style balanced case computed with GLPK).
    const cost = [[3, 1, 7, 4], [2, 6, 5, 9], [8, 3, 3, 2]].flat()
    const cons: Con[] = [
      ...[300, 400, 500].map((s, i): Con => [EQ, (x) => x[4 * i] + x[4 * i + 1] + x[4 * i + 2] + x[4 * i + 3] - s]),
      ...[250, 350, 400, 200].map((d, j): Con => [EQ, (x) => x[j] + x[4 + j] + x[8 + j] - d])]
    const r = run(problem('min', all(12, 0), (x) => dot(cost, x), cons, pos(12)), { engine: 'lp' })
    expect(r).toMatchObject({ code: 0, f: 2850 })
    const free = run(problem('min', [0, 0], (x) => x[0] + 2 * x[1], [[GE, (x) => x[0] + x[1] + 5], [GE, (x) => x[1] - x[0] - 1]], { upper: [inf, 100] }), { engine: 'lp' })
    expect(free.x[0]).toBeCloseTo(-3, 10)
    expect(free.f).toBeCloseTo(-7, 10)
    const boxed = run(problem('max', [0, 0], (x) => x[0] + x[1], [[LE, (x) => x[0] + 2 * x[1] - 6]], { lower: [-1, -1], upper: [3, 9] }), { engine: 'lp' })
    expect(boxed.x).toEqual([3, 1.5])
  })

  it('value of', () => {
    const r = run(wyndor({ sense: 'value', target: 20 }), { engine: 'lp' })
    expect(r).toMatchObject({ code: 0, f: 20, feasible: true })
    expect(run(wyndor({ sense: 'value', target: 50 }), { engine: 'lp' }).code).toBe(5)
  })

  it('integers: branch and bound against known optima', () => {
    const knap = (w: number[], v: number[], cap: number) => run(problem('max', all(w.length, 0), (x) => dot(v, x), [[LE, (x) => dot(w, x) - cap]], { lower: all(w.length, 0), upper: all(w.length, 1), integer: w.map(() => true) }), { engine: 'lp', integerTolerance: 0 })
    // P01 and P07 of the FSU knapsack collection
    expect(knap([23, 31, 29, 44, 53, 38, 63, 85, 89, 82], [92, 57, 49, 68, 60, 43, 67, 84, 87, 72], 165)).toMatchObject({ code: 0, f: 309, x: [1, 1, 1, 1, 0, 1, 0, 0, 0, 0] })
    expect(knap([70, 73, 77, 80, 82, 87, 90, 94, 98, 106, 110, 113, 115, 118, 120], [135, 139, 149, 150, 156, 163, 173, 184, 192, 201, 210, 214, 221, 229, 240], 750).f).toBe(1458)
    const two = problem('max', [0, 0], (x) => 5 * x[0] + 8 * x[1], [[LE, (x) => x[0] + x[1] - 6], [LE, (x) => 5 * x[0] + 9 * x[1] - 45]], { ...pos(2), integer: [true, true] })
    expect(run(two, { engine: 'lp', integerTolerance: 0 })).toMatchObject({ code: 0, x: [0, 5], f: 40 })
    expect(run(two, { engine: 'lp', ignoreIntegers: true }).f).toBeCloseTo(41.25, 10)
    expect(run(two, { engine: 'lp', maxSubproblems: 1 }).code).toBe(16)
    // no whole number between the bounds
    expect(run({ ...two, lower: [0.2, 0], upper: [0.8, 9] }, { engine: 'lp' }).code).toBe(19)
  })

  it('alldifferent', () => {
    const r = run(problem('min', [1, 1, 1, 1], (x) => dot([4, 1, 3, 2], x), [], { different: [[0, 1, 2, 3]] }), { engine: 'lp', integerTolerance: 0 })
    expect(r).toMatchObject({ code: 0, x: [1, 4, 2, 3], f: 20 })
  })
})

describe('GRG Nonlinear', () => {
  // Hock & Schittkowski (1981), problem number, f*, and the published solution where it is unique.
  const HS: [string, Problem, number, number[]?][] = [
    ['1', problem('min', [-2, 1], (x) => 100 * (x[1] - x[0] ** 2) ** 2 + (1 - x[0]) ** 2, [], { lower: [-inf, -1.5] }), 0, [1, 1]],
    ['6', problem('min', [-1.2, 1], (x) => (1 - x[0]) ** 2, [[EQ, (x) => 10 * (x[1] - x[0] ** 2)]]), 0, [1, 1]],
    ['7', problem('min', [2, 2], (x) => Math.log(1 + x[0] ** 2) - x[1], [[EQ, (x) => (1 + x[0] ** 2) ** 2 + x[1] ** 2 - 4]]), -Math.sqrt(3), [0, Math.sqrt(3)]],
    ['28', problem('min', [-4, 1, 1], (x) => (x[0] + x[1]) ** 2 + (x[1] + x[2]) ** 2, [[EQ, (x) => x[0] + 2 * x[1] + 3 * x[2] - 1]]), 0, [0.5, -0.5, 0.5]],
    ['35', problem('min', [0.5, 0.5, 0.5], (x) => 9 - 8 * x[0] - 6 * x[1] - 4 * x[2] + 2 * x[0] ** 2 + 2 * x[1] ** 2 + x[2] ** 2 + 2 * x[0] * x[1] + 2 * x[0] * x[2], [[GE, (x) => 3 - x[0] - x[1] - 2 * x[2]]], pos(3)), 1 / 9, [4 / 3, 7 / 9, 4 / 9]],
    ['39', problem('min', [2, 2, 2, 2], (x) => -x[0], [[EQ, (x) => x[1] - x[0] ** 3 - x[2] ** 2], [EQ, (x) => x[0] ** 2 - x[1] - x[3] ** 2]]), -1, [1, 1, 0, 0]],
    ['43', problem('min', [0, 0, 0, 0], (x) => x[0] ** 2 + x[1] ** 2 + 2 * x[2] ** 2 + x[3] ** 2 - 5 * x[0] - 5 * x[1] - 21 * x[2] + 7 * x[3], [
      [GE, (x) => 8 - x[0] ** 2 - x[1] ** 2 - x[2] ** 2 - x[3] ** 2 - x[0] + x[1] - x[2] + x[3]],
      [GE, (x) => 10 - x[0] ** 2 - 2 * x[1] ** 2 - x[2] ** 2 - 2 * x[3] ** 2 + x[0] + x[3]],
      [GE, (x) => 5 - 2 * x[0] ** 2 - x[1] ** 2 - x[2] ** 2 - 2 * x[0] + x[1] + x[3]]]), -44, [0, 1, 2, -1]],
    ['65', problem('min', [-5, 5, 0], (x) => (x[0] - x[1]) ** 2 + (x[0] + x[1] - 10) ** 2 / 9 + (x[2] - 5) ** 2, [[GE, (x) => 48 - x[0] ** 2 - x[1] ** 2 - x[2] ** 2]], { lower: [-4.5, -4.5, -5], upper: [4.5, 4.5, 5] }), 0.9535288567, [3.650461821, 3.65046168, 4.6204170507]],
    ['71', problem('min', [1, 5, 5, 1], (x) => x[0] * x[3] * (x[0] + x[1] + x[2]) + x[2], [[GE, (x) => x[0] * x[1] * x[2] * x[3] - 25], [EQ, (x) => x[0] ** 2 + x[1] ** 2 + x[2] ** 2 + x[3] ** 2 - 40]], { lower: all(4, 1), upper: all(4, 5) }), 17.0140173, [1, 4.7429994, 3.8211503, 1.3794082]],
    ['76', problem('min', all(4, 0.5), (x) => x[0] ** 2 + 0.5 * x[1] ** 2 + x[2] ** 2 + 0.5 * x[3] ** 2 - x[0] * x[2] + x[2] * x[3] - x[0] - 3 * x[1] + x[2] - x[3], [[LE, (x) => x[0] + 2 * x[1] + x[2] + x[3] - 5], [LE, (x) => 3 * x[0] + x[1] + 2 * x[2] - x[3] - 4], [GE, (x) => x[1] + 4 * x[2] - 1.5]], pos(4)), -4.681818181],
    ['100', problem('min', [1, 2, 0, 4, 0, 1, 1], (x) => (x[0] - 10) ** 2 + 5 * (x[1] - 12) ** 2 + x[2] ** 4 + 3 * (x[3] - 11) ** 2 + 10 * x[4] ** 6 + 7 * x[5] ** 2 + x[6] ** 4 - 4 * x[5] * x[6] - 10 * x[5] - 8 * x[6], [
      [GE, (x) => 127 - 2 * x[0] ** 2 - 3 * x[1] ** 4 - x[2] - 4 * x[3] ** 2 - 5 * x[4]],
      [GE, (x) => 282 - 7 * x[0] - 3 * x[1] - 10 * x[2] ** 2 - x[3] + x[4]],
      [GE, (x) => 196 - 23 * x[0] - x[1] ** 2 - 6 * x[5] ** 2 + 8 * x[6]],
      [GE, (x) => -4 * x[0] ** 2 - x[1] ** 2 + 3 * x[0] * x[1] - 2 * x[2] ** 2 - 5 * x[5] + 11 * x[6]]]), 680.6300573],
    ['113', problem('min', [2, 3, 5, 5, 1, 2, 7, 3, 6, 10], (x) => x[0] ** 2 + x[1] ** 2 + x[0] * x[1] - 14 * x[0] - 16 * x[1] + (x[2] - 10) ** 2 + 4 * (x[3] - 5) ** 2 + (x[4] - 3) ** 2 + 2 * (x[5] - 1) ** 2 + 5 * x[6] ** 2 + 7 * (x[7] - 11) ** 2 + 2 * (x[8] - 10) ** 2 + (x[9] - 7) ** 2 + 45, [
      [GE, (x) => 105 - 4 * x[0] - 5 * x[1] + 3 * x[6] - 9 * x[7]],
      [GE, (x) => -10 * x[0] + 8 * x[1] + 17 * x[6] - 2 * x[7]],
      [GE, (x) => 8 * x[0] - 2 * x[1] - 5 * x[8] + 2 * x[9] + 12],
      [GE, (x) => -3 * (x[0] - 2) ** 2 - 4 * (x[1] - 3) ** 2 - 2 * x[2] ** 2 + 7 * x[3] + 120],
      [GE, (x) => -5 * x[0] ** 2 - 8 * x[1] - (x[2] - 6) ** 2 + 2 * x[3] + 40],
      [GE, (x) => -0.5 * (x[0] - 8) ** 2 - 2 * (x[1] - 4) ** 2 - 3 * x[4] ** 2 + x[5] + 30],
      [GE, (x) => -(x[0] ** 2) - 2 * (x[1] - 2) ** 2 + 2 * x[0] * x[1] - 14 * x[4] + 6 * x[5]],
      [GE, (x) => 3 * x[0] - 6 * x[1] - 12 * (x[8] - 8) ** 2 + 7 * x[9]]]), 24.3062091]
  ]
  for (const [name, p, f, x] of HS) for (const derivatives of ['forward', 'central'] as const) it(`Hock-Schittkowski ${name} (${derivatives} derivatives)`, () => {
    const r = run(p, { derivatives })
    expect(r.feasible).toBe(true)
    expect([0, 1, 2]).toContain(r.code)
    expect(Math.abs(r.f - f) / Math.max(1, Math.abs(f))).toBeLessThan(2e-6)
    if (x) x.forEach((v, j) => expect(Math.abs(r.x[j] - v)).toBeLessThan(2e-3))
  })

  it("Lagrange multipliers and the solution of Excel's example", () => {
    const r = run(problem('min', [1, 2], (x) => (x[0] - 3) ** 2 + (x[1] + 1) ** 2, [[GE, (x) => x[0] + x[1] - 5]], pos(2)))
    expect(r.code).toBe(0)
    expect(r.x[0]).toBeCloseTo(4.5, 6)
    expect(r.x[1]).toBeCloseTo(0.5, 6)
    expect(r.sensitivity).toMatchObject({ kind: 'nonlinear', reducedGradient: [0, 0] })
    if (r.sensitivity?.kind === 'nonlinear') expect(r.sensitivity.multiplier[0]).toBeCloseTo(3, 5)
    // at a bound: the gradient there; maximum: signs of the maximum
    const b = run(problem('max', [1, 1], (x) => -((x[0] - 3) ** 2) - (x[1] + 1) ** 2, [[LE, (x) => x[0] - 2]], pos(2)))
    if (b.sensitivity?.kind !== 'nonlinear') throw new Error()
    expect(b.x[1]).toBe(0)
    expect(b.sensitivity.reducedGradient[1]).toBeCloseTo(-2, 4)
    expect(b.sensitivity.multiplier[0]).toBeCloseTo(2, 5)
  })

  it('no solution, no end, an error at the start, value of', () => {
    expect(run(problem('min', [1], (x) => x[0], [[LE, (x) => x[0] ** 2 + 1]])).code).toBe(5)
    expect(run(problem('max', [1, 1], (x) => x[0] ** 2 + x[1], [], pos(2))).code).toBe(4)
    expect(run(problem('min', [-1], (x) => Math.log(x[0]))).code).toBe(9)
    const r = run(problem('value', [1], (x) => x[0] ** 3, [], { target: 27 }))
    expect(r.code).toBe(0)
    expect(r.x[0]).toBeCloseTo(3, 6)
    expect(run(problem('value', [1], (x) => x[0] ** 2, [], { target: -1 })).code).toBe(5)
  })

  it('whole numbers in a nonlinear problem', () => {
    const r = run(problem('min', [0, 0], (x) => (x[0] - 3.3) ** 2 + (x[1] - 1.7) ** 2 + x[0] * x[1] * 0.1, [], { integer: [true, false] }), { integerTolerance: 0 })
    expect(r.code).toBe(0)
    expect(r.x[0]).toBe(3)
    expect(r.x[1]).toBeCloseTo(1.55, 5)
    // Excel's own answer to the fixture with an integer x: 5, 0
    const e = run(problem('min', [1, 2], (x) => (x[0] - 3) ** 2 + (x[1] + 1) ** 2, [[GE, (x) => x[0] + x[1] - 5]], { ...pos(2), integer: [true, false] }))
    expect(e.f).toBeCloseTo(5, 6)
  })

  it('Multistart finds the best of many valleys', () => {
    const box = (n: number, a: number) => ({ lower: all(n, -a), upper: all(n, a) })
    const camel = problem('min', [2.5, 1.5], ([x, y]) => (4 - 2.1 * x ** 2 + x ** 4 / 3) * x ** 2 + x * y + (-4 + 4 * y ** 2) * y ** 2, [], box(2, 3))
    const r = run(camel, { multistart: true })
    expect(r.code).toBe(17)
    expect(r.f).toBeCloseTo(-1.0316284535, 6)
    const rastrigin = problem('min', [4.1, -3.2], (x) => 20 + x.reduce((s, v) => s + v * v - 10 * Math.cos(2 * Math.PI * v), 0), [], box(2, 5.12))
    expect(run(rastrigin).f).toBeGreaterThan(1)
    expect(run(rastrigin, { multistart: true, population: 400 }).f).toBeCloseTo(0, 6)
    expect(run({ ...rastrigin, upper: [inf, 5] }, { multistart: true }).code).toBe(18)
  })
})

describe('Evolutionary', () => {
  it('a function with many valleys, with a constraint, with whole numbers', () => {
    const f = (x: readonly number[]) => 10 * x.length + x.reduce((s, v) => s + v * v - 10 * Math.cos(2 * Math.PI * v), 0)
    const r = run(problem('min', all(4, 3), f, [], { lower: all(4, -5.12), upper: all(4, 5.12) }), { engine: 'evolutionary' })
    expect([1, 2]).toContain(r.code)
    expect(r.f).toBeCloseTo(0, 6)
    const c = run(problem('max', [0, 0], (x) => Math.floor(x[0]) + x[1], [[LE, (x) => x[0] + x[1] - 4.5]], { lower: [0, 0], upper: [3, 3], integer: [false, true] }), { engine: 'evolutionary' })
    expect(c.f).toBe(4)
    expect(c.feasible).toBe(true)
  })
  it('a round trip (alldifferent): the shortest way through 8 places on a circle', () => {
    const at = [3, 0, 6, 1, 5, 2, 7, 4].map((k) => [Math.cos((k * Math.PI) / 4), Math.sin((k * Math.PI) / 4)])
    const p = problem('min', all(8, 1), (x) => x.reduce((s, v, i) => { const a = at[v - 1], b = at[x[(i + 1) % 8] - 1]; return a && b ? s + Math.hypot(a[0] - b[0], a[1] - b[1]) : NaN }, 0), [], { different: [[0, 1, 2, 3, 4, 5, 6, 7]] })
    const r = run(p, { engine: 'evolutionary', maxNoImprovement: 1 })
    expect(r.f).toBeCloseTo(16 * Math.sin(Math.PI / 8), 9)
    expect([...r.x].sort()).toEqual([1, 2, 3, 4, 5, 6, 7, 8])
  })
  it('asks for bounds, and tells when nothing fits', () => {
    const p = problem('min', [1], (x) => x[0], [[GE, (x) => x[0] - 50]], { lower: [0], upper: [10] })
    expect(run(p, { engine: 'evolutionary' }).code).toBe(5)
    expect(run({ ...p, upper: [inf] }, { engine: 'evolutionary' }).code).toBe(18)
  })
})

describe('limits', () => {
  const hard = problem('max', all(30, 0), (x) => dot(x.map((_, j) => 10 + ((j * 37) % 23)), x), [[LE, (x) => dot(x.map((_, j) => 10 + ((j * 37) % 23) + (j % 3) / 10), x) - 171.4]], { lower: all(30, 0), upper: all(30, 1), integer: all(30, 1).map(Boolean) })
  it('time, iterations and the stop button give the best so far', () => {
    let t = 0
    const timed = runToEnd(solver(hard, { engine: 'lp', maxTime: 1, integerTolerance: 0 }, () => (t += 0.5)).run)
    expect(timed.code).toBe(10)
    expect(run(hard, { engine: 'lp', maxIterations: 25, integerTolerance: 0 }).code).toBe(3)
    const { ctx, run: r } = solver(problem('min', [-2, 1], (x) => 100 * (x[1] - x[0] ** 2) ** 2 + (1 - x[0]) ** 2))
    for (let i = 0; i < 40; i++) r.next()
    ctx.stopped = true
    const s = runToEnd(r)
    expect(s.code).toBe(6)
    expect(s.feasible).toBe(true)
    expect(s.f).toBeLessThan(909)
  })
})
