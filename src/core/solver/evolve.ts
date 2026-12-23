/**
 * The Evolutionary method: differential evolution with random mutation for numbers, order crossover
 * and swaps for permutations. Needs nothing from the formulas but a number; finds a good solution, never a
 * proof that it is the best. Solutions within the constraints always beat those outside.
 */
import { Halt, violation, type Context, type Problem, type Run, type SolverCode } from './types'

export interface EvolveResult {
  code: SolverCode
  x: number[]
  feasible: boolean
}

interface Member {
  x: number[]
  f: number
  v: number
}

export function* evolve(p: Problem, objective: (f: number) => number, ctx: Context, random: () => number): Run<EvolveResult> {
  const { precision, convergence, mutationRate, maxNoImprovement, maxSolutions } = ctx.options
  const size = Math.max(8, Math.min(2000, Math.round(ctx.options.population)))
  const perm = new Set(p.different.flat())
  const free = p.start.map((_, j) => j).filter((j) => !perm.has(j) && p.lower[j] < p.upper[j])
  const spread = p.start.map((s, j) => {
    const lo = p.lower[j], hi = p.upper[j], w = 10 * Math.max(1, Math.abs(s))
    return [Number.isFinite(lo) ? lo : Math.min(s, Number.isFinite(hi) ? hi : s) - w, Number.isFinite(hi) ? hi : Math.max(s, Number.isFinite(lo) ? lo : s) + w]
  })
  const fit = (v: number, j: number) => {
    let r = p.integer[j] ? Math.round(v) : v
    if (r < p.lower[j]) r = p.integer[j] ? Math.ceil(p.lower[j]) : p.lower[j]
    if (r > p.upper[j]) r = p.integer[j] ? Math.floor(p.upper[j]) : p.upper[j]
    return r
  }
  const shuffle = (g: number[], x: number[]) => {
    const v = g.map((_, i) => i + 1)
    for (let i = v.length - 1; i > 0; i--) { const k = Math.floor(random() * (i + 1)); [v[i], v[k]] = [v[k], v[i]] }
    g.forEach((j, i) => (x[j] = v[i]))
  }
  const score = (x: number[]): Member => {
    const e = p.evaluate(x)
    return e ? { x, f: objective(e.f), v: violation(e.g, p.rel, e.size) <= precision ? 0 : e.g.reduce((s, g, i) => s + Math.max(0, p.rel[i] === 1 ? g : p.rel[i] === 3 ? -g : Math.abs(g)), 0) } : { x, f: Infinity, v: Infinity }
  }
  const better = (a: Member, b: Member) => (a.v !== b.v ? a.v < b.v : a.f <= b.f)

  const pop: Member[] = []
  let best = null as Member | null, bestAt = ctx.now(), found = 0, still = 0, lastBest = null as Member | null
  const take = (m: Member) => {
    if (best && !(better(m, best) && (m.v < best.v || m.f < best.f))) return
    if (m.v === Infinity) return
    // (tiny gains do not keep it running)
    if (!best || m.v < best.v || best.f - m.f > 1e-9 * Math.max(1e-6, Math.abs(best.f))) bestAt = ctx.now()
    best = m
    if (m.v === 0) { ctx.best = m.f; if (++found >= maxSolutions) throw new Halt(15) }
  }
  let code: SolverCode = 2
  try {
    const start = p.start.map(fit)
    for (const g of p.different) if (new Set(g.map((j) => start[j])).size < g.length || g.some((j) => start[j] < 1 || start[j] > g.length)) shuffle(g, start)
    for (let i = 0; i < size; i++) {
      const x = i ? p.start.map((s, j) => fit(i % 4 === 1 ? s + (random() - 0.5) * 0.2 * (spread[j][1] - spread[j][0]) : spread[j][0] + random() * (spread[j][1] - spread[j][0]), j)) : start
      if (i) for (const g of p.different) shuffle(g, x)
      const m = score(x)
      pop.push(m)
      take(m)
      ctx.check()
      yield
    }
    if (!best) return { code: 9, x: start, feasible: false }
    for (;;) {
      ctx.iterate()
      for (let i = 0; i < size; i++) {
        const pick = () => pop[Math.floor(random() * size)]
        const me = pop[i], a = pick(), b = pick(), c = pick(), lead = random() < 0.3 ? best! : random() < 0.5 ? me : c
        const F = 0.4 + 0.5 * random(), cr = random() < 0.5 ? 0.9 : 0.3
        const x = me.x.slice()
        const sure = free.length ? free[Math.floor(random() * free.length)] : -1
        for (const j of free) {
          if (j === sure || random() < cr) x[j] = lead.x[j] + F * (a.x[j] - b.x[j])
          if (random() < mutationRate / Math.sqrt(free.length)) x[j] = random() < 0.5 ? spread[j][0] + random() * (spread[j][1] - spread[j][0]) : best!.x[j] + (random() - 0.5) * Math.max(p.integer[j] ? 3 : 1e-6, Math.abs(best!.x[j]) * 10 ** (-4 * random()))
          x[j] = fit(x[j], j)
        }
        for (const g of p.different) {
          const other = random() < 0.4 ? best! : c
          if (random() < 0.7) cross(g, x, other.x, random)
          if (random() < Math.max(0.5, mutationRate)) mutate(g, x, random)
        }
        const m = score(x)
        if (better(m, me)) pop[i] = m
        take(m)
        ctx.check()
        yield
      }
      const now = ctx.now()
      if (now - bestAt > maxNoImprovement * 1000) { code = 2; break }
      // Converged: nearly all of the population is as good as the best one.
      const near = pop.filter((m) => m.v === best!.v && Math.abs(m.f - best!.f) <= convergence * 1e-4 * Math.max(1e-3, Math.abs(best!.f))).length
      const alike = perm.size ? pop.filter((m) => m.v === best!.v && m.f === best!.f).length : size
      still = best === lastBest ? still + 1 : 0
      lastBest = best
      if (near >= 0.99 * size && alike >= 0.99 * size && (best!.v === 0 || still > 100)) { code = 1; break }
    }
  } catch (e) {
    if (!(e instanceof Halt)) throw e
    code = e.code
  }
  const top = best as Member | null
  if (!top) return { code: code === 2 ? 9 : code, x: p.start.map(fit), feasible: false }
  if (top.v > 0 && (code === 1 || code === 2)) code = 5
  return { code, x: top.x, feasible: top.v === 0 }
}

function cross(group: number[], x: number[], y: number[], random: () => number): void {
  const n = group.length
  let a = Math.floor(random() * n), b = Math.floor(random() * n)
  if (a > b) [a, b] = [b, a]
  const kept = new Set<number>()
  for (let i = a; i <= b; i++) kept.add(x[group[i]])
  const rest = group.map((j) => y[j]).filter((v) => !kept.has(v))
  let k = 0
  for (let i = 0; i < n; i++) if (i < a || i > b) x[group[i]] = rest[k++]
}

function mutate(group: number[], x: number[], random: () => number): void {
  const n = group.length
  if (n < 2) return
  let a = Math.floor(random() * n), b = Math.floor(random() * n)
  if (a > b) [a, b] = [b, a]
  const kind = random()
  if (kind < 0.35) { const t = x[group[a]]; x[group[a]] = x[group[b]]; x[group[b]] = t } else if (kind < 0.75) {
    const part = group.slice(a, b + 1).map((j) => x[j]).reverse()
    part.forEach((v, i) => (x[group[a + i]] = v))
  } else {
    const v = x[group[a]]
    for (let i = a; i < b; i++) x[group[i]] = x[group[i + 1]]
    x[group[b]] = v
  }
}
