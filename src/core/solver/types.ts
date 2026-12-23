/** The mathematical side of Solver: no workbook here, so every method can be tested on plain functions. */

/** <=, =, >= : what `g(x)` must be compared with 0. */
export type Rel = 1 | 2 | 3
export const LE = 1, EQ = 2, GE = 3

export interface Problem {
  n: number
  /** Number of constraints; `evaluate` returns lhs - rhs for each. */
  rel: Rel[]
  lower: number[]
  upper: number[]
  start: number[]
  integer: boolean[]
  /** Groups of variables that must be a permutation of 1..k. */
  different: number[][]
  sense: 'min' | 'max' | 'value'
  target: number
  /** `size`: how big the compared numbers are. Null: a formula gave an error or something that is not a number. */
  evaluate(x: readonly number[]): { f: number; g: number[]; size?: number[] } | null
}

export interface SolverOptions {
  engine: 'grg' | 'lp' | 'evolutionary'
  /** How far a constraint may be off (relative to its size). */
  precision: number
  scaling: boolean
  /** Solve as if there were no integer constraints. */
  ignoreIntegers: boolean
  /** Integer optimality: stop when no better solution than this fraction away can exist. */
  integerTolerance: number
  /** Seconds / counts; Infinity = no limit. */
  maxTime: number
  maxIterations: number
  maxSubproblems: number
  maxSolutions: number
  convergence: number
  derivatives: 'forward' | 'central'
  multistart: boolean
  population: number
  /** 0: another one each time. */
  seed: number
  requireBounds: boolean
  mutationRate: number
  /** Seconds. */
  maxNoImprovement: number
}

export const DEFAULT_OPTIONS: SolverOptions = {
  engine: 'grg', precision: 1e-6, scaling: true, ignoreIntegers: false, integerTolerance: 0.01, maxTime: Infinity, maxIterations: Infinity, maxSubproblems: Infinity, maxSolutions: Infinity,
  convergence: 0.0001, derivatives: 'forward', multistart: false, population: 100, seed: 0, requireBounds: true, mutationRate: 0.075, maxNoImprovement: 30
}

/** Excel's result codes. */
export type SolverCode = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20

export const MESSAGES: Record<SolverCode, string> = {
  0: 'Solver found a solution. All constraints and optimality conditions are satisfied.',
  1: 'Solver has converged to the current solution. All constraints are satisfied.',
  2: 'Solver cannot improve the current solution. All constraints are satisfied.',
  3: 'Solver stopped when the maximum number of iterations was reached.',
  4: 'The objective cell values do not converge.',
  5: 'Solver could not find a feasible solution.',
  6: 'Solver stopped at your request.',
  7: 'The linearity conditions required by this LP Solver are not satisfied.',
  8: 'The problem is too large for Solver to handle.',
  9: 'Solver encountered an error value in the objective cell or a constraint cell.',
  10: 'Solver stopped when the maximum time was reached.',
  13: 'Error in model. Please check that all cells and constraints are valid.',
  14: 'Solver found an integer solution within tolerance. All constraints are satisfied.',
  15: 'Solver stopped when the maximum number of feasible solutions was reached.',
  16: 'Solver stopped when the maximum number of subproblems was reached.',
  17: 'Solver converged in probability to a global solution.',
  18: 'All variables must have both upper and lower bounds.',
  19: 'Variable bounds conflict in a binary or alldifferent constraint.',
  20: 'Lower and upper bounds on variables allow no feasible solution.'
}

export interface LinearSensitivity {
  kind: 'linear'
  reducedCost: number[]
  coefficient: number[]
  coefUp: number[]
  coefDown: number[]
  shadow: number[]
  rhsUp: number[]
  rhsDown: number[]
}
export interface NonlinearSensitivity {
  kind: 'nonlinear'
  reducedGradient: number[]
  multiplier: number[]
}

export interface Solution {
  code: SolverCode
  x: number[]
  f: number
  g: number[]
  feasible: boolean
  iterations: number
  subproblems: number
  sensitivity?: LinearSensitivity | NonlinearSensitivity
}

export interface Progress {
  phase: string
  iterations: number
  subproblems: number
  /** Best objective so far, once there is a feasible solution. */
  best?: number
}

/** A method runs as a generator: it yields after every evaluation, so the caller can stop or pause it anywhere. */
export type Run<T> = Generator<void, T, void>

/** Raised inside a run when a limit is reached or the user stops it; the method answers with its best so far. */
export class Halt extends Error {
  constructor(readonly code: SolverCode) { super('halt') }
}

/** What all methods share during one solve. */
export class Context {
  iterations = 0
  subproblems = 0
  best?: number
  phase = 'Setting up the problem'
  stopped = false
  readonly started: number

  constructor(readonly options: SolverOptions, readonly now: () => number) { this.started = now() }

  check(): void {
    if (this.stopped) throw new Halt(6)
    if (this.now() - this.started > this.options.maxTime * 1000) throw new Halt(10)
  }
  iterate(): void {
    this.check()
    if (this.iterations >= this.options.maxIterations) throw new Halt(3)
    this.iterations++
  }
}

/** Largest constraint violation, relative to the size of the numbers compared. */
export function violation(g: readonly number[], rel: readonly Rel[], size?: readonly number[]): number {
  let worst = 0
  for (let i = 0; i < g.length; i++) {
    const v = rel[i] === LE ? g[i] : rel[i] === GE ? -g[i] : Math.abs(g[i])
    if (v > 0) worst = Math.max(worst, v / Math.max(1, size?.[i] ?? 1))
  }
  return worst
}

/** A small deterministic generator (mulberry32). */
export function randomSource(seed: number): () => number {
  let a = seed >>> 0
  return () => {
    a = (a + 0x6d2b79f5) >>> 0
    let t = Math.imul(a ^ (a >>> 15), 1 | a)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}
