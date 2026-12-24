/** Data > Solver: the model in the workbook, solving it, keeping the answer, and the reports. */
import { formatAddress, iterateRange, rangeSize, type CellAddress, type RangeAddress } from '../model/address'
import { momentText } from '../format'
import type { CellStyle, CellValue, DefinedName } from '../model/types'
import type { Workbook } from '../model/workbook'
import { toCellData } from '../model/workbook'
import { Substitution, type CellRef, type FormulaEngine } from '../engine'
import { DEFAULT_OPTIONS, MESSAGES, solver, type Context, type Problem, type Rel, type Run, type Solution, type SolverCode, type SolverOptions } from '../solver'
import { assertCellEditable, assertWholeArrays } from './arrays'
import { addSheet, type CmdOpts } from './index'
import { absoluteRef } from './names'
import { parsePlaces } from './places'
import { describeCell, Report, REPORT, reportSheetName, type ReportValue } from './report'
import { addScenario } from './scenarios'
import { isCellLocked } from '../model/protection'

/** 1 <=, 2 =, 3 >=, 4 whole number, 5 binary, 6 all different: the numbers files use. */
export type ConstraintKind = 1 | 2 | 3 | 4 | 5 | 6
export const CONSTRAINT_SIGN: Record<ConstraintKind, string> = { 1: '<=', 2: '=', 3: '>=', 4: 'int', 5: 'bin', 6: 'dif' }

export interface SolverConstraint {
  lhs: string
  kind: ConstraintKind
  /** A number, a reference or a formula; not for int, bin and dif. */
  rhs?: string
}

export interface SolverModel {
  objective: string
  sense: 'max' | 'min' | 'value'
  target: number
  changing: string
  constraints: SolverConstraint[]
  nonNegative: boolean
  options: SolverOptions
}

export const emptyModel = (): SolverModel => ({ objective: '', sense: 'max', target: 0, changing: '', constraints: [], nonNegative: true, options: { ...DEFAULT_OPTIONS } })

// ----- the model in the hidden names files have ----------------------------------------

const ENGINES: SolverOptions['engine'][] = ['grg', 'lp', 'evolutionary']
const NO_LIMIT = 2147483647
/** Names with a fixed meaning; the constraints have numbered ones. */
const NUMBERS: { name: string; get(o: SolverOptions): number; set(o: SolverOptions, v: number): void }[] = [
  { name: 'pre', get: (o) => o.precision, set: (o, v) => (o.precision = v) },
  { name: 'scl', get: (o) => (o.scaling ? 1 : 2), set: (o, v) => (o.scaling = v === 1) },
  { name: 'rlx', get: (o) => (o.ignoreIntegers ? 1 : 2), set: (o, v) => (o.ignoreIntegers = v === 1) },
  { name: 'tol', get: (o) => o.integerTolerance, set: (o, v) => (o.integerTolerance = v) },
  { name: 'cvg', get: (o) => o.convergence, set: (o, v) => (o.convergence = v) },
  { name: 'drv', get: (o) => (o.derivatives === 'central' ? 2 : 1), set: (o, v) => (o.derivatives = v === 2 ? 'central' : 'forward') },
  { name: 'msl', get: (o) => (o.multistart ? 1 : 2), set: (o, v) => (o.multistart = v === 1) },
  { name: 'ssz', get: (o) => o.population, set: (o, v) => (o.population = v) },
  { name: 'rsd', get: (o) => o.seed, set: (o, v) => (o.seed = v) },
  { name: 'rbv', get: (o) => (o.requireBounds ? 1 : 2), set: (o, v) => (o.requireBounds = v !== 2) },
  { name: 'mrt', get: (o) => o.mutationRate, set: (o, v) => (o.mutationRate = v) },
  { name: 'mni', get: (o) => o.maxNoImprovement, set: (o, v) => (o.maxNoImprovement = v) },
  ...(['tim:maxTime', 'itr:maxIterations', 'nod:maxSubproblems', 'mip:maxSolutions'] as const).map((x) => {
    const [name, key] = x.split(':') as [string, 'maxTime' | 'maxIterations' | 'maxSubproblems' | 'maxSolutions']
    return { name, get: (o: SolverOptions) => (Number.isFinite(o[key]) ? o[key] : NO_LIMIT), set: (o: SolverOptions, v: number) => (o[key] = v >= NO_LIMIT || v <= 0 ? Infinity : v) }
  })
]
const WORDS: Partial<Record<ConstraintKind, string>> = { 4: '"integer"', 5: '"binary"', 6: '"AllDifferent"' }

/** Make references point at the model's sheet, as names need them. */
function toName(wb: Workbook, sheetId: string, text: string): string {
  const t = text.trim().replace(/^=/, '')
  const p = parsePlaces(wb, sheetId, t)
  return p ? p.map((x) => absoluteRef(wb, x.sheetId, x.range)).join(',') : t
}
function fromName(wb: Workbook, sheetId: string, formula: string): string {
  const p = parsePlaces(wb, sheetId, formula)
  if (!p) return formula
  return p.map((x) => { const full = absoluteRef(wb, x.sheetId, x.range); return x.sheetId === sheetId ? full.slice(full.lastIndexOf('!') + 1) : full }).join(',')
}

/** The Solver model kept with a sheet, or null. */
export function solverModel(wb: Workbook, sheetId: string): SolverModel | null {
  const own = new Map(wb.names.filter((n) => n.scopeSheetId === sheetId && /^solver_/i.test(n.name)).map((n) => [n.name.slice(7).toLowerCase(), n.formula.replace(/^=/, '')]))
  if (!own.has('opt') && !own.has('adj')) return null
  const m = emptyModel()
  const num = (k: string) => { const v = Number(own.get(k)); return own.has(k) && Number.isFinite(v) ? v : undefined }
  const ref = (k: string) => { const t = own.get(k); return !t || t.includes('#REF!') ? '' : fromName(wb, sheetId, t) }
  m.objective = ref('opt')
  m.changing = ref('adj')
  m.sense = (['max', 'min', 'value'] as const)[(num('typ') ?? 1) - 1] ?? 'max'
  m.target = num('val') ?? 0
  m.nonNegative = num('neg') !== 2 && (own.has('neg') || own.has('ver'))
  m.options.engine = ENGINES[(num('eng') ?? 1) - 1] ?? 'grg'
  if (num('lin') === 1 && !own.has('eng')) m.options.engine = 'lp'
  for (const n of NUMBERS) { const v = num(n.name); if (v !== undefined) n.set(m.options, v) }
  for (let i = 1; i <= (num('num') ?? 0); i++) {
    const kind = num(`rel${i}`) as ConstraintKind | undefined, lhs = ref(`lhs${i}`)
    if (!lhs || !kind || !CONSTRAINT_SIGN[kind]) continue
    m.constraints.push(kind > 3 ? { lhs, kind } : { lhs, kind, rhs: fromName(wb, sheetId, own.get(`rhs${i}`) ?? '0') })
  }
  return m
}

/** Keep a model with the sheet; null forgets it. Not an edit the user sees, but it is saved and undone with the rest. */
export function setSolverModel(wb: Workbook, sheetId: string, model: SolverModel | null, opts?: CmdOpts): void {
  const known = new RegExp(`^solver_(?:opt|adj|typ|val|neg|eng|num|ver|lin|${NUMBERS.map((n) => n.name).join('|')}|(?:lhs|rel|rhs)\\d+)$`, 'i')
  const others = wb.names.filter((n) => !(n.scopeSheetId === sheetId && (model ? known : /^solver_/i).test(n.name)))
  const names: DefinedName[] = []
  const put = (k: string, formula: string | number) => { if (formula !== '') names.push({ name: `solver_${k}`, formula: String(formula), scopeSheetId: sheetId, hidden: true }) }
  if (model) {
    put('opt', toName(wb, sheetId, model.objective))
    put('adj', toName(wb, sheetId, model.changing))
    put('typ', ['max', 'min', 'value'].indexOf(model.sense) + 1)
    put('val', model.target)
    put('neg', model.nonNegative ? 1 : 2)
    put('eng', ENGINES.indexOf(model.options.engine) + 1)
    put('ver', 3)
    for (const n of NUMBERS) put(n.name, n.get(model.options))
    put('num', model.constraints.length)
    model.constraints.forEach((c, i) => {
      put(`lhs${i + 1}`, toName(wb, sheetId, c.lhs))
      put(`rel${i + 1}`, c.kind)
      put(`rhs${i + 1}`, WORDS[c.kind] ?? toName(wb, sheetId, c.rhs ?? '0'))
    })
  }
  const next = [...others, ...names]
  if (JSON.stringify(next) === JSON.stringify(wb.names)) return
  wb.transact(opts?.label ?? 'Solver parameters', () => wb.setNames(next), opts?.origin ?? 'user')
}

// ----- the model written to cells (Load/Save) --------------------------------------------

const list = (v: (number | boolean)[]) => `={${v.map((x) => (typeof x === 'boolean' ? (x ? 'TRUE' : 'FALSE') : String(x))).join(',')}}`

/** The formulas Excel's Save Model writes, from the top down. */
export function savedModel(model: SolverModel): string[] {
  const o = model.options, lim = (v: number) => (Number.isFinite(v) ? v : 32767), none = (v: number) => (Number.isFinite(v) ? v : 0)
  const obj = model.objective.trim().replace(/^=/, '')
  return [
    model.sense === 'value' ? `=${obj}=${model.target}` : `=${model.sense.toUpperCase()}(${obj})`,
    `=COUNT(${model.changing})`,
    ...model.constraints.map((c) => (c.kind === 4 ? `=${c.lhs}=INT(${c.lhs})` : c.kind === 5 ? `=(${c.lhs}=0)+(${c.lhs}=1)=1` : c.kind === 6 ? `=${c.lhs}=COUNT(${c.lhs})` : `=${c.lhs}${CONSTRAINT_SIGN[c.kind]}${(c.rhs ?? '0').replace(/^=/, '')}`)),
    list([lim(o.maxTime), lim(o.maxIterations), o.precision, o.integerTolerance, o.engine === 'lp', false, !!o.scaling, 1, o.derivatives === 'central' ? 2 : 1, 1, o.convergence, model.nonNegative]),
    list([none(o.maxSubproblems), none(o.maxSolutions), ENGINES.indexOf(o.engine) + 1, o.population, o.seed, o.multistart, o.requireBounds, o.mutationRate, 0, 0, o.ignoreIntegers, o.maxNoImprovement])
  ]
}

export function saveSolverModel(wb: Workbook, sheetId: string, at: CellAddress, model: SolverModel, opts?: CmdOpts): RangeAddress {
  const lines = savedModel(model), sheet = wb.getSheet(sheetId)!
  const range = { start: { ...at }, end: { row: at.row + lines.length - 1, col: at.col } }
  assertWholeArrays(sheet, range)
  wb.transact(opts?.label ?? 'Save Solver model', () => {
    lines.forEach((f, i) => { const styleId = sheet.cells.styleIdOf(at.row + i, at.col); wb.setCell(sheetId, at.row + i, at.col, { value: null, formula: f.slice(1), ...(styleId ? { styleId } : {}) }) })
  }, opts?.origin ?? 'user')
  return range
}

/** Is something in the cells a saved model would take? */
export function solverCellsUsed(wb: Workbook, sheetId: string, at: CellAddress, rows: number): boolean {
  const sheet = wb.getSheet(sheetId)!
  for (let row = at.row; row < at.row + rows; row++) { const c = sheet.getCell(row, at.col); if (c && (c.value !== null || c.formula !== undefined)) return true }
  return false
}

/** Read a model back from cells. */
export function loadSolverModel(wb: Workbook, sheetId: string, range: RangeAddress): SolverModel {
  const sheet = wb.getSheet(sheetId)!, m = emptyModel()
  m.constraints = []
  let arrays = 0, sides = 0
  const down = range.start.row === range.end.row && range.start.col === range.end.col
  for (let row = range.start.row; row <= (down ? range.start.row + 500 : range.end.row); row++) {
    const f = sheet.getCell(row, range.start.col)?.formula?.trim()
    if (!f) { if (down) break; continue }
    let x: RegExpExecArray | null
    if ((x = /^(MAX|MIN)\(([^()]+)\)$/i.exec(f)) && !sides) { m.sense = x[1].toLowerCase() as 'max' | 'min'; m.objective = x[2]; sides++ }
    else if ((x = /^COUNT\((.+)\)$/i.exec(f)) && !m.changing) { m.changing = x[1]; sides++ }
    else if ((x = /^\{(.*)\}$/.exec(f))) {
      const v = x[1].split(',').map((s) => (/^TRUE$/i.test(s.trim()) ? 1 : /^FALSE$/i.test(s.trim()) ? 0 : Number(s))), o = m.options
      const lim = (n: number) => (n >= 32767 || n <= 0 ? Infinity : n)
      if (arrays++ === 0) {
        o.maxTime = lim(v[0]); o.maxIterations = lim(v[1]); o.precision = v[2]; o.integerTolerance = v[3]
        if (v[4]) o.engine = 'lp'
        o.scaling = !!v[6]; o.derivatives = v[8] === 2 ? 'central' : 'forward'; o.convergence = v[10]; m.nonNegative = !!v[11]
      } else {
        o.maxSubproblems = lim(v[0]); o.maxSolutions = lim(v[1]); o.engine = ENGINES[v[2] - 1] ?? o.engine; o.population = v[3]; o.seed = v[4]; o.multistart = !!v[5]; o.requireBounds = !!v[6]; o.mutationRate = v[7]
        o.ignoreIntegers = !!v[10]; o.maxNoImprovement = v[11]
      }
    } else if ((x = /^(.+?)=INT\(\1\)$/i.exec(f))) m.constraints.push({ lhs: x[1], kind: 4 })
    else if ((x = /^\((.+?)=0\)\+\(\1=1\)=1$/.exec(f))) m.constraints.push({ lhs: x[1], kind: 5 })
    else if ((x = /^(.+?)=COUNT\(\1\)$/i.exec(f))) m.constraints.push({ lhs: x[1], kind: 6 })
    else if (!sides && (x = /^([^<>=]+)=(-?[\d.eE+-]+)$/.exec(f))) { m.sense = 'value'; m.objective = x[1]; m.target = Number(x[2]); sides++ }
    else if ((x = /^([^<>=]+)(<=|>=|=)(.+)$/.exec(f))) m.constraints.push({ lhs: x[1], kind: x[2] === '<=' ? 1 : x[2] === '>=' ? 3 : 2, rhs: x[3] })
    else throw new Error(`${formatAddress({ row, col: range.start.col })} does not hold a part of a Solver model.`)
  }
  if (!m.changing || !m.objective) throw new Error('These cells do not hold a Solver model. Select the cells it was saved in, or the first of them.')
  return m
}

// ----- solving --------------------------------------------------------------------------

/** One comparison of the model, a constraint of a range has several. */
interface Row {
  lhs: CellRef
  kind: ConstraintKind
  rhs?: CellRef | number
  /** Row of the problem, or none: a bound on a changing cell. */
  row?: number
}

interface Session {
  sheetId: string
  model: SolverModel
  cells: CellRef[]
  objective: CellRef
  rows: Row[]
  original: number[]
  read(x: readonly number[], c: CellRef): CellValue
  problem: Problem
  ctx: Context
  run: Run<Solution>
  started: number
  seconds: number
  solution?: Solution
  changed: boolean
  release(): void
}
const sessions = new WeakMap<Workbook, Session>()

const number = (v: CellValue): number | null => (typeof v === 'number' ? v : v === null ? 0 : typeof v === 'boolean' ? Number(v) : null)

function cellsOf(wb: Workbook, sheetId: string, text: string, what: string): CellRef[] {
  const p = parsePlaces(wb, sheetId, text)
  if (!p) throw new Error(text.trim() ? `${what}: "${text.trim()}" is not a valid reference.` : `${what} is empty.`)
  const out: CellRef[] = []
  for (const { sheetId: s, range } of p) {
    const n = rangeSize(range)
    if (n.rows * n.cols + out.length > 20_000) throw new Error(`${what} has too many cells.`)
    for (const c of iterateRange(range)) out.push({ sheetId: s, row: c.row, col: c.col })
  }
  return out
}
const keyOf = (c: CellRef) => `${c.sheetId}|${c.row}|${c.col}`

/** Check a model and turn it into a problem. Throws what is wrong with it. */
function compile(wb: Workbook, sheetId: string, model: SolverModel): Omit<Session, 'ctx' | 'run' | 'started' | 'seconds' | 'changed' | 'release'> {
  if (!wb.engine) throw new Error('Formulas are not available.')
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new Error('That sheet no longer exists.')
  const obj = cellsOf(wb, sheetId, model.objective, 'Set Objective')
  if (obj.length !== 1) throw new Error('Set Objective must be a single cell.')
  const objective = obj[0]
  if (wb.getSheet(objective.sheetId)!.getCell(objective.row, objective.col)?.formula === undefined) throw new Error('The objective cell must contain a formula.')
  const cells = cellsOf(wb, sheetId, model.changing, 'By Changing Variable Cells')
  if (cells.some((c) => c.sheetId !== sheetId)) throw new Error('The variable cells must be on the active sheet.')
  const index = new Map<string, number>()
  for (const c of cells) {
    if (index.has(keyOf(c))) throw new Error(`${formatAddress(c)} is a variable cell twice.`)
    index.set(keyOf(c), index.size)
    if (sheet.getCell(c.row, c.col)?.formula !== undefined) throw new Error(`The variable cell ${formatAddress(c)} holds a formula. Variable cells must hold values.`)
    assertCellEditable(sheet, c.row, c.col)
    if (isCellLocked(wb, sheet, c.row, c.col)) throw new Error(`The variable cell ${formatAddress(c)} is locked and the sheet is protected.`)
  }
  const sub = new Substitution(wb.engine as unknown as FormulaEngine, cells)
  const n = cells.length
  const start = cells.map((c) => number(sheet.getValue(c.row, c.col)) ?? 0)
  const lower = new Array<number>(n).fill(-Infinity), upper = new Array<number>(n).fill(Infinity), integer = new Array<boolean>(n).fill(false), different: number[][] = [], rel: Rel[] = [], rows: Row[] = []
  const own = new Array<boolean>(n).fill(false)
  const o = model.options
  for (const c of model.constraints) {
    const left = cellsOf(wb, sheetId, c.lhs, 'Cell Reference')
    if (c.kind > 3) {
      const at = left.map((l) => index.get(keyOf(l)))
      if (at.some((j) => j === undefined)) throw new Error(`${c.lhs}: int, bin and dif can only be set for variable cells.`)
      for (const j of at as number[]) {
        if (c.kind !== 6) integer[j] = true
        if (c.kind === 5) { lower[j] = Math.max(lower[j], 0); upper[j] = Math.min(upper[j], 1); own[j] = true }
        if (c.kind === 6) own[j] = true
      }
      if (c.kind === 6) different.push(at as number[])
      rows.push(...left.map((lhs) => ({ lhs, kind: c.kind })))
      continue
    }
    const text = (c.rhs ?? '').trim().replace(/^=/, '')
    if (!text) throw new Error(`The constraint for ${c.lhs} has no value to compare with.`)
    const direct = parsePlaces(wb, sheetId, text)
    let right: (CellRef | number)[]
    if (direct) right = cellsOf(wb, sheetId, text, 'Constraint')
    else {
      const v = wb.engine.evaluate(text, sheetId, { row: 0, col: 0 }), k = Array.isArray(v) ? null : number(v)
      if (k === null) throw new Error(`The constraint "${text}" must be a number, a cell reference or a formula with a numeric value.`)
      right = [k]
    }
    if (right.length !== 1 && right.length !== left.length) throw new Error(`The two sides of the constraint ${c.lhs} ${CONSTRAINT_SIGN[c.kind]} ${text} must have the same number of cells.`)
    left.forEach((lhs, i) => {
      const r = right.length === 1 ? right[0] : right[i], j = index.get(keyOf(lhs))
      const fixed = typeof r === 'number' ? r : sub.affects(r) ? null : number(wb.getSheet(r.sheetId)!.getValue(r.row, r.col))
      // A constant limit on a variable cell is a bound: the methods keep to it at every step.
      if (j !== undefined && fixed !== null) {
        if (c.kind !== 1) lower[j] = Math.max(lower[j], fixed)
        if (c.kind !== 3) upper[j] = Math.min(upper[j], fixed)
        if (c.kind !== 1) own[j] = true
        rows.push({ lhs, kind: c.kind, rhs: r })
        return
      }
      rel.push(c.kind as Rel)
      rows.push({ lhs, kind: c.kind, rhs: r, row: rel.length - 1 })
    })
  }
  if (model.nonNegative) for (let j = 0; j < n; j++) if (!own[j]) lower[j] = Math.max(lower[j], 0)
  const general = rows.filter((r) => r.row !== undefined)
  const evaluate: Problem['evaluate'] = (x) => {
    sub.set(x as number[])
    const f = number(sub.value(objective) as CellValue)
    if (f === null || !Number.isFinite(f)) return null
    const g: number[] = [], size: number[] = []
    for (const r of general) {
      const a = number(sub.value(r.lhs) as CellValue), b = typeof r.rhs === 'number' ? r.rhs : number(sub.value(r.rhs!) as CellValue)
      if (a === null || b === null) return null
      g.push(a - b)
      size.push(Math.max(Math.abs(a), Math.abs(b)))
    }
    return { f, g, size }
  }
  const problem: Problem = { n, rel, lower, upper, start, integer, different, sense: model.sense, target: model.target, evaluate }
  if (o.engine === 'evolutionary' && model.nonNegative === false && o.requireBounds && lower.some((v) => v === -Infinity)) throw new Error('The Evolutionary method needs a lower and an upper bound for every variable cell. Add constraints for them, or turn off Require Bounds on Variables in the options.')
  return { sheetId, model, cells, objective, rows, original: start, problem, read: (x, c) => { sub.set(x as number[]); return sub.value(c) as CellValue } }
}

export interface SolverStatus {
  done: boolean
  phase: string
  iterations: number
  subproblems: number
  seconds: number
  best?: number
  /** Once done. */
  code?: SolverCode
  message?: string
  feasible?: boolean
  objective?: { cell: string; name: string; before: CellValue; after: CellValue }
  cells?: { cell: string; name: string; before: CellValue; after: number }[]
  /** Reports the method can give for this answer. */
  reports?: SolverReport[]
}
export type SolverReport = 'answer' | 'sensitivity' | 'limits'

/** Check a model; returns what is wrong, or null. */
export function solverProblem(wb: Workbook, sheetId: string, model: SolverModel): string | null {
  try { compile(wb, sheetId, model); return null } catch (e) { return e instanceof Error ? e.message : String(e) }
}

/** Start solving. Nothing in the workbook changes until `finishSolver`; run it with `stepSolver`. */
export function startSolver(wb: Workbook, sheetId: string, model: SolverModel): SolverStatus {
  cancelSolver(wb)
  const s = compile(wb, sheetId, model), now = () => performance.now()
  const { ctx, run } = solver(s.problem, model.options, now)
  const session: Session = { ...s, ctx, run, started: now(), seconds: 0, changed: false, release: () => {} }
  session.release = wb.on(() => { session.changed = true })
  sessions.set(wb, session)
  return status(session)
}

/** Work for about `ms` milliseconds. */
export function stepSolver(wb: Workbook, ms = 40): SolverStatus {
  const s = sessions.get(wb)
  if (!s) throw new Error('Solver is not running.')
  if (s.changed) { cancelSolver(wb); throw new Error('The workbook was changed while Solver was running. Please solve again.') }
  const until = performance.now() + ms
  while (!s.solution && performance.now() < until) {
    const r = s.run.next()
    if (r.done) { s.solution = r.value; s.seconds = (performance.now() - s.started) / 1000 }
  }
  return status(s, wb)
}

/** The stop button: the next step ends with the best answer so far. */
export function stopSolver(wb: Workbook): void {
  const s = sessions.get(wb)
  if (s) s.ctx.stopped = true
}

export function cancelSolver(wb: Workbook): void {
  sessions.get(wb)?.release()
  sessions.delete(wb)
}

function status(s: Session, wb?: Workbook): SolverStatus {
  const out: SolverStatus = { done: !!s.solution, phase: s.ctx.phase, iterations: s.ctx.iterations, subproblems: s.ctx.subproblems, seconds: s.solution ? s.seconds : (performance.now() - s.started) / 1000 }
  if (s.ctx.best !== undefined && s.model.sense !== 'value') out.best = s.model.sense === 'max' ? -s.ctx.best : s.ctx.best
  const r = s.solution
  if (!r || !wb) return out
  const at = (c: CellRef) => formatAddress(c, true, true)
  return {
    ...out, code: r.code, message: MESSAGES[r.code], feasible: r.feasible, reports: reportsFor(s),
    objective: { cell: at(s.objective), name: describeCell(wb, s.objective.sheetId, s.objective), before: s.read(s.original, s.objective), after: s.read(r.x, s.objective) },
    cells: s.cells.map((c, j) => ({ cell: at(c), name: describeCell(wb, c.sheetId, c), before: wb.getSheet(c.sheetId)!.getValue(c.row, c.col), after: r.x[j] }))
  }
}

function reportsFor(s: Session): SolverReport[] {
  const r = s.solution
  if (!r?.feasible) return []
  const whole = !s.model.options.ignoreIntegers && s.model.constraints.some((c) => c.kind > 3)
  return ['answer', ...(r.sensitivity && !whole ? ['sensitivity' as const] : []), ...(!whole && s.model.options.engine !== 'evolutionary' && s.model.sense !== 'value' ? ['limits' as const] : [])]
}

export interface FinishSolver {
  /** False: the original values stay. */
  keep: boolean
  reports?: SolverReport[]
  /** Also keep the answer as a scenario with this name. */
  scenario?: string
}

/** Close a solved problem: put the answer into the cells, add reports. One undo step. Returns the new sheets' ids. */
export function finishSolver(wb: Workbook, f: FinishSolver, opts?: CmdOpts): string[] {
  const s = sessions.get(wb), r = s?.solution
  if (!s || !r) throw new Error('Solver has no result.')
  if (s.changed) { cancelSolver(wb); throw new Error('The workbook was changed after Solver finished. Please solve again.') }
  const can = reportsFor(s), sheets: string[] = []
  for (const k of f.reports ?? []) if (!can.includes(k)) throw new Error(`There is no ${k} report for this result.`)
  s.release()
  try {
    if (f.keep || f.reports?.length || f.scenario) wb.transact(opts?.label ?? 'Solver', () => {
      for (const k of f.reports ?? []) sheets.push(k === 'answer' ? answerReport(wb, s, r) : k === 'sensitivity' ? sensitivityReport(wb, s, r) : limitsReport(wb, s, r))
      if (f.scenario) addScenario(wb, s.sheetId, { name: f.scenario, cells: s.cells.map((c, j) => ({ row: c.row, col: c.col, value: r.x[j] })), comment: 'Made by Solver' }, opts)
      if (f.keep) for (const [j, c] of s.cells.entries()) {
        const old = wb.getSheet(c.sheetId)!.getCell(c.row, c.col)
        wb.setCell(c.sheetId, c.row, c.col, { ...(old ? toCellData(old) : {}), value: r.x[j] })
      }
    }, opts?.origin ?? 'user')
  } finally { cancelSolver(wb) }
  return sheets
}

/** Solve to the end without stopping (tools, tests). */
export function solveNow(wb: Workbook, sheetId: string, model: SolverModel, seconds = 60): SolverStatus {
  startSolver(wb, sheetId, model)
  const end = performance.now() + seconds * 1000
  for (;;) {
    const s = stepSolver(wb, 1000)
    if (s.done) return s
    if (performance.now() > end) stopSolver(wb)
  }
}

// ----- reports, laid out as Excel's --------------------------------------------------------

const METHOD = { lp: 'Simplex LP', grg: 'GRG Nonlinear', evolutionary: 'Evolutionary' }
const HEAD: CellStyle = { font: { bold: true, color: '#2F75B5' }, alignment: { horizontal: 'center' } }
const BIG = 1e30

function begin(wb: Workbook, s: Session, name: string): { w: Report; id: string } {
  const id = addSheet(wb, reportSheetName(wb, `${name} Report`, 1), wb.sheetIndex(s.sheetId)).id
  wb.setSheetProp(id, 'showGridlines', false)
  const w = new Report(wb, id), bold: CellStyle = { font: { bold: true } }
  w.put(0, 0, `Mythra Ledger ${name} Report`, bold, false)
  w.put(1, 0, `Worksheet: ${wb.getSheet(s.sheetId)!.name}`, bold, false)
  w.put(2, 0, `Report Created: ${momentText(new Date())}`, bold, false)
  wb.setColWidth(id, 0, 21)
  return { w, id }
}

/** A table with Excel's report borders; `heads` has one or two lines. */
function table(w: Report, row: number, heads: string[][], body: { values: ReportValue[]; styles?: (CellStyle | undefined)[] }[]): number {
  const cols = heads[0].length
  heads.forEach((h, i) => {
    w.row(row + i, 1, h, { ...HEAD, border: { ...(i === 0 ? { top: REPORT.grayMedium } : {}), ...(i === heads.length - 1 ? { bottom: REPORT.grayMedium } : {}) } })
  })
  row += heads.length
  body.forEach((b, i) => {
    const border = { top: REPORT.grayThin, ...(i === body.length - 1 ? { bottom: REPORT.grayMedium } : {}) }
    b.values.forEach((v, k) => w.put(row, 1 + k, v, { ...b.styles?.[k], border }))
    for (let k = b.values.length; k < cols; k++) w.put(row, 1 + k, null, { border })
    row++
  })
  return row
}

const formatOf = (wb: Workbook, c: CellRef): CellStyle | undefined => { const f = wb.styles.get(wb.getSheet(c.sheetId)!.styleIdAt(c.row, c.col)).numberFormat; return f ? { numberFormat: f } : undefined }
const placeOf = (s: Session, wb: Workbook) => (c: CellRef) => { const full = absoluteRef(wb, c.sheetId, { start: c, end: c }); return c.sheetId === s.sheetId ? full.slice(full.lastIndexOf('!') + 1) : full }

function answerReport(wb: Workbook, s: Session, r: Solution): string {
  const { w, id } = begin(wb, s, 'Answer'), o = s.model.options, bold: CellStyle = { font: { bold: true } }, place = placeOf(s, wb)
  const lim = (v: number) => (Number.isFinite(v) ? String(v) : 'Unlimited')
  w.put(3, 0, `Result: ${MESSAGES[r.code]}`, bold, false).put(4, 0, 'Solver Engine', bold, false)
  w.put(5, 1, `Engine: ${METHOD[o.engine]}`, undefined, false).put(6, 1, `Solution Time: ${Number(s.seconds.toFixed(3))} Seconds.`, undefined, false).put(7, 1, `Iterations: ${r.iterations} Subproblems: ${Math.max(0, r.subproblems - 1)}`, undefined, false)
  w.put(8, 0, 'Solver Options', bold, false)
  let row = 9
  w.put(row++, 1, `Max Time ${lim(o.maxTime)}, Iterations ${lim(o.maxIterations)}, Precision ${o.precision}${o.scaling ? ', Use Automatic Scaling' : ''}`, undefined, false)
  if (o.engine === 'grg') w.put(row++, 1, `Convergence ${o.convergence}, Population Size ${o.population}, Random Seed ${o.seed}, Derivatives ${o.derivatives === 'central' ? 'Central' : 'Forward'}${o.multistart ? ', Multistart' : ''}${o.requireBounds ? ', Require Bounds' : ''}`, undefined, false)
  if (o.engine === 'evolutionary') w.put(row++, 1, `Convergence ${o.convergence}, Population Size ${o.population}, Random Seed ${o.seed}, Mutation Rate ${o.mutationRate}, Time w/o Improve ${o.maxNoImprovement} Sec${o.requireBounds ? ', Require Bounds' : ''}`, undefined, false)
  w.put(row++, 1, `Max Subproblems ${lim(o.maxSubproblems)}, Max Integer Sols ${lim(o.maxSolutions)}, Integer Tolerance ${Number((o.integerTolerance * 100).toPrecision(6))}%${s.model.nonNegative ? ', Assume NonNegative' : ''}${o.ignoreIntegers ? ', Solve Without Integer Constraints' : ''}`, undefined, false)
  row += 2
  const kind = s.model.sense === 'max' ? 'Max' : s.model.sense === 'min' ? 'Min' : 'Value Of'
  w.put(row++, 0, `Objective Cell (${kind})`, undefined, false)
  const f = formatOf(wb, s.objective)
  row = table(w, row, [['Cell', 'Name', 'Original Value', 'Final Value']], [{ values: [place(s.objective), describeCell(wb, s.objective.sheetId, s.objective), s.read(s.original, s.objective), s.read(r.x, s.objective)], styles: [undefined, undefined, f, f] }])
  row += 2
  w.put(row++, 0, 'Variable Cells', undefined, false)
  const word = (c: CellRef) => { const k = s.rows.filter((x) => x.kind > 3 && keyOf(x.lhs) === keyOf(c)).map((x) => x.kind); return k.includes(6) ? 'AllDiff' : k.includes(5) ? 'Binary' : k.includes(4) ? 'Integer' : 'Contin' }
  row = table(w, row, [['Cell', 'Name', 'Original Value', 'Final Value', 'Integer']], s.cells.map((c, j) => { const g = formatOf(wb, c); return { values: [place(c), describeCell(wb, c.sheetId, c), wb.getSheet(c.sheetId)!.getValue(c.row, c.col), r.x[j], word(c)], styles: [undefined, undefined, g, g] } }))
  row += 2
  w.put(row++, 0, 'Constraints', undefined, false)
  const limits = s.rows.filter((x) => x.kind < 4)
  const body: { values: ReportValue[]; styles?: (CellStyle | undefined)[] }[] = limits.map((c) => {
    const a = number(s.read(r.x, c.lhs)) ?? 0, b = typeof c.rhs === 'number' ? c.rhs : number(s.read(r.x, c.rhs!)) ?? 0
    const slack = c.kind === 1 ? b - a : c.kind === 3 ? a - b : 0, near = Math.abs(a - b) <= o.precision * Math.max(1, Math.abs(b))
    const g = formatOf(wb, c.lhs)
    return { values: [place(c.lhs), describeCell(wb, c.lhs.sheetId, c.lhs), a, `${place(c.lhs)}${CONSTRAINT_SIGN[c.kind]}${typeof c.rhs === 'number' ? c.rhs : place(c.rhs!)}`, near ? 'Binding' : 'Not Binding', near ? 0 : slack], styles: [undefined, undefined, g, undefined, undefined, g] }
  })
  for (const c of s.model.constraints) if (c.kind > 3) body.push({ values: [`${c.lhs}=${c.kind === 4 ? 'Integer' : c.kind === 5 ? 'Binary' : 'AllDifferent'}`] })
  if (body.length) table(w, row, [['Cell', 'Name', 'Cell Value', 'Formula', 'Status', 'Slack']], body)
  else w.put(row, 1, 'NONE', undefined, false)
  w.fit(true)
  return id
}

function sensitivityReport(wb: Workbook, s: Session, r: Solution): string {
  const { w, id } = begin(wb, s, 'Sensitivity'), t = r.sensitivity!, place = placeOf(s, wb), cap = (v: number) => (Number.isFinite(v) ? v : BIG)
  const general = s.rows.filter((x) => x.row !== undefined)
  const linear = t.kind === 'linear'
  let row = 5
  w.put(row++, 0, 'Variable Cells', undefined, false)
  row = table(w, row, linear ? [['', '', 'Final', 'Reduced', 'Objective', 'Allowable', 'Allowable'], ['Cell', 'Name', 'Value', 'Cost', 'Coefficient', 'Increase', 'Decrease']] : [['', '', 'Final', 'Reduced'], ['Cell', 'Name', 'Value', 'Gradient']], s.cells.map((c, j) => ({
    values: [place(c), describeCell(wb, c.sheetId, c), r.x[j], ...(linear ? [t.reducedCost[j], t.coefficient[j], cap(t.coefUp[j]), cap(t.coefDown[j])] : [t.reducedGradient[j]])]
  })))
  row++
  w.put(row++, 0, 'Constraints', undefined, false)
  if (general.length) table(w, row, linear ? [['', '', 'Final', 'Shadow', 'Constraint', 'Allowable', 'Allowable'], ['Cell', 'Name', 'Value', 'Price', 'R.H. Side', 'Increase', 'Decrease']] : [['', '', 'Final', 'Lagrange'], ['Cell', 'Name', 'Value', 'Multiplier']], general.map((c) => {
    const i = c.row!, rhs = typeof c.rhs === 'number' ? c.rhs : number(s.read(r.x, c.rhs!)) ?? 0
    return { values: [place(c.lhs), describeCell(wb, c.lhs.sheetId, c.lhs), number(s.read(r.x, c.lhs)) ?? 0, ...(linear ? [t.shadow[i], rhs, cap(t.rhsUp[i]), cap(t.rhsDown[i])] : [t.multiplier[i]])] }
  }))
  else w.put(row, 1, 'NONE', undefined, false)
  w.fit(true)
  return id
}

/** How far each variable can go alone, the others held, before a constraint stops it. */
function limitsReport(wb: Workbook, s: Session, r: Solution): string {
  const { w, id } = begin(wb, s, 'Limits'), place = placeOf(s, wb), p = s.problem
  const tol = s.model.options.precision
  const worst = (x: number[]): number => {
    const e = p.evaluate(x)
    if (!e) return Infinity
    let v = 0
    e.g.forEach((g, i) => { v = Math.max(v, (p.rel[i] === 1 ? g : p.rel[i] === 3 ? -g : Math.abs(g)) / Math.max(1, e.size?.[i] ?? 1)) })
    return v
  }
  const edge = (j: number, dir: 1 | -1): number | null => {
    const x = r.x.slice(), at = r.x[j], stop = dir > 0 ? p.upper[j] : p.lower[j]
    const bad = (v: number) => { x[j] = v; return worst(x) }
    const room = Math.max(tol * 1e-3, worst(x) * 1.000001)
    let good = at, step = Math.max(1, Math.abs(at)) * 1e-6
    for (;;) {
      let next = good + dir * step
      if (dir > 0 ? next >= stop : next <= stop) next = stop
      if (bad(next) > room) { // between good and next
        let far = next
        for (let k = 0; k < 200 && Math.abs(far - good) > 1e-12 * Math.max(1, Math.abs(good)); k++) { const mid = (good + far) / 2; if (bad(mid) > room) far = mid; else good = mid }
        return Number(good.toPrecision(10))
      }
      good = next
      if (good === stop) return stop
      if (Math.abs(good) > 1e15) return null
      step *= 4
    }
  }
  w.put(5, 2, 'Objective', { ...HEAD, border: { top: REPORT.grayMedium } }).style(5, 1, 5, 3, { border: { top: REPORT.grayMedium } })
  let row = table(w, 6, [['Cell', 'Name', 'Value']], [{ values: [place(s.objective), describeCell(wb, s.objective.sheetId, s.objective), s.read(r.x, s.objective)] }])
  row += 2
  const top: CellStyle = { ...HEAD, border: { top: REPORT.grayMedium } }, head: CellStyle = { ...HEAD, border: { bottom: REPORT.grayMedium } }
  const NA = { type: 'error', code: '#N/A' } as const
  for (const [c, a, b] of [[1, '', 'Cell'], [2, 'Variable', 'Name'], [3, '', 'Value'], [5, 'Lower', 'Limit'], [6, 'Objective', 'Result'], [8, 'Upper', 'Limit'], [9, 'Objective', 'Result']] as const) w.put(row, c, a, top).put(row + 1, c, b, head)
  row += 2
  s.cells.forEach((c, j) => {
    const lo = edge(j, -1), hi = edge(j, 1), border = { top: REPORT.grayThin, ...(j === s.cells.length - 1 ? { bottom: REPORT.grayMedium } : {}) }
    const at = (v: number | null): ReportValue[] => { if (v === null) return [NA, NA]; const x = r.x.slice(); x[j] = v; return [v, s.read(x, s.objective)] }
    w.row(row, 1, [place(c), describeCell(wb, c.sheetId, c), r.x[j]], { border }).row(row, 5, at(lo), { border }).row(row, 8, at(hi), { border })
    row++
  })
  w.fit(true)
  wb.setColWidth(id, 4, 21)
  wb.setColWidth(id, 7, 21)
  return id
}
