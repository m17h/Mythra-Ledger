/** Data > Data Analysis: the tools of Excel's Analysis ToolPak, with the same layout of the results. */
import { formatAddress, formatRange, rangeSize, type CellAddress, type RangeAddress } from '../model/address'
import { isError, type CellStyle, type CellValue, type ChartDef } from '../model/types'
import type { Workbook } from '../model/workbook'
import { modeSngl, median } from '../engine/functions/stats'
import { correlation, cross, fCrit, fourier, fTail, kurtosis, mean, normCdf, normInv, regression, skewness, tCrit, tTail, varP, varS } from '../analysis/stats'
import { randomSource } from '../solver/types'
import { assertWholeArrays } from './arrays'
import { addSheet, validateSheetName, type CmdOpts } from './index'
import { absoluteRef } from './names'
import { addChart } from './objects'
import { onePlace, type Place } from './places'
import { Report, REPORT, reportSheetName, type ReportValue } from './report'

export type AnalysisTool =
  | 'anova1' | 'anova2rep' | 'anova2' | 'correlation' | 'covariance' | 'descriptive' | 'exponential' | 'fTest' | 'fourier' | 'histogram'
  | 'movingAverage' | 'random' | 'rank' | 'regression' | 'sampling' | 'tPaired' | 'tEqual' | 'tUnequal' | 'zTest'

/** In the order of Excel's list. */
export const ANALYSIS_TOOLS: { id: AnalysisTool; label: string }[] = [
  { id: 'anova1', label: 'Anova: Single Factor' },
  { id: 'anova2rep', label: 'Anova: Two-Factor With Replication' },
  { id: 'anova2', label: 'Anova: Two-Factor Without Replication' },
  { id: 'correlation', label: 'Correlation' },
  { id: 'covariance', label: 'Covariance' },
  { id: 'descriptive', label: 'Descriptive Statistics' },
  { id: 'exponential', label: 'Exponential Smoothing' },
  { id: 'fTest', label: 'F-Test Two-Sample for Variances' },
  { id: 'fourier', label: 'Fourier Analysis' },
  { id: 'histogram', label: 'Histogram' },
  { id: 'movingAverage', label: 'Moving Average' },
  { id: 'random', label: 'Random Number Generation' },
  { id: 'rank', label: 'Rank and Percentile' },
  { id: 'regression', label: 'Regression' },
  { id: 'sampling', label: 'Sampling' },
  { id: 'tPaired', label: 't-Test: Paired Two Sample for Means' },
  { id: 'tEqual', label: 't-Test: Two-Sample Assuming Equal Variances' },
  { id: 'tUnequal', label: 't-Test: Two-Sample Assuming Unequal Variances' },
  { id: 'zTest', label: 'z-Test: Two Sample for Means' }
]

export type RandomDistribution = 'uniform' | 'normal' | 'bernoulli' | 'binomial' | 'poisson' | 'patterned' | 'discrete'

export interface AnalysisRequest {
  tool: AnalysisTool
  /** The data; for tests the first variable, for a regression the Y values. Not for random numbers. */
  input?: string
  /** The second variable, the X values of a regression, the bins of a histogram (optional), the value and probability columns of 'discrete'. */
  input2?: string
  groupedBy?: 'columns' | 'rows'
  /** The first row (or column) holds names. */
  labels?: boolean
  alpha?: number
  /** Hypothesized mean difference. */
  difference?: number
  /** z-test: the known variances. */
  variance1?: number
  variance2?: number
  /** Descriptive statistics: what to show. */
  summary?: boolean
  /** Percent, e.g. 95. Also the second pair of limits of a regression. */
  confidence?: number
  largest?: number
  smallest?: number
  /** Regression. */
  constantZero?: boolean
  residuals?: boolean
  standardized?: boolean
  residualPlots?: boolean
  linePlots?: boolean
  normalPlot?: boolean
  /** Histogram. */
  pareto?: boolean
  cumulative?: boolean
  /** Histogram, moving average, exponential smoothing. */
  chart?: boolean
  /** Moving average: points per average. Exponential smoothing: damping factor. */
  interval?: number
  damping?: number
  standardErrors?: boolean
  rowsPerSample?: number
  /** Random numbers. */
  distribution?: RandomDistribution
  variables?: number
  count?: number
  parameters?: number[]
  seed?: number
  /** Sampling: every n-th value, or this many random ones. */
  period?: number
  samples?: number
  inverse?: boolean
  /** Where the result goes: a cell; empty makes a new sheet (named `sheetName`). */
  output?: string
  sheetName?: string
  /** Write over cells that hold something. */
  overwrite?: boolean
}

// ----- a result before it is written --------------------------------------------------------

const HEAD: CellStyle = { font: { italic: true }, alignment: { horizontal: 'center' }, border: { top: REPORT.medium, bottom: REPORT.thin } }
const NA = { type: 'error', code: '#N/A' } as const, DIV = { type: 'error', code: '#DIV/0!' } as const, NUM = { type: 'error', code: '#NUM!' } as const
/** Not a number: what Excel shows for it. */
const n = (v: number, bad: CellValue = DIV): CellValue => (Number.isFinite(v) ? v : bad)

class Block {
  cells = new Map<string, { row: number; col: number; value: ReportValue; style?: CellStyle; wide: boolean }>()
  charts: ((ref: (r1: number, c1: number, r2: number, c2: number) => string) => Omit<ChartDef, 'id' | 'anchor'> & { row: number; col: number })[] = []

  put(row: number, col: number, value: ReportValue | undefined, style?: CellStyle, wide = true): this {
    const key = `${row},${col}`, old = this.cells.get(key)
    this.cells.set(key, { row, col, value: value === undefined ? (old?.value ?? null) : value, wide, ...(style || old?.style ? { style: { ...old?.style, ...style, border: { ...old?.style?.border, ...style?.border } } } : {}) })
    return this
  }
  row(row: number, col: number, values: ReportValue[], style?: CellStyle): this { values.forEach((v, i) => this.put(row, col + i, v, style)); return this }
  head(row: number, col: number, values: ReportValue[]): this { return this.row(row, col, values, HEAD) }
  /** The line under a table. */
  end(row: number, col: number, width: number): this { for (let i = 0; i < width; i++) this.put(row, col + i, undefined, { border: { bottom: REPORT.medium } }); return this }
  title(row: number, col: number, text: string): this { return this.put(row, col, text, undefined, false) }
}

// ----- reading the input ----------------------------------------------------------------------

interface Series { name: string; values: number[]; range: RangeAddress; sheetId: string }

function area(wb: Workbook, sheetId: string, text: string | undefined, what: string): Place {
  const p = onePlace(wb, sheetId, text ?? '', what), used = wb.getSheet(p.sheetId)!.cells.bounds()
  return { sheetId: p.sheetId, range: { start: p.range.start, end: { row: Math.max(p.range.start.row, Math.min(p.range.end.row, used?.end.row ?? 0)), col: Math.max(p.range.start.col, Math.min(p.range.end.col, used?.end.col ?? 0)) } } }
}

/** The columns (or rows) of an area, each with its name. `gaps`: empty cells are left out, else they are an error. */
function series(wb: Workbook, sheetId: string, r: AnalysisRequest, text: string | undefined, what: string, name: (i: number) => string, gaps = true): Series[] {
  const p = area(wb, sheetId, text, what), sheet = wb.getSheet(p.sheetId)!, { rows, cols } = rangeSize(p.range), down = r.groupedBy !== 'rows'
  const length = down ? rows : cols, width = down ? cols : rows
  if (length <= (r.labels ? 1 : 0)) throw new Error(`${what}: there is no data.`)
  if (width > 1000) throw new Error(`${what}: too many variables.`)
  return Array.from({ length: width }, (_, i) => {
    const at = (k: number): CellAddress => (down ? { row: p.range.start.row + k, col: p.range.start.col + i } : { row: p.range.start.row + i, col: p.range.start.col + k })
    const label = r.labels ? sheet.getValue(at(0).row, at(0).col) : null, values: number[] = []
    for (let k = r.labels ? 1 : 0; k < length; k++) {
      const c = at(k), v = sheet.getValue(c.row, c.col)
      if (v === null && gaps) continue
      if (typeof v !== 'number') throw new Error(`${what}: ${formatAddress(c)} ${v === null ? 'is empty' : 'is not a number'}.${typeof v === 'string' && k === 0 ? ' If the first cells are names, turn on Labels.' : ''}`)
      values.push(v)
    }
    return { name: label === null || isError(label) ? name(i) : String(label), values, sheetId: p.sheetId, range: { start: at(r.labels ? 1 : 0), end: at(length - 1) } }
  })
}
const single = (list: Series[], what: string): Series => { if (list.length !== 1) throw new Error(`${what} must be a single row or column.`); return list[0] }
/** One row counts as one variable, whatever way it lies. */
const line = (wb: Workbook, sheetId: string, r: AnalysisRequest, text: string | undefined, what: string, name = '', gaps = true): Series => {
  const s = rangeSize(area(wb, sheetId, text, what).range)
  return single(series(wb, sheetId, { ...r, groupedBy: s.rows === 1 && s.cols > 1 ? 'rows' : 'columns' }, text, what, () => name, gaps), what)
}
const need = (s: Series, count: number, what = s.name) => { if (s.values.length < count) throw new Error(`${what}: at least ${count} values are needed.`) }
const whole = (v: number | undefined, what: string, min = 1, max = 1e6): number => { if (v === undefined || !Number.isInteger(v) || v < min || v > max) throw new Error(`${what} must be a whole number from ${min} to ${max}.`); return v }

// ----- the tools ----------------------------------------------------------------------------

type Tool = (wb: Workbook, sheetId: string, r: AnalysisRequest, b: Block, alpha: number) => void

const twoSamples = (wb: Workbook, sheetId: string, r: AnalysisRequest, paired = false): [Series, Series] => {
  const x = line(wb, sheetId, r, r.input, 'Variable 1 Range', 'Variable 1', !paired), y = line(wb, sheetId, r, r.input2, 'Variable 2 Range', 'Variable 2', !paired)
  if (paired && x.values.length !== y.values.length) throw new Error('The two variables must have the same number of values.')
  need(x, 2); need(y, 2)
  return [x, y]
}
/** Two columns of figures with a header, as every two-sample test has. */
const testTable = (b: Block, title: string, [x, y]: [Series, Series], lines: [string, CellValue?, CellValue?][]) => {
  b.title(0, 0, title).head(2, 0, [null, x.name, y.name])
  lines.forEach((l, i) => b.row(3 + i, 0, [l[0], l[1] ?? null, l[2] ?? null]))
  b.end(2 + lines.length, 0, 3)
}
const tLines = (t: number, df: number, alpha: number): [string, CellValue?][] => [
  ['t Stat', n(t)], ['P(T<=t) one-tail', n(tTail(Math.abs(t), df))], ['t Critical one-tail', n(tCrit(alpha, df))], ['P(T<=t) two-tail', n(2 * tTail(Math.abs(t), df))], ['t Critical two-tail', n(tCrit(alpha / 2, df))]
]
const basics = (x: Series, y: Series): [string, CellValue?, CellValue?][] => [['Mean', mean(x.values), mean(y.values)], ['Variance', varS(x.values), varS(y.values)], ['Observations', x.values.length, y.values.length]]

const anovaRow = (name: string, ss: number, df: number, error?: { ms: number; df: number; alpha: number }): ReportValue[] => {
  const ms = ss / df
  if (!error) return [name, ss, df, n(ms)]
  const f = ms / error.ms
  return [name, ss, df, ms, n(f, NUM), n(fTail(f, df, error.df), NUM), n(fCrit(error.alpha, df, error.df), NUM)]
}
const ANOVA_HEAD = ['Source of Variation', 'SS', 'df', 'MS', 'F', 'P-value', 'F crit']
const squares = (x: readonly number[]) => cross(x, x)

const matrix = (wb: Workbook, sheetId: string, r: AnalysisRequest, b: Block, cell: (x: Series, y: Series, same: boolean) => ReportValue) => {
  const list = series(wb, sheetId, r, r.input, 'Input Range', (i) => `${r.groupedBy === 'rows' ? 'Row' : 'Column'} ${i + 1}`, false)
  if (list.length > 256) throw new Error('Input Range: too many variables.')
  need(list[0], 2)
  b.head(0, 0, [null, ...list.map((s) => s.name)])
  list.forEach((x, i) => { b.put(i + 1, 0, x.name); for (let j = 0; j <= i; j++) b.put(i + 1, j + 1, cell(x, list[j], i === j)) })
  b.end(list.length, 0, list.length + 1)
}

const TOOLS: Record<AnalysisTool, Tool> = {
  anova1(wb, sheetId, r, b, alpha) {
    const g = series(wb, sheetId, r, r.input, 'Input Range', (i) => `${r.groupedBy === 'rows' ? 'Row' : 'Column'} ${i + 1}`)
    if (g.length < 2) throw new Error('An analysis of variance needs at least two groups.')
    g.forEach((s) => need(s, 1))
    b.title(0, 0, 'Anova: Single Factor').title(2, 0, 'SUMMARY').head(3, 0, ['Groups', 'Count', 'Sum', 'Average', 'Variance'])
    g.forEach((s, i) => b.row(4 + i, 0, [s.name, s.values.length, mean(s.values) * s.values.length, mean(s.values), n(varS(s.values))]))
    b.end(3 + g.length, 0, 5)
    const all = g.flatMap((s) => s.values), row = 6 + g.length, within = g.reduce((t, s) => t + squares(s.values), 0), total = squares(all), dfW = all.length - g.length
    if (dfW < 1) throw new Error('An analysis of variance needs more than one value in a group.')
    b.title(row, 0, 'ANOVA').head(row + 1, 0, ANOVA_HEAD)
    b.row(row + 2, 0, anovaRow('Between Groups', Math.max(0, total - within), g.length - 1, { ms: within / dfW, df: dfW, alpha })).row(row + 3, 0, anovaRow('Within Groups', within, dfW))
    b.row(row + 5, 0, ['Total', total, all.length - 1]).end(row + 5, 0, 7)
  },

  anova2rep(wb, sheetId, r, b, alpha) {
    const p = area(wb, sheetId, r.input, 'Input Range'), s = wb.getSheet(p.sheetId)!, { rows, cols } = rangeSize(p.range), reps = whole(r.rowsPerSample, 'Rows per sample', 2)
    if (cols < 3 || rows - 1 < 2 * reps) throw new Error('Input Range: at least two columns and two samples are needed, with their names in the first row and column.')
    if ((rows - 1) % reps) throw new Error('Input Range: every sample must have the same number of rows.')
    const A = (rows - 1) / reps, B = cols - 1, at = (i: number, j: number) => s.getValue(p.range.start.row + i, p.range.start.col + j)
    const text = (v: CellValue, other: string) => (v === null || isError(v) ? other : String(v))
    const colName = Array.from({ length: B }, (_, j) => text(at(0, j + 1), `Column ${j + 1}`)), rowName = Array.from({ length: A }, (_, i) => text(at(1 + i * reps, 0), `Sample ${i + 1}`))
    const cell = (i: number, j: number) => Array.from({ length: reps }, (_, k) => { const v = at(1 + i * reps + k, j + 1); if (typeof v !== 'number') throw new Error(`Input Range: ${formatAddress({ row: p.range.start.row + 1 + i * reps + k, col: p.range.start.col + j + 1 })} is not a number.`); return v })
    const x = Array.from({ length: A }, (_, i) => Array.from({ length: B }, (_, j) => cell(i, j)))
    const sub: CellStyle = { font: { italic: true, size: 10 }, alignment: { horizontal: 'right' }, border: { bottom: { style: 'medium', color: '#000080' } } }
    b.title(0, 0, 'Anova: Two-Factor With Replication')
    b.row(2, 0, ['SUMMARY', ...colName, 'Total'])
    const part = (row: number, name: string, groups: number[][]) => {
      b.row(row, 0, [name, ...groups.map(() => null)], sub)
      ;['Count', 'Sum', 'Average', 'Variance'].forEach((label, k) => b.row(row + 1 + k, 0, [label, ...groups.map((g) => [g.length, mean(g) * g.length, mean(g), n(varS(g))][k])]))
    }
    x.forEach((g, i) => part(3 + i * 6, rowName[i], [...g, g.flat()]))
    const last = 3 + A * 6, byCol = Array.from({ length: B }, (_, j) => x.flatMap((g) => g[j]))
    part(last, 'Total', byCol)
    b.put(last, B + 1, null, sub)
    const all = x.flat(2), m = mean(all), ssA = x.reduce((t, g) => t + B * reps * (mean(g.flat()) - m) ** 2, 0), ssB = byCol.reduce((t, g) => t + A * reps * (mean(g) - m) ** 2, 0)
    const within = x.flat().reduce((t, g) => t + squares(g), 0), total = squares(all), dfW = A * B * (reps - 1), e = { ms: within / dfW, df: dfW, alpha }, row = last + 7
    b.title(row, 0, 'ANOVA').head(row + 1, 0, ANOVA_HEAD)
    b.row(row + 2, 0, anovaRow('Sample', ssA, A - 1, e)).row(row + 3, 0, anovaRow('Columns', ssB, B - 1, e)).row(row + 4, 0, anovaRow('Interaction', Math.max(0, total - ssA - ssB - within), (A - 1) * (B - 1), e)).row(row + 5, 0, anovaRow('Within', within, dfW))
    b.row(row + 7, 0, ['Total', total, all.length - 1]).end(row + 7, 0, 7)
  },

  anova2(wb, sheetId, r, b, alpha) {
    const p = area(wb, sheetId, r.input, 'Input Range'), s = wb.getSheet(p.sheetId)!, { rows, cols } = rangeSize(p.range), o = r.labels ? 1 : 0, A = rows - o, B = cols - o
    if (A < 2 || B < 2) throw new Error('Input Range: at least two rows and two columns of numbers are needed.')
    const at = (i: number, j: number) => s.getValue(p.range.start.row + i, p.range.start.col + j)
    const x = Array.from({ length: A }, (_, i) => Array.from({ length: B }, (_, j) => { const v = at(i + o, j + o); if (typeof v !== 'number') throw new Error(`Input Range: ${formatAddress({ row: p.range.start.row + i + o, col: p.range.start.col + j + o })} is not a number.`); return v }))
    const text = (v: CellValue, other: string) => (!o || v === null || isError(v) ? other : String(v))
    const line = (row: number, name: string, v: number[]) => b.row(row, 0, [name, v.length, mean(v) * v.length, mean(v), n(varS(v))])
    b.title(0, 0, 'Anova: Two-Factor Without Replication').head(2, 0, ['SUMMARY', 'Count', 'Sum', 'Average', 'Variance'])
    x.forEach((v, i) => line(3 + i, text(at(i + o, 0), `Row ${i + 1}`), v))
    const byCol = Array.from({ length: B }, (_, j) => x.map((v) => v[j]))
    byCol.forEach((v, j) => line(4 + A + j, text(at(0, j + o), `Column ${j + 1}`), v))
    b.end(3 + A + B, 0, 5)
    const all = x.flat(), m = mean(all), ssA = x.reduce((t, v) => t + B * (mean(v) - m) ** 2, 0), ssB = byCol.reduce((t, v) => t + A * (mean(v) - m) ** 2, 0), total = squares(all), error = Math.max(0, total - ssA - ssB), dfE = (A - 1) * (B - 1), e = { ms: error / dfE, df: dfE, alpha }
    const row = 6 + A + B
    b.title(row, 0, 'ANOVA').head(row + 1, 0, ANOVA_HEAD).row(row + 2, 0, anovaRow('Rows', ssA, A - 1, e)).row(row + 3, 0, anovaRow('Columns', ssB, B - 1, e)).row(row + 4, 0, anovaRow('Error', error, dfE))
    b.row(row + 6, 0, ['Total', total, all.length - 1]).end(row + 6, 0, 7)
  },

  correlation(wb, sheetId, r, b) { matrix(wb, sheetId, r, b, (x, y, same) => (same ? 1 : n(correlation(x.values, y.values)))) },
  covariance(wb, sheetId, r, b) { matrix(wb, sheetId, r, b, (x, y, same) => (same ? { formula: `VARP(${absoluteRef(wb, x.sheetId, x.range)})` } : cross(x.values, y.values) / x.values.length)) },

  descriptive(wb, sheetId, r, b) {
    const list = series(wb, sheetId, r, r.input, 'Input Range', (i) => `${r.groupedBy === 'rows' ? 'Row' : 'Column'}${i + 1}`)
    if (!r.summary && r.confidence === undefined && !r.largest && !r.smallest) throw new Error('Choose at least one kind of statistics.')
    if (r.confidence !== undefined && !(r.confidence > 0 && r.confidence < 100)) throw new Error('The confidence level must be between 0 and 100 percent.')
    list.forEach((s, i) => {
      need(s, 1)
      const x = s.values, sorted = [...x].sort((p, q) => p - q), sd = Math.sqrt(varS(x)), count = x.length, lines: [string, CellValue][] = []
      const mode = (): CellValue => { try { return modeSngl(x) } catch { return NA } }
      if (r.summary) lines.push(['Mean', mean(x)], ['Standard Error', n(sd / Math.sqrt(count))], ['Median', median(x)], ['Mode', mode()], ['Standard Deviation', n(sd)], ['Sample Variance', n(varS(x))], ['Kurtosis', n(kurtosis(x))], ['Skewness', n(skewness(x))], ['Range', sorted[count - 1] - sorted[0]], ['Minimum', sorted[0]], ['Maximum', sorted[count - 1]], ['Sum', mean(x) * count], ['Count', count])
      if (r.largest) { const k = whole(r.largest, 'Kth Largest'); lines.push([`Largest(${k})`, n(sorted[count - k], NUM)]) }
      if (r.smallest) { const k = whole(r.smallest, 'Kth Smallest'); lines.push([`Smallest(${k})`, n(sorted[k - 1], NUM)]) }
      if (r.confidence !== undefined) lines.push([`Confidence Level(${r.confidence.toFixed(1)}%)`, count < 2 ? NUM : (tCrit((1 - r.confidence / 100) / 2, count - 1) * sd) / Math.sqrt(count)])
      b.head(0, 2 * i, [s.name, null])
      lines.forEach((l, k) => b.row(2 + k, 2 * i, l))
      b.end(1 + lines.length, 2 * i, 2)
    })
  },

  exponential(wb, sheetId, r, b) {
    const s = line(wb, sheetId, r, r.input, 'Input Range', 'Actual', false), d = r.damping ?? 0.3
    if (!(d >= 0 && d <= 1)) throw new Error('The damping factor must be between 0 and 1.')
    const cells = refs(wb, s), own = ownRef(wb, sheetId, r)
    s.values.forEach((_, i) => {
      b.put(i, 0, i === 0 ? NA : { formula: i === 1 ? cells(0) : `${Number((1 - d).toPrecision(12))}*${cells(i - 1)}+${d}*${own(i - 1, 0)}` })
      if (r.standardErrors) b.put(i, 1, i < 4 ? NA : { formula: `SQRT(SUMXMY2(${cells(i - 3, i - 1)},${own(i - 3, 0, i - 1)})/3)` })
    })
    if (r.chart) smoothChart(wb, b, s, 'Exponential Smoothing')
  },

  movingAverage(wb, sheetId, r, b) {
    const s = line(wb, sheetId, r, r.input, 'Input Range', 'Actual', false), k = whole(r.interval ?? 3, 'The interval', 1, 10_000)
    if (k > s.values.length) throw new Error('The interval is longer than the data.')
    const cells = refs(wb, s), own = ownRef(wb, sheetId, r)
    s.values.forEach((_, i) => {
      b.put(i, 0, i < k - 1 ? NA : { formula: `AVERAGE(${cells(i - k + 1, i)})` })
      if (r.standardErrors) b.put(i, 1, i < 2 * k - 2 ? NA : { formula: `SQRT(SUMXMY2(${cells(i - k + 1, i)},${own(i - k + 1, 0, i)})/${k})` })
    })
    if (r.chart) smoothChart(wb, b, s, 'Moving Average')
  },

  fTest(wb, sheetId, r, b, alpha) {
    const pair = twoSamples(wb, sheetId, r), [x, y] = pair, dx = x.values.length - 1, dy = y.values.length - 1, f = varS(x.values) / varS(y.values)
    // Below 1 the test looks at the other tail.
    const p = f < 1 ? 1 - fTail(f, dx, dy) : fTail(f, dx, dy), crit = fCrit(f < 1 ? 1 - alpha : alpha, dx, dy)
    testTable(b, 'F-Test Two-Sample for Variances', pair, [...basics(x, y), ['df', dx, dy], ['F', n(f)], ['P(F<=f) one-tail', n(p)], ['F Critical one-tail', n(crit)]])
  },

  fourier(wb, sheetId, r, b) {
    const p = area(wb, sheetId, r.input, 'Input Range'), s = wb.getSheet(p.sheetId)!, { rows, cols } = rangeSize(p.range)
    if (Math.min(rows, cols) !== 1) throw new Error('Input Range must be a single row or column.')
    const o = r.labels ? 1 : 0, count = Math.max(rows, cols) - o
    if (count < 2 || count > 4096 || (count & (count - 1)) !== 0) throw new Error(`Input Range: the number of values must be a power of 2 (2, 4, 8 ... 4096); there are ${count}.`)
    const re: number[] = [], im: number[] = []
    for (let i = o; i < count + o; i++) {
      const at = { row: p.range.start.row + (rows > 1 ? i : 0), col: p.range.start.col + (rows > 1 ? 0 : i) }, c = complex(s.getValue(at.row, at.col))
      if (!c) throw new Error(`Input Range: ${formatAddress(at)} is not a number.`)
      re.push(c[0]); im.push(c[1])
    }
    const size = Math.max(...re.map((v, i) => Math.hypot(v, im[i])), 0) * count
    fourier(re, im, r.inverse)
    const tidy = (v: number) => (Math.abs(v) < 1e-15 * size ? 0 : Number(v.toPrecision(15)))
    re.forEach((v, i) => { const a = tidy(v), c = tidy(im[i]); b.put(i, 0, c === 0 ? a : `${a === 0 ? '' : a}${c > 0 && a !== 0 ? '+' : ''}${c === 1 ? '' : c === -1 ? '-' : c}i`) })
  },

  histogram(wb, sheetId, r, b) {
    const x = series(wb, sheetId, { ...r, groupedBy: 'columns' }, r.input, 'Input Range', () => '').flatMap((s) => s.values)
    if (!x.length) throw new Error('Input Range: there is no data.')
    let bins: number[], name = 'Bin'
    if (r.input2?.trim()) {
      const s = line(wb, sheetId, r, r.input2, 'Bin Range')
      bins = [...new Set(s.values)].sort((p, q) => p - q)
      if (r.labels && s.name) name = s.name
      if (!bins.length) throw new Error('Bin Range: there are no numbers.')
    } else {
      const lo = x.reduce((p, q) => Math.min(p, q)), hi = x.reduce((p, q) => Math.max(p, q)), k = Math.max(1, Math.floor(Math.sqrt(x.length)))
      bins = hi === lo ? [lo] : Array.from({ length: k }, (_, i) => Number((lo + (i * (hi - lo)) / k).toPrecision(14)))
    }
    const freq = new Array<number>(bins.length + 1).fill(0)
    for (const v of x) { let a = 0, z = bins.length; while (a < z) { const m = (a + z) >> 1; if (v <= bins[m]) z = m; else a = m + 1 } freq[a]++ }
    const rows = freq.map((f, i) => ({ bin: i < bins.length ? bins[i] : 'More', f })), percent: CellStyle = { numberFormat: '0.00%' }, w = r.cumulative ? 3 : 2
    const table = (col: number, list: typeof rows) => {
      b.head(0, col, [name, 'Frequency', ...(r.cumulative ? ['Cumulative %'] : [])])
      let sum = 0
      list.forEach((l, i) => { sum += l.f; b.put(i + 1, col, l.bin, { alignment: { horizontal: 'right' } }).put(i + 1, col + 1, l.f); if (r.cumulative) b.put(i + 1, col + 2, sum / x.length, percent) })
      b.end(list.length, col, w)
    }
    table(0, rows)
    if (r.pareto) table(w, [...rows].sort((p, q) => q.f - p.f))
    if (r.chart) b.charts.push((ref) => {
      const c = r.pareto ? w : 0
      return { type: 'column', title: 'Histogram', xAxisTitle: name, yAxisTitle: 'Frequency', legend: 'right', row: 1, col: (r.pareto ? 2 * w : w) + 1, series: [{ name: 'Frequency', categories: ref(1, c, rows.length, c), values: ref(1, c + 1, rows.length, c + 1) }, ...(r.cumulative ? [{ name: 'Cumulative %', categories: ref(1, c, rows.length, c), values: ref(1, c + 2, rows.length, c + 2), chartType: 'line' as const, secondaryAxis: true }] : [])] }
    })
  },

  random(wb, sheetId, r, b) {
    const vars = whole(r.variables ?? 1, 'Number of Variables', 1, 1000), q = r.parameters ?? [], kind = r.distribution ?? 'uniform'
    const seed = r.seed === undefined ? Math.floor(Math.random() * 2 ** 32) : whole(r.seed, 'Random Seed', 0, 2 ** 32 - 1), next = randomSource(seed)
    const want = (i: number, what: string, ok: (v: number) => boolean = () => true) => { const v = q[i]; if (v === undefined || !Number.isFinite(v) || !ok(v)) throw new Error(`${what} is not valid.`); return v }
    const p01 = (v: number) => v >= 0 && v <= 1
    let draw: () => number
    if (kind === 'patterned') {
      const from = want(0, 'From'), to = want(1, 'To'), step = want(2, 'Step', (v) => v !== 0), each = whole(q[3] ?? 1, 'Repeating each number'), times = whole(q[4] ?? 1, 'Repeating the sequence'), k = Math.floor((to - from) / step + 1e-9) + 1
      if (!(k >= 1) || k * each * times > 1_000_000) throw new Error('The pattern has no numbers, or too many.')
      for (let i = 0; i < k * each * times; i++) for (let v = 0; v < vars; v++) b.put(i, v, Number((from + (Math.floor(i / each) % k) * step).toPrecision(14)))
      return
    }
    const count = whole(r.count, 'Number of Random Numbers', 1, 1_000_000)
    if (vars * count > 1_000_000) throw new Error('That is too many random numbers.')
    if (kind === 'uniform') { const lo = want(0, 'Between'), hi = want(1, 'And', (v) => v >= lo); draw = () => lo + next() * (hi - lo) }
    else if (kind === 'normal') { const m = want(0, 'Mean'), sd = want(1, 'Standard deviation', (v) => v >= 0); draw = () => m + sd * normInv(Math.min(1 - 1e-15, Math.max(1e-15, next()))) }
    else if (kind === 'bernoulli') { const p = want(0, 'p Value', p01); draw = () => (next() < p ? 1 : 0) }
    else if (kind === 'binomial') { const p = want(0, 'p Value', p01), k = whole(q[1], 'Number of trials', 1, 10_000); draw = () => { let t = 0; for (let i = 0; i < k; i++) if (next() < p) t++; return t } }
    else if (kind === 'poisson') {
      const l = want(0, 'Lambda', (v) => v > 0 && v <= 10_000)
      // Waiting times, summed as logarithms so that a large lambda does not run out of digits.
      draw = () => { let t = 0; for (let s = -Math.log(1 - next()); s < l; s -= Math.log(1 - next())) t++; return t }
    } else {
      const p = area(wb, sheetId, r.input2, 'Value and Probability Range'), s = wb.getSheet(p.sheetId)!, { rows, cols } = rangeSize(p.range)
      if (cols !== 2) throw new Error('Value and Probability Range must have two columns.')
      const list = Array.from({ length: rows }, (_, i) => [0, 1].map((c) => s.getValue(p.range.start.row + i, p.range.start.col + c))) as number[][]
      if (list.flat().some((v) => typeof v !== 'number') || list.some((l) => l[1] < 0)) throw new Error('Value and Probability Range must hold numbers.')
      if (Math.abs(list.reduce((t, l) => t + l[1], 0) - 1) > 1e-6) throw new Error('The probabilities must add up to 1.')
      draw = () => { let u = next(); for (const [v, w] of list) if ((u -= w) < 0) return v; return list[list.length - 1][0] }
    }
    for (let i = 0; i < count; i++) for (let v = 0; v < vars; v++) b.put(i, v, draw())
  },

  rank(wb, sheetId, r, b) {
    const list = series(wb, sheetId, r, r.input, 'Input Range', (i) => `${r.groupedBy === 'rows' ? 'Row' : 'Column'}${i + 1}`)
    list.forEach((s, i) => {
      need(s, 1)
      const x = s.values.map((v, k) => ({ v, point: k + 1 })).sort((p, q) => q.v - p.v), count = x.length, col = 4 * i
      b.head(0, col, ['Point', s.name, 'Rank', 'Percent'])
      let rank = 1
      x.forEach((e, k) => {
        if (k && x[k - 1].v !== e.v) rank = k + 1
        const ties = x.filter((o) => o.v === e.v).length
        // PERCENTRANK keeps three digits.
        const share = count < 2 ? 1 : Math.floor(((count - (rank - 1) - ties) / (count - 1)) * 1000 + 1e-9) / 1000
        b.row(k + 1, col, [e.point, e.v, rank]).put(k + 1, col + 3, share, { numberFormat: '0.00%' })
      })
      b.end(count, col, 4)
    })
  },

  regression(wb, sheetId, r, b) {
    const y = line(wb, sheetId, r, r.input, 'Input Y Range', 'Y', false)
    const shape = rangeSize(area(wb, sheetId, r.input2, 'Input X Range').range), rowsWay = shape.rows === 1 || (shape.cols === y.values.length + (r.labels ? 1 : 0) && shape.rows !== shape.cols)
    const x = series(wb, sheetId, { ...r, groupedBy: rowsWay ? 'rows' : 'columns' }, r.input2, 'Input X Range', (i) => `X Variable ${i + 1}`, false), N = y.values.length
    if (x[0].values.length !== N) throw new Error('The X and Y ranges must have the same number of observations.')
    if (N < x.length + (r.constantZero ? 1 : 2)) throw new Error('There are too few observations for so many variables.')
    const level = r.confidence ?? 95
    if (!(level > 0 && level < 100)) throw new Error('The confidence level must be between 0 and 100 percent.')
    const m = regression(y.values, x.map((s) => s.values), r.constantZero)
    if (m.dfReg < 1) throw new Error('Input X Range: the X values are all the same.')
    const total = m.ssReg + m.ssRes, r2 = total === 0 ? 1 : m.ssReg / total, ms = m.ssRes / m.dfRes, df = N - (r.constantZero ? 0 : 1), f = m.ssReg / m.dfReg / ms
    // Without a constant the ToolPak still counts one for these two numbers. Statistically doubtful, but the report is Excel's.
    const adjusted = r.constantZero ? (r2 * (N - 1) - m.dfReg) / m.dfRes : 1 - ((1 - r2) * df) / m.dfRes, pF = fTail(f, m.dfReg, m.dfRes - (r.constantZero ? 1 : 0))
    b.title(0, 0, 'SUMMARY OUTPUT').put(2, 0, 'Regression Statistics', { ...HEAD, alignment: { horizontal: 'centerContinuous' } }).put(2, 1, null, { ...HEAD, alignment: { horizontal: 'centerContinuous' } })
    ;([['Multiple R', Math.sqrt(Math.max(0, r2))], ['R Square', r2], ['Adjusted R Square', n(adjusted)], ['Standard Error', n(Math.sqrt(ms))], ['Observations', N]] as [string, CellValue][]).forEach((l, i) => b.row(3 + i, 0, l))
    b.end(7, 0, 2)
    b.title(9, 0, 'ANOVA').head(10, 0, [null, 'df', 'SS', 'MS', 'F', 'Significance F'])
    b.row(11, 0, ['Regression', m.dfReg, m.ssReg, m.ssReg / m.dfReg, n(f, NUM), n(pF, NUM)]).row(12, 0, ['Residual', m.dfRes, m.ssRes, n(ms, NUM)]).row(13, 0, ['Total', df, total]).end(13, 0, 6)
    b.head(15, 0, [null, 'Coefficients', 'Standard Error', 't Stat', 'P-value', 'Lower 95%', 'Upper 95%', `Lower ${level.toFixed(1)}%`, `Upper ${level.toFixed(1)}%`])
    const t95 = tCrit(0.025, m.dfRes), tOwn = tCrit((1 - level / 100) / 2, m.dfRes)
    ;['Intercept', ...x.map((s) => s.name)].forEach((name, i) => {
      const c = m.beta[i], se = m.se[i]
      if (i === 0 && r.constantZero) { b.row(16, 0, [name, 0, NA, NA, NA, NA, NA, NA, NA]); return }
      const t = c / se
      b.row(16 + i, 0, m.dropped[i] ? [name, 0, 0, NUM, NUM, 0, 0, 0, 0] : [name, c, n(se, NUM), n(t, NUM), n(2 * tTail(Math.abs(t), m.dfRes), NUM), n(c - t95 * se, NUM), n(c + t95 * se, NUM), n(c - tOwn * se, NUM), n(c + tOwn * se, NUM)])
    })
    b.end(16 + x.length, 0, 9)
    const top = 20 + x.length, wantsRows = r.residuals || r.standardized || r.residualPlots || r.linePlots, sd = Math.sqrt(m.ssRes / (N - 1))
    if (wantsRows) {
      const cols = ['Observation', `Predicted ${y.name}`, ...(r.residuals || r.standardized || r.residualPlots ? ['Residuals'] : []), ...(r.standardized ? ['Standard Residuals'] : [])]
      b.title(top, 0, 'RESIDUAL OUTPUT').head(top + 2, 0, cols)
      m.fitted.forEach((v, i) => b.row(top + 3 + i, 0, [i + 1, v, m.residuals[i], n(m.residuals[i] / sd)].slice(0, cols.length)))
      b.end(top + 2 + N, 0, cols.length)
    }
    if (r.normalPlot) {
      const c = wantsRows ? (r.standardized ? 5 : r.residuals || r.residualPlots ? 4 : 3) : 0
      b.title(top, c, 'PROBABILITY OUTPUT').head(top + 2, c, ['Percentile', y.name])
      ;[...y.values].sort((p, q) => p - q).forEach((v, i) => b.row(top + 3 + i, c, [(100 * (i + 0.5)) / N, v]))
      b.end(top + 2 + N, c, 2)
    }
    let k = 0
    const place = () => ({ row: 1 + 11 * k, col: 10 + 1 * k++ })
    const yRef = absoluteRef(wb, y.sheetId, y.range)
    x.forEach((s) => {
      const xValues = absoluteRef(wb, s.sheetId, s.range)
      if (r.residualPlots) { const at = place(); b.charts.push((ref) => ({ type: 'scatter', title: `${s.name}  Residual Plot`, xAxisTitle: s.name, yAxisTitle: 'Residuals', legend: 'none', ...at, series: [{ xValues, values: ref(top + 3, 2, top + 2 + N, 2) }] })) }
      if (r.linePlots) { const at = place(); b.charts.push((ref) => ({ type: 'scatter', title: `${s.name} Line Fit  Plot`, xAxisTitle: s.name, yAxisTitle: y.name, legend: 'right', ...at, series: [{ name: y.name, xValues, values: yRef }, { name: `Predicted ${y.name}`, xValues, values: ref(top + 3, 1, top + 2 + N, 1) }] })) }
    })
    if (r.normalPlot) { const at = place(), c = wantsRows ? (r.standardized ? 5 : r.residuals || r.residualPlots ? 4 : 3) : 0; b.charts.push((ref) => ({ type: 'scatter', title: 'Normal Probability Plot', xAxisTitle: 'Sample Percentile', yAxisTitle: y.name, legend: 'none', ...at, series: [{ xValues: ref(top + 3, c, top + 2 + N, c), values: ref(top + 3, c + 1, top + 2 + N, c + 1) }] })) }
  },

  sampling(wb, sheetId, r, b) {
    const x = series(wb, sheetId, { ...r, groupedBy: 'columns' }, r.input, 'Input Range', () => '').flatMap((s) => s.values)
    if (!x.length) throw new Error('Input Range: there is no data.')
    let out: number[]
    if (r.period !== undefined) {
      const k = whole(r.period, 'Period')
      if (k > x.length) throw new Error('The period is longer than the data.')
      out = x.filter((_, i) => (i + 1) % k === 0)
    } else {
      const next = randomSource(r.seed ?? Math.floor(Math.random() * 2 ** 32))
      out = Array.from({ length: whole(r.samples, 'Number of Samples', 1, 1_000_000) }, () => x[Math.floor(next() * x.length)])
    }
    out.forEach((v, i) => b.put(i, 0, v))
  },

  tPaired(wb, sheetId, r, b, alpha) {
    const pair = twoSamples(wb, sheetId, r, true), [x, y] = pair, d = r.difference ?? 0, diff = x.values.map((v, i) => v - y.values[i]), df = diff.length - 1
    testTable(b, 't-Test: Paired Two Sample for Means', pair, [...basics(x, y), ['Pearson Correlation', n(correlation(x.values, y.values))], ['Hypothesized Mean Difference', d], ['df', df], ...tLines((mean(diff) - d) / Math.sqrt(varS(diff) / diff.length), df, alpha)])
  },

  tEqual(wb, sheetId, r, b, alpha) {
    const pair = twoSamples(wb, sheetId, r), [x, y] = pair, d = r.difference ?? 0, a = x.values.length, c = y.values.length, df = a + c - 2, pooled = (squares(x.values) + squares(y.values)) / df
    testTable(b, 't-Test: Two-Sample Assuming Equal Variances', pair, [...basics(x, y), ['Pooled Variance', pooled], ['Hypothesized Mean Difference', d], ['df', df], ...tLines((mean(x.values) - mean(y.values) - d) / Math.sqrt(pooled * (1 / a + 1 / c)), df, alpha)])
  },

  tUnequal(wb, sheetId, r, b, alpha) {
    const pair = twoSamples(wb, sheetId, r), [x, y] = pair, d = r.difference ?? 0, p = varS(x.values) / x.values.length, q = varS(y.values) / y.values.length
    const df = Math.max(1, Math.round((p + q) ** 2 / (p ** 2 / (x.values.length - 1) + q ** 2 / (y.values.length - 1)) || 1))
    testTable(b, 't-Test: Two-Sample Assuming Unequal Variances', pair, [...basics(x, y), ['Hypothesized Mean Difference', d], ['df', df], ...tLines((mean(x.values) - mean(y.values) - d) / Math.sqrt(p + q), df, alpha)])
  },

  zTest(wb, sheetId, r, b, alpha) {
    const pair = twoSamples(wb, sheetId, r), [x, y] = pair, d = r.difference ?? 0, { variance1: v1, variance2: v2 } = r
    if (!(v1! > 0) || !(v2! > 0)) throw new Error('Type the known variance of both variables; they must be greater than 0.')
    const z = (mean(x.values) - mean(y.values) - d) / Math.sqrt(v1! / x.values.length + v2! / y.values.length), p = normCdf(-Math.abs(z))
    testTable(b, 'z-Test: Two Sample for Means', pair, [['Mean', mean(x.values), mean(y.values)], ['Known Variance', v1, v2], ['Observations', x.values.length, y.values.length], ['Hypothesized Mean Difference', d], ['z', z], ['P(Z<=z) one-tail', p], ['z Critical one-tail', normInv(1 - alpha)], ['P(Z<=z) two-tail', 2 * p], ['z Critical two-tail', normInv(1 - alpha / 2)]])
  }
}

/** Numbers and complex numbers as text ("3+4i"). */
function complex(v: CellValue): [number, number] | null {
  if (typeof v === 'number') return [v, 0]
  if (typeof v !== 'string') return null
  const num = '(?:\\d+\\.?\\d*|\\.\\d+)(?:[eE][+-]?\\d+)?', t = v.replace(/\s/g, ''), m = new RegExp(`^([+-]?${num}(?![\\d.]*[ij]))?(?:([+-]?)(${num})?[ij])?$`).exec(t)
  if (!m || !t) return null
  const hasI = /[ij]$/.test(t)
  return [m[1] ? Number(m[1]) : 0, hasI ? (m[2] === '-' ? -1 : 1) * (m[3] ? Number(m[3]) : 1) : 0]
}

/** References to values of the input, as the output cells need them. */
function refs(wb: Workbook, s: Series): (i: number, j?: number) => string {
  const down = s.range.end.row > s.range.start.row, cell = (i: number) => ({ row: s.range.start.row + (down ? i : 0), col: s.range.start.col + (down ? 0 : i) })
  const name = absoluteRef(wb, s.sheetId, s.range), prefix = name.slice(0, name.lastIndexOf('!') + 1)
  return (i, j) => `${prefix}${j === undefined ? formatAddress(cell(i)) : formatRange({ start: cell(i), end: cell(j) })}`
}
/** References to cells of the output itself. */
function ownRef(wb: Workbook, sheetId: string, r: AnalysisRequest): (row: number, col: number, row2?: number) => string {
  const at = r.output?.trim() ? onePlace(wb, sheetId, r.output, 'Output Range').range.start : { row: 0, col: 0 }
  return (row, col, row2) => { const a = { row: at.row + row, col: at.col + col }; return row2 === undefined ? formatAddress(a) : formatRange({ start: a, end: { row: at.row + row2, col: a.col } }) }
}
const smoothChart = (wb: Workbook, b: Block, s: Series, title: string) => {
  b.charts.push((ref) => ({ type: 'line', title, xAxisTitle: 'Data Point', yAxisTitle: 'Value', legend: 'right', row: 1, col: 3, series: [{ name: 'Actual', values: absoluteRef(wb, s.sheetId, s.range) }, { name: 'Forecast', values: ref(0, 0, s.values.length - 1, 0) }] }))
}

// ----- the command ------------------------------------------------------------------------

export class OutputInUse extends Error {}
/** Also when it comes from the document's thread, where only the text of an error survives. */
export const isOutputInUse = (e: unknown): boolean => e instanceof Error && /^The output would replace data in /.test(e.message)

/** Run a tool; returns where the result is. Throws `OutputInUse` when it would replace cells and `overwrite` is not set. */
export function runAnalysis(wb: Workbook, sheetId: string, r: AnalysisRequest, opts?: CmdOpts): { sheetId: string; range: RangeAddress } {
  const label = ANALYSIS_TOOLS.find((t) => t.id === r.tool)?.label
  if (!label) throw new Error('Choose an analysis tool.')
  const alpha = r.alpha ?? 0.05
  if (!(alpha > 0 && alpha < 1)) throw new Error('Alpha must be between 0 and 1.')
  const place = r.output?.trim() ? onePlace(wb, sheetId, r.output, 'Output Range') : null
  if (!place && r.sheetName) { const bad = validateSheetName(wb, r.sheetName); if (bad) throw new Error(bad) }
  const b = new Block()
  TOOLS[r.tool](wb, sheetId, r, b, alpha)
  const at = place?.range.start ?? { row: 0, col: 0 }
  let h = 0, w = 0
  for (const c of b.cells.values()) { h = Math.max(h, c.row); w = Math.max(w, c.col) }
  const range = { start: { ...at }, end: { row: at.row + h, col: at.col + w } }
  if (range.end.row >= 1_048_576 || range.end.col >= 16_384) throw new Error('The result does not fit on the sheet there.')
  if (place) {
    const s = wb.getSheet(place.sheetId)!
    if (!r.overwrite) for (const c of b.cells.values()) if (s.getValue(at.row + c.row, at.col + c.col) !== null || s.getCell(at.row + c.row, at.col + c.col)?.formula !== undefined) throw new OutputInUse(`The output would replace data in ${formatRange(range)}.`)
    assertWholeArrays(s, range)
  }
  let id = place?.sheetId ?? ''
  wb.transact(opts?.label ?? label, () => {
    if (!place) id = addSheet(wb, r.sheetName || reportSheetName(wb, 'Analysis', 1), wb.sheetIndex(sheetId)).id
    const out = new Report(wb, id, at)
    for (const c of b.cells.values()) out.put(c.row, c.col, c.value, c.style, c.wide)
    out.fit()
    const ref = (r1: number, c1: number, r2: number, c2: number) => absoluteRef(wb, id, { start: { row: at.row + r1, col: at.col + c1 }, end: { row: at.row + r2, col: at.col + c2 } })
    for (const make of b.charts) {
      const { row, col, ...def } = make(ref), from = { row: at.row + row, col: at.col + col }
      addChart(wb, id, { ...def, anchor: { from, to: { row: from.row + 14, col: from.col + 7 } } })
    }
  }, opts?.origin ?? 'user')
  return { sheetId: id, range }
}
