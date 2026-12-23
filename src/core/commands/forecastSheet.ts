/** Data > Forecast Sheet: a new sheet with the history, a forecast with its bounds, and a chart. */
import { rangeSize, type CellAddress, type RangeAddress } from '../model/address'
import { dateToSerial, serialToParts } from '../model/dates'
import { isDateFormat } from '../format'
import { currentRegion } from '../model/region'
import type { CellValue, ChartDef } from '../model/types'
import type { Workbook } from '../model/workbook'
import { addSheet, type CmdOpts } from './index'
import { absoluteRef } from './names'
import { addChart } from './objects'
import { onePlace } from './places'
import { Report, reportSheetName } from './report'
import { createTable } from './tables'

/** 1 average, 2 count, 3 counta, 4 max, 5 median, 6 min, 7 sum: FORECAST.ETS' numbers. */
export const FORECAST_AGGREGATES = ['Average', 'Count', 'CountA', 'Max', 'Median', 'Min', 'Sum']

export interface ForecastOptions {
  /** References to one row or column each; with or without a header cell. */
  timeline: string
  values: string
  /** The last time to forecast. Default: about a third of the history more. */
  end?: number
  /** Where the forecast begins (a time of the history: the later values are only shown). Default: the last one. */
  start?: number
  /** Between 0 and 1; null leaves the bounds out. Default 0.95. */
  confidence?: number | null
  /** Points per season, 0 none. Default: found automatically. */
  season?: number | 'auto'
  missing?: 'interpolate' | 'zeros'
  aggregate?: number
  /** Add the table of smoothing constants and error measures. */
  statistics?: boolean
  chart?: 'line' | 'column'
}

interface Points {
  names: [string, string]
  points: { t: number; v: CellValue }[]
  isDate: boolean
  formats: [string | undefined, string | undefined]
  next(t: number, n: number): number
  /** The two references without headers. */
  refs: [string, string]
  /** The timeline is in order in the sheet, without empty lines. */
  sorted: boolean
}

const cellsOf = (r: RangeAddress): CellAddress[] => {
  const out: CellAddress[] = []
  for (let row = r.start.row; row <= r.end.row; row++) for (let col = r.start.col; col <= r.end.col; col++) out.push({ row, col })
  return out
}

function readPoints(wb: Workbook, sheetId: string, timeline: string, values: string): Points {
  const a = onePlace(wb, sheetId, timeline, 'Timeline'), b = onePlace(wb, sheetId, values, 'Values')
  const sa = wb.getSheet(a.sheetId)!, sb = wb.getSheet(b.sheetId)!
  // Whole columns: to the end of the data.
  for (const [p, s] of [[a, sa], [b, sb]] as const) {
    const used = s.cells.bounds()
    p.range = { start: p.range.start, end: { row: Math.max(p.range.start.row, Math.min(p.range.end.row, used?.end.row ?? 0)), col: Math.max(p.range.start.col, Math.min(p.range.end.col, used?.end.col ?? 0)) } }
  }
  const na = rangeSize(a.range), nb = rangeSize(b.range)
  if (Math.min(na.rows, na.cols) !== 1 || Math.min(nb.rows, nb.cols) !== 1) throw new Error('The timeline and the values must each be one row or one column.')
  const ca = cellsOf(a.range), cb = cellsOf(b.range)
  if (ca.length !== cb.length) throw new Error('The timeline and the values must be the same size.')
  const names: [string, string] = ['Timeline', 'Values']
  const head = sa.getValue(ca[0].row, ca[0].col), headV = sb.getValue(cb[0].row, cb[0].col)
  if (typeof head !== 'number' && (typeof head === 'string' || typeof headV === 'string')) {
    if (head !== null) names[0] = String(head)
    if (headV !== null && typeof headV !== 'object') names[1] = String(headV)
    ca.shift(); cb.shift()
  }
  if (names[0].toLowerCase() === names[1].toLowerCase()) names[1] += ' 2'
  if (!ca.length) throw new Error('A forecast needs at least two points in time.')
  const refs: Points['refs'] = [absoluteRef(wb, a.sheetId, { start: ca[0], end: ca[ca.length - 1] }), absoluteRef(wb, b.sheetId, { start: cb[0], end: cb[cb.length - 1] })]
  const points: Points['points'] = []
  ca.forEach((c, i) => {
    const t = sa.getValue(c.row, c.col), v = sb.getValue(cb[i].row, cb[i].col)
    if (t === null && v === null) return
    if (typeof t !== 'number') throw new Error('The timeline must hold dates or numbers.')
    if (v !== null && typeof v !== 'number') throw new Error('The values must be numbers.')
    points.push({ t, v })
  })
  const sorted = points.length === ca.length && points.every((x, i) => i === 0 || points[i - 1].t <= x.t)
  points.sort((x, y) => x.t - y.t)
  const times = [...new Set(points.map((p) => p.t))]
  if (times.length < 2) throw new Error('A forecast needs at least two points in time.')
  const fmt = (s: typeof sa, c: CellAddress | undefined) => (c ? wb.styles.get(s.styleIdAt(c.row, c.col)).numberFormat : undefined)
  const formats: Points['formats'] = [fmt(sa, ca[0]), fmt(sb, cb[0])]
  const isDate = isDateFormat(formats[0])
  return { names, points, isDate, formats, refs, sorted, next: stepper(times, isDate) }
}

/** The n-th time after t: whole months when the timeline is monthly, quarterly or yearly, else the constant step. */
function stepper(times: number[], isDate: boolean): Points['next'] {
  const gaps = times.slice(1).map((t, i) => t - times[i]), step = Math.min(...gaps)
  if (times.every((t) => t >= 1 && Number.isInteger(t)) && step >= 28) {
    const d = times.map(serialToParts), last = (p: { year: number; month: number }) => serialToParts(dateToSerial(p.year, p.month + 1, 0)).day
    const same = d.every((p) => p.day === d[0].day), ends = d.every((p) => p.day === last(p))
    if (same || ends) {
      const m = d.map((p) => p.year * 12 + p.month), by = Math.min(...m.slice(1).map((v, i) => v - m[i]))
      const even = gaps.every((g) => g === step)
      if (by > 0 && (isDate || !even) && m.every((v) => (v - m[0]) % by === 0)) return (t, n) => {
        const p = serialToParts(t), month = p.year * 12 + p.month - 1 + n * by, y = Math.floor(month / 12), mo = (month % 12) + 1
        const max = last({ year: y, month: mo })
        return dateToSerial(y, mo, ends ? max : Math.min(p.day, max))
      }
    }
  }
  return (t, n) => Number((t + n * step).toPrecision(14))
}

export interface ForecastSetup {
  timeline: string
  values: string
  names: [string, string]
  /** Last time of the history, the default end, the season that was found. */
  first: number
  last: number
  end: number
  season: number
  isDate: boolean
  format?: string
  count: number
}

/** What the dialog starts with: the timeline and values in the selection or the data around it. */
export function forecastSetup(wb: Workbook, sheetId: string, selection: RangeAddress): ForecastSetup {
  const sheet = wb.getSheet(sheetId)
  if (!sheet) throw new Error('That sheet no longer exists.')
  const one = rangeSize(selection)
  const area = one.rows * one.cols === 1 ? currentRegion(sheet, selection.start) : selection
  const size = area && rangeSize(area)
  if (!area || !size || (size.cols < 2 && size.rows < 2)) throw new Error('Select a timeline (dates or numbers) and the values that belong to it, two columns or rows side by side.')
  const down = size.rows >= size.cols
  const line = (i: number): RangeAddress => (down ? { start: { row: area.start.row, col: area.start.col + i }, end: { row: area.end.row, col: area.start.col + i } } : { start: { row: area.start.row + i, col: area.start.col }, end: { row: area.start.row + i, col: area.end.col } })
  // The timeline is the line with dates, or the one whose numbers go up all the way.
  const n = Math.min(down ? size.cols : size.rows, 20)
  let time = 0
  for (let i = 0; i < n; i++) {
    const c = cellsOf(line(i))[1]
    if (c && typeof sheet.getValue(c.row, c.col) === 'number' && isDateFormat(wb.styles.get(sheet.styleIdAt(c.row, c.col)).numberFormat)) { time = i; break }
  }
  let value = -1
  for (let i = 0; i < n && value < 0; i++) if (i !== time) { const c = cellsOf(line(i))[1]; if (c && typeof sheet.getValue(c.row, c.col) === 'number') value = i }
  if (value < 0) throw new Error('Select a timeline (dates or numbers) and the values that belong to it, two columns or rows side by side.')
  return forecastFacts(wb, sheetId, absoluteRef(wb, sheetId, line(time)), absoluteRef(wb, sheetId, line(value)))
}

/** The same for references the user typed. */
export function forecastFacts(wb: Workbook, sheetId: string, timeline: string, values: string): ForecastSetup {
  const p = readPoints(wb, sheetId, timeline, values), times = [...new Set(p.points.map((x) => x.t))], last = times[times.length - 1]
  const s = wb.engine?.evaluate(`FORECAST.ETS.SEASONALITY(${p.refs[1]},${p.refs[0]})`, sheetId, { row: 0, col: 0 })
  const season = typeof s === 'number' && s > 1 ? s : 1
  return { timeline, values, names: p.names, first: times[0], last, end: p.next(last, Math.max(1, season > 1 ? season : 0, Math.ceil(times.length / 3))), season, isDate: p.isDate, count: times.length, ...(p.formats[0] ? { format: p.formats[0] } : {}) }
}

const MAX_FORECAST = 10_000

/** Check the options: where the forecast starts and ends, and the arguments its formulas share. */
function planForecast(wb: Workbook, sheetId: string, f: ForecastOptions, p: Points): { level: number | null; base: number; start: number; extra: number[]; flag: string } {
  if (!wb.engine) throw new Error('Formulas are not available.')
  const { points } = p, lastTime = points[points.length - 1].t
  const level = f.confidence === undefined ? 0.95 : f.confidence
  if (level !== null && !(level > 0 && level < 1)) throw new Error('The confidence level must be between 0% and 100%.')
  const season = f.season === undefined || f.season === 'auto' ? 1 : f.season
  if (!Number.isInteger(season) || season < 0 || season > 8760) throw new Error('The seasonality must be a whole number from 0 to 8760.')
  const how = f.aggregate ?? 1
  if (!(how >= 1 && how <= 7 && Number.isInteger(how))) throw new Error('Choose how to combine duplicates.')
  const from = f.start ?? lastTime
  // The last point of the history the forecast is made from.
  let base = -1
  points.forEach((x, i) => { if (x.t <= from + 1e-9) base = i })
  const used = new Set(points.slice(0, base + 1).map((x) => x.t)).size
  if (used < 2) throw new Error('The forecast must start after at least two points of the timeline.')
  const start = points[base].t
  const setupEnd = f.end ?? p.next(lastTime, Math.max(1, Math.ceil(new Set(points.map((x) => x.t)).size / 3)))
  if (!(setupEnd > start)) throw new Error('The forecast must end after it starts.')
  const extra: number[] = []
  for (let n = 1; ; n++) {
    const t = p.next(lastTime, n)
    if (t > setupEnd + 1e-6) break
    if (extra.push(t) > MAX_FORECAST) throw new Error('That is too many points to forecast. Choose an earlier end.')
  }
  if (!extra.length && base === points.length - 1) throw new Error('The forecast ends before the next point of the timeline.')

  const flag = `${season},${f.missing === 'zeros' ? 0 : 1}${how === 1 ? '' : `,${how}`}`
  const probe = wb.engine.evaluate(`FORECAST.ETS(${p.next(lastTime, 1)},${p.refs[1]},${p.refs[0]},${flag})`, sheetId, { row: 0, col: 0 })
  if (typeof probe !== 'number') throw new Error('No forecast can be made from these values. The timeline needs an even step, with less than a third of its points missing.')
  return { level, base, start, extra, flag }
}

/** Returns the new sheet's id. */
export function createForecastSheet(wb: Workbook, sheetId: string, f: ForecastOptions, opts?: CmdOpts): string {
  if (!wb.engine) throw new Error('Formulas are not available.')
  const p = readPoints(wb, sheetId, f.timeline, f.values)
  const { points, names } = p, { level, base, start, extra, flag } = planForecast(wb, sheetId, f, p)

  let id = ''
  wb.transact(opts?.label ?? 'Forecast sheet', () => {
    const name = wb.getSheet(sheetId)!.name
    id = addSheet(wb, reportSheetName(wb, `${name.slice(0, 20)} Forecast`), wb.sheetIndex(sheetId)).id
    const w = new Report(wb, id), n = points.length, rows = n + extra.length
    const dates = p.formats[0] ? { numberFormat: p.formats[0] } : undefined, own = p.formats[1] && p.formats[1] !== 'General' ? p.formats[1] : undefined
    const number = own ? { numberFormat: own } : undefined, bound = { numberFormat: own ?? '0.00' }
    const values = `$B$2:$B$${base + 2}`, time = `$A$2:$A$${base + 2}`
    w.row(0, 0, [names[0], names[1], `Forecast(${names[1]})`, ...(level === null ? [] : [`Lower Confidence Bound(${names[1]})`, `Upper Confidence Bound(${names[1]})`])])
    for (let i = 0; i < rows; i++) {
      const row = i + 1, t = i < n ? points[i].t : extra[i - n]
      w.put(row, 0, t, dates)
      if (i < n) w.put(row, 1, points[i].v, number)
      if (i === base) {
        // The lines meet the history at its last point.
        const v = points[i].v
        w.put(row, 2, v, number)
        if (level !== null) w.put(row, 3, v, bound).put(row, 4, v, bound)
      } else if (i > base && t > start) {
        const at = `A${row + 1}`, c = `C${row + 1}`, half = `FORECAST.ETS.CONFINT(${at},${values},${time},${level},${flag})`
        w.put(row, 2, { formula: `FORECAST.ETS(${at},${values},${time},${flag})` }, number)
        if (level !== null) w.put(row, 3, { formula: `${c}-${half}` }, bound).put(row, 4, { formula: `${c}+${half}` }, bound)
      }
    }
    const cols = level === null ? 3 : 5
    createTable(wb, id, { start: { row: 0, col: 0 }, end: { row: rows, col: cols - 1 } })
    const side = cols + 1
    if (f.statistics) {
      w.row(0, side, ['Statistic', 'Value'])
      ;['Alpha', 'Beta', 'Gamma', 'MASE', 'SMAPE', 'MAE', 'RMSE'].forEach((x, i) => w.put(i + 1, side, x).put(i + 1, side + 1, { formula: `FORECAST.ETS.STAT(${values},${time},${i + 1},${flag})` }, { numberFormat: '#,##0.00' }))
      createTable(wb, id, { start: { row: 0, col: side }, end: { row: 7, col: side + 1 } })
    }
    w.fit()
    const ref = (c: number) => absoluteRef(wb, id, { start: { row: 1, col: c }, end: { row: rows, col: c } })
    const bounds = level === null ? [] : [3, 4]
    const chart: Omit<ChartDef, 'id'> = {
      type: f.chart ?? 'line',
      series: [1, 2, ...bounds].map((c) => ({ name: [names[1], `Forecast(${names[1]})`, `Lower Confidence Bound(${names[1]})`, `Upper Confidence Bound(${names[1]})`][c - 1], values: ref(c), categories: ref(0), color: ['#156082', '#E97132', '#F2AA84', '#F2AA84'][c - 1], ...(f.chart === 'column' && c > 2 ? { chartType: 'line' as const } : {}) })),
      title: '', legend: 'bottom',
      anchor: { from: { row: f.statistics ? 9 : 1, col: side }, to: { row: f.statistics ? 29 : 21, col: side + 9 } }
    }
    addChart(wb, id, chart)
  }, opts?.origin ?? 'user')
  return id
}

export interface ForecastPreview { times: number[]; values: (number | null)[]; forecast: (number | null)[]; lower: (number | null)[]; upper: (number | null)[] }

/** The lines of the dialog's little chart; a long history shows its last part. Throws what the sheet would not be made for. */
export function forecastPreview(wb: Workbook, sheetId: string, f: ForecastOptions): ForecastPreview {
  const p = readPoints(wb, sheetId, f.timeline, f.values), plan = planForecast(wb, sheetId, f, p)
  const sorted = p.sorted && plan.base < p.points.length - 1, at = (text: string) => { const r = onePlace(wb, sheetId, text).range, long = r.end.row > r.start.row; return long ? { start: r.start, end: { row: r.start.row + plan.base, col: r.end.col } } : { start: r.start, end: { row: r.end.row, col: r.start.col + plan.base } } }
  const part = (text: string) => { const s = onePlace(wb, sheetId, text); return absoluteRef(wb, s.sheetId, at(text)) }
  const [time, vals] = sorted ? [part(p.refs[0]), part(p.refs[1])] : p.refs
  const all = [...p.points.slice(plan.base + 1).map((x) => x.t), ...plan.extra].slice(0, 120)
  const ask = (fn: string): (number | null)[] => {
    const r = wb.engine!.evaluate(fn, sheetId, { row: 0, col: 0 })
    return (Array.isArray(r) ? r.flat() : [r]).map((v) => (typeof v === 'number' ? v : null))
  }
  const target = `{${all.join(';')}}`, mid = ask(`FORECAST.ETS(${target},${vals},${time},${plan.flag})`)
  const half = plan.level === null ? [] : ask(`FORECAST.ETS.CONFINT(${target},${vals},${time},${plan.level},${plan.flag})`)
  const history = p.points.slice(Math.max(0, plan.base - 200), plan.base + 1), later = p.points.slice(plan.base + 1), v0 = history[history.length - 1]?.v
  const out: ForecastPreview = { times: [], values: [], forecast: [], lower: [], upper: [] }
  const join = typeof v0 === 'number' ? v0 : null
  history.forEach((h, i) => { const last = i === history.length - 1; out.times.push(h.t); out.values.push(typeof h.v === 'number' ? h.v : null); out.forecast.push(last ? join : null); out.lower.push(last && plan.level !== null ? join : null); out.upper.push(last && plan.level !== null ? join : null) })
  all.forEach((t, i) => { const m = mid[i] ?? null, h = half[i] ?? null, v = later[i]?.v; out.times.push(t); out.values.push(typeof v === 'number' ? v : null); out.forecast.push(m); out.lower.push(m !== null && h !== null ? m - h : null); out.upper.push(m !== null && h !== null ? m + h : null) })
  return out
}
