/** Claude's chart tool: a thin wrapper over the commands the ribbon and the Format pane use. */
import { addChart, deleteObjects, updateChart } from '../commands/objects'
import { addChartSheet, moveChart, PIVOT_CHART_TYPES_REFUSED, pivotChartDef, uniqueChartSheetName } from '../commands/charts'
import type { Anchor } from '../charts/anchor'
import { tidy } from '../charts/edit'
import { chartDataRange, chartFromRange, DEFAULT_CHART_H, DEFAULT_CHART_W } from '../charts/fromRange'
import { isNameRef } from '../charts/refs'
import { defaultVariant, variantById, variantPatch, type ChartVariant } from '../charts/variants'
import { MAX_COLS, MAX_ROWS, parseSheetRange, type RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { ChartDef, ChartSeries } from '../model/types'
import type { Workbook } from '../model/workbook'
import { CHART_HELP, chartSchema, type chartRegistry } from './chartSchemas'
import { need, sheetFor, target, type ToolContext, type ToolResult } from './index'

const opts = { origin: 'claude' as const }
type Args = ReturnType<typeof chartRegistry.chart.schema.parse>
type Json = Record<string, unknown>
const isObject = (v: unknown): v is Json => !!v && typeof v === 'object' && !Array.isArray(v)

/** `patch` over `base`: objects merge, null removes, everything else replaces. */
function merge(base: unknown, patch: Json): Json {
  const out: Json = isObject(base) ? { ...base } : {}
  for (const [k, v] of Object.entries(patch)) {
    if (v === null) delete out[k]
    else out[k] = isObject(v) && k !== 'gradient' ? merge(out[k], v) : v
  }
  // One colour (or none) in place of a gradient.
  if (typeof patch.color === 'string' || patch.none === true) {
    if (!patch.gradient) delete out.gradient
    for (const k of ['fill', 'line']) if (isObject(out[k]) && !(isObject(patch[k]) && patch[k].gradient)) { const { gradient: _g, ...rest } = out[k]; void _g; out[k] = rest }
  }
  return out
}
/** Series given with an index change that series; without one the list replaces all of them. */
function mergeSeries(was: ChartSeries[], given: unknown): unknown {
  if (!Array.isArray(given) || !given.some((s) => isObject(s) && 'index' in s)) return given
  const out: unknown[] = [...was]
  for (const s of given) {
    if (!isObject(s) || typeof s.index !== 'number' || !was[s.index]) throw new Error(`data.series entries with index need an existing series (0 to ${was.length - 1}); do not mix them with new ones.`)
    const { index, ...rest } = s
    out[index as number] = merge(was[index as number], rest)
  }
  return out
}

const plain = (ref: string) => ref.trim().replace(/^=/, '')
function checkRef(wb: Workbook, ref: string, what: string): string {
  const t = plain(ref), p = parseSheetRange(t)
  if (p ? p.sheet && !wb.getSheetByName(p.sheet) : false) throw new Error(`${what}: sheet "${p!.sheet}" does not exist.`)
  if (!p && !/^[{(]/.test(t) && !/\(.*\)$/s.test(t) && !wb.names.some((n) => n.name.toLowerCase() === t.split('!').pop()!.toLowerCase())) throw new Error(`${what} is not a range: ${ref}. Use e.g. "Sheet1!$B$2:$B$10", a defined name or constants {1,2,3}.`)
  return t
}
const at = (o: unknown, path: readonly PropertyKey[]): unknown => path.reduce<unknown>((v, k) => (v as Record<PropertyKey, unknown> | undefined)?.[k], o)
/**
 * Checked and with its references as they are stored. `was`: the chart before; what it already said
 * (a file may go past the limits here) is not held against the change.
 */
function checked(wb: Workbook, input: Json, was?: ChartDef): Omit<ChartDef, 'id'> {
  const { id: _id, z: _z, ...rest } = input
  void _id; void _z
  const read = chartSchema.safeParse(rest)
  if (!read.success && !(was && read.error.issues.every((e) => e.code !== 'unrecognized_keys' && at(rest, e.path) !== undefined && at(rest, e.path) === at(was, e.path)))) throw read.error
  const def = read.success ? read.data : (rest as unknown as Omit<ChartDef, 'id'>)
  if (!def.pivot && !def.series.length) throw new Error('A chart needs at least one series.')
  if (def.type === 'combo') for (const s of def.series) if (s.chartType && !['column', 'line', 'area', 'bar', 'scatter'].includes(s.chartType)) throw new Error(`A combo chart cannot have a series of type ${s.chartType}.`)
  const series = def.pivot ? def.series : def.series.map((s, i): ChartSeries => {
    const field = (x: string) => `data.series[${i}].${x}`
    const cells = (k: 'categories' | 'xValues' | 'sizes') => (s[k] ? { [k]: checkRef(wb, s[k], field(k)) } : {})
    return {
      ...s, values: checkRef(wb, s.values, field('values')), ...cells('categories'), ...cells('xValues'), ...cells('sizes'), ...(s.name?.startsWith('=') ? { name: plain(s.name) } : {}),
      ...(s.labels && s.labels.cells ? { labels: { ...s.labels, cells: checkRef(wb, s.labels.cells, field('labels.cells')) } } : {})
    }
  })
  return { ...def, ...(def.titleRef ? { titleRef: checkRef(wb, def.titleRef, 'data.titleRef') } : {}), series }
}

export function chartTool(ctx: ToolContext, a: Args): ToolResult {
  const wb = ctx.wb
  if (a.action === 'help') return CHART_HELP
  const s = sheetFor(ctx, a.sheet)
  if (a.action === 'list') return { items: s.props.charts, ...(s.props.chartSheet ? { chartSheet: true } : {}) }
  const variant = a.variant === undefined ? undefined : variantById(a.variant)
  if (a.variant !== undefined && !variant) throw new Error(`Unknown variant: ${a.variant}. Use action help for the list.`)
  if (a.pivot !== undefined && a.action !== 'add') throw new Error('pivot is for action add.')

  if (a.action === 'add') {
    const own = a.newSheet !== undefined
    const def = checked(wb, { ...create(ctx, a, s, variant), anchor: { from: { row: 0, col: 0 }, to: { row: 1, col: 1 } } })
    if (own) {
      const { anchor: _at, ...rest } = def
      void _at
      const made = addChartSheet(wb, rest, { ...(a.newSheet ? { name: a.newSheet } : {}), before: s.id }, opts)
      return { message: 'add: chart', id: made.id, sheet: wb.getSheet(made.sheetId)!.name }
    }
    const given = (a.data as { anchor?: Anchor } | undefined)?.anchor
    const anchor = given ? chartSchema.shape.anchor.parse(given) : place(ctx, a, s, beside(ctx, a, def, s))
    return { message: 'add: chart', id: addChart(wb, s.id, { ...def, anchor }, opts), sheet: s.name }
  }

  const key = need(a.id, 'id'), chart = s.props.charts.find((c) => c.id === key) ?? s.props.charts.find((c) => c.name?.toLowerCase() === key.toLowerCase())
  if (!chart) throw new Error('chart id not found.')
  if (a.action === 'remove') {
    if (s.props.chartSheet) throw new Error('This chart is a sheet of its own. Delete the sheet with sheet_operation.')
    deleteObjects(wb, s.id, [chart.id], opts)
    return { message: 'Removed chart' }
  }
  if (a.action === 'move') {
    if ((a.toSheet === undefined) === (a.newSheet === undefined)) throw new Error('Give toSheet or newSheet.')
    const to = a.toSheet === undefined ? undefined : sheetFor(ctx, a.toSheet)
    const made = moveChart(wb, s.id, chart.id, to ? { sheetId: to.id, anchor: place(ctx, a, to, null, s.props.chartSheet ? undefined : chart.anchor) } : { newSheet: a.newSheet || uniqueChartSheetName(wb) }, opts)
    return { message: 'move: chart', id: made.id, sheet: wb.getSheet(made.sheetId)!.name }
  }

  let next: Json = { ...chart }
  if (a.dataRange) {
    if (chart.pivot) throw new Error('The data of a PivotChart comes from its PivotTable.')
    const { s: src, r } = target(ctx, a.dataRange)
    const fresh = chartFromRange(wb, src, r, plainType(variant?.type ?? chart.type), layoutOf(a)).series
    next.series = fresh.map((x, i) => { const { name: _n, values: _v, categories: _c, xValues: _x, sizes: _z, points: _p, ...looks } = chart.series[i] ?? { values: '' }; void _n; void _v; void _c; void _x; void _z; void _p; return { ...looks, ...x } })
  }
  if (variant) next = { ...next, ...variantPatch(variant, next as unknown as ChartDef) }
  if (a.data) {
    const { series, type, ...rest } = a.data
    if (chart.pivot && Array.isArray(series) && series.some((x) => !isObject(x) || !('index' in x) || 'values' in x || 'categories' in x)) throw new Error('The series of a PivotChart come from its PivotTable; entries with index can format them.')
    if (type !== undefined && type !== next.type) {
      const t = chartSchema.shape.type.parse(type)
      next = { ...next, ...variantPatch(typeVariant(t), next as unknown as ChartDef) }
    }
    next = merge(next, rest)
    if (series !== undefined) next.series = mergeSeries(next.series as ChartSeries[], series)
  }
  if (a.at !== undefined || a.width !== undefined || a.height !== undefined) next.anchor = place(ctx, a, s, null, chart.anchor)
  const def = checked(wb, clean(next), chart)
  if (def.pivot && PIVOT_CHART_TYPES_REFUSED.has(def.type)) throw new Error('This chart type cannot show a PivotTable. Choose a column, bar, line, area, pie, doughnut, radar or combo chart.')
  // Fields that are gone have to be named to be taken away.
  const gone = Object.fromEntries(Object.keys(chart).filter((k) => k !== 'id' && k !== 'z' && !(k in def)).map((k) => [k, undefined]))
  updateChart(wb, s.id, chart.id, { ...gone, ...def }, opts)
  return { message: 'update: chart', id: chart.id, sheet: s.name }
}

const clean = (def: Json): Json => Object.fromEntries(Object.entries(def).filter(([k, v]) => v !== undefined && !(k !== 'series' && isObject(v) && tidy(v) === undefined && !KEEP_EMPTY.has(k))))
/** An empty object here means "there is one, as usual". */
const KEEP_EMPTY = new Set(['dropLines', 'highLowLines', 'upDownBars', 'dataTable'])
const typeVariant = (t: ChartDef['type']): ChartVariant => { if (t === 'map') throw new Error('Map charts cannot be made here: they only come from files, and are shown as their title and data.'); return defaultVariant(t) }
const plainType = (t: ChartDef['type']): ChartDef['type'] => (t === 'combo' ? 'column' : t)
const layoutOf = (a: Args) => (a.seriesIn ? { byColumns: a.seriesIn === 'columns' } : {})

/** A new chart from what was given, without its place. */
function create(ctx: ToolContext, a: Args, s: Sheet, variant: ChartVariant | undefined): Json {
  const wb = ctx.wb, { series, type, ...rest } = a.data ?? {}
  delete (rest as Json).anchor
  const wanted = variant ?? (type === undefined ? undefined : typeVariant(chartSchema.shape.type.parse(type)))
  let base: Json
  if (a.pivot !== undefined) {
    if (a.dataRange || series) throw new Error('A PivotChart takes its data from the PivotTable: leave out dataRange and data.series.')
    const home = wb.sheets.flatMap((x) => (x.props.pivots ?? []).map((p) => ({ sheetId: x.id, p }))).find(({ p }) => p.id === a.pivot || p.name.toLowerCase() === a.pivot!.toLowerCase())
    if (!home) throw new Error(`PivotTable not found: ${a.pivot}. Use pivot_table with action list.`)
    base = pivotChartDef(wb, home.sheetId, home.p.id, { type: wanted?.type, ...(variant ? { variant: variant.id } : {}) }) as unknown as Json
  } else if (a.dataRange) {
    if (series) throw new Error('Give dataRange or data.series, not both.')
    const { s: src, r } = target(ctx, a.dataRange, parseSheetRange(a.dataRange)?.sheet ? undefined : s.name)
    const def = chartFromRange(wb, src, r, wanted && plainType(wanted.type), layoutOf(a))
    if (!def.series.length) throw new Error('That range has no data to plot.')
    base = { ...def, ...(wanted ? variantPatch(wanted, def) : {}) }
  } else {
    if (!Array.isArray(series)) throw new Error('Give dataRange, pivot or data.series.')
    const list = series as ChartSeries[]
    base = { type: wanted?.type ?? 'column', series: list, ...(variant ? variantPatch(variant, { type: 'column', series: list }) : {}) }
    // A type per series as given wins over the one of the subtype.
    if (base.type === 'combo') base.series = (base.series as ChartSeries[]).map((x, i) => ({ ...x, ...(list[i].chartType ? { chartType: list[i].chartType } : {}), ...(list[i].secondaryAxis !== undefined ? { secondaryAxis: list[i].secondaryAxis } : {}) }))
  }
  return clean(merge(base, rest))
}

/** Where a new chart goes when nobody says: right of its data, below other charts there. */
function beside(ctx: ToolContext, a: Args, def: Pick<ChartDef, 'series'>, s: Sheet): { row: number; col: number } | null {
  let r: RangeAddress | undefined
  if (a.pivot !== undefined) r = s.props.pivots?.find((p) => p.id === a.pivot || p.name.toLowerCase() === a.pivot!.toLowerCase())?.output ?? undefined
  else {
    const block = chartDataRange(def as ChartDef)
    if (block && (block.sheet ? ctx.wb.getSheetByName(block.sheet)?.id === s.id : true)) r = block.range
  }
  if (!r) return null
  const col = r.end.col + 2
  let row = r.start.row
  for (const c of [...s.props.charts].sort((x, y) => x.anchor.from.row - y.anchor.from.row)) if (c.anchor.from.col <= col + 6 && c.anchor.to.col >= col && c.anchor.from.row <= row + 14 && c.anchor.to.row >= row) row = c.anchor.to.row + 2
  return { row, col }
}

/** `px` pixels on from pixel `d` of line `i`; lines are columns or rows with their sizes. */
function step(size: (i: number) => number, i: number, d: number, px: number, max: number): [line: number, offset: number] {
  let rest = d + px
  while (i < max - 1 && rest >= size(i)) rest -= size(i++)
  return [i, Math.round(Math.min(rest, size(i)) * 100) / 100]
}
function span(size: (i: number) => number, a: number, da: number, b: number, db: number): number {
  let px = db - da
  for (let i = a; i < b; i++) px += size(i)
  return Math.max(1, px)
}

/** The anchor for `at`, width and height; what is not given stays as it was, or as new charts are. */
function place(ctx: ToolContext, a: Args, s: Sheet, near: { row: number; col: number } | null, was?: Anchor): Anchor {
  const cols = (i: number) => s.colWidth(i), rows = (i: number) => s.rowHeight(i)
  const start = a.at !== undefined ? { ...target(ctx, a.at, s.name).r.start, dx: 0, dy: 0 } : { dx: 0, dy: 0, ...(was?.from ?? near ?? { row: 1, col: 1 }) }
  const w = a.width ?? (was ? span(cols, was.from.col, was.from.dx ?? 0, was.to.col, was.to.dx ?? 0) : DEFAULT_CHART_W)
  const h = a.height ?? (was ? span(rows, was.from.row, was.from.dy ?? 0, was.to.row, was.to.dy ?? 0) : DEFAULT_CHART_H)
  const [col, dx] = step(cols, start.col, start.dx, w, MAX_COLS), [row, dy] = step(rows, start.row, start.dy, h, MAX_ROWS)
  return { from: { row: start.row, col: start.col, dx: start.dx, dy: start.dy }, to: { row, col, dx, dy } }
}
