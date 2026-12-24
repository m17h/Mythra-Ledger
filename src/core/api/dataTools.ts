/** Claude's tools for cleaning data, sparklines, page setup and sheet view: thin wrappers over the app's commands. */
import type { z } from 'zod'
import * as cmd from '../commands'
import { replacePrintSettings } from '../commands/print'
import { addSparklines, clearSparklines, groupsInRanges, sheetSparklines, updateSparklineGroups } from '../commands/sparklines'
import { colToLetters, formatAddress, formatRange, MAX_COLS, MAX_ROWS, parseRange, quoteSheetName, type RangeAddress } from '../model/address'
import { inRegion, regionOf, validTag } from '../locale/region'
import { dataRegionOf, guessHeader } from '../model/region'
import type { Sheet } from '../model/sheet'
import { tableAt, tableAutoFilter } from '../model/tables'
import type { PrintSettings, SparklineGroup } from '../model/types'
import { DEFAULT_MARGINS, PAPERS, paperCode } from '../print/paper'
import { pageSettings, sparklineLook, type dataRegistry } from './dataSchemas'
import { index, need, sheetFor, target, type ToolContext, type ToolResult } from './index'

const opts = { origin: 'claude' as const }
type Args<K extends keyof typeof dataRegistry> = ReturnType<(typeof dataRegistry)[K]['schema']['parse']>

export function cleanDataTool(ctx: ToolContext, a: Args<'clean_data'>): ToolResult {
  const wb = ctx.wb, { s, r } = target(ctx, a.range, a.sheet)
  if (a.action === 'flash_fill') {
    const done = cmd.flashFill(wb, s.id, r.start, opts)
    return { message: `Filled ${done.filled.length} cells`, sheet: s.name, range: done.range && formatRange(done.range) }
  }
  if (a.action === 'text_to_columns') {
    const used = s.usedRange(), rows = used ? { start: { row: Math.max(r.start.row, used.start.row), col: r.start.col }, end: { row: Math.min(r.end.row, used.end.row), col: r.end.col } } : r
    if (rows.start.row > rows.end.row) throw new Error('There is no text in this range.')
    if (a.region !== undefined && !validTag(a.region)) throw new Error(`Unknown region: ${a.region}. Give a language tag such as de-DE.`)
    const done = inRegion(regionOf(a.region ?? 'en-US'), () => cmd.splitColumn(wb, s.id, rows, a.delimiter, opts))
    return { message: `Split into ${done.columns} column(s) at ${JSON.stringify(done.delimiter)}`, sheet: s.name }
  }
  const table = tableAt(s, r.start.row, r.start.col) ?? undefined
  const region = table ? tableAutoFilter(table).range : dataRegionOf(s, { active: r.start, ranges: [r] })
  const used = s.usedRange()
  if (!region || !used || region.start.row > used.end.row || region.start.col > used.end.col) throw new Error('There is no data in this range.')
  const columns = a.columns?.map((c) => { const i = index(c, 'col'); if (i < region.start.col || i > region.end.col) throw new Error(`Column ${c} is outside ${formatRange(region)}.`); return i })
  const done = cmd.removeDuplicateRows(wb, s.id, region, { header: table ? table.headerRow : (a.hasHeader ?? guessHeader(wb, s, region)), columns, table }, opts)
  return { message: done.removed ? `Removed ${done.removed} duplicate row(s); ${done.kept} remain` : 'No duplicate values found.', sheet: s.name, range: formatRange(region) }
}

export function sparklineTool(ctx: ToolContext, a: Args<'sparkline'>): ToolResult {
  const wb = ctx.wb
  const at = a.range === undefined ? undefined : target(ctx, a.range, a.sheet), s = at?.s ?? sheetFor(ctx, a.sheet)
  if (a.action === 'list') {
    const groups = at ? groupsInRanges(s, [at.r]) : sheetSparklines(s)
    return { sheet: s.name, items: groups.slice(0, 200).map(({ id, sparklines, ...g }) => { void id; return { ...g, cells: sparklines.slice(0, 200).map((x) => ({ cell: formatAddress(x.location), data: x.source })), count: sparklines.length } }) }
  }
  const { r } = need(at, 'range'), done = { sheet: s.name, range: formatRange(r) }
  if (a.action === 'clear') {
    if (!groupsInRanges(s, [r]).length) throw new Error('There are no sparklines in this range.')
    clearSparklines(wb, s.id, r, false, opts)
    return { message: 'Cleared sparklines', ...done }
  }
  const look = sparklineLook.parse(Object.fromEntries(Object.entries(a.look ?? {}).filter(([, v]) => v !== null))) as Partial<SparklineGroup>
  for (const [k, v] of Object.entries(a.look ?? {})) if (v === null) Object.assign(look, { [k]: undefined })
  if (a.action === 'add') {
    const src = target(ctx, need(a.data, 'data'), a.data!.includes('!') ? undefined : s.name)
    const id = addSparklines(wb, s.id, a.type ?? 'line', `${quoteSheetName(src.s.name)}!${formatRange(src.r)}`, r, opts)
    if (Object.keys(look).length) updateSparklineGroups(wb, s.id, [id], look, opts)
    return { message: 'Added sparklines', ...done }
  }
  const groups = groupsInRanges(s, [r])
  if (!groups.length) throw new Error('There are no sparklines in this range.')
  updateSparklineGroups(wb, s.id, groups.map((g) => g.id), { ...look, ...(a.type ? { type: a.type } : {}) }, opts)
  return { message: `Changed ${groups.length} sparkline group(s)`, ...done }
}

const lines = (from: number, to: number, axis: 'row' | 'col') => (axis === 'row' ? `${from + 1}:${to + 1}` : `${colToLetters(from)}:${colToLetters(to)}`)
/** The page setup in the words of the tool. */
export function shownPageSetup(p: PrintSettings | undefined): Record<string, unknown> {
  if (!p) return {}
  const { paperSize, printArea, extraPrintAreas, printTitlesRows, printTitlesCols, rowBreaks, colBreaks, hfAlignWithMargins, hfScaleWithDoc, ...rest } = p
  const code = paperSize === undefined ? undefined : paperCode(paperSize)
  return {
    ...rest,
    ...(code === undefined ? {} : { paper: PAPERS.find((x) => x.code === code)?.name ?? String(code) }),
    ...(printArea ? { printArea: [printArea, ...(extraPrintAreas ?? [])].map(formatRange).join(',') } : {}),
    ...(printTitlesRows ? { titleRows: lines(...printTitlesRows, 'row') } : {}), ...(printTitlesCols ? { titleColumns: lines(...printTitlesCols, 'col') } : {}),
    ...(rowBreaks?.length ? { rowBreaks: rowBreaks.map((r) => r + 1) } : {}), ...(colBreaks?.length ? { columnBreaks: colBreaks.map(colToLetters) } : {}),
    ...(hfAlignWithMargins === undefined ? {} : { alignWithMargins: hfAlignWithMargins }), ...(hfScaleWithDoc === undefined ? {} : { scaleWithDocument: hfScaleWithDoc })
  }
}

export function pageSetupTool(ctx: ToolContext, a: Args<'page_setup'>): ToolResult {
  const s = sheetFor(ctx, a.sheet)
  if (a.action === 'get') return { sheet: s.name, ...shownPageSetup(s.props.print) }
  const raw = need(a.data, 'data'), gone = Object.keys(raw).filter((k) => raw[k] === null)
  for (const k of gone) if (!(k in pageSettings.shape)) throw new Error(`Unknown setting: ${k}`)
  const d = pageSettings.partial().parse(Object.fromEntries(Object.entries(raw).filter(([, v]) => v !== null)))
  if (!gone.length && !Object.keys(d).length) throw new Error('data has no settings.')
  const next: PrintSettings = { ...s.props.print }, off = (k: string) => gone.includes(k)
  const { paper, margins, printArea, titleRows, titleColumns, rowBreaks, columnBreaks, alignWithMargins, scaleWithDocument, ...plain } = d
  Object.assign(next, plain)
  for (const k of gone) if (k in next) delete (next as Record<string, unknown>)[k]
  if (paper !== undefined) next.paperSize = String(paperNamed(paper)); else if (off('paper')) delete next.paperSize
  if (margins) next.margins = { ...DEFAULT_MARGINS, ...next.margins, ...margins }
  if (printArea !== undefined) { const [first, ...more] = printArea.split(',').map((x) => onSheet(ctx, s, x)); next.printArea = first; next.extraPrintAreas = more.length ? more : undefined } else if (off('printArea')) { delete next.printArea; delete next.extraPrintAreas }
  if (titleRows !== undefined) next.printTitlesRows = band(titleRows, 'row'); else if (off('titleRows')) delete next.printTitlesRows
  if (titleColumns !== undefined) next.printTitlesCols = band(titleColumns, 'col'); else if (off('titleColumns')) delete next.printTitlesCols
  if (rowBreaks) next.rowBreaks = [...new Set(rowBreaks.map((r) => r - 1))].sort((x, y) => x - y); else if (off('rowBreaks')) delete next.rowBreaks
  if (columnBreaks) next.colBreaks = [...new Set(columnBreaks.map((c) => index(c, 'col')))].filter((c) => c > 0).sort((x, y) => x - y); else if (off('columnBreaks')) delete next.colBreaks
  if (alignWithMargins !== undefined) next.hfAlignWithMargins = alignWithMargins ? undefined : false
  if (scaleWithDocument !== undefined) next.hfScaleWithDoc = scaleWithDocument ? undefined : false
  // A size in percent and a number of pages exclude each other, as in the Page Setup dialog.
  if (plain.scale !== undefined && plain.fitToWidth === undefined && plain.fitToHeight === undefined) { delete next.fitToWidth; delete next.fitToHeight }
  if ((plain.fitToWidth !== undefined || plain.fitToHeight !== undefined) && plain.scale === undefined) delete next.scale
  replacePrintSettings(ctx.wb, s.id, next, opts)
  return { message: 'Changed the page setup', sheet: s.name, ...shownPageSetup(s.props.print) }
}

function onSheet(ctx: ToolContext, s: Sheet, text: string): RangeAddress {
  const t = target(ctx, text.trim(), text.includes('!') ? undefined : s.name)
  if (t.s.id !== s.id) throw new Error('The print area must be on the same sheet.')
  return t.r
}
function band(text: string, axis: 'row' | 'col'): [number, number] {
  const r = parseRange(text.includes(':') ? text : `${text}:${text}`)
  const whole = r && (axis === 'row' ? r.start.col === 0 && r.end.col === MAX_COLS - 1 : r.start.row === 0 && r.end.row === MAX_ROWS - 1)
  if (!whole) throw new Error(`${text}: use ${axis === 'row' ? 'rows such as 1:2' : 'columns such as A:B'}.`)
  return [r.start[axis], r.end[axis]]
}
function paperNamed(name: string): number {
  const t = name.trim().toLowerCase(), hit = PAPERS.find((p) => p.name.toLowerCase() === t || String(p.code) === t)
  if (!hit) throw new Error(`Unknown paper: ${name}. Available: ${PAPERS.map((p) => p.name).join(', ')}`)
  return hit.code
}
