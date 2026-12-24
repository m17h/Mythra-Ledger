/** Claude's auditing, Go To Special, Paste Special, sort and advanced-filter tools: thin wrappers over the same commands the app uses. */
import type { z } from 'zod'
import * as cmd from '../commands'
import { colToLetters, formatAddress, formatRange, parseAddress, quoteSheetName, rangeSize, type CellAddress, type RangeAddress } from '../model/address'
import { formatCellValue } from '../format'
import type { SortKey } from '../model/types'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'
import { formulaText } from './protectionTool'
import { index, need, sheetFor, target, type ToolContext, type ToolResult } from './index'
import type { auditRegistry, filterColumns, sortKeys } from './auditSchemas'

const opts = { origin: 'claude' as const }
type Args<K extends keyof typeof auditRegistry> = ReturnType<(typeof auditRegistry)[K]['schema']['parse']>
/** Areas listed in an answer; the count tells about the rest. */
const LIST = 200

function cellOf(ctx: ToolContext, s: Sheet, text?: string): CellAddress {
  if (text === undefined) return ctx.selection.active
  const at = parseAddress(text.replace(/\$/g, ''))
  if (!at) throw new Error(`Invalid cell address: ${text}`)
  return at
}
const place = (ctx: ToolContext, sheetId: string, r: RangeAddress) => `${quoteSheetName(ctx.wb.getSheet(sheetId)?.name ?? '?')}!${formatRange(r)}`


export function traceTool(ctx: ToolContext, a: Args<'trace_formula'>): ToolResult {
  const wb = ctx.wb
  const s = sheetFor(ctx, a.sheet)
  const one = (c: { sheetId: string; row: number; col: number }) => place(ctx, c.sheetId, { start: c, end: c })
  if (a.direction === 'circular') {
    const cells = cmd.circularCells(wb, s.id)
    return { count: cells.length, cells: cells.slice(0, LIST).map((c) => ({ cell: one(c), formula: formulaText(wb, wb.getSheet(c.sheetId), c.row, c.col) })), iterative: !!wb.props.iterativeCalc?.enabled }
  }
  const at = cellOf(ctx, s, a.cell)
  const t = a.direction === 'error' ? { arrows: cmd.traceError(wb, s.id, at), more: false } : cmd.traceArrows(wb, s.id, at, a.direction, a.levels, true)
  const formula = formulaText(wb, s, at.row, at.col)
  return {
    cell: one({ sheetId: s.id, ...at }), formula, count: t.arrows.length,
    links: t.arrows.slice(0, LIST).map((x) => ({ from: place(ctx, x.from.sheetId, x.from.range), to: one(x.to), level: x.level, ...(x.error ? { error: true } : {}) })),
    ...(t.more || t.arrows.length > LIST ? { truncated: true } : {})
  }
}

export function errorsTool(ctx: ToolContext, a: Args<'check_errors'>): ToolResult {
  const wb = ctx.wb
  const at = a.range ? target(ctx, a.range, a.sheet) : undefined
  const s = at?.s ?? sheetFor(ctx, a.sheet)
  const checks = a.checks
  if (a.action === 'list') {
    const rules = checks && Object.fromEntries(cmd.ERROR_CHECKS.map(([c]) => [c, checks.includes(c)]))
    const { items, more } = cmd.listErrors(wb, s, rules, a.limit, at?.r)
    return {
      sheet: s.name, count: items.length, ...(more ? { truncated: true } : {}),
      items: items.map((e) => {
        const c = s.getCell(e.row, e.col)
        return { cell: formatAddress(e), check: e.check, title: cmd.checkTitle(s, e.row, e.col, e.check), value: formatCellValue(s.getValue(e.row, e.col), undefined).text, ...(c?.formula !== undefined ? { formula: formulaText(wb, s, e.row, e.col) } : {}), fixes: cmd.errorFixes(wb, s, e.row, e.col, e.check).map((f) => f.fix) }
      })
    }
  }
  const r = need(at, 'range').r
  if (a.action === 'fix') {
    const fixed = cmd.fixErrors(wb, s.id, [r], need(a.fix, 'fix'), opts)
    if (!fixed) throw new Error('Nothing in this range needs that fix. Use action "list".')
    return { message: `Fixed ${fixed} cell(s)`, sheet: s.name, range: formatRange(r) }
  }
  for (const c of need(checks, 'checks')) cmd.ignoreErrors(wb, s.id, [r], c, opts)
  return { message: 'These checks are ignored for the range', sheet: s.name, range: formatRange(r) }
}

export function goToTool(ctx: ToolContext, a: Args<'go_to_special'>): ToolResult {
  const at = a.range ? target(ctx, a.range, a.sheet) : undefined
  const s = at?.s ?? sheetFor(ctx, a.sheet)
  if (a.select && s.props.hidden) throw new Error('Unhide sheet first.')
  const own = !a.cell && !at && s.id === ctx.activeSheetId ? ctx.selection.active : undefined
  const active = a.cell ? cellOf(ctx, s, a.cell) : (own ?? at?.r.start ?? { row: 0, col: 0 })
  // Some kinds start from the cell (its region, its precedents), the others search an area.
  const scope: RangeAddress[] = [at?.r ?? { start: active, end: active }]
  const types = a.types && { numbers: a.types.includes('numbers'), text: a.types.includes('text'), logicals: a.types.includes('logicals'), errors: a.types.includes('errors') }
  const r = cmd.goToSpecial(ctx.wb, s, active, scope, { kind: a.kind, types, allLevels: a.allLevels, same: a.same })
  if (r.objects?.length) return { sheet: s.name, objects: r.objects }
  if (!r.ranges.length) return { sheet: s.name, count: 0, message: r.message ?? cmd.NO_CELLS }
  if (a.select) {
    const inside = r.ranges.find((x) => active.row >= x.start.row && active.row <= x.end.row && active.col >= x.start.col && active.col <= x.end.col)
    ctx.setActiveSheet(s.id)
    ctx.setSelection({ active: inside ? active : r.ranges[0].start, ranges: r.ranges })
  }
  const cells = r.ranges.reduce((n, x) => { const { rows, cols } = rangeSize(x); return n + rows * cols }, 0)
  return { sheet: s.name, count: r.ranges.length, cells, ranges: r.ranges.slice(0, LIST).map(formatRange), ...(r.ranges.length > LIST ? { truncated: true } : {}), selected: a.select }
}

export function pasteTool(ctx: ToolContext, a: Args<'paste_special'>): ToolResult {
  const from = target(ctx, a.source, a.sheet), to = target(ctx, a.range, a.range.includes('!') ? undefined : a.sheet)
  if (a.cut) {
    if ((a.what ?? 'all') !== 'all' || a.operation !== 'none' || a.skipBlanks || a.transpose || a.link) throw new Error('cut moves the cells as they are; leave the other choices out.')
    cmd.moveRange(ctx.wb, from.s.id, from.r, to.s.id, to.r.start, opts)
    return { message: 'Moved', sheet: to.s.name, range: formatRange({ start: to.r.start, end: { row: to.r.start.row + from.r.end.row - from.r.start.row, col: to.r.start.col + from.r.end.col - from.r.start.col } }) }
  }
  const copied = cmd.copyRanges(ctx.wb, from.s.id, [from.r]), clip = a.what === undefined ? cmd.withObjects(ctx.wb, copied) : copied
  const done = cmd.pasteSpecial(ctx.wb, to.s.id, to.r, clip, { what: a.what, operation: a.operation, skipBlanks: a.skipBlanks, transpose: a.transpose, link: a.link }, opts)
  return { message: 'Pasted', sheet: to.s.name, range: formatRange(done) }
}

/** Filters and sorts compare the colours that are shown. */
export const shownColors = <T extends z.infer<typeof filterColumns>[string]>(wb: Workbook, f: T): T => (f.color?.color ? { ...f, color: { ...f.color, color: wb.color(f.color.color) } } : f)

export function sortKeysFrom(wb: Workbook, range: RangeAddress, keys: z.infer<typeof sortKeys>, leftToRight: boolean): SortKey[] {
  return keys.map(({ column, row, by, color, icon, ...k }) => {
    const col = leftToRight ? need(row, 'row') - 1 : index(need(column, 'column'), 'col')
    const axis = leftToRight ? 'row' : 'col'
    if (col < range.start[axis] || col > range.end[axis]) throw new Error(`Sort ${leftToRight ? 'rows' : 'columns'} must lie within range.`)
    if (by === 'icon') need(icon, 'icon')
    return { col, ...k, ...(by && by !== 'value' ? { by } : {}), ...(color && (by === 'cellColor' || by === 'fontColor') ? { color: wb.color(color) } : {}), ...(icon && by === 'icon' ? { icon } : {}) }
  })
}

export function advancedFilterTool(ctx: ToolContext, a: Args<'advanced_filter'>): ToolResult {
  const wb = ctx.wb
  if (a.action === 'clear') {
    const s = sheetFor(ctx, a.sheet)
    if (!cmd.clearAdvancedFilter(wb, s.id, opts)) throw new Error('This sheet has no advanced filter.')
    return { message: 'Cleared the advanced filter', sheet: s.name }
  }
  const { s, r } = target(ctx, need(a.range, 'range'), a.sheet)
  const other = (text: string) => { const t = target(ctx, text, text.includes('!') ? undefined : s.name); return { sheetId: t.s.id, range: t.r } }
  const criteria = a.criteria ? other(a.criteria) : undefined
  const copyTo = a.copyTo ? other(a.copyTo) : undefined
  if (copyTo && !a.overwrite) {
    const t = wb.getSheet(copyTo.sheetId)!
    const used = t.usedRange()
    const { start, end } = copyTo.range
    // Without headings to choose from, the copy is as wide as the list.
    const width = Math.max(end.col, start.col + (rangeSize(copyTo.range).cols > 1 ? 0 : r.end.col - r.start.col))
    for (let col = start.col; used && col <= Math.min(width, used.end.col); col++)
      if (t.cells.someInColumn(col, (_, c) => c.value !== null || c.formula !== undefined, start.row + 1, used.end.row)) throw new Error(`Cells below ${formatAddress(start)} (column ${colToLetters(col)}) would be cleared. Ask the user, then use overwrite: true, or choose another place.`)
  }
  const done = cmd.advancedFilter(wb, s.id, { range: r, criteria, copyTo, unique: a.unique }, opts)
  return { message: `${done.found} of ${done.total} records found`, found: done.found, total: done.total, ...(done.output ? { copied: place(ctx, done.output.sheetId, done.output.range) } : { sheet: s.name }) }
}
