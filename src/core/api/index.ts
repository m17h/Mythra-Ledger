import * as cmd from '../commands'
import { Workbook, newId } from '../model/workbook'
import { carveValidations } from '../commands/rangeRules'
import { formatAddress, formatRange, iterateRange, lettersToCol, MAX_COLS, MAX_ROWS, parseAddress, parseSheetRange, rangeSize, rangesIntersect, type CellAddress, type RangeAddress } from '../model/address'
import type { Sheet } from '../model/sheet'
import { shownError, type CellStyle, type CellValue, type SheetProps } from '../model/types'
import { formatCellValue } from '../format'
import { inInvariant, userRegion } from '../locale/region'
import { isToolName, toolRegistry, type ToolName } from './schemas'
import { ruleSchema, validationSchema } from './definitions'
import { chartTool } from './chartTool'
import { newGuid } from '../comments'
import { readLinks, showLinks } from '../links'
import { hasPassword, isFormulaHidden, shownFormula } from '../model/protection'
import { HIDDEN_FORMULA, lockInfo, protectionTool, shownTables } from './protectionTool'
import { checkboxTool, commentTool, shapeTool } from './objectTools'
import { pivotTool } from './pivotTool'
import { applyAutoFilter } from '../commands/filter'
import { findAll, replaceAll, type FindOptions } from '../commands/findReplace'
import { autoFill } from '../commands/fill'
import { analysisTool, consolidateTool, dataTableTool, forecastTool, goalSeekTool, scenarioTool, solverTool } from './whatifTools'
import { advancedFilterTool, errorsTool, goToTool, pasteTool, shownColors, sortKeysFrom, traceTool } from './auditTools'
import { cellStyleTool, readableStyle, richTextTool, themeTool } from './formatTools'
import { outlineTool, subtotalTool, tableTool } from './tableTools'
import { workbookOverview } from './overview'
import { WINDOW_TOOL_NAMES } from './windowSchemas'
import { cleanDataTool, pageSetupTool, sparklineTool } from './dataTools'

export interface ToolContext {
  wb: Workbook
  activeSheetId: string
  selection: { active: CellAddress; ranges: RangeAddress[] }
  setActiveSheet(id: string): void
  setSelection(selection: ToolContext['selection']): void
  replaceWorkbook(wb: Workbook): void
  dirty?: boolean
  /** A saved action the user runs: its changes are the user's, not Claude's. */
  by?: { origin: 'user' | 'claude'; author: string }
}
export type ToolResult = Record<string, unknown>
const opts = { origin: 'claude' as const }
const labels = new WeakMap<Workbook, Set<string>>()
const reads = new Set(['get_workbook_overview', 'get_selection', 'read_range', 'find', 'evaluate_formula', 'trace_formula'])
/** Read calculated values and then write: they make their own undo step (see whatifTools), and cannot follow edits of the same batch. */
const solo = new Set(['goal_seek', 'scenario', 'solver', 'forecast_sheet', 'consolidate', 'analysis_tool'])
const outside = new Set([...reads, ...solo, 'undo', 'redo', 'create_new_workbook', 'select_range', 'go_to_special', 'recalculate', ...WINDOW_TOOL_NAMES])
const CAP = 10000
/** An action the user runs may touch as much as the same command by hand. */
const USER_CAP = 5_000_000
export function sheetFor(ctx: ToolContext, name?: string): Sheet {
  const s = name ? ctx.wb.getSheet(name) ?? ctx.wb.getSheetByName(name) : ctx.wb.getSheet(ctx.activeSheetId)
  if (!s) throw new Error(`Sheet not found: ${name ?? ctx.activeSheetId}. Use get_workbook_overview.`)
  return s
}
export function target(ctx: ToolContext, ref: string, name?: string): { s: Sheet; r: RangeAddress } {
  const p = parseSheetRange(ref)
  if (!p || p.range.end.row >= MAX_ROWS || p.range.end.col >= MAX_COLS) throw new Error(`Invalid or out-of-bounds A1 range: ${ref}`)
  const s = sheetFor(ctx, p.sheet ?? name)
  if (p.sheet && name && sheetFor(ctx, name).id !== s.id) throw new Error('Sheet argument conflicts with range prefix.')
  return { s, r: p.range }
}
function bounded(ctx: ToolContext, r: RangeAddress): void { const cap = ctx.by ? USER_CAP : CAP; const { rows, cols } = rangeSize(r); if (rows * cols > cap) throw new Error(`Range exceeds ${cap} cells. Split into smaller ranges.`) }
export function index(v: string | number, axis: 'row' | 'col'): number {
  const n = typeof v === 'number' ? v - 1 : axis === 'col' ? lettersToCol(v) : /^\d+$/.test(v) ? Number(v) - 1 : -1
  if (!Number.isInteger(n) || n < 0 || n >= (axis === 'row' ? MAX_ROWS : MAX_COLS)) throw new Error(`Invalid ${axis} index: ${v}`)
  return n
}
export function need<T>(v: T | undefined, label: string): T { if (v === undefined) throw new Error(`${label} is required`); return v }
export function validateFormula(wb: Workbook, f: string): string { const clean = f.replace(/^=/, ''); const error = wb.engine?.validate(clean); if (error) throw new Error(`Invalid formula: ${error}`); return clean }
function matcher(text: string, regex: boolean, caseSensitive: boolean): RegExp {
  // Avoid pathological regex backtracking on the renderer thread. Simple regex remains useful.
  if (regex && (/[(){}\\]/.test(text) || /[+*?]{2}/.test(text))) throw new Error('Regex supports character classes, anchors, dots and simple quantifiers; groups, braces and escapes are disabled for safety.')
  return new RegExp(regex ? text : text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), caseSensitive ? 'g' : 'gi')
}
/** Dropdown sources: references need a leading "=" (Sheet!$A$1:$A$5); anything else is a literal list. */
function listSource(f: string): string {
  const t = f.trim()
  return !t.startsWith('=') && t.includes(':') && !t.includes(',') && parseSheetRange(t) ? '=' + t : f
}
/** Searchable text of a cell value as the user sees it (TRUE/FALSE, error codes); null for blanks. */
function valueText(v: CellValue): string | null {
  if (v === null) return null
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  if (typeof v === 'object') return shownError(v)
  return String(v)
}
function selection(ctx: ToolContext): ToolResult {
  const s = sheetFor(ctx)
  const a = ctx.selection.active
  const preview = Array.from({ length: 3 }, (_, i) => Array.from({ length: 4 }, (_, j) => { const v = s.getValue(a.row + i, a.col + j); return typeof v === 'string' && v.length > 240 ? v.slice(0, 240) + '… [truncated; use read_range]' : v }))
  return { sheet: s.name, sheetId: s.id, activeCell: formatAddress(a), ranges: ctx.selection.ranges.map(formatRange), preview }
}

const CLEARABLE = /^(font|fill|border|alignment|protection)(\.[a-zA-Z]+)?$|^numberFormat$/
/** A style patch with the paths of `clear` ("fill", "font.bold") taken away. */
function stylePatch(style: CellStyle | undefined, clear: string[] | undefined): CellStyle {
  if (!style && !clear) throw new Error('style or clear is required')
  const out: Record<string, unknown> = {}
  for (const path of clear ?? []) {
    if (!CLEARABLE.test(path)) throw new Error(`clear: unknown setting ${path}. Use e.g. fill, border, font.bold, alignment.wrapText, numberFormat.`)
    const [part, field] = path.split('.')
    if (field && !(part in out && out[part] === undefined)) out[part] = { ...(out[part] as object | undefined), [field]: undefined }
    else out[part] = undefined
  }
  for (const [k, v] of Object.entries(style ?? {})) out[k] = v && typeof v === 'object' ? { ...(out[k] as object | undefined), ...v } : v
  return out as CellStyle
}

/**
 * Throws useful errors; the IPC executor turns these into MCP isError results. Tools read and write numbers, dates and
 * formulas in the invariant form, whatever the user's region is.
 */
export const executeTool = (ctx: ToolContext, name: string, raw: unknown): ToolResult => inInvariant(() => runTool(ctx, name, raw))

function runTool(ctx: ToolContext, name: string, raw: unknown): ToolResult {
  if (!isToolName(name)) throw new Error(`Unknown Mythra Ledger tool: ${name}`)
  // Validation before transaction, including all child schemas before the first mutation.
  const args = toolRegistry[name].schema.parse(raw)
  if (name === 'apply_operations') {
    const batch = toolRegistry.apply_operations.schema.parse(args)
    for (const item of batch.operations) {
      if (!isToolName(item.tool) || outside.has(item.tool) || item.tool === 'apply_operations' || (item.tool === 'sheet_operation' && ['activate', 'delete', 'hide', 'show_view'].includes(String(item.args.action))) || ['list', 'help'].includes(String(item.args.action))) throw new Error(`Tool ${item.tool} is not allowed in a batch`)
      toolRegistry[item.tool].schema.parse(item.args)
    }
  }
  const run = () => dispatch(ctx, name, args)
  if (outside.has(name) || ['list', 'help'].includes((args as { action?: string }).action ?? '') || (name === 'sheet_operation' && (args as { action?: string }).action === 'activate')) return run()
  return commit(ctx, name, run)
}

/** Run `write` as one undo step that belongs to Claude. */
function commit<T>(ctx: ToolContext, name: string, write: () => T): T {
  if (ctx.by) return ctx.wb.transact(name.replaceAll('_', ' '), write, ctx.by.origin)
  const label = `Claude: ${name} [${newId('call')}]`
  const result = ctx.wb.transact(label, write, 'claude')
  own(ctx.wb, label)
  return result
}
function own(wb: Workbook, label: string): string {
  let owned = labels.get(wb); if (!owned) { owned = new Set(); labels.set(wb, owned) }
  owned.add(label)
  if (owned.size > wb.maxHistory * 2 + 100) owned.delete(owned.values().next().value!)
  return label
}
/** The label of an undo step made for Claude outside executeTool: its undo tool may take that back. */
export const claudeLabel = (wb: Workbook, name: string): string => own(wb, `Claude: ${name} [${newId('call')}]`)

/** View > Custom Views, by name. */
function customViewTool(ctx: ToolContext, action: 'save_view' | 'show_view' | 'delete_view', name: string, print = true, hidden = true): ToolResult {
  const wb = ctx.wb, view = wb.props.customViews?.find((v) => v.name.toLowerCase() === name.trim().toLowerCase())
  if (action === 'save_view') {
    cmd.keepCustomView(wb, { id: view?.id ?? newGuid().replace(/[{}]/g, '').toUpperCase(), name, print, hidden, sheetId: ctx.activeSheetId }, ctx.selection.active)
    return { message: `Saved the view ${name.trim()}` }
  }
  if (!view) throw new Error(`There is no view called ${name}. Use get_workbook_overview.`)
  if (action === 'delete_view') { cmd.deleteCustomView(wb, view.id); return { message: `Deleted the view ${view.name}` } }
  const { all, sheetId, active } = cmd.showCustomView(wb, view.id)
  if (sheetId !== undefined) ctx.setActiveSheet(sheetId)
  if (active) ctx.setSelection({ active, ranges: [{ start: active, end: active }] })
  return { message: `Shown as in ${view.name}`, ...(all ? {} : { warning: 'Some settings could not be applied, because a sheet or the workbook is protected.' }) }
}

function dispatch(ctx: ToolContext, name: ToolName, raw: unknown): ToolResult {
  const wb = ctx.wb, step = <T,>(write: () => T): T => commit(ctx, name, write)
  // Each branch parses a concrete schema, preserving precise inferred types.
  switch (name) {
    case 'get_selection': return selection(ctx)
    case 'get_workbook_overview': return { ...selection(ctx), ...workbookOverview(wb) }
    case 'read_range': {
      const a = toolRegistry[name].schema.parse(raw); const { s, r } = target(ctx, a.range, a.sheet)
      const { rows, cols } = rangeSize(r); const total = rows * cols; const end = Math.min(total, a.offset + a.limit)
      const data: unknown[][] = []; let currentRow = -1; let chars = 0; let processed = a.offset
      const truncated: { address: string; field: string; length: number }[] = []
      for (let n = a.offset; n < end; n++) {
        if (chars > 100000) break
        const row = r.start.row + Math.floor(n / cols); const col = r.start.col + n % cols; const cell = s.getCell(row, col)
        if (row !== currentRow) { data.push([]); currentRow = row }
        const clip = <T,>(value: T, field: string): T | string => { if (typeof value === 'string' && value.length > a.textLimit) { truncated.push({ address: formatAddress({ row, col }), field, length: value.length }); return value.slice(0, a.textLimit) } return value }
        const v = clip(cell?.value ?? null, 'value'); const f = cell?.formula === undefined ? null : isFormulaHidden(wb, s, row, col) ? HIDDEN_FORMULA : clip('=' + showLinks(wb.links, cell.formula), 'formula')
        const entry = a.formats ? { value: a.mode === 'formulas' ? f : v, ...(a.mode === 'both' ? { formula: f } : {}), style: readableStyle(wb.styles.get(s.styleIdAt(row, col)), cell?.value ?? null, cell?.formula), display: clip(formatCellValue(cell?.value ?? null, wb.styles.get(s.styleIdAt(row, col)).numberFormat).text, 'display') } : a.mode === 'values' ? v : a.mode === 'formulas' ? f : f === null ? v : { v, f }
        data[data.length - 1].push(entry); chars += JSON.stringify(entry).length; processed = n + 1
      }
      return { sheet: s.name, range: formatRange(r), offset: a.offset, start: a.offset < total ? formatAddress({ row: r.start.row + Math.floor(a.offset / cols), col: r.start.col + a.offset % cols }) : null, columns: cols, grid: data, nextOffset: processed < total ? processed : null, totalCells: total, ...(truncated.length ? { truncated } : {}) }
    }
    case 'write_range': case 'set_formulas': {
      const a = name === 'write_range' ? toolRegistry.write_range.schema.parse(raw) : toolRegistry.set_formulas.schema.parse(raw)
      const { s, r } = target(ctx, a.range, a.sheet)
      const values = 'values' in a ? a.values : a.formulas.map(row => row.map(f => ({ formula: f })))
      const cols = values[0]?.length ?? 0
      if (!cols || values.some(row => row.length !== cols) || values.length * cols > CAP) throw new Error('Provide a rectangular, nonempty grid of at most 10000 cells.')
      const dest = { start: r.start, end: { row: r.start.row + values.length - 1, col: r.start.col + cols - 1 } }
      if (dest.end.row >= MAX_ROWS || dest.end.col >= MAX_COLS) throw new Error('Write exceeds spreadsheet bounds.')
      if ((r.end.row !== r.start.row || r.end.col !== r.start.col) && (r.end.row !== dest.end.row || r.end.col !== dest.end.col)) throw new Error('Grid dimensions must match the supplied range (or use just its top-left cell).')
      for (const row of values) for (const value of row) { if (typeof value === 'string' && value.length > 1 && value.startsWith('=')) validateFormula(wb, value); else if (value && typeof value === 'object' && 'formula' in value) validateFormula(wb, value.formula) }
      cmd.setRangeInputs(wb, s.id, r.start, values, opts)
      const before = a.expandTables ? s.props.tables : []
      if (a.expandTables) cmd.autoExpandTables(wb, s.id, dest, opts)
      const grown = before.length ? s.props.tables.filter(t => { const old = before.find(x => x.id === t.id); return old && formatRange(old.range) !== formatRange(t.range) }) : []
      return { message: `Wrote ${values.length * cols} cells to ${s.name}!${formatRange(dest)}`, sheet: s.name, range: formatRange(dest), ...(grown.length ? { expandedTables: grown.map(t => ({ name: t.name, range: formatRange(t.range) })) } : {}) }
    }
    case 'fill': {
      const a = toolRegistry[name].schema.parse(raw); const { s, r } = target(ctx, a.range, a.sheet); const src = target(ctx, a.source, s.id)
      bounded(ctx, r); bounded(ctx, src.r)
      if (a.mode !== 'copy' || a.what !== 'all') {
        autoFill(wb, s.id, src.r, r, { ...opts, mode: a.mode, what: a.what })
        return { message: `Filled ${s.name}!${formatRange(r)}`, sheet: s.name, range: formatRange(r) }
      }
      const ds = rangeSize(r), ss = rangeSize(src.r)
      if (ds.rows % ss.rows || ds.cols % ss.cols) throw new Error('Destination dimensions must be multiples of source dimensions.')
      const copied = cmd.snapshotRange(wb, src.s.id, src.r), clip = src.s === s && rangesIntersect(src.r, r) ? copied : cmd.withObjects(wb, copied)
      if (!wb.engine && clip.cells.some(row => row.some(c => c?.formula))) throw new Error('Formula engine is not ready.')
      cmd.pasteRange(wb, s.id, r, clip, 'all', false, opts); return { message: `Filled ${s.name}!${formatRange(r)}`, sheet: s.name, range: formatRange(r) }
    }
    case 'clear_range': { const a = toolRegistry[name].schema.parse(raw); const { s, r } = target(ctx, a.range, a.sheet); cmd.clearRange(wb, s.id, r, a.what, opts); return { message: `Cleared ${s.name}!${formatRange(r)}`, sheet: s.name, range: formatRange(r) } }
    case 'format_range': { const a = toolRegistry[name].schema.parse(raw); const { s, r } = target(ctx, a.range, a.sheet); if (!(r.start.row === 0 && r.end.row === MAX_ROWS - 1) && !(r.start.col === 0 && r.end.col === MAX_COLS - 1)) bounded(ctx, r); cmd.formatRange(wb, s.id, r, stylePatch(a.style, a.clear), opts); return { message: 'Formatted range', sheet: s.name, range: formatRange(r) } }
    case 'set_borders': { const a = toolRegistry[name].schema.parse(raw); const { s, r } = target(ctx, a.range, a.sheet); bounded(ctx, r); cmd.setBorders(wb, s.id, r, a.preset, a.edge, opts); return { message: 'Applied borders', sheet: s.name, range: formatRange(r) } }
    case 'merge_cells': { const a = toolRegistry[name].schema.parse(raw); const { s, r } = target(ctx, a.range, a.sheet); bounded(ctx, r); if (a.mode === 'unmerge') cmd.unmergeCells(wb, s.id, r, opts); else cmd.mergeCells(wb, s.id, r, a.mode, opts); return { message: a.mode, sheet: s.name, range: formatRange(r) } }
    case 'insert_delete': { const a = toolRegistry[name].schema.parse(raw); const col = a.axis === 'col'
      if ((a.at === undefined) === (a.range === undefined)) throw new Error('Give at (rows or columns) or range (cells).')
      if (a.range !== undefined) { const { s, r } = target(ctx, a.range, a.sheet); if (a.action === 'insert') cmd.insertCells(wb, s.id, r, col ? 'right' : 'down', opts); else cmd.deleteCells(wb, s.id, r, col ? 'left' : 'up', opts); return { message: `${a.action} cells`, sheet: s.name, range: formatRange(r) } }
      const s = sheetFor(ctx, a.sheet); const at = index(a.at!, a.axis); if (at + a.count > (a.axis === 'row' ? MAX_ROWS : MAX_COLS)) throw new Error('Band exceeds bounds.'); const fn = a.axis === 'row' ? a.action === 'insert' ? cmd.insertRows : cmd.deleteRows : a.action === 'insert' ? cmd.insertCols : cmd.deleteCols; fn(wb, s.id, at, a.count, opts); return { message: `${a.action} ${a.count} ${a.axis}s`, sheet: s.name } }
    case 'resize': case 'hide': {
      const a = name === 'resize' ? toolRegistry.resize.schema.parse(raw) : toolRegistry.hide.schema.parse(raw); const s = sheetFor(ctx, a.sheet)
      const from = index(a.from, a.axis), to = index(a.to ?? a.from, a.axis)
      if (to < from || to - from > CAP) throw new Error('Invalid or too large index band.')
      if ('hidden' in a) cmd.setHidden(wb, s.id, a.axis, from, to, a.hidden, opts)
      else {
        if (a.autofit && a.axis === 'row') { cmd.autofitRows(wb, s.id, from, to, opts); return { message: 'Resized', sheet: s.name } }
        const fitted = new Map<number, number>()
        if (a.autofit) for (const [pos, cell] of s.cellsInRange(s.usedRange() ?? { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } })) {
          const i = pos[a.axis]; if (i < from || i > to) continue
          const text = formatCellValue(cell.value, wb.styles.get(s.styleIdAt(pos.row, pos.col)).numberFormat, userRegion()).text
          const estimate = a.axis === 'col' ? Math.min(600, Math.max(...text.split('\n').map(t => t.length)) * 7.5 + 18) : Math.min(400, text.split('\n').length * 20 + 4)
          fitted.set(i, Math.max(fitted.get(i) ?? (a.axis === 'row' ? s.props.defaultRowHeight : s.props.defaultColWidth), estimate))
        }
        for (let i = from; i <= to; i++) {
          let size = a.size
          if (a.autofit) size = fitted.get(i) ?? (a.axis === 'row' ? s.props.defaultRowHeight : s.props.defaultColWidth)
          if (a.axis === 'row') cmd.setRowHeights(wb, s.id, i, i, size, opts); else cmd.setColWidths(wb, s.id, i, i, size, opts)
        }
      }
      return { message: name === 'hide' ? 'Updated visibility' : 'Resized (autofit uses estimated text metrics)', sheet: s.name }
    }
    case 'sheet_operation': {
      const a = toolRegistry[name].schema.parse(raw)
      if (a.action === 'add') { const s = cmd.addSheet(wb, a.name, a.index === undefined ? undefined : a.index - 1, opts); return { message: 'Added sheet', sheet: s.name, id: s.id } }
      if (a.action === 'save_view' || a.action === 'show_view' || a.action === 'delete_view') return customViewTool(ctx, a.action, need(a.name, 'name'), a.print, a.hidden)
      const s = sheetFor(ctx, a.sheet)
      switch (a.action) {
        case 'rename': cmd.renameSheet(wb, s.id, need(a.name, 'name'), opts); break
        case 'delete': cmd.deleteSheet(wb, s.id, opts); if (ctx.activeSheetId === s.id) ctx.setActiveSheet(wb.sheets.find(sh => !sh.props.hidden)!.id); break
        case 'duplicate': { const copy = cmd.duplicateSheet(wb, s.id, opts); if (a.name) cmd.renameSheet(wb, copy.id, a.name, opts); return { message: 'Duplicated sheet', sheet: copy.name, id: copy.id } }
        case 'move': { const i = need(a.index, 'index') - 1; if (i >= wb.sheets.length) throw new Error('Index exceeds sheet count.'); wb.moveSheet(s.id, i); break }
        case 'tab_color': wb.setSheetProp(s.id, 'tabColor', a.color); break
        case 'activate': if (s.props.hidden) throw new Error('Unhide sheet first.'); ctx.setActiveSheet(s.id); break
        case 'hide': if (wb.sheets.filter(s => !s.props.hidden).length < 2 && !s.props.hidden) throw new Error('Keep at least one visible sheet.'); wb.setSheetProp(s.id, 'hidden', true); if (ctx.activeSheetId === s.id) ctx.setActiveSheet(wb.sheets.find(sh => !sh.props.hidden)!.id); break
        case 'show': wb.setSheetProp(s.id, 'hidden', false); break
        case 'view':
          if ([a.gridlines, a.headings, a.outlineSymbols, a.zoom, a.layout].every(v => v === undefined)) throw new Error('view needs gridlines, headings, outlineSymbols, zoom or layout.')
          if (a.layout !== undefined) { if (s.props.chartSheet) throw new Error('A chart sheet has no other views.'); for (const [k, v] of Object.entries(cmd.viewModePatch(s.props, a.layout === 'normal' ? undefined : a.layout))) wb.setSheetProp(s.id, k as keyof SheetProps, v as never) }
          if (a.gridlines !== undefined) wb.setSheetProp(s.id, 'showGridlines', a.gridlines)
          if (a.headings !== undefined) wb.setSheetProp(s.id, 'showHeaders', a.headings)
          if (a.outlineSymbols !== undefined) wb.setSheetProp(s.id, 'hideOutline', a.outlineSymbols ? undefined : true)
          if (a.zoom !== undefined) wb.setSheetProp(s.id, 'zoom', a.zoom / 100)
          break
      }
      return { message: `${a.action}: ${s.name}`, sheet: s.name }
    }
    case 'select_range': { const a = toolRegistry[name].schema.parse(raw); const { s, r } = target(ctx, a.range, a.sheet); if (s.props.hidden) throw new Error('Unhide sheet first.'); ctx.setActiveSheet(s.id); ctx.setSelection({ active: r.start, ranges: [r] }); return { message: 'Selected range', sheet: s.name, range: formatRange(r) } }
    case 'sort_range': { const a = toolRegistry[name].schema.parse(raw); const { s, r } = target(ctx, a.range, a.sheet); bounded(ctx, r); cmd.sortRange(wb, s.id, r, sortKeysFrom(wb, r, a.keys, a.leftToRight), a.hasHeader, { ...opts, caseSensitive: a.caseSensitive, leftToRight: a.leftToRight, keepHidden: true }); return { message: 'Sorted range', sheet: s.name, range: formatRange(r) } }
    case 'set_autofilter': { const a = toolRegistry[name].schema.parse(raw); const { s, r } = target(ctx, a.range, a.sheet); const columns = Object.fromEntries(Object.entries(a.columns ?? {}).map(([k, v]) => { const i = index(k, 'col'); if (i < r.start.col || i > r.end.col) throw new Error('Filter column outside range.'); return [i, shownColors(wb, v)] })); if (a.enabled && s.props.tables.some(t => rangesIntersect(t.range, r))) throw new Error('This range belongs to a table: use the table tool with action filter.'); applyAutoFilter(wb, s.id, a.enabled ? { range: r, columns } : undefined, 'Filter', undefined, 'claude'); return { message: 'Updated autofilter' } }
    case 'find': case 'replace': {
      const a = name === 'find' ? toolRegistry.find.schema.parse(raw) : toolRegistry.replace.schema.parse(raw); const s0 = sheetFor(ctx, a.sheet)
      const { s, r } = a.range ? target(ctx, a.range, a.sheet) : { s: s0, r: s0.usedRange() ?? { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } } }
      if (a.in === 'both') {
        if (a.regex) throw new Error('regex is for in: values or formulas.')
        const how: FindOptions = { within: 'sheet', sheetId: s.id, ranges: [r], lookIn: 'formulas', matchCase: a.caseSensitive, entireCell: a.wholeCell }, hit = findAll(wb, a.text, how), n = replaceAll(wb, a.text, a.replacement, how, opts)
        for (const m of hit) { const f = s.getCell(m.row, m.col)?.formula; if (f !== undefined) validateFormula(wb, f) }
        return { message: `Replaced text in ${n} cells`, sheet: s.name, range: formatRange(r) }
      }
      if ('wholeCell' in a && a.wholeCell) throw new Error('wholeCell is for in: both.')
      const re = matcher(a.text, a.regex, a.caseSensitive); const hits: unknown[] = []; let total = 0
      const cells = [...s.cellsInRange(r)].sort(([x], [y]) => x.row - y.row || x.col - y.col)
      if (name === 'replace' && cells.length > CAP) throw new Error('Replace capped at 10000 populated cells; use a smaller range.')
      for (const [pos, cell] of cells) {
        if (a.in === 'values' && cell.formula !== undefined && name === 'replace') continue
        const text = a.in === 'formulas' ? shownFormula(wb, s, pos.row, pos.col) : valueText(cell.value)
        if (text == null) continue
        re.lastIndex = 0; if (!re.test(text)) continue; re.lastIndex = 0
        if ('replacement' in a) {
          const next = text.replace(re, () => a.replacement)
          if (a.in === 'formulas') { validateFormula(wb, next); cmd.setRangeInputs(wb, s.id, pos, [[{ formula: next }]], opts) }
          // Text that only looked like a number/date (e.g. '007) stays text after the replacement.
          // (Replaced down to nothing, the cell is cleared: "'" alone would be an empty-text cell.)
          else cmd.setCellInput(wb, s.id, pos.row, pos.col, next !== '' && typeof cell.value === 'string' && cmd.editText(cell, undefined, wb.links).startsWith("'") ? "'" + next : next, opts)
        }
        else if (total >= a.offset && hits.length < a.limit) hits.push({ address: formatAddress(pos), value: cell.value, formula: cell.formula === undefined ? undefined : shownFormula(wb, s, pos.row, pos.col) ?? HIDDEN_FORMULA })
        total++
      }
      return 'replacement' in a ? { message: `Replaced text in ${total} cells`, sheet: s.name, range: formatRange(r) } : { sheet: s.name, matches: hits, total, nextOffset: a.offset + hits.length < total ? a.offset + hits.length : null }
    }
    case 'freeze_panes': {
      const a = toolRegistry[name].schema.parse(raw), s = sheetFor(ctx, a.sheet), some = a.rows || a.cols
      if (a.split && some && s.props.chartSheet) throw new Error('A chart sheet cannot be split.')
      // Page Layout view shows no panes.
      if (some && s.props.view === 'pageLayout') for (const [k, v] of Object.entries(cmd.viewModePatch(s.props, undefined))) wb.setSheetProp(s.id, k as keyof SheetProps, v as never)
      const split = a.split ? cmd.splitAfter(s, { rows: a.rows, cols: a.cols, to: { row: Math.min(a.rows, MAX_ROWS - 1), col: Math.min(a.cols, MAX_COLS - 1) } }, s.props) : undefined
      wb.setSheetProp(s.id, 'freeze', some && !a.split ? { rows: a.rows, cols: a.cols } : undefined)
      if (split || s.props.split) wb.setSheetProp(s.id, 'split', split)
      return { message: split ? 'Split the window' : 'Updated frozen panes', sheet: s.name }
    }
    case 'conditional_format': {
      const a = toolRegistry[name].schema.parse(raw); const s = sheetFor(ctx, a.sheet)
      if (a.action === 'list') return { items: s.props.conditionalFormats }
      if (a.action === 'remove' && a.id === undefined && a.range !== undefined) {
        const { s: on, r } = target(ctx, a.range, a.sheet), kept = on.props.conditionalFormats.filter((x) => !x.ranges.some((y) => rangesIntersect(y, r))), gone = on.props.conditionalFormats.length - kept.length
        if (gone) wb.setSheetProp(on.id, 'conditionalFormats', kept)
        return { message: `Removed ${gone} conditional format(s)` }
      }
      if (a.action === 'remove') { const id = need(a.id, 'id'); if (!s.props.conditionalFormats.some(x => x.id === id)) throw new Error('Conditional format not found.'); wb.setSheetProp(s.id, 'conditionalFormats', s.props.conditionalFormats.filter(x => x.id !== id)); return { message: 'Removed conditional format' } }
      const { s: dest, r } = target(ctx, need(a.range, 'range'), a.sheet); const rules = need(a.rules, 'rules').map(x => ruleSchema.parse(x)); if (!rules.length) throw new Error('At least one rule required.')
      const id = newId('cf'); wb.setSheetProp(dest.id, 'conditionalFormats', [...dest.props.conditionalFormats, { id, ranges: [r], rules, priority: a.priority ?? dest.props.conditionalFormats.length + 1, stopIfTrue: a.stopIfTrue }]); return { message: 'Added conditional format', id }
    }
    case 'protection': return protectionTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'table': return tableTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'outline': return outlineTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'subtotal': return subtotalTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'clean_data': return cleanDataTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'sparkline': return sparklineTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'page_setup': return pageSetupTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'rich_text': return richTextTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'cell_style': return cellStyleTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'theme': return themeTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'trace_formula': return traceTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'check_errors': return errorsTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'go_to_special': return goToTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'paste_special': return pasteTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'advanced_filter': return advancedFilterTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'data_table': return dataTableTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'goal_seek': return goalSeekTool(ctx, toolRegistry[name].schema.parse(raw), step)
    case 'scenario': return scenarioTool(ctx, toolRegistry[name].schema.parse(raw), step)
    case 'solver': return solverTool(ctx, toolRegistry[name].schema.parse(raw), step)
    case 'forecast_sheet': return forecastTool(ctx, toolRegistry[name].schema.parse(raw), step)
    case 'consolidate': return consolidateTool(ctx, toolRegistry[name].schema.parse(raw), step)
    case 'analysis_tool': return analysisTool(ctx, toolRegistry[name].schema.parse(raw), step)
    case 'chart': return chartTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'data_validation': {
      const a = toolRegistry[name].schema.parse(raw)
      const dest = a.range !== undefined ? target(ctx, a.range, a.sheet) : { s: sheetFor(ctx, a.sheet), r: undefined }
      const s = dest.s; const list = s.props.dataValidations
      if (a.action === 'list') return { items: list }
      // Cells have one rule: a new one takes the place of what they had.
      if (a.action === 'remove' && a.id === undefined && dest.r) { wb.setSheetProp(s.id, 'dataValidations', carveValidations(wb, list, dest.r)); return { message: `Removed ${name}` } }
      const existing = list.find(x => x.id === a.id)
      if (a.action !== 'add' && !existing) throw new Error(`${name} id not found.`)
      if (a.action === 'remove') { wb.setSheetProp(s.id, 'dataValidations', list.filter(x => x.id !== a.id)); return { message: `Removed ${name}` } }
      const id = existing?.id ?? newId(name)
      const data = { ...existing, ...need(a.data, 'data'), id }
      const ranges = dest.r ? [dest.r] : existing?.ranges; const parsed = validationSchema.parse(data); const item = { ...parsed, formulas: parsed.type === 'list' ? parsed.formulas.map(listSource) : parsed.formulas, id, ranges: need(ranges, 'range') }; const others = list.filter((x) => x.id !== id); wb.setSheetProp(s.id, 'dataValidations', [...(dest.r ? carveValidations(wb, others, dest.r) : others), item])
      return { message: `${a.action}: ${name}`, id, sheet: s.name }
    }
    case 'defined_name': {
      const a = toolRegistry[name].schema.parse(raw); const scopeSheetId = a.sheetScoped ? sheetFor(ctx, a.sheet).id : undefined
      if (a.action === 'list') return { items: wb.names.filter((n) => !n.hidden).map((n) => ({ ...n, formula: showLinks(wb.links, n.formula) })) }
      if (a.action === 'create_from_selection') {
        const { s, r } = target(ctx, need(a.range, 'range'), a.sheet)
        const from = a.from ? Object.fromEntries(a.from.map(e => [e, true])) : cmd.guessNameEdges(wb, s.id, r)
        const created = cmd.createNamesFromSelection(wb, s.id, r, from, opts)
        if (!created.length) throw new Error('No labels were found to make names of. Say in from where they are.')
        return { message: `Created ${created.length} name(s)`, names: created }
      }
      const n = need(a.name, 'name').trim(); const existing = wb.names.find(x => x.name.toLowerCase() === n.toLowerCase() && x.scopeSheetId === scopeSheetId)
      if (a.action === 'add' && existing) throw new Error('Name already exists.')
      if (a.action === 'remove') { if (!existing) throw new Error('Name not found.'); cmd.deleteNames(wb, [existing], opts); return { message: `remove: ${n}` } }
      if (a.action === 'update' && !existing) throw new Error('Name not found.')
      const problem = cmd.nameProblem(wb, n, scopeSheetId, existing); if (problem) throw new Error(`Invalid defined name. ${problem}`)
      if (existing) cmd.deleteNames(wb, [existing], opts)
      cmd.defineName(wb, { name: n, formula: validateFormula(wb, need(a.formula, 'formula')), scopeSheetId, comment: a.comment ?? existing?.comment }, undefined, opts)
      return { message: `${a.action}: ${n}` }
    }
    case 'shape': return shapeTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'checkbox': return checkboxTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'comment': return commentTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'hyperlink': { const a = toolRegistry[name].schema.parse(raw); const { s, r } = target(ctx, a.range, a.sheet); if (a.target && !/^(https?:|mailto:|#)/i.test(a.target)) throw new Error('Only http(s), mailto or internal links are supported.'); wb.setHyperlink(s.id, r.start.row, r.start.col, a.target ? { target: a.target, tooltip: a.tooltip } : undefined); return { message: 'Updated hyperlink' } }
    case 'evaluate_formula': { const a = toolRegistry[name].schema.parse(raw); const s = sheetFor(ctx, a.sheet); const at = a.at ? parseAddress(a.at) : ctx.selection.active; if (!at) throw new Error('Invalid at address.'); if (!wb.engine) throw new Error('Formula engine is not ready.'); return { value: wb.engine.evaluate(readLinks(wb.links, validateFormula(wb, a.formula), (n) => !!wb.getSheetByName(n), wb.folder).formula, s.id, at) } }
    case 'recalculate': { const a = toolRegistry[name].schema.parse(raw); if (!wb.engine) throw new Error('Formula engine is not ready.')
      if (a.mode || a.iterative) {
        const was = { enabled: false, maxIterations: 100, maxChange: 0.001, ...wb.props.iterativeCalc }
        commit(ctx, name, () => wb.setWorkbookProps({ ...wb.props, ...(a.mode ? { calcMode: a.mode === 'exceptDataTables' ? 'autoNoTable' : a.mode } : {}), ...(a.iterative ? { iterativeCalc: { ...was, ...a.iterative } } : {}) }))
        return { message: 'Changed the calculation options' }
      }
      wb.engine.recalculate(a.full); return { message: 'Recalculated workbook' } }
    case 'undo': case 'redo': { const label = name === 'undo' ? wb.undoLabel : wb.redoLabel; if (!label || !labels.get(wb)?.has(label)) throw new Error(`Cannot ${name}: the next step is not a Claude tool change. Use the app's history controls.`); return { message: name === 'undo' ? wb.undo() ? 'Undid Claude change' : 'Nothing to undo' : wb.redo() ? 'Redid Claude change' : 'Nothing to redo' } }
    case 'create_new_workbook': { toolRegistry[name].schema.parse(raw); if (ctx.dirty !== false && (wb.canUndo || wb.names.length || wb.sheets.length > 1 || wb.sheets.some(s => s.cells.size || s.props.tables.length || s.props.charts.length || s.props.images.length || s.props.shapes?.length || s.comments.size || s.hyperlinks.size))) throw new Error('Save the current workbook first; unsaved content will not be discarded.'); const next = new Workbook(); ctx.replaceWorkbook(next); return { message: 'Created empty workbook' } }
    case 'data_source': case 'action': case 'version_history': throw new Error(`${name} runs in the app window, not here.`)
    case 'pivot_table': return pivotTool(ctx, toolRegistry[name].schema.parse(raw))
    case 'apply_operations': { const a = toolRegistry[name].schema.parse(raw); return { message: `Applied ${a.operations.length} operations in one undo step`, results: a.operations.map(x => dispatch(ctx, x.tool as ToolName, x.args)) } }
  }
}

export { toolRegistry, toolNames } from './schemas'
