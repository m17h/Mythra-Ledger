import { z } from 'zod'
import { auditRegistry, filterColumns, sortKeys } from './auditSchemas'
import { borderSchema, color, edge, fillSchema, fontSchema, formatRegistry } from './formatSchemas'
import { chartRegistry } from './chartSchemas'
import { protectionRegistry } from './protectionSchemas'
import { objectRegistry } from './objectSchemas'
import { pivotRegistry } from './pivotSchemas'
import { expandTables, tableRegistry } from './tableSchemas'
import { dataRegistry } from './dataSchemas'
import { windowRegistry } from './windowSchemas'
import { whatifRegistry } from './whatifSchemas'

// Browser-safe contracts: main registers these exact shapes with MCP; renderer validates again.
const sheet = z.string().optional().describe('Sheet name or id; defaults to active sheet. A sheet prefix in range also works.')
const range = z.string().describe('A1 reference, e.g. A1:D20 or \'Sales 2026\'!A1:D20.')
const input = z.union([z.string(), z.number(), z.boolean(), z.null(), z.object({ formula: z.string() }), z.object({ value: z.union([z.string(), z.number(), z.boolean(), z.null()]) })])
const grid = z.array(z.array(input).max(10000)).min(1).max(10000)
export const styleSchema = z.object({
  font: fontSchema.optional(),
  fill: fillSchema.optional(),
  border: borderSchema.optional(),
  alignment: z.object({ horizontal: z.enum(['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed']).optional(), vertical: z.enum(['top', 'middle', 'bottom', 'justify', 'distributed']).optional(), wrapText: z.boolean().optional(), shrinkToFit: z.boolean().optional(), indent: z.number().int().min(0).max(250).optional(), textRotation: z.number().min(-90).max(255).optional() }).optional(),
  numberFormat: z.string().optional(), protection: z.object({ locked: z.boolean().optional(), hidden: z.boolean().optional() }).optional()
})
const op = z.enum(['add', 'update', 'remove', 'list'])
const record = z.record(z.string(), z.unknown())
const registry = {
  get_workbook_overview: { description: 'What is in this workbook: sheets with used ranges and everything on them (tables, charts, PivotTables, shapes, filters, scenarios, protection …), defined names, queries, links, actions, theme, current selection. What there is none of is left out.', schema: z.object({}) },
  get_selection: { description: 'Get active sheet, selected A1 ranges, active cell and a small preview.', schema: z.object({}) },
  read_range: { description: 'Read compact row-major values/formulas. Paginate with offset (cells) and limit <=2000. Formats optional (style; runs when parts of the text look different). Long strings are marked truncated; raise textLimit to read them in full. Payload also capped at about 100KB.', schema: z.object({ sheet, range, mode: z.enum(['values', 'formulas', 'both']).default('both'), formats: z.boolean().default(false), offset: z.number().int().min(0).default(0), limit: z.number().int().min(1).max(2000).default(500), textLimit: z.number().int().min(32).max(32767).default(1000) }) },
  write_range: { description: 'Write a rectangular 2D grid starting at range top-left. Strings parse like typed input (= formulas, dates, percentages); apostrophe forces text. Max 10000 cells. Cells written directly below or right of a table join it (expandTables:false to prevent), and one formula in a table column fills the column.', schema: z.object({ sheet, range, values: grid, expandTables }) },
  set_formulas: { description: 'Write a rectangular 2D array of formulas starting at top-left; leading = optional. Syntax checked before writing.', schema: z.object({ sheet, range, formulas: z.array(z.array(z.string())).min(1), expandTables }) },
  fill: { description: 'Fill range from source; relative references move along. mode copy repeats the source; auto (range includes the source and extends it one way) continues numbers, dates and lists as the fill handle does, series always counts on. what: formats or values only.', schema: z.object({ sheet, source: range, range, mode: z.enum(['copy', 'auto', 'series']).default('copy'), what: z.enum(['all', 'formats', 'values']).default('all') }) },
  clear_range: { description: 'Clear contents, formats, comments, hyperlinks or all. Confirm destructive bulk deletion with user first.', schema: z.object({ sheet, range, what: z.enum(['all', 'contents', 'formats', 'comments', 'hyperlinks']).default('contents') }) },
  format_range: { description: 'Deep-merge font, fill (pattern, gradient), border (diagonals), alignment (wrapText), protection and Excel numberFormat style patch. Colours: #RRGGBB, or theme:accent1 / theme:accent1:0.6 (slots lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink; tint -1 to 1), which follow the workbook theme. clear takes settings away: fill, border, font.bold, numberFormat, ... For parts of a cell\'s text use rich_text.', schema: z.object({ sheet, range, style: styleSchema.optional(), clear: z.array(z.string()).max(40).optional() }) },
  set_borders: { description: 'Apply a border preset to the specified A1 range.', schema: z.object({ sheet, range, preset: z.enum(['all', 'outside', 'inside', 'top', 'bottom', 'left', 'right', 'none', 'thickOutside']), edge: edge.optional() }) },
  merge_cells: { description: 'Merge, merge-and-center, merge-across or unmerge. Merging discards all but top-left contents; confirm first.', schema: z.object({ sheet, range, mode: z.enum(['merge', 'center', 'across', 'unmerge']).default('merge') }) },
  insert_delete: { description: 'Insert/delete rows or columns. at is a ONE-based row number or column letters. range instead of at: only these cells; those behind them move up or down (axis row), left or right (col). Confirm destructive deletes first.', schema: z.object({ sheet, axis: z.enum(['row', 'col']), action: z.enum(['insert', 'delete']), at: z.union([z.number().int().positive(), z.string()]).optional(), range: range.optional(), count: z.number().int().positive().max(10000).default(1) }) },
  resize: { description: 'Set row heights/column widths in CSS pixels, reset to default, or estimate autofit from formatted text. from/to are one-based row numbers or column letters.', schema: z.object({ sheet, axis: z.enum(['row', 'col']), from: z.union([z.number().int().positive(), z.string()]), to: z.union([z.number().int().positive(), z.string()]).optional(), size: z.number().positive().max(4096).optional(), autofit: z.boolean().default(false) }) },
  hide: { description: 'Hide/unhide rows or columns; indices are one-based row numbers or column letters.', schema: z.object({ sheet, axis: z.enum(['row', 'col']), from: z.union([z.number().int().positive(), z.string()]), to: z.union([z.number().int().positive(), z.string()]).optional(), hidden: z.boolean() }) },
  sheet_operation: { description: 'Add/rename/delete/duplicate/move/tab-color/activate/hide/show sheet, or view: show gridlines, headings, outlineSymbols, zoom (percent), layout (which view). save_view, show_view, delete_view: custom views of the whole workbook by name (panes, zoom, hidden sheets; print:false / hidden:false leave out print settings / hidden rows, columns and filters; not with tables). index is ONE-based. Confirm sheet deletion first.', schema: z.object({ sheet, action: z.enum(['add', 'rename', 'delete', 'duplicate', 'move', 'tab_color', 'activate', 'hide', 'show', 'view', 'save_view', 'show_view', 'delete_view']), name: z.string().optional(), print: z.boolean().optional(), hidden: z.boolean().optional(), index: z.number().int().positive().optional(), color: color.optional(), gridlines: z.boolean().optional(), headings: z.boolean().optional(), outlineSymbols: z.boolean().optional(), zoom: z.number().min(10).max(400).optional(), layout: z.enum(['normal', 'pageBreakPreview', 'pageLayout']).optional() }) },
  select_range: { description: 'Activate the sheet and select an A1 range so the user can see it.', schema: z.object({ sheet, range }) },
  sort_range: { description: 'Stable sort rows by one or more absolute column letters, preserving formulas; hasHeader skips first row. Keys compare values, or with by a cell colour, font colour or icon (the chosen look goes on top); customList gives an own order. leftToRight sorts columns by one-based rows (key.row; hasHeader then skips the first column). Hidden rows stay where they are.', schema: z.object({ sheet, range, keys: sortKeys, hasHeader: z.boolean().default(true), caseSensitive: z.boolean().default(false), leftToRight: z.boolean().default(false) }) },
  set_autofilter: { description: 'Set/remove the sheet autofilter and hide the rows that do not match. columns maps column LETTERS to filter objects: values (the displayed texts to keep), dateGroups, custom, top10, color, icon or dynamic (today, thisMonth, aboveAverage, ...). Inside a table use the table tool, action filter.', schema: z.object({ sheet, range, enabled: z.boolean().default(true), columns: filterColumns.optional() }) },
  find: { description: 'Find in values/formulas, optional regular expression; paginated results of nonempty cells.', schema: z.object({ sheet, range: range.optional(), text: z.string().max(500), regex: z.boolean().default(false), caseSensitive: z.boolean().default(false), in: z.enum(['values', 'formulas']).default('values'), offset: z.number().int().min(0).default(0), limit: z.number().int().positive().max(500).default(100) }) },
  replace: { description: 'Replace text in values, formulas or both (as the Replace dialog does: * and ? stand for any text, wholeCell matches whole cells) in a bounded range. Strings are parsed as typed inputs. Confirm bulk replacement first.', schema: z.object({ sheet, range, text: z.string().min(1).max(500), replacement: z.string(), regex: z.boolean().default(false), caseSensitive: z.boolean().default(false), in: z.enum(['values', 'formulas', 'both']).default('values'), wholeCell: z.boolean().optional() }) },
  freeze_panes: { description: 'Freeze top rows/left columns by count; split:true splits the window there instead (panes scroll by themselves). Zero clears both.', schema: z.object({ sheet, rows: z.number().int().min(0).max(1048576).default(0), cols: z.number().int().min(0).max(16384).default(0), split: z.boolean().optional() }) },
  conditional_format: { description: 'Add/list/remove conditional formatting. Add: range + rules matching Mythra Ledger ConditionalFormatRule (cellIs, expression, colorScale, dataBar, containsText, top10, aboveAverage, duplicateValues, blanks, iconSet). Remove: id, or every rule touching range.', schema: z.object({ sheet, action: z.enum(['add', 'list', 'remove']), id: z.string().optional(), range: range.optional(), rules: z.array(record).optional(), priority: z.number().int().positive().optional(), stopIfTrue: z.boolean().optional() }) },
  data_validation: { description: 'Add/update/list/remove validation. data: {type:any|whole|decimal|list|date|time|textLength|custom,formulas:string[] (list: literal \"Yes,No\" or a reference with leading = like \"=$A$1:$A$5\"),operator?,allowBlank?,showDropdown?,errorMessage?,...}. range required when adding; remove takes id or range.', schema: z.object({ sheet, action: op, id: z.string().optional(), range: range.optional(), data: record.optional() }) },
  defined_name: { description: 'Add/update/list/remove a defined name. Formula is a reference or expression without =; use absolute references (Sheet1!$A$1:$A$9). sheetScoped restricts scope. create_from_selection names the cells of range after their labels (from: top, left, bottom, right; default guessed).', schema: z.object({ action: z.enum(['add', 'update', 'remove', 'list', 'create_from_selection']), range: range.optional(), from: z.array(z.enum(['top', 'left', 'bottom', 'right'])).min(1).optional(), comment: z.string().max(255).optional(), name: z.string().optional(), formula: z.string().optional(), sheet, sheetScoped: z.boolean().default(false) }) },
  ...tableRegistry,
  ...auditRegistry,
  ...whatifRegistry,
  ...formatRegistry,
  ...dataRegistry,
  ...objectRegistry,
  hyperlink: { description: 'Set/remove hyperlink on range top-left. target is https/mailto URL or #Sheet!A1; omit to remove.', schema: z.object({ sheet, range, target: z.string().optional(), tooltip: z.string().optional() }) },
  evaluate_formula: { description: 'Evaluate a scratch formula without writing any cell. at defaults to active cell.', schema: z.object({ sheet, formula: z.string(), at: z.string().optional() }) },
  recalculate: { description: 'Recalculate all formulas, or change the calculation options: mode, iterative (for circular references).', schema: z.object({ full: z.boolean().default(true), mode: z.enum(['automatic', 'exceptDataTables', 'manual']).optional(), iterative: z.object({ enabled: z.boolean(), maxIterations: z.number().int().min(1).max(32767), maxChange: z.number().min(0) }).partial().optional() }) },
  undo: { description: 'Undo only if the top undo step belongs to a Mythra Ledger Claude tool; never silently undoes the user\'s later edits.', schema: z.object({}) },
  redo: { description: 'Redo only if the top redo step belongs to a Mythra Ledger Claude tool.', schema: z.object({}) },
  create_new_workbook: { description: 'Replace an EMPTY or SAVED workbook only. Unsaved nonempty workbooks must be saved by user first. confirmed must be true after asking user.', schema: z.object({ confirmed: z.literal(true) }) },
  ...pivotRegistry, ...chartRegistry,
  ...protectionRegistry,
  ...windowRegistry,
  apply_operations: { description: 'Execute up to 50 mutating Mythra Ledger operations atomically in ONE undo step. No nested batches, undo/redo, selection/sheet activation, reads, recalculate or new workbook.', schema: z.object({ operations: z.array(z.object({ tool: z.string(), args: record })).min(1).max(50) }) }
}
export const toolRegistry = registry
export type ToolName = keyof typeof registry
export const toolNames = Object.keys(registry) as ToolName[]
export function isToolName(name: string): name is ToolName { return Object.hasOwn(registry, name) }
