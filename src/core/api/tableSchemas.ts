/** Schemas of Claude's tools for tables, outlines and subtotals (spread into the registry in schemas.ts). */
import { z } from 'zod'

const sheet = z.string().optional().describe('Sheet name; default active sheet')
const range = z.string().describe('A1 range, optionally Sheet!A1:B2')
const line = z.union([z.number().int().positive(), z.string()])

export const filterColumns = z.record(z.string(), z.object({
  values: z.array(z.union([z.string(), z.number(), z.boolean(), z.null()])).optional(),
  custom: z.array(z.object({ operator: z.string(), value: z.string() })).optional(),
  top10: z.object({ top: z.boolean(), percent: z.boolean(), value: z.number() }).optional()
}))
/** On the write tools: take cells beside a table into it and fill calculated columns, as typing does. */
export const expandTables = z.boolean().default(true)

const totals = z.enum(['none', 'average', 'count', 'countNums', 'max', 'min', 'sum', 'stdDev', 'var', 'custom'])
const tableColumn = z.object({
  name: z.string().min(1).optional(), totalsFunction: totals.optional(), totalsFormula: z.string().optional(),
  calculatedFormula: z.string().optional()
})
const tableData = z.object({
  name: z.string().optional(), columns: z.array(tableColumn).min(1).optional(),
  headerRow: z.boolean().optional(), totalsRow: z.boolean().optional(), styleName: z.string().nullable().optional(),
  showBandedRows: z.boolean().optional(), showBandedColumns: z.boolean().optional(), showFirstColumn: z.boolean().optional(), showLastColumn: z.boolean().optional(),
  filterButton: z.boolean().optional()
}).strict()

export const tableRegistry = {
  table: {
    description: 'Excel tables. Identify a table by id or its name in "table". Actions: list; add (range incl. header row; hasHeaders:false inserts a header row above; data optional); update (data: name, styleName e.g. TableStyleMedium2/TableStyleLight9/TableStyleDark1 or null for none, headerRow, totalsRow, showBandedRows, showBandedColumns, showFirstColumn, showLastColumn, filterButton, columns: one entry per column in order with name/totalsFunction/totalsFormula/calculatedFormula); set_totals (column + totalsFunction, custom needs formula; turns the total row on and writes SUBTOTAL formulas); set_formula (column + formula such as =[@Qty]*[@Price] fills the whole column); rename_column (column, name); resize (range incl. header); insert_rows/delete_rows (at = one-based SHEET row, count); insert_columns (before = column name, omit for the right edge; name); delete_columns (column); filter (columns maps COLUMN NAMES to filter objects and hides other rows; omit to clear); remove = convert to a normal range, cells are kept. Structured references (Table1[Qty], Table1[@Qty], Table1[#Totals]) follow renames. Confirm deletes first.',
    schema: z.object({
      sheet, action: z.enum(['add', 'update', 'remove', 'list', 'resize', 'rename_column', 'set_totals', 'set_formula', 'insert_rows', 'delete_rows', 'insert_columns', 'delete_columns', 'filter']),
      id: z.string().optional(), table: z.string().optional(), range: range.optional(), hasHeaders: z.boolean().default(true), data: tableData.optional(),
      column: z.string().optional(), name: z.string().optional(), totalsFunction: totals.optional(), formula: z.string().optional(),
      at: z.number().int().positive().optional(), count: z.number().int().positive().max(10000).default(1), before: z.string().optional(),
      columns: filterColumns.optional()
    })
  },
  outline: {
    description: 'Group rows or columns into an outline (up to 7 nested groups). group/ungroup need axis, from, to (one-based row numbers or column letters); collapse/expand hide or show the group at range (a cell in it or its summary line); level shows the outline down to that level (1 = summaries only); auto builds groups from the formulas (optional range); clear removes groups (optional range); settings: summaryAbove / summaryLeft; list returns the groups.',
    schema: z.object({
      sheet, action: z.enum(['group', 'ungroup', 'collapse', 'expand', 'level', 'auto', 'clear', 'settings', 'list']), axis: z.enum(['row', 'col']).optional(),
      from: line.optional(), to: line.optional(), range: range.optional(), level: z.number().int().min(1).max(8).optional(), summaryAbove: z.boolean().optional(), summaryLeft: z.boolean().optional()
    })
  },
  subtotal: {
    description: 'Data > Subtotal: insert SUBTOTAL rows at each change in groupBy plus a grand total, and outline the list. range includes the header row; sort by groupBy first. groupBy/columns are column LETTERS. replace removes existing subtotals first. action remove takes all subtotals out again. Not available inside a table.',
    schema: z.object({
      sheet, action: z.enum(['add', 'remove']).default('add'), range, groupBy: z.string().optional(), columns: z.array(z.string()).min(1).optional(),
      function: z.enum(['sum', 'count', 'average', 'max', 'min', 'product', 'countNums', 'stdDev', 'stdDevp', 'var', 'varp']).default('sum'),
      replace: z.boolean().default(true), pageBreaks: z.boolean().default(false), summaryBelow: z.boolean().default(true)
    })
  }
}
