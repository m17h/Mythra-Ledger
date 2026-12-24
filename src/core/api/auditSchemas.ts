/** Schemas of Claude's auditing, selection, paste and advanced-filter tools, and the shared shapes for filters and sorts. */
import { z } from 'zod'
import { color } from './formatSchemas'

const sheet = z.string().optional().describe('Sheet name; default active sheet')
const range = z.string().describe('A1 range, optionally Sheet!A1:B2')
/** A conditional-format icon, 0 = lowest. */
const icon = z.object({ set: z.string().describe('Icon set such as 3TrafficLights1, 3Arrows, 5Rating'), id: z.number().int().min(0).max(4).optional().describe('0 = lowest icon; omit for cells without an icon') })
/** The names of DYNAMIC_TYPES in commands/filterCriteria.ts (a test compares them); written out so that main loads no commands. */
export const dynamicTypes = [
  'tomorrow', 'today', 'yesterday', 'nextWeek', 'thisWeek', 'lastWeek', 'nextMonth', 'thisMonth', 'lastMonth', 'nextQuarter', 'thisQuarter', 'lastQuarter',
  'nextYear', 'thisYear', 'lastYear', 'yearToDate', 'Q1', 'Q2', 'Q3', 'Q4', 'M1', 'M2', 'M3', 'M4', 'M5', 'M6', 'M7', 'M8', 'M9', 'M10', 'M11', 'M12', 'aboveAverage', 'belowAverage'
] as const

/** Filter objects per column (set_autofilter: column letters, table tool: column names). */
export const filterColumns = z.record(z.string(), z.object({
  values: z.array(z.union([z.string(), z.number(), z.boolean(), z.null()])).optional().describe('Displayed texts to keep, "" = blanks'),
  dateGroups: z.array(z.object({ year: z.number().int(), month: z.number().int().min(1).max(12).optional(), day: z.number().int().min(1).max(31).optional() })).optional().describe('Years, months or days to keep; adds to values'),
  custom: z.array(z.object({ operator: z.string(), value: z.string() })).optional(),
  top10: z.object({ top: z.boolean(), percent: z.boolean(), value: z.number() }).optional(),
  color: z.object({ by: z.enum(['cell', 'font']), color: color.optional().describe('Omit for no fill / automatic') }).optional(),
  icon: icon.optional(),
  dynamic: z.object({ type: z.enum(dynamicTypes) }).optional().describe('today, thisMonth, yearToDate, Q1, M1 (January), aboveAverage, ...')
}))

export const sortKeys = z.array(z.object({
  column: z.string().optional().describe('Column letters (top to bottom sorts)'),
  row: z.number().int().positive().optional().describe('One-based row to compare (leftToRight sorts)'),
  descending: z.boolean().optional().describe('For colours and icons: the chosen look goes to the bottom'),
  by: z.enum(['value', 'cellColor', 'fontColor', 'icon']).optional(),
  color: color.optional().describe('Colour to bring on top; omit for no fill / automatic'),
  icon: icon.optional(),
  customList: z.string().optional().describe('Comma-separated order, e.g. High,Medium,Low')
})).min(1).max(64)

const checks = z.enum(['evalError', 'calculatedColumn', 'twoDigitTextYear', 'numberStoredAsText', 'formula', 'formulaRange', 'unlockedFormula', 'emptyCellReference'])

export const auditRegistry = {
  trace_formula: {
    description: 'Formula auditing: which cells a formula reads (precedents), which formulas read a cell (dependents), or the chain that brings an error into a cell (error). levels follows the trail further, also across sheets. circular lists the cells of circular references in the workbook. Read-only.',
    schema: z.object({ sheet, cell: z.string().optional().describe('A1 address; default active cell'), direction: z.enum(['precedents', 'dependents', 'error', 'circular']).default('precedents'), levels: z.number().int().min(1).max(50).default(1) })
  },
  check_errors: {
    description: 'Background error checks (the green triangles): list what looks wrong on the sheet or in range (error values, numbers stored as text, inconsistent formulas, formulas that omit adjacent cells, unlocked formulas, text dates with 2-digit years; emptyCellReference only when named in checks). fix repairs the cells of range: convert (text to number), copyAbove/copyLeft (formula from the neighbour), includeCells (widen the reference), lock, restoreColumn, year1900/year2000. ignore hides one check for range. Ask before changing formulas.',
    schema: z.object({
      sheet, action: z.enum(['list', 'fix', 'ignore']).default('list'), range: range.optional(), checks: z.array(checks).min(1).optional(),
      fix: z.enum(['convert', 'year1900', 'year2000', 'copyAbove', 'copyLeft', 'includeCells', 'lock', 'restoreColumn']).optional(), limit: z.number().int().min(1).max(1000).default(200)
    })
  },
  go_to_special: {
    description: 'Find and select cells by kind, as Home > Find & Select > Go To Special: notes, constants, formulas (both with types), blanks, currentRegion, currentArray, objects, rowDifferences, columnDifferences, precedents, dependents (allLevels), lastCell, visible, conditionalFormats, validation (same = only like cell). Searches range, or the whole used sheet without it. cell is the starting cell. Returns the areas; select:false only reports them.',
    schema: z.object({
      sheet, kind: z.enum(['notes', 'constants', 'formulas', 'blanks', 'currentRegion', 'currentArray', 'objects', 'rowDifferences', 'columnDifferences', 'precedents', 'dependents', 'lastCell', 'visible', 'conditionalFormats', 'validation']),
      range: range.optional(), cell: z.string().optional(), types: z.array(z.enum(['numbers', 'text', 'logicals', 'errors'])).min(1).optional(), allLevels: z.boolean().default(false), same: z.boolean().default(false), select: z.boolean().default(true)
    })
  },
  paste_special: {
    description: 'Copy source and paste it at range with Excel\'s Paste Special choices. Without what it is an ordinary paste, with copies of the drawing objects on the cells. what: all (without them), formulas, values, formats, comments, validation, noBorders, columnWidths, allAndColumnWidths, formulasAndNumberFormats, valuesAndNumberFormats, valuesAndFormats, allMergingConditionalFormats. operation combines with the cells there (add, subtract, multiply, divide; formulas are composed). link writes references to the source. cut moves the cells instead; formulas follow them. Rows hidden by a filter are not copied. range is the top-left cell, or a larger area to repeat the copy in.',
    schema: z.object({
      sheet, source: range, range,
      what: z.enum(['all', 'formulas', 'values', 'formats', 'comments', 'validation', 'noBorders', 'columnWidths', 'allAndColumnWidths', 'formulasAndNumberFormats', 'valuesAndNumberFormats', 'valuesAndFormats', 'allMergingConditionalFormats']).optional(),
      operation: z.enum(['none', 'add', 'subtract', 'multiply', 'divide']).default('none'), skipBlanks: z.boolean().default(false), transpose: z.boolean().default(false), link: z.boolean().default(false), cut: z.boolean().default(false)
    })
  },
  advanced_filter: {
    description: 'Data > Advanced: filter a list (range incl. headings) by a criteria range: headings on top, conditions below; cells of one row must all hold, rows are alternatives; a formula under a heading the list does not have is tested for each row. Hides the other rows, or with copyTo writes the matches there (a top-left cell, or headings that choose the columns); everything below copyTo is cleared, so that needs overwrite:true after asking the user when cells are in the way. unique drops duplicate rows. action clear shows all rows again.',
    schema: z.object({ sheet, action: z.enum(['apply', 'clear']).default('apply'), range: range.optional(), criteria: range.optional(), copyTo: range.optional(), unique: z.boolean().default(false), overwrite: z.boolean().default(false) })
  }
}
