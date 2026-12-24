/** Schemas of Claude's tools for cleaning data, sparklines and page setup (spread into the registry in schemas.ts). */
import { z } from 'zod'
import { color } from './formatSchemas'

const sheet = z.string().optional().describe('Sheet name; default active sheet')
const range = z.string().describe('A1 range, optionally Sheet!A1:B2')

/** `data` of the page_setup tool; null takes a setting away. */
export const pageSettings = z.strictObject({
  orientation: z.enum(['portrait', 'landscape']), paper: z.string().max(40), scale: z.number().int().min(10).max(400), fitToWidth: z.number().int().min(0).max(32767), fitToHeight: z.number().int().min(0).max(32767),
  margins: z.strictObject({ top: z.number().min(0).max(50), bottom: z.number().min(0).max(50), left: z.number().min(0).max(50), right: z.number().min(0).max(50), header: z.number().min(0).max(50), footer: z.number().min(0).max(50) }).partial(),
  printArea: z.string().max(8000), titleRows: z.string().max(40), titleColumns: z.string().max(40), rowBreaks: z.array(z.number().int().min(2).max(1048576)).max(1026), columnBreaks: z.array(z.string().max(3)).max(1026),
  header: z.string().max(1000), footer: z.string().max(1000), firstHeader: z.string().max(1000), firstFooter: z.string().max(1000), evenHeader: z.string().max(1000), evenFooter: z.string().max(1000), differentFirst: z.boolean(), differentOddEven: z.boolean(),
  gridlines: z.boolean(), headings: z.boolean(), centerHorizontally: z.boolean(), centerVertically: z.boolean(), firstPageNumber: z.number().int().min(0).max(32767), pageOrder: z.enum(['downThenOver', 'overThenDown']), blackAndWhite: z.boolean(), comments: z.enum(['atEnd', 'asDisplayed']), alignWithMargins: z.boolean(), scaleWithDocument: z.boolean()
})
/** Look of a sparkline group; null takes a colour away. */
export const sparklineLook = z.strictObject({
  color, negativeColor: color, markerColor: color, highColor: color, lowColor: color, firstColor: color, lastColor: color,
  markers: z.boolean(), highPoint: z.boolean(), lowPoint: z.boolean(), firstPoint: z.boolean(), lastPoint: z.boolean(), negativePoints: z.boolean(), showAxis: z.boolean(), rightToLeft: z.boolean(),
  lineWeight: z.number().min(0.25).max(1584), minAxis: z.union([z.enum(['individual', 'group']), z.number()]), maxAxis: z.union([z.enum(['individual', 'group']), z.number()]), displayEmptyCellsAs: z.enum(['gap', 'zero', 'span'])
}).partial()

const record = z.record(z.string(), z.unknown())
export const dataRegistry = {
  clean_data: {
    description: 'Data tools. remove_duplicates: keep the first row of each combination in range (or in the whole table that range lies in); columns = letters to compare, default all; ask first. text_to_columns: split the texts of one column at delimiter (default: guessed) into the cells to its right; region ("de-DE") when their numbers and dates are not written as in the US. flash_fill: fill the column of the cell range from the examples typed there.',
    schema: z.object({ sheet, action: z.enum(['remove_duplicates', 'text_to_columns', 'flash_fill']), range, columns: z.array(z.string()).min(1).optional(), hasHeader: z.boolean().optional().describe('Default: guessed'), delimiter: z.string().min(1).max(20).optional(), region: z.string().max(35).optional() })
  },
  sparkline: {
    description: 'Small charts in cells. add: data range (one row or column of it per cell of range) and type; update: type and/or look for the groups at range; clear; list. look: color, negativeColor, highColor, ..., markers, highPoint, lowPoint, firstPoint, lastPoint, negativePoints, showAxis, lineWeight, minAxis/maxAxis (individual, group or a number), displayEmptyCellsAs (gap, zero, span).',
    schema: z.object({ sheet, action: z.enum(['add', 'update', 'clear', 'list']), range: range.optional().describe('Cells that show the sparklines'), data: z.string().optional(), type: z.enum(['line', 'column', 'winLoss']).optional(), look: record.optional() })
  },
  page_setup: {
    description: 'How a sheet prints. get, or set data (what is not named stays, null removes): orientation, paper (A4, Letter, ...), scale (percent) or fitToWidth/fitToHeight (pages, 0 = any), margins {top,bottom,left,right,header,footer} in inches, printArea ("A1:F40", several with commas), titleRows ("1:2"), titleColumns ("A:A"), rowBreaks (one-based rows that start a page), columnBreaks (letters), header/footer and firstHeader, evenHeader, ... (Excel codes &L &C &R &P &N &D &F &A), differentFirst, differentOddEven, gridlines, headings, centerHorizontally, centerVertically, firstPageNumber, pageOrder, blackAndWhite, comments (atEnd of the sheet, or asDisplayed: notes in view).',
    schema: z.object({ sheet, action: z.enum(['get', 'set']).default('set'), data: record.optional() })
  }
}
