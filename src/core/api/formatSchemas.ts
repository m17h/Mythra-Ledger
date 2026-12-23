/** Schemas for formatting: colours, fonts, fills and Claude's rich text, cell style and theme tools. */
import { z } from 'zod'
import { THEME_SLOTS } from '../model/theme'

const sheet = z.string().optional().describe('Sheet name; default active sheet')
const range = z.string().describe('A1 range, optionally Sheet!A1:B2')

/** "#RRGGBB" or a theme colour with an optional tint. */
export const color = z.string().regex(new RegExp(`^(#[0-9a-fA-F]{6}|theme:(${THEME_SLOTS.join('|')})(:-?(0|1|0?\\.\\d+))?)$`), 'Use #RRGGBB or a theme colour such as theme:accent1 or theme:accent1:0.6 (tint -1 darkest to 1 lightest)')
const hex = z.string().regex(/^#[0-9a-f]{6}$/i)

const PATTERNS = ['none', 'solid', 'darkGray', 'mediumGray', 'lightGray', 'gray125', 'gray0625', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis'] as const
const share = z.number().min(0).max(1)
const stops = z.array(z.object({ position: share, color })).min(2).max(10)
const gradient = z.discriminatedUnion('type', [
  z.object({ type: z.literal('linear'), degree: z.number().min(0).max(360).optional().describe('0 left to right, 90 top to bottom'), stops }),
  z.object({ type: z.literal('path'), left: share.optional(), right: share.optional(), top: share.optional(), bottom: share.optional(), stops })
]).describe('Replaces the plain colour. path: from an inner rectangle (sides as fractions of the cell, all 0.5 = centre) outwards')

const borderStyle = z.enum(['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'])
export const edge = z.object({ style: borderStyle, color: color.optional() })
export const fontSchema = z.object({
  name: z.string().optional(), scheme: z.enum(['minor', 'major']).optional().describe('Theme font instead of name: minor = body, major = headings'),
  size: z.number().positive().max(409).optional(), bold: z.boolean().optional(), italic: z.boolean().optional(),
  underline: z.enum(['single', 'double', 'singleAccounting', 'doubleAccounting']).optional(), strike: z.boolean().optional(), color: color.optional(), vertAlign: z.enum(['superscript', 'subscript']).optional()
})
export const fillSchema = z.object({ color: color.optional().describe('With a pattern: the colour of its lines'), pattern: z.enum(PATTERNS).optional(), patternColor: color.optional().describe('What shows behind the lines of a pattern'), gradient: gradient.optional() })
export const borderSchema = z.object({ top: edge.optional(), bottom: edge.optional(), left: edge.optional(), right: edge.optional(), diagonal: edge.optional(), diagonalUp: z.boolean().optional(), diagonalDown: z.boolean().optional() })

/** The tools; `style` is the style patch schema of schemas.ts. */
export const formatRegistry = <S extends z.ZodType>(style: S) => ({
  rich_text: {
    description: 'Formatting of parts of a cell\'s text. set: write runs [{text,font?}] into one cell (a run without font looks like the cell). format: change the font of parts of text already in the cells: by match (the piece of text; every occurrence unless occurrence says which, 1 = first) or start (ONE-based character) and length. clear: back to one look. list: the runs of the cells that have any. Only text constants, not numbers or formulas. Writing a new value drops the runs.',
    schema: z.object({
      sheet, range, action: z.enum(['set', 'format', 'clear', 'list']),
      runs: z.array(z.object({ text: z.string().min(1), font: fontSchema.optional() })).min(1).max(1000).optional(),
      parts: z.array(z.object({ match: z.string().min(1).optional(), occurrence: z.number().int().positive().optional(), start: z.number().int().positive().optional(), length: z.number().int().positive().optional(), font: fontSchema })).min(1).max(200).optional()
    })
  },
  cell_style: {
    description: 'Named cell styles (Good, Bad, Neutral, Input, Heading 1, Total, "20% - Accent1", Currency, ...). list: all names. apply: to range. create: from style, or from the look of the top-left cell of range. update: new style replaces the old definition and the cells that use it follow, except where they were formatted by hand; newName renames. duplicate, delete (its cells go back to Normal). parts limits what the style sets.',
    schema: z.object({
      sheet, action: z.enum(['list', 'apply', 'create', 'update', 'duplicate', 'delete']), range: range.optional(), name: z.string().optional(), newName: z.string().optional(),
      style: style.optional(), parts: z.array(z.enum(['number', 'alignment', 'font', 'border', 'fill', 'protection'])).min(1).optional()
    })
  },
  theme: {
    description: 'The workbook theme: colours and fonts that everything formatted with theme colours or fonts follows (cells, tables, charts). list: the current theme with its colours, and the built-in names. set: theme (built-in name, colours and fonts together), and/or colors (built-in colour set name, or an object that changes single colours: dk1, lt1, dk2, lt2, accent1-6, hlink, folHlink), and/or fonts (built-in name or {major,minor}).',
    schema: z.object({
      action: z.enum(['list', 'set']), theme: z.string().optional(),
      colors: z.union([z.string(), z.partialRecord(z.enum(THEME_SLOTS), hex)]).optional(),
      fonts: z.union([z.string(), z.object({ major: z.string().min(1), minor: z.string().min(1) })]).optional()
    })
  }
})
