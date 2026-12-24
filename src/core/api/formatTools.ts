/** Claude's rich text, cell style and theme tools: thin wrappers over the commands the ribbon uses. */
import * as cmd from '../commands'
import { cellKey, formatAddress, formatRange, iterateRange, rangeSize, type RangeAddress } from '../model/address'
import { findCellStyle, styleGallery } from '../model/cellStyles'
import { fontAt, runsOf, segments } from '../model/richText'
import type { FrozenStyle } from '../model/styles'
import type { Sheet } from '../model/sheet'
import type { ThemeColors } from '../model/theme'
import { BUILTIN_THEMES, COLOR_SETS, FONT_PAIRS } from '../model/themes'
import type { CellStyle, CellValue } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { ToolContext, ToolResult } from './index'
import { need, target } from './index'
import { styleSchema, type toolRegistry } from './schemas'

const opts = { origin: 'claude' as const }
type Args<K extends 'rich_text' | 'cell_style' | 'theme'> = ReturnType<(typeof toolRegistry)[K]['schema']['parse']>
const LIMIT = 10000

/** A cell's formatting as Claude reads it: runs as pieces of text, nothing of the file's own notes. */
export function readableStyle(style: FrozenStyle, value: CellValue, formula?: string): Record<string, unknown> {
  const { rich: _rich, native: _native, ...rest } = style
  const runs = runsOf(style, value, formula)
  return runs ? { ...rest, runs: pieces(style, value as string, runs) } : rest
}
const pieces = (style: FrozenStyle, text: string, runs: NonNullable<ReturnType<typeof runsOf>>) =>
  segments(text, runs).map((s) => ({ text: s.text, ...(s.font ? { font: s.font } : style.font ? { font: style.font } : {}) }))

function small(r: RangeAddress): void {
  const { rows, cols } = rangeSize(r)
  if (rows * cols > LIMIT) throw new Error(`Range exceeds ${LIMIT} cells. Split into smaller ranges.`)
}

export function richTextTool(ctx: ToolContext, a: Args<'rich_text'>): ToolResult {
  const wb = ctx.wb, { s, r } = target(ctx, a.range, a.sheet)
  small(r)
  const where = { sheet: s.name, range: formatRange(r) }
  const texts = () => [...iterateRange(r)].flatMap((p) => {
    const c = s.cells.peek(cellKey(p.row, p.col))
    return c && c.formula === undefined && typeof c.value === 'string' && c.value ? [{ ...p, text: c.value }] : []
  })
  switch (a.action) {
    case 'list': return { ...where, items: texts().flatMap((c) => { const runs = cmd.cellRuns(wb, s.id, c.row, c.col); return runs ? [{ address: formatAddress(c), runs: pieces(wb.styles.get(s.styleIdAt(c.row, c.col)), c.text, runs) }] : [] }) }
    case 'set': {
      const { row, col } = r.start, runs = need(a.runs, 'runs')
      if (rangeSize(r).rows * rangeSize(r).cols > 1) throw new Error('set writes one cell; give its address.')
      const text = runs.map((x) => x.text).join(''), own = wb.styles.get(s.styleIdAt(row, col)).font
      let at = 0
      const list = runs.map((x) => { const run = { at, ...(x.font ? { font: { ...fontAt(undefined, 0, own), ...x.font } } : {}) }; at += x.text.length; return run })
      // Behind an apostrophe: always text, also when it looks like a number, a date or a formula.
      cmd.setCellRich(wb, s.id, row, col, `'${text}`, list.map((x) => ({ ...x, at: x.at && x.at + 1 })), opts)
      return { message: `Wrote formatted text to ${s.name}!${formatAddress(r.start)}`, ...where }
    }
    case 'format': {
      const parts = need(a.parts, 'parts')
      if (parts.some((p) => (p.match === undefined) === (p.start === undefined))) throw new Error('Each part needs either match or start.')
      let cells = 0
      for (const c of texts()) {
        const found = parts.flatMap((p) => {
          if (p.start !== undefined) return p.start <= c.text.length ? [{ start: p.start - 1, length: p.length, font: p.font }] : []
          const all: { start: number; length: number; font: typeof p.font }[] = []
          for (let i = c.text.indexOf(p.match!); i >= 0; i = c.text.indexOf(p.match!, i + p.match!.length)) all.push({ start: i, length: p.match!.length, font: p.font })
          return p.occurrence ? all.slice(p.occurrence - 1, p.occurrence) : all
        })
        if (!found.length) continue
        cmd.formatCellText(wb, s.id, c.row, c.col, found, opts)
        cells++
      }
      if (!cells) throw new Error('No text in the range has these parts. Only text constants can have formatting for single characters.')
      return { message: `Formatted text in ${cells} cell(s)`, ...where }
    }
    case 'clear': {
      let cells = 0
      for (const c of texts()) if (cmd.cellRuns(wb, s.id, c.row, c.col)) { cmd.setCellRich(wb, s.id, c.row, c.col, `'${c.text}`, [], opts); cells++ }
      return { message: `Removed text formatting from ${cells} cell(s)`, ...where }
    }
  }
}

export function cellStyleTool(ctx: ToolContext, a: Args<'cell_style'>): ToolResult {
  const wb = ctx.wb
  if (a.action === 'list') return { items: styleGallery(wb.props).map((g) => ({ group: g.label, styles: g.styles.map((x) => x.name) })) }
  const look = (s: Sheet, r: RangeAddress): CellStyle => wb.styles.get(s.styleIdAt(r.start.row, r.start.col)) as CellStyle
  const name = need(a.name, 'name'), style = a.style && (styleSchema.parse(a.style) as CellStyle)
  if (a.action !== 'create' && !findCellStyle(wb.props, name)) throw new Error(`There is no cell style named "${name}". Use action "list".`)
  switch (a.action) {
    case 'apply': {
      const { s, r } = target(ctx, need(a.range, 'range'), a.sheet)
      cmd.applyCellStyle(wb, s.id, [r], name, opts)
      return { message: `Applied ${name}`, sheet: s.name, range: formatRange(r) }
    }
    case 'create': {
      const at = a.range ? target(ctx, a.range, a.sheet) : undefined
      if (!style && !at) throw new Error('style or range is required')
      cmd.createCellStyle(wb, { name, style: style ?? look(at!.s, at!.r), parts: a.parts }, opts)
      return { message: `Created cell style ${name.trim()}` }
    }
    case 'update': {
      if (!style && !a.newName && !a.parts) throw new Error('style, parts or newName is required')
      cmd.modifyCellStyle(wb, name, { ...(style ? { style } : {}), ...(a.parts ? { parts: a.parts } : {}), ...(a.newName ? { name: a.newName } : {}) }, opts)
      return { message: `Updated cell style ${a.newName ?? name}` }
    }
    case 'duplicate': return { message: 'Duplicated cell style', name: cmd.duplicateCellStyle(wb, name, a.newName, opts) }
    case 'delete': cmd.deleteCellStyle(wb, name, opts); return { message: `Deleted cell style ${name}; its cells use Normal now` }
  }
}

const named = <T extends { name: string }>(list: readonly T[], name: string, what: string): T => {
  const hit = list.find((x) => x.name.toLowerCase() === name.trim().toLowerCase())
  if (!hit) throw new Error(`There is no ${what} named "${name}". Available: ${list.map((x) => x.name).join(', ')}`)
  return hit
}
const current = (wb: Workbook) => { const t = wb.theme; return { name: t.name, colorSet: t.colorScheme, colors: t.colors, fontSet: t.fontScheme, fonts: { major: t.major, minor: t.minor } } }

export function themeTool(ctx: ToolContext, a: Args<'theme'>): ToolResult {
  const wb = ctx.wb
  if (a.action === 'list') return { current: current(wb), themes: BUILTIN_THEMES.map((t) => t.name), colorSets: COLOR_SETS.map((c) => c.name), fontSets: FONT_PAIRS.map((f) => f.name) }
  if (a.theme === undefined && a.colors === undefined && a.fonts === undefined) throw new Error('theme, colors or fonts is required')
  // Everything is looked up before the first change.
  const theme = a.theme === undefined ? undefined : named(BUILTIN_THEMES, a.theme, 'theme')
  const set = typeof a.colors === 'string' ? named(COLOR_SETS, a.colors, 'colour set') : undefined
  const pair = typeof a.fonts === 'string' ? named(FONT_PAIRS, a.fonts, 'font set') : typeof a.fonts === 'object' ? { name: 'Custom', ...a.fonts } : undefined
  if (theme) cmd.setTheme(wb, theme, opts)
  if (set) cmd.setThemeColors(wb, set.name, set.colors, opts)
  else if (a.colors) cmd.setThemeColors(wb, 'Custom', { ...wb.theme.colors, ...(a.colors as Partial<ThemeColors>) }, opts)
  if (pair) cmd.setThemeFonts(wb, pair.name, pair.major, pair.minor, opts)
  return { message: 'Changed the theme', ...current(wb) }
}
