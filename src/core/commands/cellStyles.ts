/** Cell styles and workbook themes: apply, create, change, delete; switch theme, colours and fonts. */
import { accountingCode, US, userRegion } from '../locale/region'
import { iterateRange, MAX_COLS, MAX_ROWS, type RangeAddress } from '../model/address'
import { digitPixels, refitPixels, standardPixels, standardRowPixels } from '../io/colWidths'
import { builtinStyle, findCellStyle, followStyle, isNormal, NORMAL, overDefaultFont, STYLE_PARTS, withCellStyle } from '../model/cellStyles'
import type { FrozenStyle } from '../model/styles'
import { refitRows } from './autoHeight'
import { THEME_SLOTS, type ThemeColors, type WorkbookTheme } from '../model/theme'
import type { CellStyle, NamedStyle, StylePart, WorkbookProps } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { CmdOpts } from './index'
import { lockedStyle, PROTECTED_CELL, protectionOf } from '../model/protection'

const origin = (opts?: CmdOpts) => opts?.origin ?? 'user'
const isFullCols = (r: RangeAddress) => r.start.row === 0 && r.end.row === MAX_ROWS - 1
const isFullRows = (r: RangeAddress) => r.start.col === 0 && r.end.col === MAX_COLS - 1
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase()

function need(wb: Workbook, name: string): NamedStyle {
  const s = findCellStyle(wb.props, name)
  if (!s) throw new Error(`There is no cell style named "${name}"`)
  return s
}

/** Apply a cell style: its kinds of formatting replace those of the cells, the others stay. */
export function applyCellStyle(wb: Workbook, sheetId: string, ranges: RangeAddress[], name: string, opts?: CmdOpts): void {
  const known = need(wb, name), sheet = wb.getSheet(sheetId)!
  // Currency is the user's one, and the workbook keeps which one that was.
  const money = userRegion() !== US && (known.builtinId === 4 || known.builtinId === 7) && !wb.props.cellStyles?.some((x) => same(x.name, known.name))
  const s: NamedStyle = money ? { ...known, custom: true, style: { ...known.style, numberFormat: accountingCode(known.builtinId === 7 ? 0 : undefined, userRegion()) } } : known
  const ids = new Map<number, number>()
  const styled = (id: number) => {
    let next = ids.get(id)
    if (next === undefined) ids.set(id, (next = wb.styles.intern(withCellStyle(wb.styles.get(id), s))))
    return next
  }
  wb.transact(opts?.label ?? `Style ${s.name}`, () => {
    if (money) putStyles(wb, [...(wb.props.cellStyles ?? []), s])
    for (const range of ranges) {
      if (isFullCols(range) || isFullRows(range)) {
        const shown = [...sheet.cellsInRange(range)].map(([a]) => [a.row, a.col, sheet.styleIdAt(a.row, a.col)] as const)
        if (isFullCols(range)) for (let c = range.start.col; c <= range.end.col; c++) wb.setColStyle(sheetId, c, styled(sheet.colStyles.get(c) ?? 0))
        else for (let r = range.start.row; r <= range.end.row; r++) wb.setRowStyle(sheetId, r, styled(sheet.rowStyles.get(r) ?? 0))
        for (const [row, col, id] of shown) wb.setCellStyleId(sheetId, row, col, styled(id))
      } else for (const a of iterateRange(range)) wb.setCellStyleId(sheetId, a.row, a.col, styled(sheet.styleIdAt(a.row, a.col)))
    }
  }, origin(opts))
}

/** Change the interned styles of every cell, row and column that `next` maps to something else. */
function restyle(wb: Workbook, next: (s: FrozenStyle) => CellStyle | null): void {
  const count = wb.styles.size
  const map = new Map<number, number>()
  for (let id = 0; id < count; id++) {
    const s = id && !wb.styles.isExplicitDefault(id) ? next(wb.styles.get(id)) : null
    const to = s ? wb.styles.intern(s) : id
    if (to !== id) map.set(id, to)
  }
  if (!map.size) return
  // The look may change on protected sheets, what is locked there may not.
  if (wb.guards && wb.sheets.some((s) => protectionOf(s)))
    for (const [a, b] of map) if (lockedStyle(wb, a) !== lockedStyle(wb, b) || !!wb.styles.get(a).protection?.hidden !== !!wb.styles.get(b).protection?.hidden) throw new Error(PROTECTED_CELL)
  wb.unguarded(() => replaceStyles(wb, map))
}

function replaceStyles(wb: Workbook, map: Map<number, number>): void {
  for (const sheet of wb.sheets) {
    for (const [i, id] of [...sheet.colStyles]) if (map.has(id)) wb.setColStyle(sheet.id, i, map.get(id))
    for (const [i, id] of [...sheet.rowStyles]) if (map.has(id)) wb.setRowStyle(sheet.id, i, map.get(id))
    const hits: [number, number][] = []
    for (const key of sheet.cells.keys()) {
      const to = map.get(sheet.cells.styleIdOf(Math.floor(key / MAX_COLS), key % MAX_COLS) ?? 0)
      if (to !== undefined) hits.push([key, to])
    }
    for (const [key, to] of hits) wb.setCellStyleId(sheet.id, Math.floor(key / MAX_COLS), key % MAX_COLS, to)
  }
}

const putStyles = (wb: Workbook, list: NamedStyle[]) => wb.setWorkbookProps({ ...wb.props, cellStyles: list.length ? list : undefined })
const others = (wb: Workbook, name: string) => (wb.props.cellStyles ?? []).filter((s) => !same(s.name, name))

/** Only the kinds of formatting a style includes, and nothing that belongs to a single cell. */
function definition(style: CellStyle, parts: StylePart[]): CellStyle {
  return withCellStyle({}, { name: '', style, parts, builtinId: 0 })
}

export interface CellStyleInput { name: string; style: CellStyle; parts?: StylePart[] }

function checkName(wb: Workbook, name: string, except?: string): string {
  const n = name.trim()
  if (!n) throw new Error('A cell style needs a name')
  if (n.length > 255) throw new Error('The name of a cell style can have at most 255 characters')
  if ((except === undefined || !same(n, except)) && findCellStyle(wb.props, n)) throw new Error(`There already is a cell style named "${n}"`)
  return n
}

export function createCellStyle(wb: Workbook, s: CellStyleInput, opts?: CmdOpts): void {
  const name = checkName(wb, s.name), parts = s.parts ?? STYLE_PARTS
  wb.transact(opts?.label ?? 'New cell style', () => putStyles(wb, [...(wb.props.cellStyles ?? []), { name, parts, style: definition(s.style, parts) }]), origin(opts))
}

/** Change a style; cells that use it follow, except where they were formatted by hand. */
export function modifyCellStyle(wb: Workbook, name: string, change: Partial<CellStyleInput>, opts?: CmdOpts): void {
  const was = need(wb, name)
  if (change.name !== undefined && !same(change.name, was.name) && was.builtinId !== undefined) throw new Error('Built-in cell styles cannot be renamed; duplicate the style instead')
  const parts = isNormal(was) ? STYLE_PARTS : change.parts ?? was.parts
  const now: NamedStyle = {
    ...was, parts,
    name: change.name === undefined ? was.name : checkName(wb, change.name, was.name),
    style: definition(change.style ?? was.style, parts),
    ...(was.builtinId === undefined ? {} : { custom: true })
  }
  wb.transact(opts?.label ?? 'Modify cell style', () => {
    if (isNormal(was)) return changeNormal(wb, was, now)
    const before = wb.props
    putStyles(wb, [...others(wb, was.name), now])
    restyle(wb, (s) => (s.named !== undefined && same(s.named, was.name) ? followStyle(s, was, now, before) : null))
  }, origin(opts))
}

type DefaultFont = WorkbookProps['defaultFont']

/** Widths and heights count digits and lines of the default font: the sheets keep them when the font changes. */
function refitSheets(wb: Workbook, from: DefaultFont, to: DefaultFont): void {
  const was = digitPixels(from), now = digitPixels(to), h0 = standardRowPixels(from), h1 = standardRowPixels(to)
  wb.unguarded(() => {
    for (const s of wb.sheets) {
      if (was !== now) {
        const d = s.props.defaultColWidth
        wb.setSheetProp(s.id, 'defaultColWidth', d === standardPixels(was) ? standardPixels(now) : refitPixels(d, was, now))
        for (const [c, w] of [...s.colWidths]) wb.setColWidth(s.id, c, refitPixels(w, was, now), s.bestFit.has(c))
      }
      if (h0 !== h1 && Math.abs(s.props.defaultRowHeight - h0) <= 1) wb.setSheetProp(s.id, 'defaultRowHeight', h1)
    }
    if (from.name !== to.name || from.size !== to.size) refitRows(wb)
  })
}

/**
 * Normal is the look of every unformatted cell. Name and size of its font are the workbook's default
 * font; the rest is what style 0 shows (StyleTable.setNormal). Formatted cells follow in the kinds of
 * formatting that still were Normal's.
 */
function changeNormal(wb: Workbook, was: NamedStyle, now: NamedStyle): void {
  const before = wb.props, old = before.defaultFont, font = now.style.font ?? {}
  const scheme = font.scheme ?? (font.name === undefined ? old.scheme : undefined)
  const next: DefaultFont = { name: scheme ? wb.theme[scheme] : font.name ?? old.name, size: font.size ?? old.size, ...(scheme ? { scheme } : {}), ...(old.color !== undefined && font.color === old.color ? { color: old.color } : {}) }
  const own = overDefaultFont(font, next), { font: _f, ...look } = now.style, style: CellStyle = { ...look, ...(own ? { font: own } : {}) }
  const normal: NamedStyle = { ...now, style, custom: true }
  if (wb.guards && wb.sheets.some((s) => protectionOf(s)) && JSON.stringify(style.protection ?? {}) !== JSON.stringify(was.style.protection ?? {})) throw new Error(PROTECTED_CELL)
  const rest = others(wb, was.name), list = Object.keys(style).length ? [...rest, normal] : rest
  wb.setWorkbookProps({ ...before, defaultFont: next, cellStyles: list.length ? list : undefined })
  restyle(wb, (s) => {
    // Cells from a file spell the default font out.
    let out = s as CellStyle
    const f = s.font, name = f?.name ?? (f?.scheme ? wb.theme[f.scheme] : old.name)
    if (f && (f.size === old.size || f.size === undefined) && name === old.name && (f.size !== undefined || f.name !== undefined || f.scheme)) {
      const { name: _n, scheme: _s, size: _z, ...own } = f
      out = { ...out, font: own }
    }
    if (s.named === undefined) out = followStyle(out as FrozenStyle, was, { ...normal, style }, before)
    return out === s ? null : out
  })
  refitSheets(wb, old, next)
}

export function duplicateCellStyle(wb: Workbook, name: string, as?: string, opts?: CmdOpts): string {
  const s = need(wb, name)
  let copy = as
  for (let i = 2; copy === undefined; i++) if (!findCellStyle(wb.props, `${s.name} ${i}`)) copy = `${s.name} ${i}`
  createCellStyle(wb, { name: copy, style: s.style as CellStyle, parts: s.parts }, { label: 'Duplicate cell style', ...opts })
  return copy
}

/** Delete a style: its cells go back to Normal, except for what was formatted by hand. */
export function deleteCellStyle(wb: Workbook, name: string, opts?: CmdOpts): void {
  const was = need(wb, name)
  if (isNormal(was)) throw new Error('The Normal style cannot be deleted')
  wb.transact(opts?.label ?? 'Delete cell style', () => {
    const before = wb.props
    // A built-in style stays known, out of sight, as Excel keeps it in the file.
    putStyles(wb, [...others(wb, was.name), ...(was.builtinId === undefined ? [] : [{ ...(builtinStyle(was.name) ?? was), hidden: true }])])
    restyle(wb, (s) => (s.named !== undefined && same(s.named, was.name) ? followStyle(s, was, NORMAL, before) : null))
  }, origin(opts))
}

/** Take over the cell styles of another workbook. `replace`: styles with the same name change to the other's look. */
export function mergeCellStyles(wb: Workbook, from: Pick<WorkbookProps, 'cellStyles'>, replace: boolean, opts?: CmdOpts): number {
  let n = 0
  wb.transact(opts?.label ?? 'Merge styles', () => {
    for (const s of from.cellStyles ?? []) {
      if (isNormal(s)) continue
      const own = wb.props.cellStyles?.find((x) => same(x.name, s.name))
      if (!own && s.builtinId === undefined) createCellStyle(wb, { ...s, style: s.style }, opts)
      else if (!own && !s.custom) continue
      else if (replace || !own) modifyCellStyle(wb, s.name, { style: s.style, parts: s.parts }, opts)
      else continue
      n++
    }
  }, origin(opts))
  return n
}

// ---- themes -------------------------------------------------------------------------------------

function putTheme(wb: Workbook, theme: WorkbookTheme, label: string, opts?: CmdOpts): void {
  for (const slot of THEME_SLOTS) if (!/^#[0-9a-f]{6}$/i.test(theme.colors[slot] ?? '')) throw new Error(`The theme colour ${slot} must be written like #4472C4`)
  if (!theme.major.trim() || !theme.minor.trim()) throw new Error('A theme needs a font for headings and one for the body')
  const font = wb.props.defaultFont
  // One property: colours and fonts that refer to the theme change without touching a cell.
  const next = font.scheme ? { ...font, name: theme[font.scheme] } : font
  wb.transact(opts?.label ?? label, () => {
    wb.setWorkbookProps({ ...wb.props, theme, defaultFont: next })
    refitSheets(wb, font, next)
  }, origin(opts))
}
export const setTheme = (wb: Workbook, theme: WorkbookTheme, opts?: CmdOpts): void => putTheme(wb, theme, `Theme ${theme.name}`, opts)
export const setThemeColors = (wb: Workbook, name: string, colors: ThemeColors, opts?: CmdOpts): void =>
  putTheme(wb, { ...wb.theme, colorScheme: name, colors }, `Theme colors ${name}`, opts)
export const setThemeFonts = (wb: Workbook, name: string, major: string, minor: string, opts?: CmdOpts): void =>
  putTheme(wb, { ...wb.theme, fontScheme: name, major, minor }, `Theme fonts ${name}`, opts)
