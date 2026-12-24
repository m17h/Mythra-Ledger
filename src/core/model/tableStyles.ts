/**
 * Excel's built-in table styles (TableStyleLight1-21, Medium1-28, Dark1-11) as data, and the style a
 * table gives one of its cells. The cell's own formatting always wins over the table style, property
 * by property (see grid/render.ts and print/printRender.ts); conditional formats go on top.
 */
import type { BorderEdge, BorderStyle, FontStyle, TableDef, WorkbookProps } from './types'
import { OFFICE_THEME, resolveColor, themeColor, type ThemeColors, type ThemeSlot } from './theme'

/** One element of a table style ("wholeTable", "headerRow", ...). Edges are those of the element's block. */
export interface TableElement {
  fill?: string
  color?: string
  bold?: boolean
  italic?: boolean
  underline?: FontStyle['underline']
  strike?: boolean
  top?: BorderEdge
  bottom?: BorderEdge
  left?: BorderEdge
  right?: BorderEdge
  /** Lines between the rows / columns of the element's block. */
  horizontal?: BorderEdge
  vertical?: BorderEdge
}

export interface TableStyleDef {
  name: string
  wholeTable?: TableElement
  headerRow?: TableElement
  totalRow?: TableElement
  firstColumn?: TableElement
  lastColumn?: TableElement
  /** Odd stripes (the first data row / column is striped). Even stripes keep the whole-table look, or that of `…Stripe2`. */
  rowStripe?: TableElement
  columnStripe?: TableElement
  rowStripe2?: TableElement
  columnStripe2?: TableElement
  /** Rows / columns of an odd and an even stripe; absent: one each. */
  rowBands?: [number, number]
  columnBands?: [number, number]
  firstHeaderCell?: TableElement
  lastHeaderCell?: TableElement
  firstTotalCell?: TableElement
  lastTotalCell?: TableElement
}

/** Elements of a style as files name them, in the order of ST_TableStyleType; pivot/styles.ts numbers them the same way. */
export const STYLE_ELEMENTS: readonly string[] = [
  'wholeTable', 'headerRow', 'totalRow', 'firstColumn', 'lastColumn', 'firstRowStripe', 'secondRowStripe', 'firstColumnStripe', 'secondColumnStripe',
  'firstHeaderCell', 'lastHeaderCell', 'firstTotalCell', 'lastTotalCell', 'firstSubtotalColumn', 'secondSubtotalColumn', 'thirdSubtotalColumn',
  'firstSubtotalRow', 'secondSubtotalRow', 'thirdSubtotalRow', 'blankRow', 'firstColumnSubheading', 'secondColumnSubheading', 'thirdColumnSubheading',
  'firstRowSubheading', 'secondRowSubheading', 'thirdRowSubheading', 'pageFieldLabels', 'pageFieldValues'
]

/** `size`: how many rows or columns a stripe has, when more than one. */
export type CustomElement = TableElement & { size?: number }
/** A style somebody made, from the opened file. Its colours may be those of the theme. */
export interface CustomTableStyle {
  name: string
  /** Offered for tables / for PivotTables. */
  table: boolean
  pivot: boolean
  /** By the place in STYLE_ELEMENTS. */
  elements: Record<number, CustomElement>
}
export type CustomTableStyles = WorkbookProps['tableStyles']

const resolved = new WeakMap<CustomTableStyle, { theme: ThemeColors; elements: (CustomElement | undefined)[] }>()
/** Elements of a custom style in the colours of the theme; undefined: there is no such style. */
export function customElements(name: string, theme: ThemeColors, custom: CustomTableStyles): (CustomElement | undefined)[] | undefined {
  const style = custom?.find((s) => s.name.toLowerCase() === name.toLowerCase())
  if (!style) return undefined
  const had = resolved.get(style)
  if (had?.theme === theme) return had.elements
  const elements: (CustomElement | undefined)[] = []
  for (const [at, e] of Object.entries(style.elements)) {
    const out = { ...e }
    if (e.fill) out.fill = resolveColor(e.fill, theme)
    if (e.color) out.color = resolveColor(e.color, theme)
    for (const side of ['top', 'bottom', 'left', 'right', 'horizontal', 'vertical'] as const) if (e[side]?.color) out[side] = { ...e[side], color: resolveColor(e[side].color, theme) }
    elements[Number(at)] = out
  }
  resolved.set(style, { theme, elements })
  return elements
}
/** Custom styles as a group of the gallery. */
export const customStyleGroup = (custom: CustomTableStyles, kind: 'table' | 'pivot'): { label: string; names: string[] }[] => {
  const names = (custom ?? []).filter((s) => s[kind]).map((s) => s.name)
  return names.length ? [{ label: 'Custom', names }] : []
}

/** What a table style contributes to one cell. */
export interface TableCellStyle {
  fill?: string
  color?: string
  bold?: boolean
  italic?: boolean
  underline?: FontStyle['underline']
  strike?: boolean
  top?: BorderEdge
  right?: BorderEdge
  bottom?: BorderEdge
  left?: BorderEdge
}

export const DEFAULT_TABLE_STYLE = 'TableStyleMedium2'

const range = (kind: string, n: number) => Array.from({ length: n }, (_, i) => `TableStyle${kind}${i + 1}`)
/** Style names in gallery order. */
export const TABLE_STYLE_GROUPS: { label: string; names: string[] }[] = [
  { label: 'Light', names: range('Light', 21) },
  { label: 'Medium', names: range('Medium', 28) },
  { label: 'Dark', names: range('Dark', 11) }
]

/** "Table Style Medium 2": the name Excel shows for a style. */
export function tableStyleLabel(name: string | undefined): string {
  if (!name) return 'None'
  const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(name)
  return m ? `Table Style ${m[1]} ${m[2]}` : name
}

const caches = new WeakMap<ThemeColors, Map<string, TableStyleDef | null>>()

const customDefs = new WeakMap<object, TableStyleDef>()
/** Definition of a built-in style or of one of `custom`; undefined for "None" and for names nobody knows. */
export function tableStyle(name: string | undefined, theme: ThemeColors = OFFICE_THEME, custom?: CustomTableStyles): TableStyleDef | undefined {
  if (!name) return undefined
  const own = customElements(name, theme, custom)
  if (own) {
    let def = customDefs.get(own)
    if (!def) customDefs.set(own, (def = {
      name, wholeTable: own[0], headerRow: own[1], totalRow: own[2], firstColumn: own[3], lastColumn: own[4],
      rowStripe: own[5], rowStripe2: own[6], columnStripe: own[7], columnStripe2: own[8], rowBands: [own[5]?.size ?? 1, own[6]?.size ?? 1], columnBands: [own[7]?.size ?? 1, own[8]?.size ?? 1],
      firstHeaderCell: own[9], lastHeaderCell: own[10], firstTotalCell: own[11], lastTotalCell: own[12]
    }))
    return def
  }
  let cache = caches.get(theme)
  if (!cache) caches.set(theme, (cache = new Map()))
  let def = cache.get(name)
  if (def === undefined) cache.set(name, (def = build(name, theme)))
  return def ?? undefined
}

function build(name: string, theme: ThemeColors): TableStyleDef | null {
  const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(name)
  if (!m) return null
  const n = Number(m[2])
  const c = (slot: ThemeSlot, tint = 0) => themeColor(slot, tint, theme)
  const line = (style: BorderStyle, color: string): BorderEdge => ({ style, color })
  const box = (e: BorderEdge) => ({ top: e, bottom: e, left: e, right: e })
  const grid = (e: BorderEdge) => ({ ...box(e), horizontal: e, vertical: e })
  const white = c('lt1')
  const black = c('dk1')
  if (n < 1) return null
  /** Column of the style in its block of seven: 0 = neutral (dk1), 1-6 = accents. */
  const k = (n - 1) % 7
  const block = Math.floor((n - 1) / 7)
  const slot: ThemeSlot = k === 0 ? 'dk1' : (`accent${k}` as ThemeSlot)
  const main = c(slot)
  // Tints of black: Excel uses 85% / 65% white for the neutral column.
  const soft = k === 0 ? c('lt1', -0.15) : c(slot, 0.8)
  const mid = k === 0 ? c('lt1', -0.35) : c(slot, 0.6)
  const bold = { bold: true }

  if (m[1] === 'Light') {
    if (n > 21) return null
    const thin = line('thin', main)
    if (block === 0) {
      const color = k === 0 ? black : c(slot, -0.25)
      return {
        name,
        wholeTable: { color, top: thin, bottom: thin },
        headerRow: { bold: true, color, bottom: thin },
        totalRow: { bold: true, color, top: thin },
        firstColumn: bold,
        lastColumn: bold,
        rowStripe: { fill: soft },
        columnStripe: { fill: soft }
      }
    }
    if (block === 1) {
      return {
        name,
        wholeTable: { color: black, ...box(thin) },
        headerRow: { bold: true, color: white, fill: main },
        totalRow: { bold: true, top: line('double', main) },
        firstColumn: bold,
        lastColumn: bold,
        rowStripe: { top: thin, bottom: thin },
        columnStripe: { left: thin, right: thin }
      }
    }
    return {
      name,
      wholeTable: { color: black, ...grid(thin) },
      headerRow: { bold: true, bottom: line('medium', main) },
      totalRow: { bold: true, top: line('double', main) },
      firstColumn: bold,
      lastColumn: bold,
      rowStripe: { fill: soft },
      columnStripe: { fill: soft }
    }
  }

  if (m[1] === 'Medium') {
    if (n > 28) return null
    const head: TableElement = { bold: true, color: white, fill: main }
    if (block === 0) {
      const thin = line('thin', k === 0 ? black : c(slot, 0.4))
      return {
        name,
        wholeTable: { color: black, ...box(thin), horizontal: thin },
        headerRow: head,
        totalRow: { bold: true, top: line('double', main) },
        firstColumn: bold,
        lastColumn: bold,
        rowStripe: { fill: soft },
        columnStripe: { fill: soft }
      }
    }
    if (block === 1) {
      const thin = line('thin', white)
      return {
        name,
        wholeTable: { color: black, fill: soft, ...grid(thin) },
        headerRow: { ...head, bottom: line('thick', white) },
        totalRow: { ...head, top: line('thick', white) },
        firstColumn: head,
        lastColumn: head,
        rowStripe: { fill: mid },
        columnStripe: { fill: mid }
      }
    }
    if (block === 2) {
      const edge = line('medium', black)
      const thin = line('thin', black)
      const gray = c('lt1', -0.15)
      return {
        name,
        wholeTable: k === 0 ? { color: black, ...grid(thin), top: edge, bottom: edge } : { color: black, top: edge, bottom: edge },
        headerRow: { ...head, bottom: edge },
        totalRow: { top: line('double', black) },
        firstColumn: head,
        lastColumn: head,
        rowStripe: { fill: gray },
        columnStripe: { fill: gray }
      }
    }
    const thin = line('thin', k === 0 ? black : c(slot, 0.4))
    return {
      name,
      wholeTable: { color: black, fill: soft, ...grid(thin) },
      headerRow: { bold: true, color: black, fill: k === 0 ? undefined : c(slot, 0.9) },
      totalRow: { bold: true, color: black, top: line('medium', black) },
      firstColumn: bold,
      lastColumn: bold,
      rowStripe: { fill: mid },
      columnStripe: { fill: mid }
    }
  }

  if (n > 11) return null
  if (n <= 7) {
    const fill = k === 0 ? c('dk1', 0.45) : main
    const dark = k === 0 ? c('dk1', 0.25) : c(slot, -0.25)
    const sep = line('medium', white)
    return {
      name,
      wholeTable: { color: white, fill },
      headerRow: { bold: true, color: white, fill: black, bottom: sep },
      totalRow: { bold: true, color: white, fill: k === 0 ? c('dk1', 0.15) : c(slot, -0.5), top: sep },
      firstColumn: { bold: true, color: white, fill: dark, right: sep },
      lastColumn: { bold: true, color: white, fill: dark, left: sep },
      rowStripe: { fill: dark },
      columnStripe: { fill: dark }
    }
  }
  // Dark 8-11: a light body of one accent under a header of the next.
  const i = n - 8
  const body = (['dk1', 'accent1', 'accent3', 'accent5'] as ThemeSlot[])[i]
  const headFill = c((['dk1', 'accent2', 'accent4', 'accent6'] as ThemeSlot[])[i])
  return {
    name,
    wholeTable: { color: black, fill: i === 0 ? c('lt1', -0.15) : c(body, 0.8) },
    headerRow: { color: white, fill: headFill },
    totalRow: { bold: true, top: line('double', black) },
    firstColumn: bold,
    lastColumn: bold,
    rowStripe: { fill: i === 0 ? c('lt1', -0.35) : c(body, 0.6) },
    columnStripe: { fill: i === 0 ? c('lt1', -0.35) : c(body, 0.6) }
  }
}

/** Which stripe (0 odd, 1 even) line `at` belongs to, and where the stripe begins and ends. */
export function bandOf(at: number, [a, b]: [number, number] = [1, 1]): { even: 0 | 1; from: number; to: number } {
  const start = at - (at % (a + b)), even = at - start >= a ? 1 : 0
  return even ? { even, from: start + a, to: start + a + b - 1 } : { even, from: start, to: start + a - 1 }
}
/** Fill and font an element lays over what is there. */
export function layElement(out: TableCellStyle, e: TableElement): void {
  if (e.fill) out.fill = e.fill
  if (e.color) out.color = e.color
  if (e.bold) out.bold = true
  if (e.italic) out.italic = true
  if (e.underline) out.underline = e.underline
  if (e.strike) out.strike = true
}

type StyledTable = Pick<TableDef, 'range' | 'headerRow' | 'totalsRow' | 'showBandedRows' | 'showBandedColumns' | 'showFirstColumn' | 'showLastColumn'>

/**
 * The table style's contribution to the cell at (row, col), or null outside the table.
 * `stripe` = 0-based index of the row among the table's VISIBLE data rows (filtered rows do not
 * break the bands, as in Excel); by default the plain row offset.
 */
export function tableCellStyle(def: TableStyleDef, t: StyledTable, row: number, col: number, stripe?: number): TableCellStyle | null {
  const { start, end } = t.range
  if (row < start.row || row > end.row || col < start.col || col > end.col) return null
  const out: TableCellStyle = {}
  const apply = (e: TableElement | undefined, r1: number, r2: number, c1: number, c2: number) => {
    if (!e) return
    layElement(out, e)
    const top = row === r1 ? e.top : e.horizontal
    const bottom = row === r2 ? e.bottom : e.horizontal
    const left = col === c1 ? e.left : e.vertical
    const right = col === c2 ? e.right : e.vertical
    if (top) out.top = top
    if (bottom) out.bottom = bottom
    if (left) out.left = left
    if (right) out.right = right
  }
  const isHeader = t.headerRow && row === start.row
  const isTotal = t.totalsRow && row === end.row
  const dataStart = start.row + (t.headerRow ? 1 : 0)
  const dataEnd = end.row - (t.totalsRow ? 1 : 0)
  apply(def.wholeTable, start.row, end.row, start.col, end.col)
  if (!isHeader && !isTotal) {
    if (t.showBandedColumns) {
      const b = bandOf(col - start.col, def.columnBands)
      apply(b.even ? def.columnStripe2 : def.columnStripe, dataStart, dataEnd, start.col + b.from, Math.min(end.col, start.col + b.to))
    }
    if (t.showBandedRows) {
      const at = stripe ?? row - dataStart, b = bandOf(at, def.rowBands)
      apply(b.even ? def.rowStripe2 : def.rowStripe, row - (at - b.from), Math.min(dataEnd, row + (b.to - at)), start.col, end.col)
    }
  }
  if (t.showLastColumn && col === end.col) apply(def.lastColumn, start.row, end.row, col, col)
  if (t.showFirstColumn && col === start.col) apply(def.firstColumn, start.row, end.row, col, col)
  if (isHeader) apply(def.headerRow, row, row, start.col, end.col)
  if (isTotal) apply(def.totalRow, row, row, start.col, end.col)
  // Corner cells belong to the first and last column as well as to the row, and show only with both.
  if (t.showLastColumn && col === end.col) apply(isHeader ? def.lastHeaderCell : isTotal ? def.lastTotalCell : undefined, row, row, col, col)
  if (t.showFirstColumn && col === start.col) apply(isHeader ? def.firstHeaderCell : isTotal ? def.firstTotalCell : undefined, row, row, col, col)
  return out
}
