/**
 * Excel's built-in PivotTable styles (PivotStyleLight1-28, Medium1-28, Dark1-28) as data, and what a
 * style gives one cell of a report. Painted under the cell's own formatting, like table styles.
 */
import { bandOf, customElements, layElement, type CustomTableStyles, type TableCellStyle, type TableElement } from '../model/tableStyles'
import { OFFICE_THEME, themeColor, type ThemeColors, type ThemeSlot } from '../model/theme'
import type { BorderEdge, BorderStyle, WorkbookProps } from '../model/types'
import type { PivotDef } from './types'

export const DEFAULT_PIVOT_STYLE = 'PivotStyleLight16'
/** The style new PivotTables of a workbook get. */
export const newPivotStyle = (wb: { props: WorkbookProps }): string => wb.props.defaultStyles?.pivot ?? DEFAULT_PIVOT_STYLE

/**
 * Per block of seven styles: the neutral one, and the one for the accents 1-6 (A = the accent).
 * "element:properties": F fill, C text, B bold, then edges (l t b r, h v = between rows / columns)
 * with - thin, = medium, # thick, " double. Colours: L light 1, D dark 1, A accent, then the tint in %.
 * N removes the lines of the elements under it. Elements are numbered as in Excel's XlTableStyleElementType.
 */
const DATA: Record<'Light' | 'Medium' | 'Dark', [string, string][]> = {
  Light: [
    [
      '0:CD,h-L-15 1:B,CD,t-D50,b-D50 2:FL,B,CD,t-D50,b-D50 5:FL-15,t-L-35,b-L-35 7:FL-15,l-L-35,t-L-35,b-L-35,r-L-35,v-L-35,h-L-35 16:B,CD 17:B,CD50 23:B,CD 24:B,CD50 26:t-D50,b-D50 27:t-D50,b-D50',
      '0:CD,h-A80 1:B,CD,t-A,b-A 2:FL,B,CD,t-A,b-A 5:FA80,t-A60,b-A60 7:FA80,l-A60,t-A60,b-A60,r-A60,v-A60,h-A60 16:B,CD 17:B,CA 23:B,CD 24:B,CA 26:t-A,b-A 27:t-A,b-A'
    ],
    [
      '0:CD,h-L-15 1:B,CD,l=D50,t=D50,b=D50,r=D50,h-L 2:B,CD,l=D50,t=D50,b=D50,r=D50 3:r-D50 5:l-L-35,t-L-35,b-L-35,r-L-35 7:l-L-45,t-L-45,b-L-45,r-L-45 16:FL-15,B,CD,t-L-35,b-L-35 17:B,CD 21:t-L-35 23:FL-15,B,CD,b-L 24:B,CD',
      '0:CA-25,h-A80 1:B,CD,l=A,t=A,b=A,r=A,h-L 2:B,CD,l=A,t=A,b=A,r=A 3:r-A 5:l-A60,t-A60,b-A60,r-A60 7:l-A,t-A,b-A,r-A 16:FA80,B,CD,t-A60,b-A60 17:B,CD 21:t-A80 22:t-A80 23:FA80,B,CD,b-L 24:B,CD'
    ],
    [
      '1:FL-15,B,CD,b-L-35 2:FL-15,B,CD,t-L-35 5:FL-15 7:FL-15,l-L-25,r-L-25 13:FL-15 16:B,CD,t-D50,b-D50 17:B,CD 23:B,CD,b-L-35 24:B,CD 26:FL-15,b-L-35 27:FL-15,b-L-35',
      '1:FA80,B,CD,b-A40 2:FA80,B,CD,t-A40 5:FL-15 7:FL-15,l-L-25,r-L-25 13:FL-15 16:B,CD,t-A,b-A 17:B,CD 23:B,CD,b-A40 24:B,CD 26:FA80,b-A40 27:FA80,b-A40'
    ],
    [
      '0:CD,l-D50,t-D50,b-D50,r-D50,v-D50 1:B,CD,b-D50 2:B,CD,t-D50 3:B,CD 5:FL-15,t-D50,b-D50 7:FL-15 13:B,CD,l-L-35,r-L-35 16:B,CD 17:B,CD 26:B,CD',
      '0:CA-25,l-A,t-A,b-A,r-A,v-A 1:CA-25,b-A 2:CA-25,t-A 3:CA-25 5:FA80,t-D50,b-D50 7:FA80 13:CA-25 16:CA-25 17:CA-25 26:CA-25'
    ]
  ],
  Medium: [
    [
      '0:CD,h-L-15 1:FD50,CL,h-D50 2:B,CD,t"D50 5:t-D50,b-D50,h-D50 7:l-D50,r-D50 9:B,CL 16:FL-35,B,CL 17:FL-15,B,CD 20:b-L-15 23:FL-35,CL,b-L-15,h-L-15 24:FL-15,b-L-15 26:t-L-15,b-L-15 27:t-L-15,b-L-15',
      '0:CD,h-A80 1:FA-25,CL,h-A-25 2:B,CD,t"A-25 5:t-A-25,b-A-25,h-A-25 7:l-A-25,r-A-25 9:B,CL 16:FA40,B,CL 17:FL-15,B,CD 20:b-A60 23:FA40,CL,b-A80,h-A40 24:FA80,b-A 26:t-A80,b-A80 27:t-A80,b-A80'
    ],
    [
      '0:CD 1:FD50,B,CL,t=D50 2:B,CD,t-D,b=D50 5:t-L-25,b-L-25,h-L-25 7:l=L-15,r=L-15 13:B,CD,l=L-25,t=L-25,b=L-25,r=L-25 16:FL-25,B,CD 17:B,CD 23:FL-15,B,CD 24:B,CD 26:FL-15 27:FL-15',
      '0:CD 1:FA,B,CL,t=A-25 2:B,CD,t-A-25,b=A-25 5:t-A40,b-A40,h-A40 7:l-A40,r-A40 13:B,CD,l=A60,t=A60,b=A60,r=A60 16:FA60,B,CD 17:B,CD 23:FA80,B,CD 24:B,CD 26:FA80 27:FA80'
    ],
    [
      '0:FL-5,CD,l-L-15,r-L-15,v-L-15 1:N,FD,CL 2:N,FD,CL 5:FL-15,t-L-25,b-L-25 7:FL-15,l-L-25,r-L-25 13:FL-25,CD,l-L-35,t-L-35,r-L-35 16:B,CD,b-L-25 17:B,CD50 23:B,CD 24:B,CD50 25:B,CD 26:t-D,b-D 27:t-D,b-D',
      '0:FA80,CD,l-A60,r-A60,v-A60 1:N,FD,CL 2:N,FD,CL 5:FA80,t-A60,b-A60 7:FA80,l-A60,r-A60 13:FA60,CD,l-A40,t-A40,r-A40 16:B,CD,b-A60 17:B,CD50 23:B,CD 24:B,CD50 25:B,CD 26:t-D,b-D 27:t-D,b-D'
    ],
    [
      '0:FL-15,CD50,v-L 1:B,CD50,b-L 2:B,CD50 3:FL-25,B,CD50 6:FL-25 8:FL-25 16:B,CD 17:B,CD 23:B,CD 26:FL-25,B,CD50',
      '0:FA80,CA-25,v-L 1:B,CA-25,b-L 2:B,CA-25 3:FA60,B,CA-25 6:FA60 8:FA60 16:B,CD 17:B,CD 23:B,CD 26:FA60,B,CA-25'
    ]
  ],
  Dark: [
    [
      '0:FL-25,CD,h-L-15 1:FD50,B,CL,b-L,h-D50 2:FD50,B,CL 6:FL-35 8:l-L-15,r-L-15 16:B,CD,b-L-35 23:FL-15,B,CD,t-L-35,b-L-35 24:B,CD 26:FD50,B,CL,h-D50 27:FD50,CL,h-D50',
      '0:FA60,CD,h-A80 1:FA-50,B,CL,b-A,h-A-50 2:FA-50,B,CL 6:FA40 8:l-A80,r-A80 16:B,CD,b-A80 23:FA80,B,CD,t-A40,b-A40 24:B,CD 26:FA-50,B,CL,h-A-50 27:FA-50,CL,h-A-50'
    ],
    [
      '0:FL-15,CD,l=D50,t=D50,b=D50,r=D50 1:FD25,B,CL 2:FD25,B,CL 6:t-L-25,b-L-25 7:l-L-45,r-L-45 8:l-L-45,r-L-45 16:FL-25,B,CD 21:t=L-25 22:t=L-25 23:FL-25,B,CD,b=L-15 24:B,CD 26:l=D50,t=D50,b=D50 27:t=D50,b=D50,r=D50',
      '0:FA80,CD,l=D50,t=D50,b=D50,r=D50 1:FD25,B,CL 2:FD25,B,CL 6:t-A60,b-A60 7:l-A40,r-A40 8:l-A40,r-A40 16:FA60,B,CD 21:t=A80 22:t=A80 23:FA60,B,CD,b=A80 24:B,CD 26:l=D50,t=D50,b=D50 27:t=D50,b=D50,r=D50'
    ],
    [
      '0:FL-45,CL-15 1:FD,B,CL 2:FD,B,CL 5:t-L-35,b-L-35 7:l-L-25,r-L-25 13:FD50,l-L-35,t-L-35,b-L-35,r-L-35 16:B,CL 20:b-L-35 23:FD50,B,CL,b-180 24:B,CL 26:B,CL',
      '0:FA,CA80 1:FD,B,CL 2:FD,B,CL 5:t-A40,b-A40 7:l-A40,r-A40 13:FA-25,l-A40,t-A40,b-A40,r-A40 16:B,CL 20:b-A40 23:FA-25,B,CL 24:B,CL 26:B,CL'
    ],
    [
      '0:FL-50,CL-15,v-L 1:FD50,b=L 2:B,CL,t=L 3:FD50 6:FL-45 8:FL-45 9:B,CL 16:B,CL-15 17:B,CD 23:B,CL 24:B,CL 26:FD50',
      '0:FA,CA80,v-L 1:FA-25,b=L 2:B,CL,t=L 3:FA-25 6:FA40 8:FA40 9:B,CL 16:CA80 17:B,CL 23:B,CL 24:B,CL 26:FA-25'
    ]
  ]
}

export const PIVOT_STYLE_GROUPS: { label: string; names: string[] }[] = (['Light', 'Medium', 'Dark'] as const).map((kind) => ({
  label: kind,
  names: Array.from({ length: 28 }, (_, i) => `PivotStyle${kind}${i + 1}`)
}))

/** "Pivot Style Light 16": the name Excel shows for a style. */
export function pivotStyleLabel(name: string | undefined): string {
  if (!name) return 'None'
  const m = /^PivotStyle(Light|Medium|Dark)(\d+)$/.exec(name)
  return m ? `Pivot Style ${m[1]} ${m[2]}` : name
}

/** `bare`: takes the lines of the elements under it away. */
type Elements = ((TableElement & { bare?: boolean; size?: number }) | undefined)[]
const caches = new WeakMap<ThemeColors, Map<string, Elements | null>>()

/** Elements of a built-in style or of one of `custom`; undefined for "None" and for names nobody knows. */
export function pivotStyle(name: string | undefined, theme: ThemeColors = OFFICE_THEME, custom?: CustomTableStyles): Elements | undefined {
  if (!name) return undefined
  const own = customElements(name, theme, custom)
  if (own) return own
  let cache = caches.get(theme)
  if (!cache) caches.set(theme, (cache = new Map()))
  let def = cache.get(name)
  if (def === undefined) cache.set(name, (def = build(name, theme)))
  return def ?? undefined
}

const EDGES: Record<string, BorderStyle> = { '-': 'thin', '=': 'medium', '#': 'thick', '"': 'double' }
const SIDES = { l: 'left', r: 'right', t: 'top', b: 'bottom', h: 'horizontal', v: 'vertical' } as const

function build(name: string, theme: ThemeColors): Elements | null {
  const m = /^PivotStyle(Light|Medium|Dark)(\d+)$/.exec(name)
  const n = m ? Number(m[2]) : 0
  if (!m || n < 1 || n > 28) return null
  const accent = (n - 1) % 7
  let text = DATA[m[1] as 'Light'][Math.floor((n - 1) / 7)][accent ? 1 : 0]
  if (name === 'PivotStyleLight2') text = text.replace(/B,CA/g, 'CA')
  const color = (s: string) => {
    const slot: ThemeSlot = s[0] === 'L' ? 'lt1' : s[0] === 'D' ? 'dk1' : (`accent${s[0] === 'A' ? accent : s[0]}` as ThemeSlot)
    return themeColor(slot, Number(s.slice(1)) / 100, theme)
  }
  const out: Elements = []
  for (const part of text.split(' ')) {
    const [id, props] = part.split(':')
    const e: NonNullable<Elements[number]> = {}
    for (const p of props.split(',')) {
      if (p === 'B') e.bold = true
      else if (p === 'N') e.bare = true
      else if (p[0] === 'F') e.fill = color(p.slice(1))
      else if (p[0] === 'C') e.color = color(p.slice(1))
      else e[SIDES[p[0] as 'l']] = { style: EDGES[p[1]], color: color(p.slice(2)) } satisfies BorderEdge
    }
    out[Number(id)] = e
  }
  return out
}

const WHOLE = 0, HEADER = 1, GRAND_ROW = 2, FIRST_COLUMN = 3, GRAND_COLUMN = 4, ROW_STRIPE = 5, COL_STRIPE = 7, CORNER = 9
const SUBTOTAL_COLUMN = 13, SUBTOTAL_ROW = 16, BLANK_ROW = 19, COL_HEADING = 20, ROW_HEADING = 23, FILTER_LABEL = 26, FILTER_VALUE = 27

/** Is a report line painted as a heading of its group? */
const heading = (def: Styled, line: string) => {
  if (line[0] !== 'c') return line[0] === 'g'
  const f = def.report!.rowLevels[digit(line[2])]
  return ((f >= 0 ? def.rows[f]?.layout : def.valuesLayout) ?? def.layout ?? 'compact') !== 'tabular'
}
type Styled = Pick<PivotDef, 'location' | 'report' | 'styleOptions' | 'rows' | 'layout' | 'valuesLayout'>
const digit = (s: string) => parseInt(s, 36)

/** The style's contribution to the cell at (row, col) of the sheet, or null outside the report. */
export function pivotCellStyle(els: Elements, def: Styled, row: number, col: number): TableCellStyle | null {
  const map = def.report
  if (!map) return null
  const r = row - def.location.row
  const c = col - def.location.col
  if (r < 0 || c < 0) return null
  const out: TableCellStyle = {}
  const apply = (e: Elements[number], r1: number, r2: number, c1: number, c2: number) => {
    if (!e || r < r1 || r > r2 || c < c1 || c > c2) return
    layElement(out, e)
    if (e.bare) for (const side of ['top', 'bottom', 'left', 'right'] as const) delete out[side]
    const top = r === r1 ? e.top : e.horizontal
    const bottom = r === r2 ? e.bottom : e.horizontal
    const left = c === c1 ? e.left : e.vertical
    const right = c === c2 ? e.right : e.vertical
    if (top) out.top = top
    if (bottom) out.bottom = bottom
    if (left) out.left = left
    if (right) out.right = right
  }
  if (r < map.filterRows) {
    const f = map.filterCells.find((x) => x[0] === r && (x[1] === c || x[1] === c - 1))
    if (!f) return null
    const span = map.filterCells.filter((x) => x[1] === f[1])
    const label = c === f[1]
    const [r1, r2] = [Math.min(...span.map((x) => x[0])), Math.max(...span.map((x) => x[0]))]
    apply(els[WHOLE], r1, r2, f[1], f[1] + 1)
    for (const side of ['top', 'bottom', 'left', 'right'] as const) if (out[side]?.style === 'medium') delete out[side]
    apply(els[label ? FILTER_LABEL : FILTER_VALUE], r1, r2, c, c)
    return out
  }
  const top = map.filterRows
  const body = top + map.headerRows
  const L = map.labelCols
  const lines = map.rows.length / 3
  const cols = map.cols.length / 3
  const last = Math.max(0, L + cols - 1)
  const end = body + lines - 1
  if (r > end || c > last) return null
  const o = def.styleOptions ?? {}
  const rowHeaders = o.rowHeaders !== false
  const colHeaders = o.colHeaders !== false
  const line = r >= body ? map.rows.slice((r - body) * 3, (r - body) * 3 + 3) : ''
  const column = c >= L ? map.cols.slice((c - L) * 3, (c - L) * 3 + 3) : ''
  let dataEnd = lines
  while (dataEnd > 0 && map.rows[(dataEnd - 1) * 3] === 't' && lines > 1) dataEnd--
  apply(els[WHOLE], top, end, 0, last)
  const bands = (first: number): [number, number] => [els[first]?.size ?? 1, els[first + 1]?.size ?? 1]
  if (o.colStripes && c >= L && r >= body) { const b = bandOf(c - L, bands(COL_STRIPE)); apply(els[COL_STRIPE + b.even], body, end, L + b.from, Math.min(last, L + b.to)) }
  if (o.rowStripes && r >= body) { const b = bandOf(r - body, bands(ROW_STRIPE)); apply(els[ROW_STRIPE + b.even], body + b.from, Math.min(end, body + b.to), 0, last) }
  if (rowHeaders && c < L) apply(els[FIRST_COLUMN], top, end, 0, L - 1)
  if (colHeaders && r < body) {
    apply(els[HEADER], top, body - 1, 0, last)
    if (c === 0 && r === top && map.colLevels.length) apply(els[CORNER], r, r, 0, 0)
  }
  if (column[0] === 's') apply(els[SUBTOTAL_COLUMN + Math.min(2, digit(column[2]))], top, end, c, c)
  if (colHeaders && r < body && c >= L && r > top) {
    const level = r - top - 1
    if (level < map.headerRows - 2) apply(els[COL_HEADING + Math.min(2, level)], r, r, L, last)
  }
  if (column[0] === 't' && cols > 1) {
    let first = L + cols - 1
    while (first > L && map.cols[(first - L - 1) * 3] === 't') first--
    apply(els[GRAND_COLUMN], top, end, first, last)
  }
  if (line) {
    const level = Math.min(2, digit(line[2]))
    if (line[0] === 's') apply(els[SUBTOTAL_ROW + level], r, r, 0, last)
    else if (heading(def, line) && rowHeaders) apply(els[ROW_HEADING + level], r, r, 0, last)
    else if (line[0] === 'b') apply(els[BLANK_ROW], r, r, 0, last)
    else if (line[0] === 't' && (lines > 1 || map.colLevels.length)) {
      if (rowHeaders && map.rowLevels[0] === -1) apply(els[ROW_HEADING], r, r, 0, last)
      apply(els[GRAND_ROW], body + dataEnd, end, 0, last)
    } else if (rowHeaders && c < L) {
      // Tabular form: the label of a group stands in its own column beside the rows of the group.
      const k = map.levelCols.indexOf(c)
      if (k >= 0 && k < map.rowLevels.length - 1 && map.levelCols[k + 1] !== c) {
        const starts = (at: number) => { const x = map.rows.slice(at * 3, at * 3 + 3); return !'ic'.includes(x[0]) || digit(x[1]) <= k }
        let a = r - body
        let b = a + 1
        while (a > 0 && !starts(a)) a--
        while (b < lines && !starts(b)) b++
        apply(els[ROW_HEADING + Math.min(2, k)], body + a, body + b - 1, c, c)
      }
    }
  }
  return out
}

/** Expand / collapse mark of a label cell: what a click on its button does. */
export function pivotFold(def: PivotDef, row: number, col: number, empty: (row: number, col: number) => boolean): 'open' | 'closed' | null {
  const map = def.report
  if (!map || def.options?.showButtons === false || def.readOnly) return null
  const r = row - def.location.row - map.filterRows
  const c = col - def.location.col
  if (r < 1 || c < 0) return null
  const state = (code: string, levels: number[], at: (k: number) => boolean, next: () => boolean): 'open' | 'closed' | null => {
    if (!code || !'gci'.includes(code[0])) return null
    const last = levels.length - 1 - (levels[levels.length - 1] === -1 ? 1 : 0)
    for (let k = digit(code[1]); k <= digit(code[2]); k++) {
      if (levels[k] === undefined || levels[k] < 0 || k >= last || !at(k)) continue
      if (k === digit(code[2])) return code[0] === 'c' ? 'closed' : code[0] === 'g' ? 'open' : null
      // A closed group whose lines are the value fields: no label of the next field.
      return digit(code[2]) > last && next() ? 'closed' : 'open'
    }
    return null
  }
  if (r >= map.headerRows && c < map.labelCols) {
    const code = map.rows.slice((r - map.headerRows) * 3, (r - map.headerRows) * 3 + 3)
    return state(code, map.rowLevels, (k) => map.levelCols[k] === c, () => empty(row, col + 1))
  }
  if (r < map.headerRows && c >= map.labelCols && map.colLevels.length) {
    const code = map.cols.slice((c - map.labelCols) * 3, (c - map.labelCols) * 3 + 3)
    return state(code, map.colLevels, (k) => k === r - 1, () => empty(row + 1, col))
  }
  return null
}

/** Drop-down button of a caption or report filter: the area and its fields shown under it. */
export function pivotButton(def: PivotDef, row: number, col: number): { area: 'rows' | 'cols' | 'filters'; fields: number[] } | null {
  const map = def.report
  if (!map || def.readOnly) return null
  const r = row - def.location.row
  const c = col - def.location.col
  if (r < 0 || c < 0) return null
  if (r < map.filterRows) {
    const f = map.filterCells.find((x) => x[0] === r && x[1] === c - 1)
    return f ? { area: 'filters', fields: [f[2]] } : null
  }
  if (def.options?.showHeaders === false) return null
  const compact = (def.layout ?? 'compact') === 'compact'
  if (r === map.filterRows + map.headerRows - 1 && c < map.labelCols) {
    const fields = map.rowLevels.filter((f, k) => f >= 0 && map.levelCols[k] === c)
    return fields.length ? { area: 'rows', fields } : null
  }
  if (r === map.filterRows && c >= map.labelCols && def.cols.length) {
    const fields = compact ? (c === map.labelCols ? map.colLevels : []) : map.colLevels.slice(c - map.labelCols, c - map.labelCols + 1)
    const real = fields.filter((f) => f >= 0)
    return real.length ? { area: 'cols', fields: real } : null
  }
  return null
}
