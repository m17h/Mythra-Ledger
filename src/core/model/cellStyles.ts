/**
 * Named cell styles (Home > Cell Styles). A style is a set of formats; a cell it was applied to holds
 * the formats themselves plus the style's name (`CellStyle.named`), as in spreadsheet files. Changing
 * a style therefore changes the cells that still look like it, kind by kind: whatever was formatted
 * by hand since then stays (commands/cellStyles.ts).
 *
 * The workbook lists only styles that came with the file, were made or were changed; Excel's built-in
 * ones are always available from here.
 */
import type { CellStyle, FontStyle, NamedStyle, StylePart, WorkbookProps } from './types'
import { stableStringify, type DeepReadonly, type FrozenStyle } from './styles'
import { DEFAULT_THEME, themeRef, TINTS, type ThemeSlot } from './theme'

export const STYLE_PARTS: StylePart[] = ['number', 'alignment', 'font', 'border', 'fill', 'protection']
export const PART_KEYS = { number: 'numberFormat', alignment: 'alignment', font: 'font', border: 'border', fill: 'fill', protection: 'protection' } as const

const HALF = 0.499984740745262
const box = (style: 'thin' | 'double', color: string) => ({ top: { style, color }, right: { style, color }, bottom: { style, color }, left: { style, color } })
const make = (name: string, builtinId: number, parts: StylePart[], style: CellStyle): NamedStyle => ({ name, builtinId, parts, style })
const text = (name: string, id: number, font: FontStyle) => make(name, id, ['font'], { font })
const number = (name: string, id: number, numberFormat: string) => make(name, id, ['number'], { numberFormat })
const accents = Array.from({ length: 6 }, (_, i) => `accent${i + 1}` as ThemeSlot)

/** Excel's gallery: every group in the order shown there. */
export const STYLE_GROUPS: { label: string; styles: NamedStyle[] }[] = [
  {
    label: 'Good, Bad and Neutral',
    styles: [
      make('Normal', 0, [...STYLE_PARTS], {}),
      make('Bad', 27, ['font', 'fill'], { font: { color: '#9C0006' }, fill: { color: '#FFC7CE' } }),
      make('Good', 26, ['font', 'fill'], { font: { color: '#006100' }, fill: { color: '#C6EFCE' } }),
      make('Neutral', 28, ['font', 'fill'], { font: { color: '#9C5700' }, fill: { color: '#FFEB9C' } })
    ]
  },
  {
    label: 'Data and Model',
    styles: [
      make('Calculation', 22, ['font', 'border', 'fill'], { font: { bold: true, color: '#FA7D00' }, fill: { color: '#F2F2F2' }, border: box('thin', '#7F7F7F') }),
      make('Check Cell', 23, ['font', 'border', 'fill'], { font: { bold: true, color: themeRef('lt1') }, fill: { color: '#A5A5A5' }, border: box('double', '#3F3F3F') }),
      text('Explanatory Text', 53, { italic: true, color: '#7F7F7F' }),
      make('Input', 20, ['font', 'border', 'fill'], { font: { color: '#3F3F76' }, fill: { color: '#FFCC99' }, border: box('thin', '#7F7F7F') }),
      make('Linked Cell', 24, ['font', 'border'], { font: { color: '#FA7D00' }, border: { bottom: { style: 'double', color: '#FF8001' } } }),
      make('Note', 10, ['border', 'fill'], { fill: { color: '#FFFFCC' }, border: box('thin', '#B2B2B2') }),
      make('Output', 21, ['font', 'border', 'fill'], { font: { bold: true, color: '#3F3F3F' }, fill: { color: '#F2F2F2' }, border: box('thin', '#3F3F3F') }),
      text('Warning Text', 11, { color: '#FF0000' })
    ]
  },
  {
    label: 'Titles and Headings',
    styles: [
      make('Heading 1', 16, ['font', 'border'], { font: { bold: true, size: 15, color: themeRef('dk2') }, border: { bottom: { style: 'thick', color: themeRef('accent1') } } }),
      make('Heading 2', 17, ['font', 'border'], { font: { bold: true, size: 13, color: themeRef('dk2') }, border: { bottom: { style: 'thick', color: themeRef('accent1', HALF) } } }),
      make('Heading 3', 18, ['font', 'border'], { font: { bold: true, color: themeRef('dk2') }, border: { bottom: { style: 'medium', color: themeRef('accent1', TINTS['0.4']) } } }),
      text('Heading 4', 19, { bold: true, color: themeRef('dk2') }),
      text('Title', 15, { size: 18, scheme: 'major', color: themeRef('dk2') }),
      make('Total', 25, ['font', 'border'], { font: { bold: true }, border: { top: { style: 'thin', color: themeRef('accent1') }, bottom: { style: 'double', color: themeRef('accent1') } } })
    ]
  },
  {
    label: 'Themed Cell Styles',
    styles: [
      ...([['20%', '0.8', 30], ['40%', '0.6', 31], ['60%', '0.4', 32]] as const).flatMap(([label, tint, id]) =>
        accents.map((a, i) => make(`${label} - Accent${i + 1}`, id + i * 4, ['font', 'fill'], { fill: { color: themeRef(a, TINTS[tint]) } }))),
      ...accents.map((a, i) => make(`Accent${i + 1}`, 29 + i * 4, ['font', 'fill'], { font: { color: themeRef('lt1') }, fill: { color: themeRef(a) } }))
    ]
  },
  {
    label: 'Number Format',
    styles: [
      number('Comma', 3, '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)'),
      number('Comma [0]', 6, '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'),
      number('Currency', 4, '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'),
      number('Currency [0]', 7, '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)'),
      number('Percent', 5, '0%')
    ]
  }
]

const lower = (s: string) => s.toLowerCase()
const BUILTIN = new Map(STYLE_GROUPS.flatMap((g) => g.styles).map((s) => [lower(s.name), s]))
export const NORMAL = BUILTIN.get('normal')!
export const isNormal = (s: DeepReadonly<NamedStyle>): boolean => s.builtinId === 0

/** What a font has beyond the workbook's default font: all that the Normal style keeps itself. */
export function overDefaultFont(font: FontStyle, d: WorkbookProps['defaultFont']): FontStyle | undefined {
  const { name, scheme, size, color, ...rest } = font
  const out: FontStyle = { ...rest, ...(size !== undefined && size !== d.size ? { size } : {}), ...(color !== undefined && color !== d.color ? { color } : {}) }
  if (scheme !== undefined ? scheme !== d.scheme : name !== undefined && name !== d.name) Object.assign(out, scheme !== undefined ? { scheme } : { name })
  return Object.values(out).some((v) => v !== undefined && v !== false) ? out : undefined
}

type Props = Pick<WorkbookProps, 'cellStyles'>

/** A style by name: the workbook's version, else the built-in one. */
export function findCellStyle(props: Props, name: string | undefined): NamedStyle | undefined {
  if (name === undefined) return props.cellStyles?.find(isNormal) ?? NORMAL
  const key = lower(name)
  return props.cellStyles?.find((s) => lower(s.name) === key) ?? BUILTIN.get(key)
}
/** The untouched built-in style of that name, if there is one. */
export const builtinStyle = (name: string): NamedStyle | undefined => BUILTIN.get(lower(name))

/** The gallery: styles of the user first, then Excel's groups with the workbook's versions in them. */
export function styleGallery(props: Props): { label: string; styles: NamedStyle[] }[] {
  const own = (props.cellStyles ?? []).filter((s) => s.builtinId === undefined && !s.hidden)
  return [
    ...(own.length ? [{ label: 'Custom', styles: [...own].sort((a, b) => a.name.localeCompare(b.name)) }] : []),
    ...STYLE_GROUPS.map((g) => ({ label: g.label, styles: g.styles.map((s) => props.cellStyles?.find((x) => x.builtinId === s.builtinId && x.iLevel === undefined) ?? s).filter((s) => !s.hidden) }))
  ]
}

/** `base` after the style was applied. Formatting of parts of a text goes when the style sets a font. */
export function withCellStyle(base: FrozenStyle, s: DeepReadonly<NamedStyle>): CellStyle {
  const out = { ...base } as Record<string, unknown>
  const native = { ...(base.native ?? {}) } as Record<string, unknown>
  for (const part of s.parts) {
    const key = PART_KEYS[part], v = s.style[key]
    if (v === undefined) delete out[key]
    else out[key] = v
    delete native[NATIVE[part]]
  }
  if (s.style.native) Object.assign(native, s.style.native)
  if (Object.keys(native).length) out.native = native
  else delete out.native
  if (s.parts.includes('font') && !isNormal(s)) delete out.rich
  if (isNormal(s)) delete out.named
  else out.named = s.name
  return out as CellStyle
}
const NATIVE: Record<StylePart, string> = { number: 'numFmtId', alignment: 'align', font: 'font', border: 'border', fill: 'fill', protection: 'protection' }

/** One kind of formatting of a style in a form that can be compared: defaults written out are no difference. */
export function partKey(style: DeepReadonly<CellStyle>, part: StylePart, props: Pick<WorkbookProps, 'defaultFont' | 'theme'>): string {
  const v = style[PART_KEYS[part]]
  if (v === undefined) return '{}'
  if (typeof v !== 'object') return v === 'General' ? '{}' : JSON.stringify(v)
  const o = Object.fromEntries(Object.entries(v).filter(([, x]) => x !== undefined && x !== false && x !== 'general')) as Record<string, unknown>
  if (part === 'font') {
    const theme = props.theme ?? DEFAULT_THEME, d = props.defaultFont
    if (o.size === d.size) delete o.size
    const name = o.name ?? (o.scheme ? theme[o.scheme as 'minor'] : undefined)
    delete o.scheme
    if (name === undefined || name === d.name) delete o.name
    else o.name = name
    if (o.color === 'theme:dk1') delete o.color
  } else if (part === 'fill') {
    if (o.gradient) return stableStringify({ gradient: o.gradient })
    if (o.pattern === 'none') return '{}'
    if ((o.pattern ?? 'solid') === 'solid') return o.color ? stableStringify({ color: o.color }) : '{}'
  } else if (part === 'protection' && o.locked === true) delete o.locked
  return stableStringify(o)
}

/** `style` after the cell style `was` became `now` (undefined: was deleted): the kinds of formatting that still looked like it follow. */
export function followStyle(style: FrozenStyle, was: DeepReadonly<NamedStyle>, now: DeepReadonly<NamedStyle>, props: Pick<WorkbookProps, 'defaultFont' | 'theme'>): CellStyle {
  const parts = was.parts.filter((p) => partKey(style, p, props) === partKey(was.style, p, props))
  const own = [...parts, ...now.parts.filter((p) => !was.parts.includes(p) && partKey(style, p, props) === '{}')].filter((p) => now.parts.includes(p))
  const next = withCellStyle(style, { ...now, parts: own })
  // Runs of their own survive a change of the cell's style.
  return style.rich ? { ...next, rich: style.rich as CellStyle['rich'] } : next
}
