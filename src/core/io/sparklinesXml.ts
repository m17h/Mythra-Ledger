/**
 * Sparklines in OOXML: the x14:sparklineGroups worksheet extension (Excel 2010+), read from and
 * written to the raw sheet XML (ExcelJS does not model it).
 */
import { formatRange, parseRange } from '../model/address'
import { newId } from '../model/workbook'
import type { SparklineGroup } from '../model/types'
import { elements, escapeXml, unescapeXml } from './ooxml'

export const SPARKLINE_EXT_URI = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}'
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'

type ColorResolver = (attrs: Record<string, string>) => string | undefined

const COLOR_TAGS: [keyof SparklineGroup, string][] = [
  ['color', 'colorSeries'],
  ['negativeColor', 'colorNegative'],
  ['markerColor', 'colorMarkers'],
  ['firstColor', 'colorFirst'],
  ['lastColor', 'colorLast'],
  ['highColor', 'colorHigh'],
  ['lowColor', 'colorLow']
]

const flag = (v: string | undefined) => v === '1' || v === 'true'

/** Parse every sparkline group in a worksheet's XML. */
export function sparklinesFromXml(sheetXml: string, resolveColor: ColorResolver): SparklineGroup[] {
  if (!sheetXml.includes('sparklineGroup')) return []
  const out: SparklineGroup[] = []
  for (const g of elements(sheetXml, 'sparklineGroup')) {
    const a = g.attrs
    const sparklines: SparklineGroup['sparklines'] = []
    for (const s of elements(g.body, 'sparkline')) {
      const f = elements(s.body, 'f')[0]?.body
      const sq = elements(s.body, 'sqref')[0]?.body
      const loc = sq ? parseRange(unescapeXml(sq).trim()) : null
      if (!loc) continue
      sparklines.push({ location: loc.start, source: f ? unescapeXml(f).trim().replace(/^=/, '') : '#REF!' })
    }
    if (!sparklines.length) continue
    const group: SparklineGroup = {
      id: newId('spark'),
      type: a.type === 'column' ? 'column' : a.type === 'stacked' ? 'winLoss' : 'line',
      sparklines
    }
    for (const [key, tag] of COLOR_TAGS) {
      const el = elements(g.body, tag)[0]
      const c = el ? resolveColor(el.attrs) : undefined
      if (c) (group as unknown as Record<string, unknown>)[key] = c
    }
    if (flag(a.markers)) group.markers = true
    if (flag(a.high)) group.highPoint = true
    if (flag(a.low)) group.lowPoint = true
    if (flag(a.first)) group.firstPoint = true
    if (flag(a.last)) group.lastPoint = true
    if (flag(a.negative)) group.negativePoints = true
    if (flag(a.displayXAxis)) group.showAxis = true
    if (flag(a.rightToLeft)) group.rightToLeft = true
    if (a.lineWeight) group.lineWeight = Number(a.lineWeight)
    if (a.displayEmptyCellsAs === 'zero' || a.displayEmptyCellsAs === 'span') group.displayEmptyCellsAs = a.displayEmptyCellsAs
    const axis = (type: string | undefined, manual: string | undefined): SparklineGroup['minAxis'] =>
      type === 'group' ? 'group' : type === 'custom' && manual !== undefined && Number.isFinite(Number(manual)) ? Number(manual) : undefined
    const min = axis(a.minAxisType, a.manualMin)
    const max = axis(a.maxAxisType, a.manualMax)
    if (min !== undefined) group.minAxis = min
    if (max !== undefined) group.maxAxis = max
    out.push(group)
  }
  return out
}

const argb = (hex: string) => 'FF' + hex.replace('#', '').slice(-6).toUpperCase()

/** The <ext> element holding a sheet's sparkline groups (empty string when none). */
export function sparklinesToXml(groups: SparklineGroup[] | undefined): string {
  if (!groups?.length) return ''
  const body = groups
    .filter((g) => g.sparklines.length)
    .map((g) => {
      const attrs: string[] = []
      if (g.type === 'column') attrs.push('type="column"')
      if (g.type === 'winLoss') attrs.push('type="stacked"')
      attrs.push(`displayEmptyCellsAs="${g.displayEmptyCellsAs ?? 'gap'}"`)
      if (g.lineWeight !== undefined && g.lineWeight !== 0.75) attrs.push(`lineWeight="${g.lineWeight}"`)
      if (g.markers) attrs.push('markers="1"')
      if (g.highPoint) attrs.push('high="1"')
      if (g.lowPoint) attrs.push('low="1"')
      if (g.firstPoint) attrs.push('first="1"')
      if (g.lastPoint) attrs.push('last="1"')
      if (g.negativePoints) attrs.push('negative="1"')
      if (g.showAxis) attrs.push('displayXAxis="1"')
      if (g.rightToLeft) attrs.push('rightToLeft="1"')
      const axis = (v: SparklineGroup['minAxis'], kind: 'min' | 'max') =>
        v === 'group' ? `${kind}AxisType="group"` : typeof v === 'number' ? `${kind}AxisType="custom" manual${kind === 'min' ? 'Min' : 'Max'}="${v}"` : ''
      const mn = axis(g.minAxis, 'min')
      const mx = axis(g.maxAxis, 'max')
      if (mx) attrs.push(mx)
      if (mn) attrs.push(mn)
      const colors = COLOR_TAGS.map(([key, tag]) => {
        const c = g[key] as string | undefined
        return `<x14:${tag} rgb="${argb(c ?? (key === 'color' ? '#376092' : '#D00000'))}"/>`
      })
      colors.splice(2, 0, '<x14:colorAxis rgb="FF000000"/>')
      // Data that was deleted: Excel leaves the reference out, and calls a file with #REF! here damaged.
      const data = (f: string) => (f.includes('#REF!') ? '' : `<xm:f>${escapeXml(f)}</xm:f>`)
      const sparks = g.sparklines.map((s) => `<x14:sparkline>${data(s.source)}<xm:sqref>${formatRange({ start: s.location, end: s.location })}</xm:sqref></x14:sparkline>`).join('')
      return `<x14:sparklineGroup ${attrs.join(' ')}>${colors.join('')}<x14:sparklines>${sparks}</x14:sparklines></x14:sparklineGroup>`
    })
    .join('')
  if (!body) return ''
  return `<ext uri="${SPARKLINE_EXT_URI}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}">${body}</x14:sparklineGroups></ext>`
}

/**
 * Insert (or replace) the sparkline extension in the WORKSHEET's own extLst. CT_Worksheet's extLst
 * is always its last child, i.e. the one immediately before </worksheet>; extLst elements nested in
 * <cfRule> (data bars) or elsewhere are never touched. Other extensions are kept, in order.
 */
export function writeSparklinesXml(sheetXml: string, groups: SparklineGroup[] | undefined): string {
  const close = /<\/((?:[\w.-]+:)?)worksheet>\s*$/.exec(sheetXml)
  if (!close) return sheetXml
  const p = close[1]
  const tail = sheetXml.slice(close.index)
  let head = sheetXml.slice(0, close.index).replace(/\s+$/, '')
  const ext = sparklinesToXml(groups).replace(/^<ext\b/, `<${p}ext`).replace(/<\/ext>$/, `</${p}ext>`)
  const selfClosing = new RegExp(`<${p}extLst\\s*/>$`)
  if (selfClosing.test(head)) head = head.replace(selfClosing, '')
  const endTag = `</${p}extLst>`
  if (head.endsWith(endTag)) {
    // The trailing extLst is the worksheet's (extLst elements never nest directly).
    const open = head.lastIndexOf(`<${p}extLst`)
    const openEnd = head.indexOf('>', open) + 1
    const uri = SPARKLINE_EXT_URI.replace(/[{}]/g, '\\$&')
    const body = head.slice(openEnd, head.length - endTag.length).replace(new RegExp(`<${p}ext\\b[^>]*uri="${uri}"[^>]*>[\\s\\S]*?</${p}ext>`), '') + ext
    return head.slice(0, open) + (body.trim() ? head.slice(open, openEnd) + body + endTag : '') + tail
  }
  return ext ? `${head}<${p}extLst>${ext}${endTag}${tail}` : head + tail
}
