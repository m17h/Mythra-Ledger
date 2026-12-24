/**
 * Table and PivotTable styles somebody made (`tableStyles` of styles.xml with their dxfs) ->
 * WorkbookProps.tableStyles, and the styles the workbook gives new tables and PivotTables. The XML
 * itself stays in the preservation layer and is written back as it was.
 */
import { DEFAULT_TABLE_STYLE, STYLE_ELEMENTS, type CustomElement, type CustomTableStyle } from '../model/tableStyles'
import type { BorderEdge, BorderStyle } from '../model/types'
import type { Workbook } from '../model/workbook'
import { DEFAULT_PIVOT_STYLE } from '../pivot/styles'
import { flag, num, str } from './pivot/xml'
import { attr, elementsOf, kid, kidsNamed, parseEl, type El } from './preserve/xml'
import { attrColor, NO_BASE, readFont } from './styleParts'

export function readTableStyles(wb: Workbook): void {
  const kept = wb.preserved?.styles
  if (!kept?.tableStyles) return
  const root = parseEl(kept.tableStyles), tableStyles: CustomTableStyle[] = []
  for (const el of kidsNamed(root, 'tableStyle')) {
    const name = str(el, 'name'), elements: CustomTableStyle['elements'] = {}
    if (!name) continue
    let known = false, other = false
    for (const x of kidsNamed(el, 'tableStyleElement')) {
      const at = STYLE_ELEMENTS.indexOf(attr(x, 'type') ?? ''), size = num(x, 'size') ?? 1, xml = kept.dxfs[num(x, 'dxfId') ?? -1]
      if (at < 0) { other = true; continue }
      known = true
      elements[at] = { ...(xml ? readElement(parseEl(xml)) : {}), ...(size > 1 ? { size: Math.min(9, size) } : {}) }
    }
    // Slicer styles stand here too, as neither: they are read with the slicers.
    const table = flag(el, 'table', true), pivot = flag(el, 'pivot', true)
    if ((table || pivot) && (known || !other)) tableStyles.push({ name, table, pivot, elements })
  }
  const table = str(root, 'defaultTableStyle'), pivot = str(root, 'defaultPivotStyle')
  const defaults = { ...(table && table !== DEFAULT_TABLE_STYLE ? { table } : {}), ...(pivot && pivot !== DEFAULT_PIVOT_STYLE ? { pivot } : {}) }
  if (tableStyles.length) wb.props = { ...wb.props, tableStyles }
  if (Object.keys(defaults).length) wb.props = { ...wb.props, defaultStyles: defaults }
}

function readElement(dxf: El): CustomElement {
  const out: CustomElement = {}, fill = kid(dxf, 'fill'), pattern = kid(fill, 'patternFill'), font = kid(dxf, 'font')
  const colorOf = (e: El | undefined) => (e ? attrColor(e.attrs) : undefined)
  const color = pattern
    ? attr(pattern, 'patternType') === 'none' ? undefined : colorOf(kid(pattern, 'bgColor')) ?? colorOf(kid(pattern, 'fgColor'))
    : colorOf(kid(kidsNamed(kid(fill, 'gradientFill'), 'stop')[0], 'color'))
  if (color) out.fill = color
  if (font) {
    const f = readFont(font, NO_BASE)
    if (f.color) out.color = f.color
    for (const k of ['bold', 'italic', 'strike'] as const) if (f[k]) out[k] = true
    if (f.underline) out.underline = f.underline
  }
  for (const e of elementsOf(kid(dxf, 'border'))) {
    const side = SIDES[e.name.replace(/^.*:/, '')], style = attr(e, 'style')
    if (side && style && style !== 'none') out[side] = { style: style as BorderStyle, color: colorOf(kid(e, 'color')) ?? '#000000' } satisfies BorderEdge
  }
  return out
}
const SIDES: Record<string, 'left' | 'right' | 'top' | 'bottom' | 'horizontal' | 'vertical'> = { left: 'left', start: 'left', right: 'right', end: 'right', top: 'top', bottom: 'bottom', horizontal: 'horizontal', vertical: 'vertical' }
