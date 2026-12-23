/** Chart sheets (CT_Chartsheet): the tab around a chart that has a sheet of its own. */
import type { SheetProps } from '../model/types'
import { chartColor } from '../charts/colors'
import type { ThemeColors } from '../model/theme'
import { elements, escapeXml, unprefixMain } from './ooxml'
import { excelPageSetup, printFromSheet } from './printXml'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const REL_CHARTSHEET = `${REL}/chartsheet`
export const CT_CHARTSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml'

export type ChartSheetProps = Pick<SheetProps, 'tabColor' | 'print'>

/** What the model has of a chart sheet besides the chart. */
export function readChartSheet(xml: string, theme: ThemeColors): ChartSheetProps {
  const x = unprefixMain(xml), out: ChartSheetProps = {}
  const color = elements(x, 'tabColor')[0]?.attrs
  const slots = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']
  if (color?.rgb) out.tabColor = `#${color.rgb.slice(-6)}`
  else if (color?.theme !== undefined && slots[Number(color.theme)]) {
    const t = Number(color.tint ?? 0), lum = Math.round(Math.abs(t) * 100000)
    out.tabColor = chartColor(`${slots[Number(color.theme)]}${t < 0 ? ` lumMod:${100000 - lum}` : t > 0 ? ` lumMod:${100000 - lum} lumOff:${lum}` : ''}`, theme)
  }
  const m = elements(x, 'pageMargins')[0]?.attrs, s = elements(x, 'pageSetup')[0]?.attrs
  const page = { margins: m }
  const print = printFromSheet(page, {}, x)
  // Excel prints chart sheets across unless told otherwise.
  out.print = { ...(print ?? {}), orientation: s?.orientation === 'portrait' ? 'portrait' : 'landscape' }
  return out
}

/** The part of a chart sheet; `drawing` is the relationship of its drawing. */
export function chartSheetXml(p: ChartSheetProps, drawing: string, selected = false): string {
  const q = p.print ?? {}, m = q.margins ?? { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
  const page = excelPageSetup(q, {}) as { paperSize?: number }
  const hf = ([['oddHeader', q.header], ['oddFooter', q.footer], ['evenHeader', q.evenHeader], ['evenFooter', q.evenFooter], ['firstHeader', q.firstHeader], ['firstFooter', q.firstFooter]] as const).filter(([, v]) => v).map(([t, v]) => `<${t}>${escapeXml(v!)}</${t}>`).join('')
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<chartsheet xmlns="${MAIN}" xmlns:r="${REL}">${p.tabColor ? `<sheetPr><tabColor rgb="FF${p.tabColor.replace('#', '').toUpperCase()}"/></sheetPr>` : ''}<sheetViews><sheetView${selected ? ' tabSelected="1"' : ''} zoomScale="100" workbookViewId="0" zoomToFit="1"/></sheetViews><pageMargins left="${m.left}" right="${m.right}" top="${m.top}" bottom="${m.bottom}" header="${m.header}" footer="${m.footer}"/><pageSetup${page.paperSize !== undefined ? ` paperSize="${page.paperSize}"` : ''} orientation="${q.orientation ?? 'landscape'}"/>${hf ? `<headerFooter${q.differentOddEven ? ' differentOddEven="1"' : ''}${q.differentFirst ? ' differentFirst="1"' : ''}>${hf}</headerFooter>` : ''}<drawing r:id="${drawing}"/></chartsheet>`
}
