/**
 * The style and colour parts beside a chart of the newer types. Excel does not open a file in which
 * one of them has no complete pair; they only say what elements added later look like, so every chart
 * gets the standard ones (style 395, colours 10).
 */
const NS = 'xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

const clr = (name: string, mod?: number, off?: number) => (mod ? `<a:schemeClr val="${name}"><a:lumMod val="${mod}000"/><a:lumOff val="${off}000"/></a:schemeClr>` : `<a:schemeClr val="${name}"/>`)
const fill = (c: string) => `<a:solidFill>${c}</a:solidFill>`
const line = (w: number, c: string, more = '') => `<a:ln w="${w}"${more}>${fill(c)}${more ? '<a:round/>' : ''}</a:ln>`
const FLAT = ' cap="flat" cmpd="sng" algn="ctr"'
const GREY = clr('tx1', 65, 35), LIGHT = clr('tx1', 15, 85), TX = clr('tx1'), PH = clr('phClr')

/** Element, text colour, size, shape properties, which of line / fill take the series colour. */
type Entry = [name: string, font: string, size: number, shape: string, auto?: 'ln' | 'fill', mods?: boolean]
const E: (Entry | string)[] = [
  ['axisTitle', GREY, 900, ''],
  ['categoryAxis', GREY, 900, line(9525, LIGHT, FLAT)],
  ['chartArea', TX, 1000, fill(clr('bg1')) + line(9525, LIGHT, FLAT), undefined, true],
  ['dataLabel', GREY, 900, ''],
  ['dataLabelCallout', clr('dk1', 65, 35), 900, fill(clr('lt1')) + `<a:ln>${fill(clr('dk1', 25, 75))}</a:ln>`],
  ['dataPoint', TX, 0, fill(PH), 'fill'],
  ['dataPoint3D', TX, 0, fill(PH), 'fill'],
  ['dataPointLine', TX, 0, line(28575, PH, ' cap="rnd"'), 'ln'],
  ['dataPointMarker', TX, 0, fill(PH) + line(9525, clr('lt1')), 'fill'],
  '<cs:dataPointMarkerLayout symbol="circle" size="5"/>',
  ['dataPointWireframe', TX, 0, line(28575, PH, ' cap="rnd"'), 'ln'],
  ['dataTable', GREY, 900, line(9525, LIGHT)],
  ['downBar', clr('dk1'), 0, fill(clr('dk1', 65, 35)) + line(9525, GREY)],
  ['dropLine', TX, 0, line(9525, clr('tx1', 35, 65), FLAT)],
  ['errorBar', TX, 0, line(9525, GREY, FLAT)],
  ['floor', TX, 0, ''],
  ['gridlineMajor', TX, 0, line(9525, LIGHT, FLAT)],
  ['gridlineMinor', TX, 0, line(9525, LIGHT, FLAT)],
  ['hiLoLine', TX, 0, line(9525, clr('tx1', 75, 25), FLAT)],
  ['leaderLine', TX, 0, line(9525, clr('tx1', 35, 65), FLAT)],
  ['legend', GREY, 900, ''],
  ['plotArea', TX, 0, '', undefined, true],
  ['plotArea3D', TX, 0, '', undefined, true],
  ['seriesAxis', GREY, 900, line(9525, LIGHT, FLAT)],
  ['seriesLine', TX, 0, line(9525, LIGHT, ' cap="flat"')],
  ['title', GREY, 1400, ''],
  ['trendline', TX, 0, `<a:ln w="19050" cap="rnd">${fill(PH)}<a:prstDash val="sysDash"/></a:ln>`, 'ln'],
  ['trendlineLabel', GREY, 900, ''],
  ['upBar', clr('dk1'), 0, fill(clr('lt1')) + line(9525, LIGHT)],
  ['valueAxis', GREY, 900, ''],
  ['wall', TX, 0, '']
]
const AUTO = '<cs:styleClr val="auto"/>'
const CALLOUT = '<cs:bodyPr rot="0" spcFirstLastPara="1" vertOverflow="clip" horzOverflow="clip" vert="horz" wrap="square" lIns="36576" tIns="18288" rIns="36576" bIns="18288" anchor="ctr" anchorCtr="1"><a:spAutoFit/></cs:bodyPr>'
const ref = (tag: string, auto: boolean) => (auto ? `<cs:${tag} idx="0">${AUTO}</cs:${tag}>` : `<cs:${tag} idx="0"/>`)

export const CHART_STYLE_XML = `${HEAD}<cs:chartStyle ${NS} id="395">${E.map((e) => {
  if (typeof e === 'string') return e
  const [name, font, size, shape, auto, mods] = e
  return `<cs:${name}${mods ? ' mods="allowNoFillOverride allowNoLineOverride"' : ''}>${ref('lnRef', auto === 'ln')}${ref('fillRef', auto === 'fill')}<cs:effectRef idx="0"/><cs:fontRef idx="minor">${font}</cs:fontRef>${shape ? `<cs:spPr>${shape}</cs:spPr>` : ''}${size ? `<cs:defRPr sz="${size}"/>` : ''}${name === 'dataLabelCallout' ? CALLOUT : ''}</cs:${name}>`
}).join('')}</cs:chartStyle>`

const VARIATIONS = [[], [60], [80, 20], [80], [60, 40], [50], [70, 30], [70], [50, 50]]
export const CHART_COLORS_XML = `${HEAD}<cs:colorStyle ${NS} meth="cycle" id="10">${[1, 2, 3, 4, 5, 6].map((i) => clr(`accent${i}`)).join('')}${VARIATIONS.map(([mod, off]) => (mod ? `<cs:variation><a:lumMod val="${mod}000"/>${off ? `<a:lumOff val="${off}000"/>` : ''}</cs:variation>` : '<cs:variation/>')).join('')}</cs:colorStyle>`

export const REL_CHART_STYLE = 'http://schemas.microsoft.com/office/2011/relationships/chartStyle'
export const REL_CHART_COLORS = 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle'
export const CT_CHART_STYLE = 'application/vnd.ms-office.chartstyle+xml'
export const CT_CHART_COLORS = 'application/vnd.ms-office.chartcolorstyle+xml'
