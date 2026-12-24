/** Gradients of charts and map charts: from files of Excel's kind to the picture and back. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { resolveChartData } from '../charts/data'
import { fillOf, setFill, setLine } from '../charts/edit'
import { pathBox } from '../charts/gradient'
import { buildScene } from '../charts/scene'
import { chartSvg } from '../charts/svg'
import { variantById, variantOf, variantPatch } from '../charts/variants'
import { addChart, updateChart } from '../commands/objects'
import type { ChartDef } from '../model/types'
import { Workbook } from '../model/workbook'
import { importXlsxFast } from './fastImport'
import { zipFiles } from './preserve/fixture'
import { exportLeanPackage } from './save/prepare'
import { exportXlsx, importXlsx } from './xlsx'

const anchor = { from: { row: 6, col: 1 }, to: { row: 22, col: 9 } }
const concat = (d: Uint8Array | Uint8Array[]) => (Array.isArray(d) ? new Uint8Array(d.flatMap((x) => [...x])) : d)
const lean = async (wb: Workbook) => zipFiles(Object.fromEntries((await exportLeanPackage(wb)).map((p) => [p.name, concat(p.data)])))
function book(chart: Partial<ChartDef> = {}) {
  const wb = new Workbook(), s = wb.sheets[0]
  ;[['Country', 'Visitors', 'Group'], ['Canada', 120, 'A'], ['Brazil', 80, 'B'], ['Norway', 45, 'A']].forEach((r, i) => r.forEach((value, c) => wb.setCell(s.id, i, c, { value })))
  addChart(wb, s.id, { type: 'column', title: 'T', series: [{ name: `${s.name}!$B$1`, categories: `${s.name}!$A$2:$A$4`, values: `${s.name}!$B$2:$B$4` }], anchor, ...chart })
  return wb
}
/** The file with one part changed as another program would have written it, without the app's own data. */
async function changed(bytes: Uint8Array, part: RegExp, fn: (xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes), name = Object.keys(zip.files).find((n) => part.test(n))!
  zip.file(name, fn(await zip.file(name)!.async('string')))
  const wb = await zip.file('xl/workbook.xml')!.async('string')
  zip.file('xl/workbook.xml', wb.replace(/<sheet\b[^>]*name="_Cellar_Metadata"[^>]*\/>/, ''))
  return zip.generateAsync({ type: 'uint8array' })
}
const part = async (bytes: Uint8Array, name: RegExp) => { const zip = await JSZip.loadAsync(bytes), n = Object.keys(zip.files).find((x) => name.test(x)); if (!n) throw new Error(Object.keys(zip.files).join(' ')); return zip.file(n)!.async('string') }
const svg = (wb: Workbook, def = wb.sheets[0].props.charts[0]) => chartSvg(buildScene(def, resolveChartData(wb, wb.sheets[0].id, def), 480, 288))

const GRAD = '<a:gradFill flip="none" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"><a:lumMod val="5000"/><a:lumOff val="95000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/><a:tileRect r="-100000"/></a:gradFill>'
/** Another program wrote it: not taken for a part this app made. */
const inSeries = (xml: string) => xml.replace('<c:roundedCorners', '<c:date1904 val="0"/><c:roundedCorners').replace(/(<\/c:tx>)<c:spPr>.*?<\/c:spPr>/, `$1<c:spPr>${GRAD}<a:ln w="25400"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="00FF00"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill></a:ln></c:spPr>`)

describe('gradients in charts', () => {
  for (const [read, open] of [['ordinary', importXlsx], ['fast', importXlsxFast]] as const) for (const [write, save] of [['ordinary', exportXlsx], ['lean', lean]] as const) {
    it(`are drawn, and stay as the file has them (${read} import, ${write} export)`, async () => {
      const wb = await open(await changed(await exportXlsx(book()), /charts\/chartK?1\.xml$/, inSeries)), s = wb.sheets[0], c = s.props.charts[0]
      expect(c.series[0]).toMatchObject({
        color: 'accent1 lumMod:5000 lumOff:95000', fill: { gradient: { angle: 90, stops: [{ at: 0 }, { at: 1, color: '#FF0000', transparency: 0.5 }] } },
        line: { width: 2, gradient: { path: 'circle', center: [0.5, 0.5], stops: [{ color: '#00FF00' }, { color: '#0000FF' }] } }
      })
      const pic = svg(wb)
      // One upright definition for all bars; the round one needs the box of each.
      expect(pic.match(/<linearGradient /g)).toHaveLength(1)
      expect(pic).toContain('<stop offset="100%" stop-color="#FF0000" stop-opacity="0.5"/>')
      expect(pic.match(/<radialGradient id="[^"]*" gradientUnits="userSpaceOnUse"/g)).toHaveLength(3)
      expect(pic.match(/fill:url\(#[^)]*\);stroke:url\(#[^)]*\)/g)).toHaveLength(3)
      updateChart(wb, s.id, c.id, { title: 'New' })
      const xml = await part(await save(wb), /charts\/chartK?1\.xml$/)
      expect(xml).toContain('New'); expect(xml).toContain('<a:tileRect r="-100000"/>'); expect(xml).toContain('scaled="1"')
      wb.undo()
      // Another gradient, then one colour instead.
      const now = () => s.props.charts[0], gradient = { stops: [{ at: 0, color: 'accent2' }, { at: 1, color: '#123456' }], angle: 45 }
      updateChart(wb, s.id, c.id, setFill(now(), 'series:0', { gradient, color: 'accent2' }))
      expect(await part(await save(wb), /charts\/chartK?1\.xml$/)).toContain('<a:lin ang="2700000" scaled="0"/>')
      const again = (await open(await changed(await save(wb), /charts\/chartK?1\.xml$/, (x) => x))).sheets[0].props.charts[0]
      expect(again.series[0].fill?.gradient).toEqual(gradient)
      updateChart(wb, s.id, c.id, setFill(now(), 'series:0', { color: '#ABCDEF' }))
      updateChart(wb, s.id, c.id, setLine(now(), 'series:0', { none: true, color: undefined }))
      expect(fillOf(now(), 'series:0')).toEqual({ color: '#ABCDEF' })
      expect(svg(wb)).not.toContain('Gradient')
      expect(await part(await save(wb), /charts\/chartK?1\.xml$/)).not.toContain('gradFill')
    })
  }

  it('a point with one colour of its own is not drawn in the gradient of its series', async () => {
    const gradient = { stops: [{ at: 0, color: '#FFFFFF' }, { at: 1, color: '#112233' }], angle: 90 }
    const wb = book({ series: [{ values: 'Sheet1!$B$2:$B$4', fill: { gradient }, points: [{ index: 1, fill: { color: '#FF8800' } }] }] })
    const pic = svg(wb)
    expect(pic.match(/<rect[^>]*style="fill:url/g)).toHaveLength(2)
    expect(pic.match(/<rect[^>]*style="fill:#FF8800/g)).toHaveLength(1)
    const back = (await importXlsx(await changed(await exportXlsx(wb), /charts\/chartK?1\.xml$/, (x) => x))).sheets[0].props.charts[0]
    expect(back.series[0]).toMatchObject({ fill: { gradient }, points: [{ index: 1, fill: { color: '#FF8800' } }] })
    expect(back.series[0].points![0].fill!.gradient).toBeUndefined()
  })

  it('gradients of the chart area, the plot, slices and lines come back too', async () => {
    const g = (angle: number) => ({ stops: [{ at: 0, color: '#FFFFFF' }, { at: 0.4, color: 'accent3' }, { at: 1, color: '#112233' }], angle }), first = { color: '#FFFFFF' }
    const cases: Partial<ChartDef>[] = [
      { area: { fill: { ...first, gradient: g(90) } }, plotArea: { fill: { ...first, gradient: g(45) }, line: { ...first, gradient: g(0) } } },
      { type: 'pie', series: [{ values: 'Sheet1!$B$2:$B$4', points: [{ index: 0, fill: { ...first, gradient: g(90) } }] }] },
      { type: 'line', series: [{ values: 'Sheet1!$B$2:$B$4', color: '#FFFFFF', line: { width: 3, gradient: g(0) } }] },
      { type: 'funnel', series: [{ values: 'Sheet1!$B$2:$B$4', color: '#FFFFFF', fill: { gradient: g(0) } }] }
    ]
    for (const c of cases) {
      const wb = book(c), pic = svg(wb), back = await importXlsx(await changed(await exportXlsx(wb), /charts\/chart/, (x) => x))
      expect(pic).toContain('linearGradient')
      expect(pic).not.toMatch(/NaN|Infinity|undefined/)
      expect(back.sheets[0].props.charts[0]).toMatchObject(c)
      expect(svg(back).replace(/chart-clip-\d+/g, '')).toBe(pic.replace(/chart-clip-\d+/g, ''))
    }
  })

  it('the box of a path follows all its commands', () => {
    expect(pathBox('M10 20h5v-3H2L4 40ZM0 0l3 -4')).toEqual({ x: 0, y: -4, w: 15, h: 44 })
    expect(pathBox('M0 0C1 9 2 -5 3 3a2 2 0 1 0 4 0')).toEqual({ x: 0, y: -5, w: 7, h: 14 })
    expect(pathBox('')).toEqual({ x: 0, y: 0, w: 0, h: 0 })
  })
})

const CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
/** What Excel writes for a map: codes of the places, the way it is projected and its cached outlines. */
const mapXml = (values: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:cx="${CX}"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>Sheet1!$A$2:$A$4</cx:f><cx:lvl ptCount="3"><cx:pt idx="0">Canada</cx:pt><cx:pt idx="1">Brazil</cx:pt><cx:pt idx="2">Norway</cx:pt></cx:lvl></cx:strDim>${values}</cx:data></cx:chartData><cx:chart><cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>Visitors by country</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="regionMap" uniqueId="{5B0E5A3C-6C4B-4E0B-9E5A-0C1D2E3F4A5B}"><cx:tx><cx:txData><cx:f>Sheet1!$B$1</cx:f><cx:v>Visitors</cx:v></cx:txData></cx:tx><cx:dataId val="0"/><cx:layoutPr><cx:geography projectionType="robinson" viewedRegionType="world" cultureLanguage="en-US" cultureRegion="US" attribution="Powered by Bing"><cx:geoCache provider="{E9337A44-BEBE-4D9F-B70C-5C5E7DAFC167}"><cx:binary>AAAA</cx:binary></cx:geoCache></cx:geography></cx:layoutPr></cx:series></cx:plotAreaRegion></cx:plotArea><cx:legend pos="r" align="min" overlay="0"/></cx:chart></cx:chartSpace>`
const NUMBERS = '<cx:numDim type="colorVal"><cx:f>Sheet1!$B$2:$B$4</cx:f><cx:lvl ptCount="3" formatCode="General"><cx:pt idx="0">120</cx:pt><cx:pt idx="1">80</cx:pt><cx:pt idx="2">45</cx:pt></cx:lvl></cx:numDim>'
const NAMES = '<cx:strDim type="colorStr"><cx:f>Sheet1!$C$2:$C$4</cx:f><cx:lvl ptCount="3"><cx:pt idx="0">A</cx:pt><cx:pt idx="1">B</cx:pt><cx:pt idx="2">A</cx:pt></cx:lvl></cx:strDim>'

describe('map charts', () => {
  const file = async (values = NUMBERS) => changed(await exportXlsx(book({ type: 'funnel' })), /charts\/chartExK?1\.xml$/, () => mapXml(values))
  const words = (wb: Workbook) => [...svg(wb).matchAll(/<text[^>]*>([^<]*)</g)].map((m) => m[1])

  for (const [read, open] of [['ordinary', importXlsx], ['fast', importXlsxFast]] as const) for (const [write, save] of [['ordinary', exportXlsx], ['lean', lean]] as const) {
    it(`show their title and data, and stay maps in the file (${read} import, ${write} export)`, async () => {
      const wb = await open(await file()), s = wb.sheets[0], c = s.props.charts[0]
      expect(c).toMatchObject({ type: 'map', title: 'Visitors by country', series: [{ categories: 'Sheet1!$A$2:$A$4', values: 'Sheet1!$B$2:$B$4' }] })
      expect(s.props.shapes ?? []).toHaveLength(0)
      expect(words(wb)).toEqual(['Visitors by country', 'Maps are not drawn here. Excel shows this chart as a map.', 'Location', 'Canada', 'Brazil', 'Norway', 'Visitors', '120', '80', '45'])
      wb.setCell(s.id, 1, 1, { value: 121 })
      expect(words(wb)).toContain('121')
      updateChart(wb, s.id, c.id, { title: 'Guests' })
      const xml = await part(await save(wb), /charts\/chartExK?1\.xml$/)
      for (const t of ['Guests', 'projectionType="robinson"', '<cx:binary>AAAA</cx:binary>', 'type="colorVal"', 'layoutId="regionMap"']) expect(xml).toContain(t)
      expect((await open(await save(wb))).sheets[0].props.charts[0]).toMatchObject({ type: 'map', title: 'Guests' })
    })
  }

  it('can colour places by names, and become another chart', async () => {
    const wb = await importXlsx(await file(NAMES)), s = wb.sheets[0], c = s.props.charts[0]
    expect(c.series[0].values).toBe('Sheet1!$C$2:$C$4')
    expect(words(wb).slice(-3)).toEqual(['A', 'B', 'A'])
    expect(variantOf(c)).toBeTruthy()
    updateChart(wb, s.id, c.id, { ...variantPatch(variantById('clusteredBar') ?? variantOf({ type: 'bar', series: [] }), c), series: [{ ...c.series[0], values: 'Sheet1!$B$2:$B$4' }] })
    const back = (await importXlsx(await exportXlsx(wb))).sheets[0].props.charts[0]
    expect(back).toMatchObject({ type: 'bar', title: 'Visitors by country' })
  })

  it('cuts a long list to what fits', () => {
    const wb = new Workbook(), s = wb.sheets[0]
    for (let i = 0; i < 300; i++) { wb.setCell(s.id, i, 0, { value: `Place ${i}` }); wb.setCell(s.id, i, 1, { value: i }) }
    addChart(wb, s.id, { type: 'map', title: '', series: [{ categories: 'Sheet1!$A$1:$A$300', values: 'Sheet1!$B$1:$B$300' }], anchor })
    const w = words(wb), rows = w.filter((t) => /^Place \d/.test(t)).length
    expect(rows).toBeGreaterThan(5); expect(w).toContain(`\u2026 and ${300 - rows} more`)
  })

  it('a map copied to another workbook is written with what a map needs', async () => {
    const wb = book({ type: 'map' }), xml = await part(await exportXlsx(wb), /charts\/chartExK?1\.xml$/)
    expect(xml).toContain('layoutId="regionMap"'); expect(xml).toContain('<cx:numDim type="colorVal">'); expect(xml).toContain('<cx:geography ')
    expect(await part(await exportXlsx(wb), /drawings\/drawing\d+\.xml$/)).toContain('Requires="cx4"')
  })
})
