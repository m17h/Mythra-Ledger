import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import * as cmd from '../commands'
import { addChart, addImage } from '../commands/objects'
import { chartFromRange } from '../charts/fromRange'
import type { ChartDef, ChartType } from '../model/types'
import { exportXlsx, importXlsx } from './xlsx'
import { chartFromXml, resolvePart } from './chartsXml'
import { child, children, findAll, local, parseXml, path, type XNode } from './xmlTree'

function seed(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  const rows = [['Month', 'North', 'South', 'West', 'Close'], ['Jan', 12, 9, 4, 10], ['Feb', 13, 8, 6, 11], ['Mar', 15, 11, 5, 9], ['Apr', 14, 13, 7, 12]]
  wb.transact('seed', () => rows.forEach((r, i) => r.forEach((v, j) => cmd.setCellInput(wb, s.id, i, j, String(v)))))
  return wb
}
const block = { start: { row: 0, col: 0 }, end: { row: 4, col: 3 } }
const anchorAt = (row: number) => ({ from: { row, col: 6, dx: 4, dy: 2 }, to: { row: row + 12, col: 13 } })

/** Every part well-formed; every relationship target exists; every part has a content type. */
async function validatePackage(bytes: Uint8Array): Promise<JSZip> {
  const zip = await JSZip.loadAsync(bytes)
  const types = parseXml(await zip.file('[Content_Types].xml')!.async('string'))
  const overrides = new Map(children(types, 'Override').map((o) => [o.attrs.PartName, o.attrs.ContentType]))
  const defaults = new Map(children(types, 'Default').map((d) => [d.attrs.Extension.toLowerCase(), d.attrs.ContentType]))
  for (const name of Object.keys(zip.files)) {
    const f = zip.files[name]
    if (f.dir) continue
    if (/\.(xml|rels)$/.test(name)) parseXml(await f.async('string')) // throws on malformed XML
    const ext = name.split('.').pop()!.toLowerCase()
    expect(overrides.has('/' + name) || defaults.has(ext), `content type for ${name}`).toBe(true)
    if (name.endsWith('.rels')) {
      const owner = name.replace(/_rels\/([^/]+)\.rels$/, '$1')
      for (const r of children(parseXml(await f.async('string')), 'Relationship')) {
        if (r.attrs.TargetMode === 'External') continue
        const target = resolvePart(owner === '' || name === '_rels/.rels' ? 'x' : owner, r.attrs.Target)
        expect(zip.file(target), `${name} -> ${r.attrs.Target}`).not.toBeNull()
      }
    }
  }
  return zip
}

const CHART_ORDER = ['title', 'autoTitleDeleted', 'pivotFmts', 'view3D', 'floor', 'sideWall', 'backWall', 'plotArea', 'legend', 'plotVisOnly', 'dispBlanksAs']
function inOrder(node: XNode, order: string[]) {
  const seen = node.children.map((c) => order.indexOf(local(c.name))).filter((i) => i >= 0)
  expect(seen).toEqual([...seen].sort((a, b) => a - b))
}

describe('native Excel charts', () => {
  const types: [ChartType, ChartDef['stacked']?][] = [['column'], ['column', 'stacked'], ['bar', 'percent'], ['line'], ['area', 'stacked'], ['pie'], ['doughnut'], ['scatter'], ['bubble'], ['radar'], ['combo']]

  it('writes valid DrawingML for every chart type, anchored in the sheet drawing', async () => {
    const wb = seed()
    const s = wb.sheets[0]
    types.forEach(([t, st], i) => addChart(wb, s.id, { ...chartFromRange(wb, s, block, t), ...(st ? { stacked: st } : {}), title: `T${i}`, anchor: anchorAt(i * 14) }))
    addImage(wb, s.id, { src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', anchor: anchorAt(200) })
    const bytes = await exportXlsx(wb)
    const zip = await validatePackage(bytes)
    const sheet = parseXml(await zip.file('xl/worksheets/sheet1.xml')!.async('string'))
    const order = sheet.children.map((c) => local(c.name))
    expect(order.filter((n) => n === 'drawing')).toHaveLength(1)
    // <drawing> precedes legacyDrawing / tableParts / extLst
    for (const later of ['legacyDrawing', 'tableParts', 'extLst']) if (order.includes(later)) expect(order.indexOf('drawing')).toBeLessThan(order.indexOf(later))
    const charts = zip.file(/^xl\/charts\/chart\d+\.xml$/)
    expect(charts).toHaveLength(types.length)
    const drawingName = zip.file(/^xl\/drawings\/drawing\d+\.xml$/)[0].name
    const drawing = parseXml(await zip.file(drawingName)!.async('string'))
    expect(local(drawing.name)).toBe('wsDr')
    const frames = findAll(drawing, 'graphicFrame')
    expect(frames).toHaveLength(types.length)
    expect(findAll(drawing, 'pic')).toHaveLength(1)
    for (const f of charts) {
      const root = parseXml(await f.async('string'))
      expect(local(root.name)).toBe('chartSpace')
      inOrder(child(root, 'chart')!, CHART_ORDER)
      const plot = path(root, 'chart', 'plotArea')!
      // every chart group references existing axes (pie/doughnut have none)
      const axIds = new Set([...children(plot, 'catAx'), ...children(plot, 'valAx')].map((a) => child(a, 'axId')!.attrs.val))
      for (const g of plot.children.filter((c) => /Chart$/.test(local(c.name)))) for (const id of children(g, 'axId')) expect(axIds.has(id.attrs.val)).toBe(true)
      for (const ser of findAll(plot, 'ser')) expect(findAll(ser, 'f').some((x) => /^Sheet1!\$[A-Z]+\$\d+:\$[A-Z]+\$\d+$/.test(x.text))).toBe(true)
    }
  })

  it('round-trips every type through a saved file', async () => {
    const wb = seed()
    const s = wb.sheets[0]
    types.forEach(([t, st], i) => addChart(wb, s.id, { ...chartFromRange(wb, s, block, t), ...(st ? { stacked: st } : {}), title: `T${i}`, legend: 'right', palette: 'blue', anchor: anchorAt(i * 14) }))
    const back = (await importXlsx(await exportXlsx(wb))).sheets[0]
    expect(back.props.charts.map((c) => [c.type, c.stacked ?? 'none', c.title, c.palette])).toEqual(s.props.charts.map((c) => [c.type, c.stacked ?? 'none', c.title, 'blue']))
    expect(back.props.charts[3].anchor.from).toMatchObject({ row: 42, col: 6, dx: 4, dy: 2 })
  })

  it('parses an Excel-authored chart (no Cellar sidecar)', async () => {
    const wb = seed()
    const s = wb.sheets[0]
    addChart(wb, s.id, { ...chartFromRange(wb, s, block, 'bar'), stacked: 'stacked', title: 'Sales', xAxisTitle: 'Region', legend: 'top', dataLabels: true, anchor: anchorAt(1) })
    // Drop the sidecar: what remains is exactly what Excel would hand us.
    const zip = await JSZip.loadAsync(await exportXlsx(wb))
    const book = await zip.file('xl/workbook.xml')!.async('string')
    zip.file('xl/workbook.xml', book.replace(/<sheet\b[^>]*name="_Cellar_Metadata"[^>]*\/>/, ''))
    const back = (await importXlsx(await zip.generateAsync({ type: 'uint8array' }))).sheets[0]
    expect(back.props.charts).toHaveLength(1)
    const c = back.props.charts[0]
    expect(c).toMatchObject({ type: 'bar', stacked: 'stacked', title: 'Sales', legend: 'top', dataLabels: true })
    expect(c.series.map((x) => x.values)).toEqual(['Sheet1!$B$2:$B$5', 'Sheet1!$C$2:$C$5', 'Sheet1!$D$2:$D$5'])
    expect(c.series[0].name).toBe('Sheet1!$B$1')
    expect(c.series[0].categories).toBe('Sheet1!$A$2:$A$5')
    expect(c.yAxisTitle ?? c.xAxisTitle).toBe('Region')
  })

  it('reads typical Excel chart XML (lineChart with markers, scatter, doughnut)', () => {
    const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    const line = chartFromXml(`<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!$B$1</c:f></c:strRef></c:tx><c:spPr><a:ln><a:solidFill><a:srgbClr val="ff0000"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="circle"/></c:marker><c:cat><c:numRef><c:f>Data!$A$2:$A$9</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>Data!$B$2:$B$9</c:f></c:numRef></c:val></c:ser><c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart><c:dateAx><c:axId val="1"/></c:dateAx><c:valAx><c:axId val="2"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`)!
    expect(line).toMatchObject({ type: 'line', title: '', legend: 'none', gridlines: false, style: { markers: true } })
    expect(line.series[0]).toEqual({ values: 'Data!$B$2:$B$9', categories: 'Data!$A$2:$A$9', name: 'Data!$B$1', color: '#FF0000' })
    const xy = chartFromXml(`<c:chartSpace ${NS}><c:chart><c:plotArea><c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="0"/><c:order val="0"/><c:xVal><c:numRef><c:f>S!$A$1:$A$5</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>S!$B$1:$B$5</c:f></c:numRef></c:yVal></c:ser><c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:axPos val="b"/><c:majorGridlines/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:majorGridlines/></c:valAx></c:plotArea><c:legend><c:legendPos val="r"/></c:legend></c:chart></c:chartSpace>`)!
    expect(xy).toMatchObject({ type: 'scatter', legend: 'right', series: [{ values: 'S!$B$1:$B$5', xValues: 'S!$A$1:$A$5' }] })
    expect(chartFromXml(`<c:chartSpace ${NS}><c:chart><c:plotArea><c:doughnutChart><c:ser><c:val><c:numRef><c:f>A!$B$1:$B$3</c:f></c:numRef></c:val></c:ser><c:holeSize val="50"/></c:doughnutChart></c:plotArea></c:chart></c:chartSpace>`)!.type).toBe('doughnut')
  })

  it('keeps Cellar-only styling when Excel edited a chart, and drops charts deleted in Excel', async () => {
    const wb = seed()
    const s = wb.sheets[0]
    addChart(wb, s.id, { ...chartFromRange(wb, s, block, 'column'), title: 'One', palette: 'green', anchor: anchorAt(1) })
    addChart(wb, s.id, { ...chartFromRange(wb, s, block, 'line'), title: 'Two', anchor: anchorAt(20) })
    const zip = await JSZip.loadAsync(await exportXlsx(wb))
    // "Excel" retitles chart 1 and deletes chart 2's anchor from the drawing.
    const c1 = zip.file(/^xl\/charts\/chart\d+\.xml$/).sort((a, b) => a.name.localeCompare(b.name))[0]
    zip.file(c1.name, (await c1.async('string')).replace('<a:t>One</a:t>', '<a:t>Renamed in Excel</a:t>'))
    const dName = zip.file(/^xl\/drawings\/drawing\d+\.xml$/)[0].name
    const d = await zip.file(dName)!.async('string')
    const anchors = [...d.matchAll(/<xdr:twoCellAnchor\b[\s\S]*?<\/xdr:twoCellAnchor>/g)].map((m) => m[0])
    zip.file(dName, d.replace(anchors.find((a) => a.includes('Chart 2'))!, ''))
    const back = (await importXlsx(await zip.generateAsync({ type: 'uint8array' }))).sheets[0]
    expect(back.props.charts).toHaveLength(1)
    expect(back.props.charts[0]).toMatchObject({ title: 'Renamed in Excel', palette: 'green', type: 'column' })
  })

  it('files saved before native export (sidecar-only charts) still open', async () => {
    const wb = seed()
    const s = wb.sheets[0]
    addChart(wb, s.id, { ...chartFromRange(wb, s, block, 'pie'), anchor: anchorAt(1) })
    const zip = await JSZip.loadAsync(await exportXlsx(wb))
    // Strip native chart parts + the drawing reference, and the sidecar's native markers (old format).
    for (const f of zip.file(/^xl\/(charts|drawings)\//)) zip.remove(f.name)
    const sheetRels = 'xl/worksheets/_rels/sheet1.xml.rels'
    if (zip.file(sheetRels)) zip.file(sheetRels, (await zip.file(sheetRels)!.async('string')).replace(/<Relationship\b[^>]*\/drawing"[^>]*\/>/, ''))
    const sx = 'xl/worksheets/sheet1.xml'
    zip.file(sx, (await zip.file(sx)!.async('string')).replace(/<drawing\b[^>]*\/>/, ''))
    const metaPath = zip.file(/^xl\/worksheets\/sheet\d+\.xml$/).map((f) => f.name).find((n) => n !== sx)!
    zip.file(metaPath, (await zip.file(metaPath)!.async('string')).replace(/,&quot;nativeName&quot;:&quot;[^&]*&quot;,&quot;nativeHash&quot;:&quot;[^&]*&quot;/g, ''))
    const back = (await importXlsx(await zip.generateAsync({ type: 'uint8array' }))).sheets[0]
    expect(back.props.charts.map((c) => c.type)).toEqual(['pie'])
  })
})
