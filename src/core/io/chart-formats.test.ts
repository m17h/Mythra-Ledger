import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { CHARTEX } from '../charts/defaults'
import { resolveChartData } from '../charts/data'
import { buildScene } from '../charts/scene'
import { chartSvg } from '../charts/svg'
import { sampleCharts, type SampleChart } from '../charts/samples.fixture'
import { addChartSheet, createPivotChart } from '../commands/charts'
import { addChart, updateChart } from '../commands/objects'
import type { ChartDef } from '../model/types'
import type { Workbook } from '../model/workbook'
import { parseRange } from '../model/address'
import { chartFromXml, chartSpaceXml } from './chartsXml'
import { importXlsxFast } from './fastImport'
import { exportLeanPackage } from './save/prepare'
import { Package, zipFiles } from './preserve/fixture'
import { exportXlsx, importXlsx } from './xlsx'

const anchor = { from: { row: 10, col: 1, dx: 0, dy: 0 }, to: { row: 25, col: 8, dx: 0, dy: 0 } }
const sorted = (o: unknown): unknown => (Array.isArray(o) ? o.map(sorted) : o && typeof o === 'object' ? Object.fromEntries(Object.entries(o).sort(([a], [b]) => (a < b ? -1 : 1)).filter(([, v]) => v !== undefined).map(([k, v]) => [k, sorted(v)])) : o)
const concat = (d: Uint8Array | Uint8Array[]) => (Array.isArray(d) ? new Uint8Array(d.flatMap((x) => [...x])) : d)
const lean = async (wb: Workbook) => zipFiles(Object.fromEntries((await exportLeanPackage(wb)).map((p) => [p.name, concat(p.data)])))
/** As the file is without what the app adds for itself: only what Excel itself would write. */
async function native(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes), book = await zip.file('xl/workbook.xml')!.async('string')
  zip.file('xl/workbook.xml', book.replace(/<sheet\b[^>]*name="_Cellar_Metadata"[^>]*\/>/, ''))
  return zip.generateAsync({ type: 'uint8array' })
}
const { charts: all } = sampleCharts()
const cases = all.map((c) => [`${c.type}: ${c.title}`, c] as [string, SampleChart])

describe('every chart through its own XML', () => {
  it.each(cases)('%s', (_name, c) => {
    const { wb, s } = sampleCharts(), def: ChartDef = { id: 'c', anchor, ...c }
    const xml = chartSpaceXml(wb, s.id, def), back = chartFromXml(xml)!
    expect(back).toMatchObject({ type: c.type, title: c.title })
    expect(back.series.map((x) => x.values)).toEqual(c.series.map((x) => x.values))
    // Whatever was said comes back, and saying it again writes the same file.
    for (const k of ['stacked', 'axes', 'gapWidth', 'overlap', 'hole', 'firstSlice', 'dropLines', 'xAxisTitle', 'yAxisTitle'] as const) if (c[k] !== undefined && c[k] !== 'none') expect(sorted(back[k]), k).toMatchObject(sorted(c[k]) as object)
    c.series.forEach((x, i) => { for (const k of ['trendlines', 'errorBars', 'marker', 'smooth', 'secondaryAxis', 'subtotals'] as const) if (x[k] !== undefined) expect(sorted(back.series[i][k]), k).toMatchObject(sorted(x[k]) as object) })
    if (!CHARTEX.has(c.type)) expect(chartSpaceXml(wb, s.id, { ...def, ...back })).toBe(xml)
  })
})

describe('all charts in one file', { timeout: 60_000 }, () => {
  const writers = { ordinary: exportXlsx, lean } as const, readers = { ordinary: importXlsx, fast: importXlsxFast } as const
  for (const w of Object.keys(writers) as (keyof typeof writers)[]) for (const r of Object.keys(readers) as (keyof typeof readers)[]) {
    it(`written the ${w} way and read the ${r} way, they look the same`, async () => {
      const { wb, s, charts } = sampleCharts(), plain = (await Package.open(await writers[w](wb))).problems()
      charts.forEach((c, i) => addChart(wb, s.id, { ...c, anchor: { from: { row: i * 16, col: 20, dx: 0, dy: 0 }, to: { row: i * 16 + 15, col: 27, dx: 0, dy: 0 } } }))
      const bytes = await native(await writers[w](wb))
      expect((await Package.open(bytes)).problems().filter((x) => !plain.includes(x))).toEqual([])
      const again = await readers[r](bytes), t = again.sheets[0]
      expect(t.props.charts.map((c) => [c.type, c.title])).toEqual(charts.map((c) => [c.type, c.title]))
      const picture = (b: Workbook, id: string, c: ChartDef) => chartSvg(buildScene(c, resolveChartData(b, id, c), 480, 288)).replace(/chart-clip-\d+/g, 'clip')
      t.props.charts.forEach((c, i) => expect(picture(again, t.id, c), charts[i].title).toBe(picture(wb, s.id, s.props.charts[i])))
    })
  }

  it('an edit to one chart of an opened file leaves the parts of the others as they are', async () => {
    const { wb, s, charts } = sampleCharts()
    charts.forEach((c, i) => addChart(wb, s.id, { ...c, anchor: { from: { row: i * 16, col: 20 }, to: { row: i * 16 + 15, col: 27 } } }))
    const opened = await importXlsxFast(await lean(wb)), t = opened.sheets[0]
    const parts = async () => { const p = await Package.open(await lean(opened)); return new Map([...p.text].filter(([n]) => /^xl\/charts\/chart(Ex)?\d+\.xml$/.test(n))) }
    const before = await parts()
    expect(before.size).toBe(charts.length)
    updateChart(opened, t.id, t.props.charts[4].id, { title: 'Changed' })
    const after = await parts(), changed = [...after].filter(([n, x]) => before.get(n) !== x)
    expect(changed).toHaveLength(1); expect(changed[0][1]).toContain('Changed'); expect(changed[0][1]).toContain('<c:trendline>')
    opened.undo()
    expect([...await parts()]).toEqual([...before])
  })

  it('chart sheets and PivotCharts come back linked, both ways', async () => {
    for (const write of [exportXlsx, lean]) for (const read of [importXlsx, importXlsxFast]) {
      const { wb, s, charts } = sampleCharts(), plain = (await Package.open(await write(wb))).problems()
      addChartSheet(wb, charts[27], { name: 'Bridge' })
      const made = createPivotChart(wb, { name: 'P', source: { sheetId: s.id, range: parseRange('B1:C7')! }, newSheet: true, rows: [{ field: 'South' }], values: [{ field: 'North', agg: 'sum' }] }, { type: 'bar' })
      expect(made.chartId).toBeTruthy()
      const bytes = await write(wb)
      expect((await Package.open(bytes)).problems().filter((x) => !plain.includes(x))).toEqual([])
      const back = await read(bytes), sheet = back.getSheetByName('Bridge')!, home = back.sheets.find((x) => x.props.pivots?.length)!
      expect(sheet.props.chartSheet).toBe(true)
      expect(sheet.props.charts[0]).toMatchObject({ type: 'waterfall', series: [{ subtotals: [5] }] })
      expect(home.props.charts[0]).toMatchObject({ type: 'bar', pivot: { id: home.props.pivots![0].id } })
    }
  })
})
