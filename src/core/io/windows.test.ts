import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { parseRange } from '../model/address'
import { Sheet } from '../model/sheet'
import type { BookWindow } from '../model/types'
import { Workbook } from '../model/workbook'
import { importXlsxFast } from './fastImport'
import { Package, zipFiles } from './preserve/fixture'
import { exportLeanPackage } from './save/prepare'
import { exportXlsx, importXlsx } from './xlsx'

/** Made by Excel (scripts/excel/make-slicers.ps1): split and frozen panes, two windows, custom views. */
const FILE = new Uint8Array(readFileSync(new URL('./fixtures/windows.xlsx', import.meta.url)))
const panes = (wb: Workbook) => Object.fromEntries(wb.sheets.map((s) => [s.name, s.props.split ?? s.props.freeze]))
const views = (p: Package, sheet: number) => [...p.text.get(`xl/worksheets/sheet${sheet}.xml`)!.match(/<sheetViews>.*<\/sheetViews>/s)![0].matchAll(/<sheetView\b([^>]*?)\/?>/g)].map((m) => Object.fromEntries([...m[1].matchAll(/(\w+)="([^"]*)"/g)].map((a) => [a[1], a[2]])))
const lean = async (wb: Workbook) => zipFiles(Object.fromEntries((await exportLeanPackage(wb)).map((p) => [p.name, Buffer.concat((Array.isArray(p.data) ? p.data : [p.data]) as Uint8Array[])])))
const saved = async (wb: Workbook) => { const p = await Package.open(await exportXlsx(wb)); expect(p.problems()).toEqual([]); return p }
const EXCEL = {
  Split: { x: 176, y: 144, to: { row: 39, col: 8 } }, Frozen: { rows: 2, cols: 1 }, Across: { x: 282, to: { row: 0, col: 4 } }, Down: { y: 140, to: { row: 6, col: 0 } }
}

describe('windows and panes in files', { timeout: 60_000 }, () => {
  it('reads split and frozen panes as Excel saved them, and writes them back', async () => {
    const wb = await importXlsxFast(FILE)
    expect(panes(wb)).toEqual(EXCEL)
    expect(panes(await importXlsx(FILE))).toEqual(EXCEL)
    expect(panes(await importXlsxFast(await exportXlsx(wb)))).toEqual(EXCEL)
    expect((await saved(wb)).text.get('xl/worksheets/sheet1.xml')).toContain('<pane xSplit="2640" ySplit="2160" topLeftCell="I40"/>')
  })

  it('writes changed panes', async () => {
    const wb = await importXlsxFast(FILE), [a, b, c, d] = wb.sheets
    cmd.setSheetView(wb, a.id, { split: undefined })
    cmd.setSheetView(wb, b.id, { split: { x: 100, to: { row: 0, col: 3 } } })
    cmd.setSheetView(wb, c.id, { freeze: { rows: 1, cols: 0 } })
    cmd.setSheetView(wb, d.id, { split: { x: 90, y: 60, to: { row: 2, col: 1 } } })
    const want = { Split: undefined, Frozen: { x: 100, to: { row: 0, col: 3 } }, Across: { rows: 1, cols: 0 }, Down: { x: 90, y: 60, to: { row: 2, col: 1 } } }
    expect(panes(wb)).toEqual(want)
    expect(b.props.freeze).toBeUndefined()
    expect(panes(await importXlsxFast(await exportXlsx(wb)))).toEqual(want)
    const p = await saved(wb)
    expect(p.text.get('xl/worksheets/sheet1.xml')!.match(/<sheetViews>.*<\/sheetViews>/s)![0]).not.toContain('<pane')
    // One entry per pane: a selection of a pane that is gone is an error for Excel.
    expect(p.text.get('xl/worksheets/sheet2.xml')!.match(/<sheetView\b.*?<\/sheetView>/s)![0].match(/<selection [^>]*>/g)).toEqual(['<selection pane="topRight"/>'])
  })

  it('keeps the other windows of the file, each with its sheet and its settings', async () => {
    const wb = await importXlsxFast(FILE), p = await saved(wb)
    expect(p.text.get('xl/workbook.xml')!.match(/<workbookView /g)).toHaveLength(2)
    expect(views(p, 1).map((v) => [v.workbookViewId, v.tabSelected, v.zoomScale])).toEqual([['0', '1', '80'], ['1', '1', undefined]])
    expect(views(p, 2)[1]).toMatchObject({ workbookViewId: '1', showGridLines: '0', zoomScale: '150' })
    // The first window is the one changed here.
    cmd.setSheetView(wb, wb.sheets[1].id, { zoom: 0.5, showGridlines: false })
    cmd.setSheetView(wb, wb.sheets[1].id, { showGridlines: true, showHeaders: false })
    const v = views(await saved(wb), 2)
    expect(v[0]).toMatchObject({ workbookViewId: '0', zoomScale: '50', showRowColHeaders: '0' })
    expect(v[1]).toMatchObject({ workbookViewId: '1', showGridLines: '0', zoomScale: '150' })
  })

  it('a window whose sheet is deleted shows another one', async () => {
    const bytes = await (async () => { const z = await (await import('jszip')).default.loadAsync(FILE), n = 'xl/workbook.xml'; let i = 0; z.file(n, (await z.file(n)!.async('string')).replace(/<workbookView /g, (m) => (i++ ? `${m}activeTab="2" ` : m))); return z.generateAsync({ type: 'uint8array' }) })()
    const tabs = (p: Package) => [...p.text.get('xl/workbook.xml')!.matchAll(/<workbookView ([^>]*)>/g)].map((m) => m[1].match(/activeTab="(\d+)"/)?.[1] ?? '0')
    const wb = await importXlsxFast(bytes)
    expect(tabs(await saved(wb))).toEqual(['0', '2'])
    cmd.deleteSheet(wb, wb.sheets[1].id)
    expect(tabs(await saved(wb))).toEqual(['0', '1'])
    cmd.deleteSheet(wb, wb.sheets[1].id)
    const p = await saved(wb)
    expect(tabs(p)).toEqual(['0', '0'])
    expect([1, 2].map((n) => views(p, n).map((v) => v.tabSelected))).toEqual([['1', '1'], [undefined, undefined]])
  })

  const at = (ref: string) => parseRange(ref)!.start, area = (ref: string) => parseRange(ref)!
  const byName = (wb: Workbook) => wb.props.windows?.map((w) => ({ ...w, sheet: wb.getSheet(w.sheet!)?.name, sheets: Object.fromEntries(Object.entries(w.sheets).map(([id, p]) => [wb.getSheet(id)!.name, p])) }))
  const viewsXml = (p: Package, sheet: number) => p.text.get(`xl/worksheets/sheet${sheet}.xml`)!.match(/<sheetViews>.*<\/sheetViews>/s)![0]

  it('knows where every window stood: sheet, cell, selection, scroll positions of the panes', async () => {
    const wb = new Workbook()
    cmd.renameSheet(wb, wb.sheets[0].id, 'One')
    for (const n of ['Two', 'Three', 'Four']) cmd.addSheet(wb, n)
    const [one, two, three, four] = wb.sheets.map((s) => s.id)
    cmd.setSheetView(wb, two, { freeze: { rows: 1, cols: 2 } })
    cmd.setSheetView(wb, three, { split: { x: 200, y: 100, to: at('C5') } })
    const windows: BookWindow[] = [
      { sheet: three, bounds: { x: 10, y: 20, width: 900, height: 600 }, sheets: {
        [one]: { top: at('D40'), active: at('E42'), ranges: [area('A1:B2'), area('E41:F50')] },
        [two]: { corner: at('H90'), active: at('H91') },
        [three]: { top: at('B2'), corner: at('F30'), pane: 'tr', active: at('F3') } } },
      { sheet: two, bounds: { x: -300, y: 0, width: 950, height: 700 }, hidden: true, sheets: Object.fromEntries([one, two, three, four].map((id) => [id, { view: { zoom: 0.7, showGridlines: id !== two, showHeaders: true, hideOutline: undefined, freeze: undefined, split: id === one ? { y: 90, to: at('A9') } : undefined }, ...(id === one ? { corner: at('A20') } : {}) }])) }
    ]
    const token = wb.historyToken
    cmd.setBookWindows(wb, windows)
    expect([wb.historyToken === token, wb.canUndo]).toEqual([true, true])
    const want = byName(wb)
    for (const bytes of [await exportXlsx(wb), await exportXlsx(await importXlsxFast(await exportXlsx(wb)))]) {
      const p = await Package.open(bytes)
      expect(p.problems()).toEqual([])
      expect(p.text.get('xl/workbook.xml')).toMatch(/<bookViews><workbookView xWindow="150" yWindow="300" windowWidth="13500" windowHeight="9000" activeTab="2"\/><workbookView visibility="hidden" xWindow="-4500" yWindow="0" windowWidth="14250" windowHeight="10500" activeTab="1"\/><\/bookViews>/)
      expect(viewsXml(p, 1)).toContain('topLeftCell="D40"><selection activeCell="E42" activeCellId="1" sqref="A1:B2 E41:F50"/>')
      expect(viewsXml(p, 2)).toContain('<pane xSplit="2" ySplit="1" topLeftCell="H90" activePane="bottomRight" state="frozen"/><selection pane="bottomRight" activeCell="H91" sqref="H91"/>')
      expect(viewsXml(p, 3)).toContain('topLeftCell="B2"><pane xSplit="3000" ySplit="1500" topLeftCell="F30" activePane="topRight"/><selection pane="topRight" activeCell="F3" sqref="F3"/>')
      expect(byName(await importXlsx(bytes))).toEqual(want!.map((w, i) => (i ? { ...w, sheets: { ...w.sheets, One: { ...w.sheets.One, view: { ...w.sheets.One.view, split: { y: 90, to: at('A20') } }, corner: undefined } } } : { ...w, sheets: { ...w.sheets, Three: { ...w.sheets.Three, corner: undefined } } })))
    }
  })

  it('every window has its own view and a zoom for each', async () => {
    const wb = new Workbook()
    cmd.renameSheet(wb, wb.sheets[0].id, 'One')
    for (const n of ['Two', 'Three']) cmd.addSheet(wb, n)
    const [one, two, three] = wb.sheets.map((s) => s.id)
    cmd.setSheetView(wb, one, { zoom: 0.6, view: 'pageBreakPreview', viewZooms: { normal: 1.2, pageLayout: 0.9 } })
    cmd.setBookWindows(wb, [{ sheet: one, sheets: {} }, { sheet: one, sheets: {
      [one]: { view: { zoom: 1.5, showGridlines: true, showHeaders: true } },
      [two]: { view: { zoom: 0.8, view: 'pageLayout', viewZooms: { normal: 2 }, showGridlines: true, showHeaders: true }, top: at('A60') },
      [three]: { view: { zoom: 1, viewZooms: { pageBreakPreview: 0.7 }, showGridlines: true, showHeaders: true } } } }])
    const look = (b: Workbook) => { const of = (p: BookWindow['sheets'][string]['view'] = {}) => [p.view, p.zoom, p.viewZooms]; return b.sheets.map((s) => [of(s.props), of(b.props.windows![1].sheets[s.id]?.view), b.props.windows![1].sheets[s.id]?.top]) }
    const want = [
      [['pageBreakPreview', 0.6, { normal: 1.2, pageLayout: 0.9 }], [undefined, 1.5, undefined], undefined],
      [[undefined, 1, undefined], ['pageLayout', 0.8, { normal: 2 }], at('A60')],
      [[undefined, 1, undefined], [undefined, 1, { pageBreakPreview: 0.7 }], undefined]
    ]
    expect(look(wb)).toEqual(want)
    const first = await exportXlsx(wb), opened = await importXlsxFast(first)
    for (const bytes of [first, await exportXlsx(opened), await lean(wb)]) for (const read of [importXlsx, importXlsxFast]) expect(look(await read(bytes))).toEqual(want)
    // Changed in the file's own window: another view, and back to Normal.
    const [w0, w1] = opened.props.windows!, [a, b] = opened.sheets.map((s) => s.id)
    cmd.setBookWindows(opened, [w0, { ...w1, sheets: { ...w1.sheets, [a]: { view: { ...w1.sheets[a].view, view: 'pageLayout', zoom: 0.5, viewZooms: { normal: 1.5 } } }, [b]: { view: { ...w1.sheets[b].view, view: undefined, zoom: 2, viewZooms: { pageLayout: 0.8 } } } } }])
    const p = await saved(opened)
    expect(views(p, 1)[0]).toMatchObject({ view: 'pageBreakPreview', zoomScale: '60', zoomScaleNormal: '120', zoomScaleSheetLayoutView: '60', zoomScalePageLayoutView: '90' })
    expect(views(p, 1)[1]).toMatchObject({ view: 'pageLayout', zoomScale: '50', zoomScaleNormal: '150', zoomScalePageLayoutView: '50' })
    expect([views(p, 1)[1].zoomScaleSheetLayoutView, views(p, 2)[1].view]).toEqual([undefined, undefined])
    expect(views(p, 2)[1]).toMatchObject({ zoomScale: '200', zoomScaleNormal: '200', zoomScalePageLayoutView: '80' })
  })

  it('a workbook with one window, at the top of its first sheet, says nothing about it', async () => {
    const wb = new Workbook()
    cmd.addSheet(wb, 'Two')
    const again = await importXlsxFast(await exportXlsx(wb))
    expect(again.props.windows).toBeUndefined()
    // A2 selected on the second sheet: that is said, for this one only.
    cmd.setBookWindows(again, [{ sheet: again.sheets[1].id, sheets: { [again.sheets[1].id]: { active: at('A2') } } }])
    const p = await saved(again)
    expect(p.text.get('xl/workbook.xml')).toContain('<workbookView activeTab="1"/>')
    expect([1, 2].map((n) => views(p, n).map((v) => v.tabSelected))).toEqual([[undefined], ['1']])
    expect(byName(await importXlsxFast(await exportXlsx(again)))).toEqual([{ sheet: 'Two', sheets: { Two: { active: at('A2') } } }])
  })

  it("puts new windows into the file's own views and leaves what it does not know", async () => {
    const wb = await importXlsxFast(FILE), before = viewsXml(await saved(wb), 1)
    expect(wb.props.windows).toHaveLength(2)
    const [a, b] = wb.sheets, [first, second] = wb.props.windows!
    // Nothing moved: the same text.
    cmd.setBookWindows(wb, structuredClone([first, second]))
    expect(viewsXml(await saved(wb), 1)).toBe(before)
    cmd.setBookWindows(wb, [{ ...first, sheet: b.id }, { ...second, sheets: { ...second.sheets, [a.id]: { ...second.sheets[a.id], active: at('C3') } } }, { sheet: a.id, sheets: { [a.id]: { view: { zoom: 2, showGridlines: true } } } }])
    let p = await saved(wb)
    expect(views(p, 1).map((v) => [v.workbookViewId, v.tabSelected, v.zoomScale])).toEqual([['0', undefined, '80'], ['1', '1', '100'], ['2', '1', '200']])
    expect(viewsXml(p, 1)).toContain('<selection activeCell="C3" sqref="C3"/>')
    expect(p.text.get('xl/workbook.xml')!.match(/<workbookView[ /]/g)).toHaveLength(3)
    // Closed windows are gone.
    cmd.setBookWindows(wb, [first])
    p = await saved(wb)
    expect([1, 2, 3, 4].map((n) => views(p, n).length)).toEqual([1, 1, 1, 1])
    expect((await importXlsxFast(await exportXlsx(wb))).props.windows ?? [1]).toHaveLength(1)
  })

  it('new panes start afresh, and a sheet that is hidden or gone is not the one shown', async () => {
    const wb = new Workbook()
    for (const n of ['Two', 'Three']) cmd.addSheet(wb, n)
    const [one, two, three] = wb.sheets.map((s) => s.id)
    cmd.setSheetView(wb, two, { freeze: { rows: 3, cols: 0 } })
    cmd.setBookWindows(wb, [{ sheet: two, sheets: { [two]: { corner: at('A50'), active: at('B60') } } }, { sheet: three, sheets: {} }])
    cmd.setSheetView(wb, two, { split: { y: 80, to: at('A4') } })
    wb.setSheetProp(two, 'hidden', true)
    cmd.deleteSheet(wb, three)
    const p = await saved(wb)
    expect(viewsXml(p, 2)).toContain('<pane ySplit="1200" topLeftCell="A4" activePane="bottomLeft"/><selection pane="bottomLeft" activeCell="B60" sqref="B60"/>')
    expect(views(p, 1).map((v) => v.tabSelected)).toEqual(['1', '1'])
    expect(wb.getSheet(one)).toBeTruthy()
  })

  it('a chart sheet can be the one shown, in a new file and in one that is saved again', async () => {
    const wb = new Workbook(), s = wb.sheets[0].id
    cmd.setRangeInputs(wb, s, at('A1'), [['a', '1'], ['b', '2']])
    const chart = new Sheet('c1', 'Chart1')
    Object.assign(chart.props, { chartSheet: true, charts: [{ id: 'k', type: 'column', series: [{ values: 'Sheet1!$B$1:$B$2', categories: 'Sheet1!$A$1:$A$2' }], anchor: { from: at('A1'), to: at('F9') } }] })
    wb.insertSheet(chart, 1)
    const part = (p: Package, d: string) => [...p.text].find(([n]) => n.startsWith(`xl/${d}/sheet`))![1]
    const selected = (p: Package) => ['worksheets', 'chartsheets'].map((d) => part(p, d).includes('tabSelected="1"'))
    expect(selected(await saved(wb))).toEqual([true, false])
    cmd.setBookWindows(wb, [{ sheet: 'c1', sheets: {} }])
    expect(selected(await saved(wb))).toEqual([false, true])
    const again = await importXlsxFast(await exportXlsx(wb)), [cells, tab] = again.sheets
    expect(again.props.windows![0].sheet).toBe(tab.id)
    expect(selected(await saved(again))).toEqual([false, true])
    cmd.setBookWindows(again, [{ sheet: cells.id, sheets: {} }, { sheet: tab.id, sheets: {} }])
    const p = await saved(again)
    expect(part(p, 'chartsheets').match(/<sheetView [^>]*>/g)!.map((v) => v.includes('tabSelected'))).toEqual([false, true])
  })

  it('a workbook marked as final and one with damaged views', async () => {
    const wb = new Workbook()
    wb.setWorkbookProps({ ...wb.props, final: true })
    expect(() => cmd.setBookWindows(wb, [{ sheet: wb.sheets[0].id, sheets: { [wb.sheets[0].id]: { active: at('B2') } } }])).not.toThrow()
    const z = await (await import('jszip')).default.loadAsync(await exportXlsx(wb)), n = 'xl/worksheets/sheet1.xml'
    z.file(n, (await z.file(n)!.async('string')).replace(/<sheetViews>.*<\/sheetViews>/s, '<sheetViews><sheetView workbookViewId="7"/><sheetView workbookViewId="0" topLeftCell="nowhere"><selection pane="middle" activeCell="?" sqref="B2 X:Y:Z"/></sheetView></sheetViews>'))
    z.file('xl/workbook.xml', (await z.file('xl/workbook.xml')!.async('string')).replace('<workbookView', '<workbookView activeTab="99"'))
    const bad = await importXlsxFast(await z.generateAsync({ type: 'uint8array' }))
    expect(bad.sheets).toHaveLength(1)
    await saved(bad)
  })
})
