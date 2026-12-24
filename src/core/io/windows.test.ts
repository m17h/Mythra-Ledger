import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import type { Workbook } from '../model/workbook'
import { importXlsxFast } from './fastImport'
import { Package } from './preserve/fixture'
import { exportXlsx, importXlsx } from './xlsx'

/** Made by Excel (scripts/excel/make-slicers.ps1): split and frozen panes, two windows, custom views. */
const FILE = new Uint8Array(readFileSync(new URL('./fixtures/windows.xlsx', import.meta.url)))
const panes = (wb: Workbook) => Object.fromEntries(wb.sheets.map((s) => [s.name, s.props.split ?? s.props.freeze]))
const views = (p: Package, sheet: number) => [...p.text.get(`xl/worksheets/sheet${sheet}.xml`)!.match(/<sheetViews>.*<\/sheetViews>/s)![0].matchAll(/<sheetView\b([^>]*?)\/?>/g)].map((m) => Object.fromEntries([...m[1].matchAll(/(\w+)="([^"]*)"/g)].map((a) => [a[1], a[2]])))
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
})
