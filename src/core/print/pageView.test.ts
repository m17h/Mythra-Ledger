import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { movePageBreak, resizePrintArea, setPrintSettings } from '../commands/print'
import { createEngine } from '../engine'
import { importXlsxFast } from '../io/fastImport'
import { Package } from '../io/preserve/fixture'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import { paginate } from './pagination'

const letter = { paperSize: '1' }
/** 64 x 20 px cells on Letter: 10 columns and 45 rows to a page. */
function book(rows: number, cols: number): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  cmd.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, Array.from({ length: rows }, () => Array.from({ length: cols }, () => '1')))
  wb.transact('page', () => wb.setSheetProp(wb.sheets[0].id, 'print', { ...letter }))
  return wb
}
const print = (wb: Workbook) => wb.sheets[0].props.print
const starts = (wb: Workbook) => { const b = paginate(wb.sheets[0], print(wb)).bands[0]; return { rows: b.rows.map((x) => x[0]), cols: b.cols.map((x) => x[0]) } }

describe('dragging in Page Break Preview', () => {
  it('an automatic break becomes a manual one where it is dropped, as one undo step', () => {
    const wb = book(100, 15), id = wb.sheets[0].id
    expect(starts(wb)).toEqual({ rows: [0, 45, 90], cols: [0, 10] })
    movePageBreak(wb, id, { axis: 'row', area: 0, from: 45, to: 30 })
    expect(print(wb)).toEqual({ ...letter, rowBreaks: [30] })
    expect(starts(wb).rows).toEqual([0, 30, 75])
    wb.undo()
    expect(print(wb)).toEqual(letter)
    wb.redo()
    expect(print(wb)?.rowBreaks).toEqual([30])
  })

  it('the scale shrinks when the page before a break has to hold more', () => {
    const wb = book(100, 15), id = wb.sheets[0].id
    movePageBreak(wb, id, { axis: 'col', area: 0, from: 10, to: 12 })
    expect(print(wb)).toMatchObject({ colBreaks: [12], scale: Math.floor((7.1 * 96) / (12 * 64) * 100) })
    expect(starts(wb).cols).toEqual([0, 12])
    // Dropped on the edge of the area: everything on one page, no break left.
    movePageBreak(wb, id, { axis: 'col', area: 0, from: 12, to: 15 })
    expect(print(wb)?.colBreaks).toBeUndefined()
    expect(starts(wb).cols).toEqual([0])
  })

  it('titles and headings that repeat count for the scale', () => {
    const wb = book(100, 25), id = wb.sheets[0].id
    setPrintSettings(wb, id, { printTitlesCols: [0, 1], headings: true })
    const [, second, third] = starts(wb).cols
    movePageBreak(wb, id, { axis: 'col', area: 0, from: third, to: third + 3 })
    const s = starts(wb).cols
    expect(s).toContain(third + 3)
    expect(s.filter((c) => c > second + 3 && c < third + 3)).toEqual([])
  })

  it('takes the breaks it passes with it, and one dragged off the area is gone', () => {
    const wb = book(100, 5), id = wb.sheets[0].id
    setPrintSettings(wb, id, { rowBreaks: [10, 20, 30] })
    movePageBreak(wb, id, { axis: 'row', area: 0, from: 30, to: 5 })
    expect(print(wb)?.rowBreaks).toEqual([5])
    movePageBreak(wb, id, { axis: 'row', area: 0, from: 5, to: 0 })
    expect(print(wb)?.rowBreaks).toBeUndefined()
    const before = JSON.stringify(print(wb))
    movePageBreak(wb, id, { axis: 'row', area: 0, from: 17, to: 5 })
    movePageBreak(wb, id, { axis: 'row', area: 3, from: 45, to: 5 })
    expect(JSON.stringify(print(wb))).toBe(before)
  })

  it('a sheet fitted to pages gets the scale that gave, and breaks that were off do not come back', () => {
    const wb = book(100, 20), id = wb.sheets[0].id
    setPrintSettings(wb, id, { fitToWidth: 1, fitToHeight: 0, rowBreaks: [7], colBreaks: [3] })
    const scale = Math.round(paginate(wb.sheets[0], print(wb)).scale * 100), first = starts(wb).rows[1]
    movePageBreak(wb, id, { axis: 'row', area: 0, from: first, to: first - 5 })
    expect(print(wb)).toEqual({ ...letter, scale, rowBreaks: [first - 5] })
  })

  it('edges change the area they belong to, and make one of the whole sheet when there is none', () => {
    const wb = book(20, 10), id = wb.sheets[0].id
    resizePrintArea(wb, id, 0, parseRange('A1:D20')!)
    expect(print(wb)?.printArea).toEqual(parseRange('A1:D20'))
    setPrintSettings(wb, id, { extraPrintAreas: [parseRange('F1:G5')!] })
    resizePrintArea(wb, id, 1, parseRange('F2:H5')!)
    expect(print(wb)).toMatchObject({ printArea: parseRange('A1:D20'), extraPrintAreas: [parseRange('F2:H5')] })
  })
})

describe('views in files', { timeout: 60_000 }, () => {
  const attrs = async (bytes: Uint8Array) => (await Package.open(bytes)).text.get('xl/worksheets/sheet1.xml')!.match(/<sheetView\b[^>]*>/)![0]
  const viewOf = (wb: Workbook) => { const { view, zoom, viewZooms, freeze } = wb.sheets[0].props; return { view, zoom, viewZooms, freeze } }
  it('each view keeps its own zoom, in the model and in the file', async () => {
    const wb = book(5, 5), id = wb.sheets[0].id, go = (view?: 'pageBreakPreview' | 'pageLayout') => cmd.setSheetView(wb, id, cmd.viewModePatch(wb.sheets[0].props, view))
    cmd.setSheetView(wb, id, { zoom: 1.2, freeze: { rows: 1, cols: 0 } })
    go('pageBreakPreview')
    expect(viewOf(wb)).toEqual({ view: 'pageBreakPreview', zoom: 0.6, viewZooms: { normal: 1.2 }, freeze: { rows: 1, cols: 0 } })
    cmd.setSheetView(wb, id, { zoom: 0.8 })
    const bytes = await exportXlsx(wb)
    expect(await attrs(bytes)).toMatch(/ view="pageBreakPreview"/)
    expect(await attrs(bytes)).toMatch(/ zoomScale="80".* zoomScaleNormal="120" zoomScaleSheetLayoutView="80"/)
    for (const read of [importXlsx, importXlsxFast]) expect(viewOf(await read(bytes))).toEqual(viewOf(wb))
    go()
    expect(viewOf(wb)).toMatchObject({ view: undefined, zoom: 1.2, viewZooms: { pageBreakPreview: 0.8 } })
    const normal = await exportXlsx(wb)
    expect(await attrs(normal)).not.toContain(' view=')
    expect(viewOf(await importXlsxFast(normal))).toMatchObject({ zoom: 1.2, viewZooms: { pageBreakPreview: 0.8 } })
    go('pageLayout')
    expect(viewOf(wb)).toMatchObject({ view: 'pageLayout', zoom: 1, viewZooms: { normal: 1.2, pageBreakPreview: 0.8 } })
    expect(wb.sheets[0].props.freeze).toBeUndefined()
    // How a sheet is shown is no undo step.
    expect(wb.undoLabel).toBe('page')
  })

  it('is part of a custom view', async () => {
    const wb = book(5, 5), s = wb.sheets[0]
    cmd.setSheetView(wb, s.id, cmd.viewModePatch(s.props, 'pageBreakPreview'))
    cmd.keepCustomView(wb, { id: '11111111-2222-3333-4444-555555555555', name: 'Pages', print: false, hidden: false, sheetId: s.id }, undefined)
    cmd.setSheetView(wb, s.id, cmd.viewModePatch(s.props, undefined))
    const again = await importXlsxFast(await exportXlsx(wb)), v = again.props.customViews![0]
    expect(v.sheets[again.sheets[0].id]).toEqual({ zoom: 0.6, view: 'pageBreakPreview' })
    cmd.showCustomView(again, v.id)
    expect(again.sheets[0].props).toMatchObject({ view: 'pageBreakPreview', zoom: 0.6 })
  })
})
