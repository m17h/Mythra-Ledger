import { describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import type { PrintSettings } from '@core/model/types'
import { axesAt1, toSheet } from '../objects/scene'
import { placeInPanes } from '../objects/placement'
import { pageGeometry } from '../print/pageBreaks'
import { cellInPane, cellRect, clipRangeToPane, hitTest, keepScrolled, paneRangeRect, panes, scrolledLines, scrolledPx, scrollLimit, scrollToReveal, visibleSpan, type Viewport } from './layout'
import { papers, titlePanes } from './pageLayout'

let version = 0
/** 64 x 20 px cells on Letter with the usual margins: 10 columns and 45 rows to a page of 816 x 1056 px, 16 px apart. */
function view(print: PrintSettings = {}, o: Partial<Viewport> = {}, zoom = 1): Viewport {
  const wb = new Workbook(), sheet = wb.sheets[0]
  wb.transact('x', () => { wb.setSheetProp(sheet.id, 'print', { paperSize: '1', margins: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 }, ...print }); wb.setSheetProp(sheet.id, 'zoom', zoom); wb.setSheetProp(sheet.id, 'view', 'pageLayout') })
  last = sheet
  return { geom: { ...pageGeometry(sheet, ++version, 1), headerW: 36, headerH: 20, frozenRows: 0, frozenCols: 0 }, width: 1800, height: 1300, scrollX: 0, scrollY: 0, ...o }
}
let last: Workbook['sheets'][0]
const X = 36 + 16 + 96, Y = 20 + 16 + 96, W = 816 + 16, H = 1056 + 16
// 6.5 x 9 inches hold 9 columns and 43 rows.
const COLS = 9, ROWS = 43

describe('Page Layout view', () => {
  it('every page is a pane whose cells stand where the page is', () => {
    const vp = view(), all = panes(vp)
    expect(all.map((p) => [p.page!.row, p.page!.col])).toEqual([[0, 0], [0, 1], [1, 0], [1, 1]])
    expect(cellRect(vp, 0, 0)).toEqual({ x: X, y: Y, w: 64, h: 20 })
    expect(cellRect(vp, ROWS, COLS)).toEqual({ x: X + W, y: Y + H, w: 64, h: 20 })
    for (const p of all) {
      const { start } = p.page!.cells, r = cellRect(vp, start.row, start.col)
      expect(paneRangeRect(vp, { start, end: start }, p)).toEqual(r)
      expect(cellRect(p.page!.vp, start.row, start.col)).toEqual(r)
      expect([cellInPane(vp, p, start.row, start.col), all.filter((q) => cellInPane(vp, q, start.row, start.col)).length]).toEqual([true, 1])
    }
    // A range over two pages is cut at the page.
    expect(clipRangeToPane({ start: { row: 40, col: 7 }, end: { row: 50, col: 12 } }, all[3], vp.geom)).toEqual({ start: { row: ROWS, col: COLS }, end: { row: 50, col: 12 } })
    expect(papers(vp)[4].paper).toEqual({ x: 36 + 16 + W, y: 20 + 16 + H, w: 816, h: 1056 })
  })

  it('margins and the space between pages are no cells; dragging over them goes to the nearest', () => {
    const vp = view()
    expect(hitTest(vp, X + 70, Y + 30)).toMatchObject({ zone: 'cell', row: 1, col: 1 })
    expect(hitTest(vp, X + W + 5, Y + H + 25)).toMatchObject({ zone: 'cell', row: ROWS + 1, col: COLS })
    expect(hitTest(vp, X + COLS * 64 + 50, Y + 30)).toMatchObject({ zone: 'outside', row: 1, col: COLS - 1 })
    expect(hitTest(vp, 40, 5).zone).toBe('outside')
    expect(hitTest(vp, X + 64, 5)).toMatchObject({ zone: 'colHeader', resizeCol: 0 })
    expect(hitTest(vp, X + COLS * 64 + 3, 5)).toMatchObject({ zone: 'colHeader', resizeCol: COLS - 1 })
    expect(hitTest(vp, 5, Y + H + 1)).toMatchObject({ zone: 'rowHeader', row: ROWS })
  })

  it('scrolls to a cell with the margin above the first row of a page, and to the end of the sheet', () => {
    const vp = view({}, { height: 700, scrollY: 0 })
    expect(scrollToReveal(vp, 3, 3)).toEqual({ scrollX: 0, scrollY: 0 })
    expect(scrollToReveal({ ...vp, scrollY: 3000 }, ROWS, 0).scrollY).toBe(16 + H)
    const max = scrollLimit(vp), end = { ...vp, scrollX: max.x, scrollY: max.y }
    expect(visibleSpan(end).rows.last).toBe(1048575)
    expect(visibleSpan(end).cols.last).toBe(16383)
  })

  it('scroll positions go over to the other views and back by their first line', () => {
    const vp = view(), normal = { ...vp.geom, pages: undefined }
    expect(keepScrolled(normal, vp.geom, 'rows', 50 * 20)).toBe(vp.geom.pages!.rows.at(50))
    expect(keepScrolled(vp.geom, normal, 'rows', vp.geom.pages!.rows.at(50) + 5)).toBe(1005)
    expect([keepScrolled(normal, vp.geom, 'rows', 0), keepScrolled(vp.geom, normal, 'rows', 0)]).toEqual([0, 0])
    for (const n of [0, 12.5, ROWS + 0.5, 99.25]) expect(scrolledLines(vp.geom, 'rows', scrolledPx(vp.geom, 'rows', n))).toBeCloseTo(n)
  })

  it('titles stand on every page after their own, and the print scale is part of the zoom of the cells', () => {
    const vp = view({ printTitlesRows: [0, 1], scale: 50 }), g = vp.geom, on = titlePanes(vp)
    expect(g.zoom).toBe(0.5)
    expect(g.pages!.rows.starts.slice(0, 3)).toEqual([0, 86, 170])
    expect(on.map((p) => [p.rows, p.clip.y])).toEqual(Array.from({ length: 2 }, () => [{ first: 0, last: 1 }, Y + H]))
    expect(cellRect(vp, 86, 0).y).toBe(Y + H + 20)
    expect(hitTest(vp, X + 5, Y + H + 5).zone).toBe('outside')
  })

  it('objects are placed and found on their pages', () => {
    const vp = view({}, {}, 0.5), at1 = axesAt1(last, vp.geom)
    for (const p of [{ x: 10, y: 10 }, { x: COLS * 64 + 30, y: ROWS * 20 + 15 }]) {
      const row = Math.floor(p.y / 20), col = Math.floor(p.x / 64), r = cellRect(vp, row, col)
      expect(toSheet(vp, at1, r.x + (p.x - col * 64) / 2, r.y + (p.y - row * 20) / 2)).toEqual(p)
    }
    // An object over the edge of a page shows on both.
    expect(placeInPanes(vp, { x: COLS * 32 - 20, y: 5, w: 40, h: 10 }).filter((p) => p.pane.page!.row === 0).map((p) => p.pane.page!.col).slice(0, 2)).toEqual([0, 1])
  })
})
