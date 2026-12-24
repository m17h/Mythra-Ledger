import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { setPrintSettings } from '../commands/print'
import { createEngine } from '../engine'
import { Axis } from '../model/axis'
import { Workbook } from '../model/workbook'
import { sheetAxes } from '../shapes/place'
import { formatSection, putLook, readFields, sectionText, showFields, takeLook } from './headerFooter'
import { headerKind, PageAxis, pageOfCell, pageStarts, sheetPages } from './pageGrid'
import { paginate } from './pagination'

function book(rows: number, cols: number): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  cmd.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, Array.from({ length: rows }, () => Array.from({ length: cols }, () => '1')))
  setPrintSettings(wb, wb.sheets[0].id, { paperSize: '1' })
  return wb
}
const pagesOf = (wb: Workbook) => { const s = wb.sheets[0], layout = paginate(s, s.props.print); return { layout, ...sheetPages(sheetAxes(s), s.props.print, layout) } }
/** The pages of the view are those that print. */
function same(wb: Workbook): void {
  const { layout, rows, cols } = pagesOf(wb)
  for (const b of layout.bands) {
    expect(rows).toEqual(expect.arrayContaining(b.rows.map((r) => r[0])))
    expect(rows.filter((r) => r >= b.rows[0][0] && r <= b.rows.at(-1)![1])).toEqual(b.rows.map((r) => r[0]))
    expect(cols.filter((c) => c >= b.cols[0][0] && c <= b.cols.at(-1)![1])).toEqual(b.cols.map((c) => c[0]))
  }
}

describe('pages over the whole sheet', () => {
  it('are those that print, with breaks, titles, sizes, hidden rows, scale and print areas', () => {
    const wb = book(200, 25), id = wb.sheets[0].id
    same(wb)
    expect(pagesOf(wb).rows.slice(0, 3)).toEqual([0, 45, 90])
    cmd.setRowHeights(wb, id, 10, 40, 33); cmd.setColWidths(wb, id, 2, 4, 150); cmd.setHidden(wb, id, 'row', 60, 90, true)
    same(wb)
    setPrintSettings(wb, id, { rowBreaks: [20, 100], colBreaks: [3], printTitlesRows: [0, 2], printTitlesCols: [0, 0], scale: 83 })
    same(wb)
    setPrintSettings(wb, id, { headings: true })
    same(wb)
    setPrintSettings(wb, id, { fitToWidth: 1 })
    same(wb)
    setPrintSettings(wb, id, { fitToWidth: undefined, printArea: { start: { row: 7, col: 2 }, end: { row: 150, col: 11 } } })
    same(wb)
  })

  it('a line larger than a page has a page of its own, and hidden lines alone have none', () => {
    const tall = new Axis(10, 20, [[2, 500], [5, 0], [6, 0]])
    expect(pageStarts(tall, () => 100, [])).toEqual([0, 2, 3])
    expect(pageStarts(tall, () => 100, [5, 7])).toEqual([0, 2, 3, 7])
    expect(pageStarts(new Axis(4, 0, []), () => 100, [])).toEqual([0])
  })

  it('covers a sheet of a million rows at once', () => {
    const t = performance.now(), starts = pageStarts(new Axis(1048576, 20, []), () => 900, [])
    expect(starts.length).toBe(Math.ceil(1048576 / 45))
    expect(performance.now() - t).toBeLessThan(1000)
  })

  it('finds lines on the papers and back', () => {
    const lines = new Axis(100, 20, []), p = new PageAxis(lines, [0, 40, 80], [0, 1], 1000, 90, 820, 16)
    expect([p.at(0), p.at(39), p.at(40)]).toEqual([106, 886, 16 + 1016 + 90 + 40])
    for (const i of [0, 13, 39, 40, 79, 80, 99]) expect([p.lineAt(p.at(i) + 5), p.inside(p.at(i) + 5)]).toEqual([i, true])
    expect([p.lineAt(0), p.lineAt(1000), p.lineAt(1040), p.lineAt(1e9)]).toEqual([0, 39, 40, 99])
    expect([p.inside(50), p.inside(1000), p.inside(1040)]).toEqual([false, false, false])
  })

  it('numbers pages in the order they print and picks their headers', () => {
    const wb = book(100, 15), { layout } = pagesOf(wb)
    expect([pageOfCell(layout, 0, 0), pageOfCell(layout, 50, 0), pageOfCell(layout, 0, 12), pageOfCell(layout, 500, 0)]).toEqual([{ index: 0, count: 6 }, { index: 1, count: 6 }, { index: 3, count: 6 }, null])
    expect([0, 1, 2].map((i) => headerKind({ differentFirst: true, differentOddEven: true }, i))).toEqual(['first', 'even', 'normal'])
    expect(headerKind({ differentOddEven: true, firstPageNumber: 2 }, 0)).toBe('even')
    expect(headerKind(undefined, 1)).toBe('normal')
  })
})

describe('header sections edited in place', () => {
  it('the look in front comes off the text and goes back', () => {
    for (const raw of ['&"Arial,Bold Italic"&U&KFF0000&14Sales &A', '&"-,Bold"&12 2026', '&"-,Regular"x', 'plain &P', '&K01+000&9small']) {
      const { look, text } = takeLook(raw)
      const again = putLook(look, text)
      expect(formatSection(again, { page: 1, pages: 2, sheet: 'S', file: 'F' }).map((r) => ({ ...r, bold: r.bold || undefined, italic: r.italic || undefined }))).toEqual(formatSection(raw, { page: 1, pages: 2, sheet: 'S', file: 'F' }).map((r) => ({ ...r, bold: r.bold || undefined, italic: r.italic || undefined })))
      expect(putLook(takeLook(again).look, takeLook(again).text)).toBe(again)
    }
    expect(takeLook('&B&12Title &Bplain')).toEqual({ look: { bold: true, size: 12 }, text: 'Title &Bplain' })
    expect(sectionText(formatSection(putLook({ size: 12 }, '2026'), { page: 1, pages: 1, sheet: '', file: '' }))).toContain('2026')
  })
  it('fields are shown as Excel shows them', () => {
    expect(showFields('&A, &P of &N && &Z&F')).toBe('&[Tab], &[Page] of &[Pages] && &[Path]&[File]')
    expect(readFields('&[Tab], &[page] of &[Pages] && &[Path]&[File] &[What]')).toBe('&A, &P of &N && &Z&F &[What]')
  })
})
