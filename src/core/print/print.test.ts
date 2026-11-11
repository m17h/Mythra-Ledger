import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { parseRange } from '../model/address'
import { setRangeInputs, setColWidths, setRowHeights, insertRows, deleteRows } from '../commands'
import { insertPageBreak, removePageBreak, resetPageBreaks, setPrintArea, setPrintSettings, shiftBreaks } from '../commands/print'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { openXml, elements, unescapeXml } from '../io/ooxml'
import { paginate as layoutOf, pageAt, pageBreakLines, pageRange, PX_PER_INCH, usedPrintRange, type PaginateOptions } from './pagination'
import type { PrintSettings } from '../model/types'
import { MAX_COLS, MAX_ROWS } from '../model/address'

/** Layout plus its materialised page list (fine for the small sheets in these tests). */
function paginate(sheet: Parameters<typeof layoutOf>[0], print: PrintSettings | undefined, opts?: PaginateOptions) {
  const l = layoutOf(sheet, print, opts)
  return Object.assign(l, { pages: pageRange(l) })
}
import { formatHeaderFooter, headerFooterLabel, joinSections, sectionText, splitSections } from './headerFooter'
import { marginPresetOf, marginsOf, pageSizeInches, paperCode, paperOf } from './paper'

const range = (s: string) => parseRange(s)!

function filled(rows: number, cols: number): Workbook {
  const wb = new Workbook(), s = wb.sheets[0]
  setRangeInputs(wb, s.id, { row: 0, col: 0 }, Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => r * cols + c)))
  return wb
}

describe('paper and margins', () => {
  it('accepts OOXML codes and names and orients the page', () => {
    expect(paperCode('9')).toBe(9)
    expect(paperCode('a4')).toBe(9)
    expect(paperCode(undefined, 1)).toBe(1)
    expect(paperOf({ paperSize: '5' }).name).toBe('Legal')
    expect(pageSizeInches({ paperSize: '1', orientation: 'landscape' })).toEqual({ width: 11, height: 8.5 })
  })
  it('recognises the Excel margin presets', () => {
    expect(marginPresetOf(undefined)).toBe('normal')
    expect(marginPresetOf({ margins: { top: 1, bottom: 1, left: 1, right: 1, header: 0.5, footer: 0.5 } })).toBe('wide')
    expect(marginPresetOf({ margins: { top: 0.75, bottom: 0.75, left: 0.25, right: 0.25, header: 0.3, footer: 0.3 } })).toBe('narrow')
    expect(marginPresetOf({ margins: { top: 2, bottom: 1, left: 1, right: 1, header: 0.5, footer: 0.5 } })).toBe('custom')
    expect(marginsOf({ margins: { top: -1, bottom: 1, left: 1, right: 1, header: 0.5, footer: 0.5 } }).top).toBe(0.75)
  })
})

describe('pagination', () => {
  const letter = { paperSize: '1' }
  it('splits the used range into Letter pages, down then over', () => {
    // Letter portrait, Normal margins: 7.1in × 9.5in of content = 681.6 × 912 px.
    const wb = filled(100, 12), s = wb.sheets[0]
    const layout = paginate(s, letter)
    expect(layout.paper).toEqual({ width: 8.5 * PX_PER_INCH, height: 11 * PX_PER_INCH })
    expect(layout.content.width).toBeCloseTo(681.6)
    // 64px columns: 10 fit across (640), 20px rows: 45 fit down (900).
    expect(layout.pages.map(p => [p.rows, p.cols])).toEqual([
      [[0, 44], [0, 9]], [[45, 89], [0, 9]], [[90, 99], [0, 9]],
      [[0, 44], [10, 11]], [[45, 89], [10, 11]], [[90, 99], [10, 11]]
    ])
    expect(pageBreakLines(layout)).toEqual({ rows: [45, 90], cols: [10] })
  })
  it('honours page order, print area, manual breaks and hidden lines', () => {
    const wb = filled(100, 12), s = wb.sheets[0]
    expect(paginate(s, { ...letter, pageOrder: 'overThenDown' }).pages.slice(0, 2).map(p => p.cols)).toEqual([[0, 9], [10, 11]])
    expect(paginate(s, { ...letter, printArea: range('B2:C5') }).pages).toMatchObject([{ rows: [1, 4], cols: [1, 2] }])
    expect(paginate(s, { ...letter, printArea: range('A1:C20'), rowBreaks: [5, 12] }).pages.map(p => p.rows)).toEqual([[0, 4], [5, 11], [12, 19]])
    expect(paginate(s, { ...letter, printArea: range('A1:C20'), rowBreaks: [5] }, { ignorePrintArea: true }).pages.map(p => p.rows[0]).slice(0, 4)).toEqual([0, 5, 50, 95])
    s.hiddenRows.add(40); s.hiddenRows.add(41)
    expect(paginate(s, letter).pages[0].rows).toEqual([0, 46])
  })
  it('scales and fits to pages like Excel (whole percent, never above 100%)', () => {
    const wb = filled(100, 12), s = wb.sheets[0]
    const half = paginate(s, { ...letter, scale: 50 })
    expect(half.scale).toBe(0.5)
    expect(half.pages.length).toBe(2)
    const one = paginate(s, { ...letter, fitToWidth: 1, fitToHeight: 1 })
    expect(one.pages.length).toBe(1)
    expect(one.scale).toBeLessThan(0.46)
    expect(one.scale).toBeGreaterThan(0.40)
    const cols = paginate(s, { ...letter, fitToWidth: 1, fitToHeight: 0 })
    expect(new Set(cols.pages.map(p => p.cols[0])).size).toBe(1)
    expect(cols.pages.length).toBeGreaterThan(1)
    // Fitting ignores manual breaks.
    expect(paginate(s, { ...letter, fitToWidth: 1, fitToHeight: 1, rowBreaks: [10] }).pages.length).toBe(1)
    const tiny = filled(2, 2)
    expect(paginate(tiny.sheets[0], { ...letter, fitToWidth: 1, fitToHeight: 1 }).scale).toBe(1)
  })
  it('repeats print titles on later pages and reserves room for them', () => {
    const wb = filled(100, 3), s = wb.sheets[0]
    const layout = paginate(s, { ...letter, printTitlesRows: [0, 1] })
    expect(layout.pages[0].titleRows).toBeNull()
    expect(layout.pages[1].titleRows).toEqual([0, 1])
    // 45 rows fit on page 1; later pages lose two rows to the repeated titles.
    expect(layout.pages[1].rows).toEqual([45, 87])
    const wide = filled(3, 30)
    setColWidths(wide, wide.sheets[0].id, 0, 0, 100)
    const w = paginate(wide.sheets[0], { ...letter, printTitlesCols: [0, 0] })
    expect(w.pages[1].titleCols).toEqual([0, 0])
  })
  it('gives an empty sheet no pages and an oversized row its own page', () => {
    const wb = new Workbook()
    expect(paginate(wb.sheets[0], letter).pages).toEqual([])
    const big = filled(3, 1)
    setRowHeights(big, big.sheets[0].id, 1, 1, 2000)
    expect(paginate(big.sheets[0], letter).pages.map(p => p.rows)).toEqual([[0, 0], [1, 1], [2, 2]])
  })
})

describe('pagination at scale and with several areas (review fixes)', () => {
  const letter = { paperSize: '1' }
  it('never materialises the page list: a whole-sheet area counts pages without building them', () => {
    const wb = new Workbook(), s = wb.sheets[0]
    const whole = { start: { row: 0, col: 0 }, end: { row: MAX_ROWS - 1, col: MAX_COLS - 1 } }
    const t0 = Date.now()
    const l = layoutOf(s, { ...letter, printArea: whole })
    // 1,048,576 rows / 45 per page x 16,384 cols / 10 per page
    expect(l.pageCount).toBe(Math.ceil(MAX_ROWS / 45) * Math.ceil(MAX_COLS / 10))
    expect(l.pageCount).toBeGreaterThan(30_000_000)
    expect(pageAt(l, l.pageCount - 1)).toMatchObject({ rows: [MAX_ROWS - 1 - ((MAX_ROWS - 1) % 45), MAX_ROWS - 1], cols: [16380, 16383] })
    expect(pageAt(l, l.pageCount)).toBeNull()
    expect(Date.now() - t0).toBeLessThan(5000)
  })
  it('clips a whole-sheet selection to the content, like Excel', () => {
    const wb = filled(3, 2), s = wb.sheets[0]
    const whole = { start: { row: 0, col: 0 }, end: { row: MAX_ROWS - 1, col: MAX_COLS - 1 } }
    const l = layoutOf(s, letter, { areas: [whole] })
    expect(l.pageCount).toBe(1)
    expect(pageAt(l, 0)).toMatchObject({ rows: [0, 2], cols: [0, 1] })
    expect(layoutOf(new Workbook().sheets[0], letter, { areas: [whole] }).pageCount).toBe(0)
  })
  it('prints every area of a multi-area print range on its own pages', () => {
    const wb = filled(20, 6), s = wb.sheets[0]
    const l = layoutOf(s, { ...letter, printArea: range('A1:B3'), extraPrintAreas: [range('D10:F12'), range('A15:A15')] })
    expect(pageRange(l).map(p => [p.area, p.rows, p.cols])).toEqual([[0, [0, 2], [0, 1]], [1, [9, 11], [3, 5]], [2, [14, 14], [0, 0]]])
  })
  it('includes pictures above or left of the first used cell', () => {
    const wb = filled(3, 3), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[null, null, null]])
    s.cells.clear()
    setRangeInputs(wb, s.id, { row: 10, col: 5 }, [['x']])
    s.props.images = [{ id: 'i', src: 'data:image/png;base64,', anchor: { from: { row: 2, col: 1 }, to: { row: 4, col: 3 } } }]
    expect(usedPrintRange(s)).toEqual({ start: { row: 2, col: 1 }, end: { row: 10, col: 5 } })
  })
})

describe('header and footer codes', () => {
  const ctx = { page: 3, pages: 7, sheet: 'Budget', file: 'Book1.xlsx', path: 'C:\\Work\\Book1.xlsx', now: new Date(2026, 10, 11, 14, 5), formatDate: () => '11/11/2026' }
  it('splits sections (text before a section code is centred)', () => {
    expect(splitSections('Title&RPage &P')).toEqual({ left: '', center: 'Title', right: 'Page &P' })
    expect(splitSections('&LA&&B&CMid')).toEqual({ left: 'A&&B', center: 'Mid', right: '' })
    expect(joinSections({ left: 'A', right: 'B' })).toBe('&LA&RB')
  })
  it('expands &P &N &D &T &F &A &Z and && with offsets', () => {
    const s = formatHeaderFooter('&LConfidential &&Co&CPage &P of &N&R&D &T', ctx)
    expect(sectionText(s.left)).toBe('Confidential &Co')
    expect(sectionText(s.center)).toBe('Page 3 of 7')
    expect(sectionText(s.right)).toBe('11/11/2026 2:05 PM')
    expect(sectionText(formatHeaderFooter('&C&Z&F - &A, &P+1', ctx).center)).toBe('C:\\Work\\Book1.xlsx - Budget, 4')
    expect(headerFooterLabel('', ctx)).toBe('(none)')
    expect(headerFooterLabel('&C&A&RPage &P', ctx)).toBe('Budget, Page 3')
  })
  it('turns font codes into styled runs', () => {
    const runs = formatHeaderFooter('&C&"Arial,Bold"&14Big &Bplain&K00FF00 green', ctx).center
    expect(runs[0]).toMatchObject({ text: 'Big ', font: 'Arial', bold: true, size: 14 })
    expect(runs[1]).toMatchObject({ text: 'plain', bold: false })
    expect(runs[2]).toMatchObject({ text: ' green', color: '#00FF00' })
  })
})

describe('page setup commands', () => {
  it('are undoable and keep settings minimal', () => {
    const wb = filled(5, 5), id = wb.sheets[0].id
    setPrintSettings(wb, id, { orientation: 'landscape' })
    setPrintArea(wb, id, range('A1:C3'))
    insertPageBreak(wb, id, { row: 2, col: 1 })
    insertPageBreak(wb, id, { row: 0, col: 0 })
    expect(wb.sheets[0].props.print).toEqual({ orientation: 'landscape', printArea: range('A1:C3'), rowBreaks: [2], colBreaks: [1] })
    removePageBreak(wb, id, { row: 2 })
    expect(wb.sheets[0].props.print?.rowBreaks).toBeUndefined()
    resetPageBreaks(wb, id)
    expect(wb.sheets[0].props.print).toEqual({ orientation: 'landscape', printArea: range('A1:C3') })
    wb.undo(); wb.undo(); wb.undo()
    expect(wb.sheets[0].props.print).toEqual({ orientation: 'landscape', printArea: range('A1:C3') })
    wb.undo(); wb.undo()
    expect(wb.sheets[0].props.print).toBeUndefined()
  })
  it('moves manual breaks with inserted and deleted rows', () => {
    expect(shiftBreaks([5, 10], 3, 2, true)).toEqual([7, 12])
    expect(shiftBreaks([5, 10], 4, 3, false)).toEqual([4, 7])
    const wb = filled(20, 2), id = wb.sheets[0].id
    insertPageBreak(wb, id, { row: 10 })
    insertRows(wb, id, 2, 3)
    expect(wb.sheets[0].props.print?.rowBreaks).toEqual([13])
    deleteRows(wb, id, 0, 1)
    expect(wb.sheets[0].props.print?.rowBreaks).toEqual([12])
  })
})

describe('page setup xlsx round-trip', () => {
  const full = {
    orientation: 'landscape' as const, paperSize: '9', fitToWidth: 1, fitToHeight: 0,
    margins: { top: 1, bottom: 1, left: 0.5, right: 0.5, header: 0.4, footer: 0.4 },
    printArea: range('A1:E40'), printTitlesRows: [0, 0] as [number, number],
    header: '&L&A&C&"Arial,Bold"Report&R&D', footer: '&CPage &P of &N',
    differentFirst: true, firstHeader: '&CCover', differentOddEven: true, evenFooter: '&LPage &P',
    gridlines: true, headings: true, centerHorizontally: true, centerVertically: true,
    firstPageNumber: 5, pageOrder: 'overThenDown' as const, blackAndWhite: true,
    rowBreaks: [10, 20], colBreaks: [3]
  }
  it('writes native OOXML that Excel reads, and reads it back without the sidecar', async () => {
    const wb = filled(40, 5), id = wb.sheets[0].id
    setPrintSettings(wb, id, full)
    const bytes = await exportXlsx(wb)
    const xml = await openXml(bytes)
    const sheetXml = await xml.zip.file(xml.sheets[0].path)!.async('string')
    expect(elements(sheetXml, 'brk').map(b => b.attrs.id)).toEqual(['10', '20', '3'])
    expect(sheetXml.indexOf('<rowBreaks')).toBeGreaterThan(sheetXml.indexOf('<headerFooter'))
    expect(elements(sheetXml, 'printOptions')[0].attrs).toMatchObject({ headings: '1', gridLines: '1', horizontalCentered: '1', verticalCentered: '1' })
    expect(elements(sheetXml, 'pageSetup')[0].attrs).toMatchObject({ orientation: 'landscape', paperSize: '9', fitToWidth: '1', fitToHeight: '0', firstPageNumber: '5', useFirstPageNumber: '1', pageOrder: 'overThenDown', blackAndWhite: '1' })
    expect(elements(sheetXml, 'pageSetUpPr')[0].attrs.fitToPage).toBe('1')
    expect(elements(sheetXml, 'headerFooter')[0].attrs).toMatchObject({ differentFirst: '1', differentOddEven: '1' })
    // Via the sidecar.
    expect((await importXlsx(bytes)).sheets[0].props.print).toMatchObject(full)
    // Natively: edit the XML as another app would (signature mismatch -> sidecar ignored).
    xml.zip.file(xml.sheets[0].path, sheetXml.replace('<brk id="20"', '<brk id="25"'))
    const native = await importXlsx(await xml.zip.generateAsync({ type: 'uint8array' }))
    expect(native.sheets[0].props.print).toMatchObject({ ...full, rowBreaks: [10, 25] })
  })
  it('does not treat Excel\'s default fitToWidth/Height as Fit To when Adjust To is used', async () => {
    const wb = filled(3, 3), id = wb.sheets[0].id
    setPrintSettings(wb, id, { scale: 80 })
    const xml = await openXml(await exportXlsx(wb))
    const sheetXml = await xml.zip.file(xml.sheets[0].path)!.async('string')
    // Make it look like an Excel file (no Cellar sidecar match) with default fit attributes.
    xml.zip.file(xml.sheets[0].path, sheetXml.replace(/<pageSetup\b/, '<pageSetup fitToWidth="1" fitToHeight="1"'))
    const read = await importXlsx(await xml.zip.generateAsync({ type: 'uint8array' }))
    expect(read.sheets[0].props.print).toMatchObject({ scale: 80 })
    expect(read.sheets[0].props.print?.fitToWidth).toBeUndefined()
    expect(read.sheets[0].props.print?.fitToHeight).toBeUndefined()
  })
})

describe('page setup xlsx round-trip (review fixes)', () => {
  const nativeOnly = async (bytes: Uint8Array, edit: (sheetXml: string, bookXml: string) => [string, string]) => {
    const xml = await openXml(bytes)
    const sheetXml = await xml.zip.file(xml.sheets[0].path)!.async('string')
    const [sx, bx] = edit(sheetXml, xml.workbook)
    xml.zip.file(xml.sheets[0].path, sx)
    xml.zip.file('xl/workbook.xml', bx)
    return importXlsx(await xml.zip.generateAsync({ type: 'uint8array' }))
  }
  it('writes one Print_Area name with every area and reads all areas back (also from Excel files)', async () => {
    const wb = filled(20, 6), id = wb.sheets[0].id
    setPrintArea(wb, id, [range('A1:B3'), range('D10:F12')])
    const bytes = await exportXlsx(wb)
    const book = (await openXml(bytes)).workbook
    const names = elements(book, 'definedName').filter(n => n.attrs.name === '_xlnm.Print_Area')
    expect(names).toHaveLength(1)
    expect(unescapeXml(names[0].body)).toBe("'Sheet1'!$A$1:$B$3,'Sheet1'!$D$10:$F$12")
    expect((await importXlsx(bytes)).sheets[0].props.print).toMatchObject({ printArea: range('A1:B3'), extraPrintAreas: [range('D10:F12')] })
    // As Excel writes it, with the sidecar ignored (changed print XML) and whole columns.
    const read = await nativeOnly(bytes, (sx, bx) => [sx.replace('<pageMargins', '<printOptions gridLines="1"/><pageMargins'), bx.replace(/<definedName name="_xlnm.Print_Area"[^>]*>[^<]*</, '<definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$B$3,Sheet1!$E:$F<')])
    expect(read.sheets[0].props.print?.printArea).toEqual(range('A1:B3'))
    expect(read.sheets[0].props.print?.extraPrintAreas).toEqual([{ start: { row: 0, col: 4 }, end: { row: 1048575, col: 5 } }])
  })
  it('imports only manual page breaks (man="1"), not Excel\'s automatic ones', async () => {
    const wb = filled(40, 2), id = wb.sheets[0].id
    insertPageBreak(wb, id, { row: 10 })
    const read = await nativeOnly(await exportXlsx(wb), (sx, bx) => [sx.replace(/<rowBreaks\b[\s\S]*?<\/rowBreaks>/, '<rowBreaks count="3" manualBreakCount="1"><brk id="10" max="16383" man="1"/><brk id="20" max="16383"/><brk id="30" max="16383" man="0"/></rowBreaks>'), bx])
    expect(read.sheets[0].props.print?.rowBreaks).toEqual([10])
  })
  it('round-trips header/footer "align with margins" and "scale with document"', async () => {
    const wb = filled(3, 2), id = wb.sheets[0].id
    setPrintSettings(wb, id, { hfAlignWithMargins: false, hfScaleWithDoc: false })
    const bytes = await exportXlsx(wb)
    const xml = await openXml(bytes)
    const sheetXml = await xml.zip.file(xml.sheets[0].path)!.async('string')
    expect(elements(sheetXml, 'headerFooter')[0].attrs).toMatchObject({ alignWithMargins: '0', scaleWithDoc: '0' })
    expect(sheetXml.indexOf('<headerFooter')).toBeGreaterThan(sheetXml.indexOf('<pageMargins'))
    const read = await nativeOnly(bytes, (sx, bx) => [sx.replace('<headerFooter', '<printOptions headings="1"/><headerFooter'), bx])
    expect(read.sheets[0].props.print).toMatchObject({ hfAlignWithMargins: false, hfScaleWithDoc: false })
    // With text too, the attributes join ExcelJS's element.
    setPrintSettings(wb, id, { header: '&CTitle', hfScaleWithDoc: undefined })
    const x2 = await openXml(await exportXlsx(wb))
    const s2 = await x2.zip.file(x2.sheets[0].path)!.async('string')
    expect(elements(s2, 'headerFooter')).toHaveLength(1)
    expect(elements(s2, 'headerFooter')[0].attrs).toEqual({ alignWithMargins: '0' })
  })
  it('keeps every print area through row insertions and deletions', () => {
    const wb = filled(20, 3), id = wb.sheets[0].id
    setPrintArea(wb, id, [range('A1:B3'), range('A10:B12')])
    insertRows(wb, id, 5, 2)
    expect(wb.sheets[0].props.print?.extraPrintAreas).toEqual([range('A12:B14')])
    deleteRows(wb, id, 11, 3)
    expect(wb.sheets[0].props.print?.extraPrintAreas).toBeUndefined()
    expect(wb.sheets[0].props.print?.printArea).toEqual(range('A1:B3'))
  })
})
