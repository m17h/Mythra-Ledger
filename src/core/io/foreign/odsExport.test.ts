/** Writing .ods files, read back with our own reader. Excel's reading of them was compared by hand (see scripts/excel/make-formats.ps1). */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { formatCellValue } from '../../format'
import { createEngine } from '../../engine'
import { parseRange } from '../../model/address'
import type { CellStyle, ConditionalFormatRule, DataValidation, SheetProps } from '../../model/types'
import { Workbook } from '../../model/workbook'
import { addSheet, renameSheet } from '../../commands'
import { addChartSheet } from '../../commands/charts'
import { createTable } from '../../commands/tables'
import { importXlsx } from '../xlsx'
import { odsToPackage } from './ods'
import { exportOds } from './odsExport'

const range = (s: string) => parseRange(s)!
type Input = number | string | boolean | null | { code: string } | [formula: string]
class Book {
  wb = new Workbook()
  constructor() { createEngine(this.wb) }
  s = this.wb.sheets[0]
  put(a1: string, v: Input, style?: CellStyle): this {
    const { row, col } = range(a1).start, styleId = style && this.wb.styles.intern(style)
    this.wb.transact('t', () => this.wb.setCell(this.s.id, row, col, Array.isArray(v) ? { value: null, formula: v[0], styleId } : { value: v !== null && typeof v === 'object' ? { type: 'error', code: v.code as '#N/A' } : v, styleId }))
    return this
  }
  props(p: Partial<SheetProps>): this { this.wb.transact('t', () => { for (const [k, v] of Object.entries(p)) this.wb.setSheetProp(this.s.id, k as keyof SheetProps, v as never) }); return this }
  sheet(name: string): this { addSheet(this.wb, name); this.s = this.wb.sheets.at(-1)!; return this }
  async back() {
    const out = await exportOds(this.wb), book = await odsToPackage(out.bytes), wb = await importXlsx(await book.package()), s = wb.sheets[0]
    const zip = await JSZip.loadAsync(out.bytes), content = await zip.file('content.xml')!.async('string')
    const at = (a1: string) => { const { row, col } = range(a1).start; return { v: s.getValue(row, col), f: s.getCell(row, col)?.formula, style: wb.styles.get(s.styleIdAt(row, col)), array: s.getCell(row, col)?.arrayRange } }
    return { ...out, wb, s, at, content, zip, unread: book.lost.list() }
  }
}

describe('exportOds', () => {
  it('is a package other programs recognise', async () => {
    const { bytes } = await new Book().put('A1', 1).back(), text = new TextDecoder('latin1').decode(bytes.subarray(0, 90))
    expect(text.slice(30)).toMatch(/^mimetypeapplication\/vnd\.oasis\.opendocument\.spreadsheet/)
    expect(bytes[8]).toBe(0) // stored, not compressed
  })
  it('keeps values and formulas', async () => {
    const b = new Book().put('A1', 1.5).put('A2', 'a  b\tc\n<&> "x" ').put('A3', true).put('A4', { code: '#N/A' }).put('A5', ' x').put('B1', ['A1*2']).put('B2', ['A2&"!"']).put('B3', ['1/0']).put('B4', ['SUM(A1:A1,Rate)'])
    b.wb.transact('t', () => b.wb.setNames([{ name: 'Rate', formula: '0.5' }, { name: 'Here', formula: 'Sheet1!$A$1:$B$2' }, { name: 'Left', formula: 'Sheet1!A$1', scopeSheetId: b.s.id }]))
    const r = await b.back()
    expect(['A1', 'A2', 'A3', 'A4', 'A5'].map((a) => r.at(a).v)).toEqual([1.5, 'a  b\tc\n<&> "x" ', true, { type: 'error', code: '#N/A' }, ' x'])
    expect(['B1', 'B2', 'B3', 'B4'].map((a) => [r.at(a).f, r.at(a).v])).toEqual([['A1*2', 3], ['A2&"!"', 'a  b\tc\n<&> "x" !'], ['1/0', { type: 'error', code: '#DIV/0!' }], ['SUM(A1:A1,Rate)', 2]])
    expect(r.wb.names.length).toBe(3)
    expect(r.wb.names.map((n) => n.formula).sort()).toEqual(['0.5', 'Sheet1!$A$1:$B$2', 'Sheet1!A$1'])
    expect([r.lost, r.unread]).toEqual([[], []])
  })
  it('gives arrays the size they have, and tables their ranges', async () => {
    const b = new Book().put('A1', 'n').put('A2', 1).put('A3', 2).put('A4', 3)
    createTable(b.wb, b.s.id, range('A1:A4'), { headers: true } as never)
    const name = b.s.props.tables[0].name
    b.put('C1', ['SEQUENCE(2,2)']).put('F1', [`SUM(${name}[n])`])
    const r = await b.back()
    expect([r.at('C1').v, r.at('D2').v, r.at('F1').f, r.at('F1').v]).toEqual([1, 4, 'SUM($A$2:$A$4)', 6])
    expect(r.at('C1').array).toEqual(range('C1:D2'))
    expect(r.lost).toEqual(['1 table (its cells and filter buttons are there)'])
    expect(r.s.props.autoFilter?.range).toEqual(range('A1:A4'))
  })
  it.each([
    ['0.00', 1234.5], ['#,##0.00', -1234.5], ['0%', 0.256], ['0.0#%', 0.5], ['$#,##0.00;[Red]-$#,##0.00', -5], ['#,##0.00 [$€-407]', 12.5], ['0.00E+00', 12345], ['##0.0E+0', 12345], ['# ?/?', 2.5], ['# ??/16', 2.25], ['yyyy-mm-dd', 45351], ['d mmm yyyy h:mm:ss', 45351.527], ['dddd, mmmm d', 45351],
    ['[h]:mm:ss', 1.75], ['h:mm AM/PM', 0.75], ['mm:ss.00', 0.0123], ['000-00-0000', 123456789], ['(000) 000-0000', 5551234567], ['0.0,,"M"', 12345678], ['"x"0;"y"0;"zero"', 0], ['0;-0;;@', 0], [';;;', 5], ['[>=100]"big" 0;[<0]"neg" 0;0.0', 250], ['[>=100]"big" 0;[<0]"neg" 0;0.0', 5], ['[Blue]0;[Red]0', -3], ['General "pcs"', 7], ['0.0##', 1.5], ['"Text: "@', 'abc'], ['0;-0;0;"<"@">"', 'abc'], ['[=1]"yes";[=0]"no";0', 1]
  ])('writes the number format %s', async (code, value) => {
    const r = await new Book().put('A1', value, { numberFormat: code }).back(), a = r.at('A1'), show = (f: string | undefined) => { const t = formatCellValue(value, f); return [t.text, t.color] }
    expect([show(a.style.numberFormat), a.v]).toEqual([show(code), value])
  })
  it('keeps dates to the last digit', async () => {
    const b = new Book(), list = [1, 59, 60, 61, 45351.1, 45351.987654321, 45351 + 1 / 3, 2958465, 0.1, 0.999999999999, 1.5]
    list.forEach((v, i) => b.put(`A${i + 1}`, v, { numberFormat: 'yyyy-mm-dd hh:mm:ss' }).put(`B${i + 1}`, v, { numberFormat: '[h]:mm:ss' }))
    const r = await b.back()
    expect(list.map((_, i) => r.at(`A${i + 1}`).v)).toEqual(list)
    expect(list.map((_, i) => r.at(`B${i + 1}`).v)).toEqual(list)
    expect(r.content).toContain('office:date-value="1900-03-01T00:00:00"')
  })
  it('keeps the look of cells', async () => {
    const full: CellStyle = { font: { name: 'Arial', size: 14, bold: true, italic: true, underline: 'doubleAccounting', strike: true, color: '#123456', vertAlign: 'superscript' }, fill: { color: '#FFCC00' }, border: { top: { style: 'thick', color: '#FF0000' }, bottom: { style: 'double', color: '#000000' }, left: { style: 'hair', color: '#000000' }, right: { style: 'mediumDashDotDot', color: '#000000' }, diagonal: { style: 'dotted', color: '#0000FF' }, diagonalDown: true }, alignment: { horizontal: 'right', vertical: 'middle', textRotation: -45, wrapText: true, shrinkToFit: true, indent: 2 }, protection: { locked: false, hidden: true } }
    const b = new Book().put('A1', 'x', full).put('A2', 'x', { alignment: { textRotation: 255 } }).put('A3', 5, { named: 'Good', font: { color: '#006100' }, fill: { color: '#C6EFCE' } }).put('A4', 5, { named: 'Good' }).put('A5', 5, { fill: { gradient: { type: 'linear', stops: [{ position: 0, color: '#FF0000' }, { position: 1, color: '#00FF00' }] } } })
    const r = await b.back()
    expect(r.at('A1').style).toMatchObject(full)
    expect(r.at('A2').style.alignment?.textRotation).toBe(255)
    expect(r.at('A3').style).toMatchObject({ named: 'Good', fill: { color: '#C6EFCE' }, font: { color: '#006100' } })
    expect([r.at('A4').style.fill, r.at('A5').style.fill?.color, r.lost]).toEqual([undefined, '#FF0000', ['gradient and pattern fills (saved as plain colours)']])
  })
  it('keeps the layout of a sheet', async () => {
    const b = new Book().put('A1', 1).put('E9', 2)
    b.wb.transact('t', () => {
      const { wb, s } = b, style = wb.styles.intern({ fill: { color: '#FFFF00' } })
      wb.setColWidth(s.id, 1, 131); wb.setRowHeight(s.id, 2, 40); wb.setRowHidden(s.id, 5, true); wb.setColHidden(s.id, 7, true); wb.setColStyle(s.id, 3, style); wb.setRowStyle(s.id, 7, style)
      wb.setComment(s.id, 3, 3, { author: 'Ada', text: 'one\ntwo', replies: [{ author: 'Bo', text: 'three' }] })
      wb.setHyperlink(s.id, 0, 0, { target: 'https://example.com/?a=1&b=2' }); wb.setHyperlink(s.id, 8, 4, { target: "#'My sheet'!B2" })
    })
    b.props({ freeze: { rows: 1, cols: 2 }, zoom: 1.5, showGridlines: false, tabColor: '#AABBCC', rightToLeft: true, merges: [range('E1:G1'), range('B2:C4')], rowGroups: [{ start: 2, end: 6, level: 1 }, { start: 3, end: 4, level: 2 }], print: { orientation: 'landscape', paperSize: '9', margins: { top: 1, bottom: 1.25, left: 0.5, right: 0.25, header: 0.3, footer: 0.4 }, printArea: range('A1:E9'), printTitlesRows: [0, 1], printTitlesCols: [0, 0], header: '&LLeft && &A&CPage &P of &N', footer: 'x', fitToWidth: 1, fitToHeight: 0, gridlines: true } })
    b.sheet('My sheet').put('B2', 'there').props({ hidden: true })
    const r = await b.back(), { s } = r
    expect([s.rowHeights.get(2), [...s.hiddenRows], [...s.hiddenCols]]).toEqual([40, [5], [7]])
    expect(r.content).toContain('style:column-width="98.25pt"')
    expect([s.styleIdAt(100, 3), s.styleIdAt(7, 100)].map((i) => r.wb.styles.get(i).fill?.color)).toEqual(['#FFFF00', '#FFFF00'])
    expect(s.props).toMatchObject({ freeze: { rows: 1, cols: 2 }, zoom: 1.5, showGridlines: false, tabColor: '#AABBCC', rightToLeft: true, merges: [range('E1:G1'), range('B2:C4')], rowGroups: [{ start: 2, end: 6, level: 1 }, { start: 3, end: 4, level: 2 }] })
    expect(s.props.print).toMatchObject({ orientation: 'landscape', paperSize: '9', margins: { top: 1, bottom: 1.25, left: 0.5, right: 0.25, header: 0.3, footer: 0.4 }, printArea: range('A1:E9'), printTitlesRows: [0, 1], printTitlesCols: [0, 0], header: '&LLeft && &A&CPage &P of &N', footer: '&Cx', fitToWidth: 1, fitToHeight: 0, gridlines: true })
    expect([...s.comments.values()]).toMatchObject([{ author: 'Ada', text: 'one\ntwo\nBo: three' }])
    expect([...s.hyperlinks.values()].map((h) => h.target)).toEqual(['https://example.com/?a=1&b=2', "#'My sheet'!B2"])
    expect([r.wb.sheets[1].props.hidden, r.lost, r.unread]).toEqual([true, [], []])
  })
  it('keeps validation rules', async () => {
    const rules: Omit<DataValidation, 'id' | 'ranges'>[] = [
      { type: 'list', formulas: ['Yes,No'], allowBlank: true, showDropdown: true }, { type: 'list', formulas: ['=$F$1:$F$3'], allowBlank: false }, { type: 'whole', operator: 'between', formulas: ['1', 'F1*2'], errorStyle: 'warning', errorTitle: 'E', errorMessage: 'no', promptTitle: 'P', prompt: 'hint' },
      { type: 'textLength', operator: 'lessThanOrEqual', formulas: ['5'] }, { type: 'custom', formulas: ['ISNUMBER(E1)'] }, { type: 'date', operator: 'greaterThan', formulas: ['45000'] }, { type: 'decimal', operator: 'notBetween', formulas: ['0', '1'], showErrorAlert: false }]
    const b = new Book().props({ dataValidations: rules.map((v, i) => ({ ...v, id: `v${i}`, ranges: [range(`${'ABCDEGH'[i]}1:${'ABCDEGH'[i]}${i === 0 ? 1048576 : 9}`)] })) }), r = await b.back(), got = r.s.props.dataValidations
    expect(got.map((v) => [v.ranges, v.type, v.operator ?? 'between', v.formulas])).toEqual(b.s.props.dataValidations.map((v) => [v.ranges, v.type, v.operator ?? 'between', v.formulas]))
    expect(got[2]).toMatchObject({ errorStyle: 'warning', errorTitle: 'E', errorMessage: 'no', promptTitle: 'P', prompt: 'hint' })
    expect([got[1].allowBlank ?? false, got[6].showErrorAlert, r.lost]).toEqual([false, false, []])
  })
  it('keeps conditional formats, also for programs that only read those of the standard', async () => {
    const style: CellStyle = { fill: { color: '#FF0000' }, font: { bold: true, color: '#FFFFFF' } }
    const rules: ConditionalFormatRule[] = [{ type: 'cellIs', operator: 'greaterThan', values: ['5'], style }, { type: 'cellIs', operator: 'notBetween', values: ['1', 'B1'], style }, { type: 'expression', formula: '$A1>B1', style }, { type: 'containsText', operator: 'contains', text: 'a"b', style }, { type: 'containsText', operator: 'beginsWith', text: 'x', style }, { type: 'top10', rank: 3, bottom: true, style }, { type: 'top10', rank: 10, percent: true, style }, { type: 'aboveAverage', below: true, style }, { type: 'duplicateValues', style }, { type: 'duplicateValues', unique: true, style }, { type: 'blanks', style }, { type: 'colorScale', colors: ['#FF0000', '#FFFF00', '#00FF00'], stops: ['min', 'percentile:50', 'max'] }, { type: 'dataBar', color: '#638EC6' }, { type: 'iconSet', iconSet: '3Arrows' }]
    const b = new Book().put('A1', 7).props({ conditionalFormats: rules.map((r, i) => ({ id: `c${i}`, ranges: [range('A1:A9')], rules: [r], priority: i + 1 })) })
    const r = await b.back(), got = r.s.props.conditionalFormats.map((c) => c.rules[0])
    expect(got.map((g) => g.type)).toEqual(rules.map((x) => (x.type === 'blanks' ? 'expression' : x.type)))
    for (const [i, x] of rules.entries()) if (x.type !== 'blanks' && x.type !== 'iconSet' && x.type !== 'dataBar') expect(got[i]).toMatchObject(x)
    // Without LibreOffice's own list the maps of the styles say the same.
    r.zip.file('content.xml', r.content.replace(/<calcext:conditional-formats>.*<\/calcext:conditional-formats>/s, ''))
    const plain = await importXlsx(await (await odsToPackage(await r.zip.generateAsync({ type: 'uint8array' }))).package())
    expect(plain.sheets[0].props.conditionalFormats.length).toBe(11)
    expect(plain.sheets[0].props.conditionalFormats[0]).toMatchObject({ ranges: [range('A1:A9')], rules: [rules[0]] })
    expect(r.lost).toEqual([])
  })
  it('keeps filters and the rows they hide', async () => {
    const b = new Book()
    ;[['a', 'b', 'c'], ['x', 1, 'red'], ['y', 2, 'rose'], ['', 3, 'blue']].forEach((row, i) => row.forEach((v, c) => b.put(`${'ABC'[c]}${i + 1}`, v === '' ? null : v)))
    b.props({ autoFilter: { range: range('A1:C4'), columns: { 0: { values: ['x', ''] }, 1: { custom: [{ operator: 'greaterThan', value: '0' }, { operator: 'lessThan', value: '3' }] }, 2: { custom: [{ operator: 'beginsWith', value: 'r' }] }, 3: { color: { by: 'cell', color: '#FF0000' } } } } })
    b.wb.transact('t', () => { b.wb.setRowHidden(b.s.id, 2, true); b.wb.setRowHidden(b.s.id, 3, true) })
    const r = await b.back(), f = r.s.props.autoFilter!
    expect(f.range).toEqual(range('A1:C4'))
    expect([f.columns[1], f.columns[2]]).toMatchObject([{ custom: [{ value: '0' }, { value: '3' }] }, { custom: [{ operator: 'beginsWith', value: 'r' }] }])
    expect([[...r.s.hiddenRows], r.lost]).toEqual([[2, 3], ['1 filter condition (its rows stay hidden)']])
    expect(r.content.match(/table:visibility="filter"/g)?.length).toBe(2)
  })
  it('does not give away what protection hides', async () => {
    const b = new Book().put('A1', 7).put('A2', ['A1*3'], { protection: { hidden: true } }).put('A3', ['A1*4'])
    b.props({ protection: { enabled: true, allowSelectLockedCells: false, allowInsertRows: true, password: { algorithm: 'SHA-512', hash: 'QUJD', salt: 'QUJD', spin: 1 } } })
    b.wb.transact('t', () => b.wb.setWorkbookProps({ ...b.wb.props, protection: { structure: true } }))
    const r = await b.back()
    expect([r.at('A2').f, r.at('A2').v, r.at('A3').f]).toEqual([undefined, 21, 'A1*4'])
    expect(r.content).not.toContain('A1]*3')
    expect(r.content + (await r.zip.file('settings.xml')!.async('string'))).not.toContain('QUJD')
    expect(r.s.props.protection).toMatchObject({ enabled: true, allowSelectLockedCells: false, allowInsertRows: true })
    expect([r.s.props.protection?.password, r.wb.props.protection?.structure]).toEqual([undefined, true])
    expect(r.lost).toEqual(['1 hidden formula (its value is there)', '1 protection password (the protection is there, without it)'])
  })
  it('keeps formatted parts of a text', async () => {
    const b = new Book()
    const { withRuns } = await import('../../model/richText')
    b.put('A1', 'plain bold\nred', withRuns({}, 'plain bold\nred', [{ at: 0 }, { at: 6, font: { bold: true } }, { at: 11, font: { color: '#FF0000' } }]))
    const r = await b.back(), rich = r.at('A1').style.rich
    expect([r.at('A1').v, rich?.runs.map((x) => [x.at, !!x.font?.bold, x.font?.color])]).toEqual(['plain bold\nred', [[0, false, undefined], [6, true, undefined], [10, false, undefined], [11, false, '#FF0000']]])
  })
  it('writes names of sheets as formulas need them', async () => {
    const b = new Book()
    renameSheet(b.wb, b.s.id, "It's 1.5 $")
    b.put('A1', 2).put('B1', 3)
    b.wb.transact('t', () => b.wb.setNames([{ name: 'N', formula: "'It''s 1.5 $'!$A$1" }]))
    b.props({ autoFilter: { range: range('A1:B2'), columns: {} } })
    const first = b.s
    b.sheet('Other').put('A1', ["SUM('It''s 1.5 $'!A1:B1)*N"])
    const r = await b.back()
    expect([r.wb.sheets[0].name, r.wb.sheets[1].getCell(0, 0)?.formula, r.wb.sheets[1].getValue(0, 0), r.s.props.autoFilter?.range]).toEqual([first.name, "SUM('It''s 1.5 $'!A1:B1)*N", 10, range('A1:B2')])
  })
  it('stays small when whole columns have rules and styles', async () => {
    const b = new Book().put('A5000', 1).put('C1', 2)
    b.props({ conditionalFormats: [{ id: 'c', ranges: [range('A1:XFD1048576')], rules: [{ type: 'expression', formula: 'A1=1', style: { fill: { color: '#FF0000' } } }], priority: 1 }], merges: [range('E1:E1048576')] })
    const r = await b.back()
    expect(r.content.length).toBeLessThan(12_000)
    expect(r.s.props.conditionalFormats[0].ranges).toEqual([range('A1:XFD1048576')])
    expect([r.at('A5000').v, r.s.props.merges]).toEqual([1, [range('E1:E1048576')]])
  })
})

it('leaves out chart sheets and says so', async () => {
  const b = new Book().put('A1', 1).put('A2', 2)
  addChartSheet(b.wb, { type: 'column', series: [{ values: 'Sheet1!A1:A2' }] }, { before: b.s.id })
  expect(b.wb.sheets).toHaveLength(2)
  const r = await b.back()
  expect(r.wb.sheets.map((s) => s.name)).toEqual(['Sheet1'])
  expect([r.at('A2').v, r.lost]).toEqual([2, ['1 chart']])
})
