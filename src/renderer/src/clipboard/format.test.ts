import { describe, expect, it } from 'vitest'
import { parseHTMLTable, parseTSV, toHTML, toTSV } from './format'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { findAll, replaceAll, makeMatcher } from '@core/commands/findReplace'

describe('TSV', () => {
  it('round-trips with quoting', () => {
    const grid = [['a', 'b\tc'], ['line1\nline2', 'say "hi"']]
    expect(parseTSV(toTSV(grid))).toEqual(grid)
  })
  it('parses Excel output with trailing newline and empty cells', () => {
    expect(parseTSV('1\t\t3\r\n4\t5\t6\r\n')).toEqual([['1', '', '3'], ['4', '5', '6']])
    expect(parseTSV('single')).toEqual([['single']])
  })
  it('keeps stray quotes literal', () => {
    expect(parseTSV('5" pipe\tx')).toEqual([['5" pipe', 'x']])
  })
})

describe('HTML tables', () => {
  it('parses Excel-style HTML with class styles and merges', () => {
    const html = `<html><head><style><!--.xl65{font-weight:700;color:#FF0000}.xl66{background:#FFFF00;mso-number-format:"0\\.00"}--></style></head>
      <body><table><tr><td class=xl65>Head</td><td colspan=2>Wide</td></tr>
      <tr><td class="xl66">1.5</td><td>a &amp; b</td><td>x<br>y</td></tr></table></body></html>`
    const t = parseHTMLTable(html)!
    expect(t.cells.length).toBe(2)
    expect(t.cells[0][0]!.text).toBe('Head')
    expect(t.cells[0][0]!.style?.font?.bold).toBe(true)
    expect(t.cells[0][0]!.style?.font?.color).toBe('#FF0000')
    expect(t.cells[0][1]!.text).toBe('Wide')
    expect(t.cells[0][2]).toBeNull()
    expect(t.merges).toEqual([{ start: { row: 0, col: 1 }, end: { row: 0, col: 2 } }])
    expect(t.cells[1][0]!.style?.fill?.color).toBe('#FFFF00')
    expect(t.cells[1][0]!.numberFormat).toBe('0.00')
    expect(t.cells[1][1]!.text).toBe('a & b')
    expect(t.cells[1][2]!.text).toBe('x\ny')
  })
  it('parses Google Sheets / web tables with inline styles and rowspan', () => {
    const html = '<meta charset="utf-8"><google-sheets-html-origin><table><tbody><tr><td rowspan="2" style="font-weight:bold;background-color:rgb(255,0,0)">A</td><td>B</td></tr><tr><td>C</td></tr></tbody></table>'
    const t = parseHTMLTable(html)!
    expect(t.cells[0][0]!.style?.fill?.color).toBe('#FF0000')
    expect(t.cells[1][0]).toBeNull()
    expect(t.cells[1][1]!.text).toBe('C')
  })
  it('reads parts of a text with their own font, from Excel and from elsewhere', () => {
    const excel = parseHTMLTable(`<style><!--.xl65{font-size:11.0pt;font-family:Calibri;color:black}
      .font5{color:red;font-size:11.0pt;font-weight:700;font-family:Calibri}.font6{color:black;font-size:11.0pt;font-family:Calibri}--></style>
      <table><tr><td class=xl65>one <font class="font5">two</font><font class="font6"> three</font></td></tr></table>`)!.cells[0][0]!
    expect(excel.text).toBe('one two three')
    expect(excel.runs!.map((r) => r.at)).toEqual([0, 4, 7])
    expect(excel.runs![1].font).toMatchObject({ bold: true, color: '#FF0000' })
    expect(excel.runs![2].font?.bold).toBeFalsy()
    const web = parseHTMLTable('<table><tr><td>H<sub>2</sub>O <b>is <i>wet</i></b></td><td><b>all</b></td></tr></table>')!.cells[0]
    expect(web[0]!.text).toBe('H2O is wet')
    expect(web[0]!.runs!.map((r) => [r.at, r.font])).toMatchObject([[0, {}], [1, { vertAlign: 'subscript' }], [2, {}], [4, { bold: true }], [7, { bold: true, italic: true }]])
    // One look for the whole text is the look of the cell.
    expect(web[1]).toMatchObject({ style: { font: { bold: true } } })
    expect(web[1]!.runs).toBeUndefined()
  })
  it('returns null without a table and builds HTML', () => {
    expect(parseHTMLTable('<p>hi</p>')).toBeNull()
    expect(toHTML([[{ text: 'a<b', css: 'font-weight:bold' }]])).toContain('a&lt;b')
  })
})

describe('find & replace', () => {
  it('finds with wildcards, case and entire cell', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['Apple', 'apple pie'], ['banana', '=1+1']])
    expect(findAll(wb, 'apple', { within: 'sheet', sheetId: s.id }).length).toBe(2)
    expect(findAll(wb, 'apple', { within: 'sheet', sheetId: s.id, matchCase: true }).length).toBe(1)
    expect(findAll(wb, 'apple', { within: 'sheet', sheetId: s.id, entireCell: true }).length).toBe(1)
    expect(findAll(wb, 'b*a', { within: 'sheet', sheetId: s.id, entireCell: true }).map((m) => m.text)).toEqual(['banana'])
    expect(findAll(wb, '1+1', { within: 'sheet', sheetId: s.id, lookIn: 'formulas' }).length).toBe(1)
    expect(makeMatcher('a~*b').test('a*b')).toBe(true)
  })
  it('replaces all as one undo step', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['cat'], ['concat'], ['dog']])
    expect(replaceAll(wb, 'cat', 'bird', { within: 'sheet', sheetId: s.id })).toBe(2)
    expect(s.getValue(1, 0)).toBe('conbird')
    wb.undo()
    expect(s.getValue(0, 0)).toBe('cat')
    expect(s.getValue(1, 0)).toBe('concat')
  })
})
