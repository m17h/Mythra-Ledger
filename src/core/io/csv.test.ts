import { describe, it, expect } from 'vitest'
import { importCsv, exportCsv, parseCsv, detectDelimiter } from './csv'
import { setRangeInputs } from '../commands'
import { Workbook } from '../model/workbook'

describe('CSV / TSV', () => {
  it('handles BOM, CRLF, escaped quotes, commas and embedded newlines', () => {
    const text = '\uFEFFname,note,empty\r\n"Doe, Jane","said ""hi""\r\nnext",\r\n'
    expect(parseCsv(text)).toEqual([['name', 'note', 'empty'], ['Doe, Jane', 'said "hi"\r\nnext', '']])
    const wb = importCsv(new TextEncoder().encode(text))
    expect(wb.sheets[0].getValue(1, 0)).toBe('Doe, Jane')
    expect(wb.sheets[0].getValue(1, 1)).toBe('said "hi"\r\nnext')
    expect(wb.canUndo).toBe(false)
  })
  it('auto-detects TSV and semicolon without counting quoted separators', () => {
    expect(detectDelimiter('a\tb\n"x,y,z"\t2')).toBe('\t')
    expect(detectDelimiter('"a,b,c";d\n3;4')).toBe(';')
    expect(importCsv('a\tb\n1\tTRUE').sheets[0].getValue(1, 1)).toBe(true)
  })
  it('parses formulas, errors, dates, percentages and forced text via parseInput', () => {
    const wb = importCsv('=1+2,#N/A,2025-03-14,12%,\'00123,FALSE')
    const s = wb.sheets[0]
    expect(s.getCell(0, 0)?.formula).toBe('1+2')
    expect(s.getValue(0, 1)).toEqual({ type: 'error', code: '#N/A' })
    expect(typeof s.getValue(0, 2)).toBe('number')
    expect(wb.styles.get(s.getCell(0, 2)?.styleId).numberFormat).toBe('yyyy-mm-dd')
    expect(s.getValue(0, 3)).toBe(0.12)
    expect(s.getValue(0, 4)).toBe('00123')
    expect(s.getValue(0, 5)).toBe(false)
  })
  it('exports displayed cached values, correct quoting and optional BOM', () => {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[{ value: 'a,b' }, { value: 'a"b' }, { value: 'a\nb' }, true]])
    wb.setCell(s.id, 1, 0, { value: 3, formula: '1+2' })
    expect(exportCsv(wb, s, { bom: true })).toBe('\uFEFF"a,b","a""b","a\nb",TRUE\r\n3,,,\r\n')
  })
  it('retains leading blank coordinates and uses a requested delimiter', () => {
    const wb = new Workbook(), s = wb.sheets[0]
    wb.setCell(s.id, 1, 1, { value: 'x\ty' })
    expect(exportCsv(wb, s.id, { delimiter: '\t' })).toBe('\t\r\n\t"x\ty"\r\n')
  })
  it('does not invent final rows; handles empty and single-field quoted records', () => {
    expect(parseCsv('')).toEqual([])
    expect(parseCsv('a\n')).toEqual([['a']])
    expect(parseCsv('""')).toEqual([['']])
    expect(parseCsv('\n\n')).toEqual([[''], ['']])
    expect(parseCsv('a,')).toEqual([['a', '']])
    expect(exportCsv(new Workbook())).toBe('')
  })
  it('tolerates malformed quoting like Excel, but rejects invalid delimiters', () => {
    expect(parseCsv('"unterminated\nstill,going')).toEqual([['unterminated\nstill,going']])
    expect(parseCsv('"closed"x,y')).toEqual([['closedx', 'y']])
    expect(parseCsv('5" pipe,"x""y"')).toEqual([['5" pipe', 'x"y']])
    expect(() => parseCsv('a', '::')).toThrow('delimiter')
  })
})
