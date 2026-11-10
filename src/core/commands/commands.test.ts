import { describe, expect, it } from 'vitest'
import { book, err } from '../engine/testutil'
import * as cmd from './index'
import { MAX_ROWS, parseAddress, parseRange } from '../model/address'
import { autoFill } from './fill'
import { findAll, replaceAll, replaceInText } from './findReplace'

const R = (s: string) => parseRange(s)!
const A = (s: string) => parseAddress(s)!

describe('structural edits (insert/delete rows & columns)', () => {
  it('adjusts formulas on the same and other sheets; undo/redo restore them', () => {
    const t = book({ A1: 1, A2: 2, A3: '=SUM(A1:A2)', 'Sheet2!A1': '=Sheet1!A2*2' }, ['Sheet2'])
    cmd.insertRows(t.wb, t.sheetId, 1, 1)
    expect(t.wb.sheets[0].getCell(3, 0)?.formula).toBe('SUM(A1:A3)')
    expect(t.wb.sheets[1].getCell(0, 0)?.formula).toBe('Sheet1!A3*2')
    expect(t.get('Sheet2!A1')).toBe(4)
    t.wb.undo()
    expect(t.wb.sheets[0].getCell(2, 0)?.formula).toBe('SUM(A1:A2)')
    expect(t.wb.sheets[1].getCell(0, 0)?.formula).toBe('Sheet1!A2*2')
    t.wb.redo()
    expect(t.get('A4')).toBe(3)
  })

  it('turns references to deleted rows into #REF!', () => {
    const t = book({ A1: 1, A2: 2, B1: '=A2' })
    cmd.deleteRows(t.wb, t.sheetId, 1, 1)
    expect(t.get('B1')).toEqual(err('#REF!'))
  })

  it('refuses to push data off the last column instead of corrupting the next row', () => {
    const t = book({ A2: 'keep' })
    cmd.setRangeInputs(t.wb, t.sheetId, { row: 0, col: 16383 }, [['edge']])
    expect(() => cmd.insertCols(t.wb, t.sheetId, 0, 1)).toThrow('off the end')
    expect(t.get('A2')).toBe('keep')
    expect(t.wb.sheets[0].getValue(0, 16383)).toBe('edge')
    expect(t.wb.undoLabel).toBe('Edit cells')
  })

  it('re-keys autofilter criteria when columns are inserted/deleted', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.setSheetProps(t.wb, t.sheetId, { autoFilter: { range: R('B1:C5'), columns: { 2: { values: ['x'] } }, sort: [{ col: 2 }] } })
    cmd.insertCols(t.wb, t.sheetId, 0, 1)
    expect(s.props.autoFilter?.range).toEqual(R('C1:D5'))
    expect(Object.keys(s.props.autoFilter!.columns)).toEqual(['3'])
    expect(s.props.autoFilter!.sort).toEqual([{ col: 3 }])
    cmd.deleteCols(t.wb, t.sheetId, 3, 1)
    expect(s.props.autoFilter!.columns).toEqual({})
  })

  it('moves chart anchors with the cells and keeps series references in step', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.setSheetProps(t.wb, t.sheetId, { charts: [{ id: 'c', type: 'column', series: [{ values: 'Sheet1!A1:A3' }], anchor: { from: { row: 5, col: 1 }, to: { row: 10, col: 4 } } }] })
    cmd.insertRows(t.wb, t.sheetId, 0, 2)
    expect(s.props.charts[0].anchor.from.row).toBe(7)
    expect(s.props.charts[0].anchor.to.row).toBe(12)
    expect(s.props.charts[0].series[0].values).toBe('Sheet1!A3:A5')
    t.wb.undo()
    expect(s.props.charts[0].anchor.from.row).toBe(5)
  })

  it('keeps table column definitions in step with the table range', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.setSheetProps(t.wb, t.sheetId, { tables: [{ id: 't', name: 'Sales', range: R('A1:B3'), columns: [{ name: 'a' }, { name: 'b' }], headerRow: true, totalsRow: false }] })
    cmd.insertCols(t.wb, t.sheetId, 1, 1)
    expect(s.props.tables[0].range).toEqual(R('A1:C3'))
    expect(s.props.tables[0].columns.map((c) => c.name)).toEqual(['a', 'Column1', 'b'])
    cmd.deleteCols(t.wb, t.sheetId, 0, 1)
    expect(s.props.tables[0].columns.map((c) => c.name)).toEqual(['Column1', 'b'])
  })

  it('shifts column widths and merges; deleting across a merge shrinks it', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.setColWidths(t.wb, t.sheetId, 1, 1, 100)
    cmd.mergeCells(t.wb, t.sheetId, R('B1:C1'))
    cmd.insertCols(t.wb, t.sheetId, 0, 1)
    expect(s.colWidths.get(2)).toBe(100)
    expect(s.props.merges).toEqual([R('C1:D1')])
    t.wb.undo()
    expect(s.colWidths.get(1)).toBe(100)
    expect(s.props.merges).toEqual([R('B1:C1')])
    cmd.mergeCells(t.wb, t.sheetId, R('A2:A4'))
    cmd.deleteRows(t.wb, t.sheetId, 0, 2)
    expect(s.props.merges).toEqual([R('A1:A2')])
  })
})

describe('sheets', () => {
  it('removes names scoped to a deleted sheet (restored by undo)', () => {
    const t = book({}, ['Sheet2'])
    const id = t.sheet('Sheet2')
    t.wb.transact('n', () => t.wb.setNames([{ name: 'x', formula: '1', scopeSheetId: id }, { name: 'y', formula: '2' }]))
    cmd.deleteSheet(t.wb, id)
    expect(t.wb.names.map((n) => n.name)).toEqual(['y'])
    t.wb.undo()
    expect(t.wb.names.length).toBe(2)
  })

  it('keeps duplicated sheet names within the 31-character limit', () => {
    const t = book()
    cmd.renameSheet(t.wb, t.sheetId, 'A'.repeat(31))
    const a = cmd.duplicateSheet(t.wb, t.sheetId)
    const b = cmd.duplicateSheet(t.wb, t.sheetId)
    expect(a.name).toBe('A'.repeat(27) + ' (2)')
    expect(b.name).toBe('A'.repeat(27) + ' (3)')
    expect(cmd.validateSheetName(t.wb, a.name, a.id)).toBeNull()
  })

  it('rename with spaces quotes references; delete gives #REF!', () => {
    const t = book({ 'Sheet2!A1': 5, A1: '=Sheet2!A1' }, ['Sheet2'])
    cmd.renameSheet(t.wb, t.sheet('Sheet2'), 'My Data')
    expect(t.wb.sheets[0].getCell(0, 0)?.formula).toBe("'My Data'!A1")
    expect(t.get('A1')).toBe(5)
    cmd.deleteSheet(t.wb, t.sheet('My Data'))
    expect(t.get('A1')).toEqual(err('#REF!'))
  })
})

describe('cut/paste, paste, sort', () => {
  it('cut/paste moves comments and hyperlinks with the cells', () => {
    const t = book({ A1: 5, B1: '=A1+1' })
    t.wb.transact('n', () => {
      t.wb.setComment(t.sheetId, 0, 0, { text: 'hi' })
      t.wb.setHyperlink(t.sheetId, 0, 0, { target: 'https://example.com' })
    })
    cmd.moveRange(t.wb, t.sheetId, R('A1'), t.sheetId, A('C3'))
    const s = t.wb.sheets[0]
    expect(s.comments.get(cmd.cellKey(2, 2))?.text).toBe('hi')
    expect(s.hyperlinks.get(cmd.cellKey(2, 2))?.target).toBe('https://example.com')
    expect(s.comments.has(cmd.cellKey(0, 0))).toBe(false)
    expect(s.getCell(0, 1)?.formula).toBe('C3+1')
    t.wb.undo()
    expect(s.comments.get(cmd.cellKey(0, 0))?.text).toBe('hi')
    expect(s.comments.has(cmd.cellKey(2, 2))).toBe(false)
  })

  it('cut/paste of whole columns carries the column formatting', () => {
    const t = book({ A1: 1 })
    cmd.formatRange(t.wb, t.sheetId, R('A:A'), { font: { bold: true } })
    cmd.moveRange(t.wb, t.sheetId, R('A:A'), t.sheetId, A('C1'))
    const s = t.wb.sheets[0]
    expect(t.wb.styles.get(s.styleIdAt(50, 2)).font?.bold).toBe(true)
    expect(s.styleIdAt(50, 0)).toBe(0)
  })

  it('cut/paste outside the sheet throws without changing anything', () => {
    const t = book({ A1: 1, A2: 2 })
    expect(() => cmd.moveRange(t.wb, t.sheetId, R('A1:A2'), t.sheetId, { row: MAX_ROWS - 1, col: 0 })).toThrow('outside')
    expect(t.get('A1')).toBe(1)
  })

  it('pasting unmerged cells over a merged area unmerges it', () => {
    const t = book({ A1: 1, B1: 2 })
    cmd.mergeCells(t.wb, t.sheetId, R('D1:E1'))
    cmd.mergeCells(t.wb, t.sheetId, R('G1:H1'))
    cmd.pasteRange(t.wb, t.sheetId, R('D1'), cmd.snapshotRange(t.wb, t.sheetId, R('A1:B1')))
    expect(t.wb.sheets[0].props.merges).toEqual([R('G1:H1')])
    expect(t.range('D1:E1')).toEqual([[1, 2]])
    t.wb.undo()
    expect(t.wb.sheets[0].props.merges).toEqual([R('D1:E1'), R('G1:H1')])
  })

  it('paste values keeps computed values; paste translates relative refs', () => {
    const t = book({ A1: 1, A2: 2, B1: '=A1*$A$1' })
    cmd.pasteRange(t.wb, t.sheetId, R('B2'), cmd.snapshotRange(t.wb, t.sheetId, R('B1')))
    expect(t.wb.sheets[0].getCell(1, 1)?.formula).toBe('A2*$A$1')
    cmd.pasteRange(t.wb, t.sheetId, R('C1'), cmd.snapshotRange(t.wb, t.sheetId, R('B2')), 'values')
    expect(t.wb.sheets[0].getCell(0, 2)).toEqual({ value: 2 })
  })

  it('sort moves comments with their rows; blanks last; header kept', () => {
    const t = book()
    t.fill('A1', [['Name', 'N'], ['b', 2], ['a', null], ['c', 1], [null, 5], ['a', 3]])
    t.wb.transact('n', () => t.wb.setComment(t.sheetId, 1, 0, { text: 'was b' }))
    cmd.sortRange(t.wb, t.sheetId, R('A1:B6'), [{ col: 0 }, { col: 1, descending: true }], true)
    expect(t.range('A1:B6')).toEqual([['Name', 'N'], ['a', 3], ['a', null], ['b', 2], ['c', 1], [null, 5]])
    const s = t.wb.sheets[0]
    expect(s.comments.get(cmd.cellKey(3, 0))?.text).toBe('was b')
    expect(s.comments.size).toBe(1)
    t.wb.undo()
    expect(s.comments.get(cmd.cellKey(1, 0))?.text).toBe('was b')
  })
})

describe('clear & format', () => {
  it('clear formats on a whole column removes the column style and merges', () => {
    const t = book({ A5: 1 })
    cmd.formatRange(t.wb, t.sheetId, R('A:A'), { font: { bold: true } })
    cmd.mergeCells(t.wb, t.sheetId, R('A7:A8'))
    cmd.clearRange(t.wb, t.sheetId, R('A:A'), 'formats')
    const s = t.wb.sheets[0]
    expect(s.styleIdAt(10, 0)).toBe(0)
    expect(s.styleIdAt(4, 0)).toBe(0)
    expect(s.props.merges).toEqual([])
    expect(t.get('A5')).toBe(1)
    t.wb.undo()
    expect(t.wb.styles.get(s.styleIdAt(10, 0)).font?.bold).toBe(true)
  })

  it('borders on whole columns use column styles instead of materialising every cell', () => {
    const t = book({ B5: 1 })
    const s = t.wb.sheets[0]
    cmd.setBorders(t.wb, t.sheetId, R('A:B'), 'outside')
    expect(s.cells.size).toBeLessThan(10)
    const at = (row: number, col: number) => t.wb.styles.get(s.styleIdAt(row, col)).border ?? {}
    expect(Object.keys(at(100, 0))).toEqual(['left'])
    expect(Object.keys(at(100, 1))).toEqual(['right'])
    expect(Object.keys(at(4, 1))).toEqual(['right'])
    expect(Object.keys(at(0, 0)).sort()).toEqual(['left', 'top'])
    expect(Object.keys(at(MAX_ROWS - 1, 1)).sort()).toEqual(['bottom', 'right'])
    cmd.setBorders(t.wb, t.sheetId, R('D:E'), 'inside')
    expect(Object.keys(at(0, 3)).sort()).toEqual(['bottom', 'right'])
    expect(Object.keys(at(100, 4)).sort()).toEqual(['bottom', 'left', 'top'])
  })
})

describe('typed input and formula bar', () => {
  it('parses common inputs', () => {
    expect(cmd.parseInput('5%')).toEqual({ value: 0.05, impliedFormat: '0%' })
    expect(cmd.parseInput('$1,000').value).toBe(1000)
    expect(cmd.parseInput('(5)').value).toBe(-5)
    expect(cmd.parseInput('1e3').value).toBe(1000)
    expect(cmd.parseInput('007').value).toBe(7)
    expect(cmd.parseInput('-5%').value).toBe(-0.05)
  })

  it('keeps dates before 1900 (or after 9999) as text instead of negative serials', () => {
    expect(cmd.parseInput('1/1/1899').value).toBe('1/1/1899')
    expect(cmd.parseInput('1899-12-31').value).toBe('1899-12-31')
    expect(cmd.parseInput('1/2/124').value).toBe('1/2/124')
    expect(cmd.parseInput('1/1/1900').value).toBe(1)
  })

  it('shows at most 15 significant digits in the formula bar', () => {
    expect(cmd.editText({ value: 0.1 + 0.2 })).toBe('0.3')
    expect(cmd.editText({ value: 1234.5 })).toBe('1234.5')
    expect(cmd.editText({ value: 1e21 })).toBe('1e+21')
  })
})

describe('fill and find/replace', () => {
  it('fills numeric, month, text-number, date and formula series', () => {
    const t = book()
    t.fill('A1', [[1], [2]])
    autoFill(t.wb, t.sheetId, R('A1:A2'), R('A1:A5'))
    expect(t.range('A3:A5')).toEqual([[3], [4], [5]])
    t.set('B1', 'Jan'); autoFill(t.wb, t.sheetId, R('B1'), R('B1:B3'))
    expect(t.range('B2:B3')).toEqual([['Feb'], ['Mar']])
    t.set('C1', 'Item 1'); autoFill(t.wb, t.sheetId, R('C1'), R('C1:C3'))
    expect(t.range('C2:C3')).toEqual([['Item 2'], ['Item 3']])
    t.set('D1', '1/2/2024'); autoFill(t.wb, t.sheetId, R('D1'), R('D1:D2'))
    expect(t.get('D2')).toBe((t.get('D1') as number) + 1)
    t.set('E1', '=A1*2'); autoFill(t.wb, t.sheetId, R('E1'), R('E1:E3'))
    expect(t.range('E1:E3')).toEqual([[2], [4], [6]])
  })

  it('treats regex characters literally and replaces inside formulas', () => {
    const t = book({ A1: 'a.b', A2: 'axb', A3: '=SUM(B1:B2)' })
    expect(replaceAll(t.wb, '.', '-', { within: 'sheet', sheetId: t.sheetId })).toBe(1)
    expect(t.get('A2')).toBe('axb')
    replaceAll(t.wb, 'B2', 'B3', { within: 'sheet', sheetId: t.sheetId })
    expect(t.wb.sheets[0].getCell(2, 0)?.formula).toBe('SUM(B1:B3)')
  })

  it('replacing with a * wildcard replaces the cell once', () => {
    expect(replaceInText('abc', '*', 'X')).toBe('X')
    expect(replaceInText('abc', 'b*', 'X')).toBe('aX')
    expect(replaceInText('abcb', 'b', 'X')).toBe('aXcX')
  })

  it('finds number-like text by its content and keeps it text after replace', () => {
    const t = book()
    t.set('A1', "'007")
    const opts = { within: 'sheet' as const, sheetId: t.sheetId, entireCell: true }
    expect(findAll(t.wb, '007', opts).length).toBe(1)
    replaceAll(t.wb, '007', '008', opts)
    expect(t.get('A1')).toBe('008')
  })
})

describe('data validation & conditional formats follow structural edits', () => {
  it('leaves literal dropdown lists alone but shifts list/criteria references', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.setSheetProps(t.wb, t.sheetId, {
      dataValidations: [
        { id: 'a', ranges: [R('B5:B9')], type: 'list', formulas: ['Q1,Q2,Q3'] },
        { id: 'b', ranges: [R('C5:C9')], type: 'list', formulas: ['=$A$1:$A$3'] },
        { id: 'c', ranges: [R('D5:D9')], type: 'custom', formulas: ['=A1>0'] }
      ],
      conditionalFormats: [{ id: 'x', ranges: [R('A1:A3')], priority: 1, rules: [{ type: 'expression', formula: '=A1>0', style: {} }] }]
    })
    cmd.insertRows(t.wb, t.sheetId, 0, 1)
    expect(s.props.dataValidations.map((d) => d.formulas)).toEqual([['Q1,Q2,Q3'], ['=$A$2:$A$4'], ['=A2>0']])
    expect(s.props.dataValidations[0].ranges).toEqual([R('B6:B10')])
    expect(s.props.conditionalFormats[0].rules[0]).toMatchObject({ formula: '=A2>0' })
    expect(s.props.conditionalFormats[0].ranges).toEqual([R('A2:A4')])
  })
})

describe('moving cells', () => {
  it('overlapping move shifts the referenced range', () => {
    const t = book({ A1: 1, A2: 2, A3: 3, B1: '=SUM(A1:A3)' })
    cmd.moveRange(t.wb, t.sheetId, R('A1:A3'), t.sheetId, { row: 1, col: 0 })
    expect(t.range('A1:A4')).toEqual([[null], [1], [2], [3]])
    expect(t.wb.sheets[0].getCell(0, 1)?.formula).toBe('SUM(A2:A4)')
  })

  it('moving a formula to another sheet keeps its references (no #REF!)', () => {
    const t = book({ A1: 1, A5: 10, B1: '=A1+A5' }, ['Data 2'])
    cmd.moveRange(t.wb, t.sheetId, R('A1:B1'), t.sheet('Data 2'), { row: 0, col: 0 })
    expect(t.get('Data 2!B1')).toBe(11)
    expect(t.wb.sheets[1].getCell(0, 1)?.formula).toBe("'Data 2'!A1+Sheet1!A5")
    cmd.setCellInput(t.wb, t.sheetId, 4, 0, '20')
    expect(t.get('Data 2!B1')).toBe(21)
    t.wb.undo()
    t.wb.undo()
    expect(t.wb.sheets[0].getCell(0, 1)?.formula).toBe('A1+A5')
    expect(t.get('B1')).toBe(11)
  })
})

describe('formula bar text for formatted numbers', () => {
  const round = (text: string) => cmd.parseInput(text).value
  it('shows dates, times and percentages like Excel and re-parses to the same value', () => {
    const date = cmd.parseInput('1/2/2024').value as number
    expect(cmd.editText({ value: date }, 'm/d/yyyy')).toBe('1/2/2024')
    expect(cmd.editText({ value: date }, 'd-mmm-yy')).toBe('1/2/2024')
    expect(cmd.editText({ value: date + 0.5625 }, 'm/d/yyyy h:mm')).toBe('1/2/2024 1:30:00 PM')
    expect(round('1/2/2024 1:30:00 PM')).toBeCloseTo(date + 0.5625, 9)
    expect(cmd.editText({ value: 0.5625 }, 'h:mm AM/PM')).toBe('1:30:00 PM')
    expect(round('1:30:00 PM')).toBeCloseTo(0.5625, 9)
    expect(cmd.editText({ value: 0.05 }, '0%')).toBe('5%')
    expect(cmd.editText({ value: 0.125 }, '0.0%')).toBe('12.5%')
    expect(round('12.5%')).toBe(0.125)
    expect(cmd.editText({ value: 1234.5 }, '#,##0.00')).toBe('1234.5')
    expect(cmd.editText({ value: 45 }, '"$"#,##0')).toBe('45')
    expect(cmd.editText({ value: 45 })).toBe('45')
  })
})
