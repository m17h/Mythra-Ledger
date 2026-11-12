/**
 * Regression tests for Excel-parity fixes: formatting inherited by inserted rows/columns, sheet
 * geometry (freeze panes, print settings, outline groups) following structural edits, internal
 * hyperlinks following sheet renames, notes/hyperlinks travelling with copy/paste, duplicated
 * sheet-scoped names, and conditional-format formulas surviving deletion of their top-left row.
 */
import { describe, expect, it } from 'vitest'
import { book } from '../engine/testutil'
import * as cmd from './index'
import { parseRange } from '../model/address'
import type { Sheet } from '../model/sheet'
import type { Workbook } from '../model/workbook'

const R = (s: string) => parseRange(s)!

/** Everything insert/delete can touch, for "undo fully restores" checks. */
function snap(wb: Workbook, s: Sheet) {
  return JSON.stringify({
    cells: [...s.cells].map(([k, c]) => [k, c.value, c.formula, c.styleId]),
    rowHeights: [...s.rowHeights],
    colWidths: [...s.colWidths],
    rowStyles: [...s.rowStyles],
    colStyles: [...s.colStyles],
    hiddenRows: [...s.hiddenRows],
    comments: [...s.comments],
    links: [...s.hyperlinks],
    props: s.props,
    names: wb.names
  })
}

describe('inserted rows/columns inherit formatting like Excel', () => {
  it('a new row takes the row above: row style, height and cell styles, but no values', () => {
    const t = book({ B2: 'x', C2: 5 })
    const s = t.wb.sheets[0]
    cmd.formatRange(t.wb, t.sheetId, R('A2:XFD2'), { fill: { color: '#FFFF00' } }) // whole row 2
    cmd.formatRange(t.wb, t.sheetId, R('B2'), { font: { bold: true } })
    cmd.setRowHeights(t.wb, t.sheetId, 1, 1, 40)
    const before = snap(t.wb, s)
    cmd.insertRows(t.wb, t.sheetId, 2, 2)
    for (const r of [2, 3]) {
      expect(s.rowStyles.get(r)).toBe(s.rowStyles.get(1))
      expect(s.rowHeights.get(r)).toBe(40)
      expect(t.wb.styles.get(s.styleIdAt(r, 1)).font?.bold).toBe(true)
      expect(t.wb.styles.get(s.styleIdAt(r, 1)).fill?.color).toBe('#FFFF00')
      expect(t.wb.styles.get(s.styleIdAt(r, 2)).fill?.color).toBe('#FFFF00')
      expect(s.getValue(r, 1)).toBeNull()
      expect(s.getValue(r, 2)).toBeNull()
    }
    // Cells that only carry the row default are not materialised.
    expect(s.getCell(2, 2)).toBeUndefined()
    // The source row keeps its content.
    expect(t.get('B2')).toBe('x')
    expect(t.wb.undoLabel).toBe('Insert rows')
    t.wb.undo()
    expect(snap(t.wb, s)).toBe(before)
    t.wb.redo()
    expect(s.rowHeights.get(3)).toBe(40)
  })

  it('inserting at row 1 takes the formatting of the row below', () => {
    const t = book({ A1: 'head' })
    const s = t.wb.sheets[0]
    cmd.formatRange(t.wb, t.sheetId, R('A1'), { font: { italic: true } })
    cmd.setRowHeights(t.wb, t.sheetId, 0, 0, 30)
    cmd.insertRows(t.wb, t.sheetId, 0, 1)
    expect(t.wb.styles.get(s.styleIdAt(0, 0)).font?.italic).toBe(true)
    expect(s.rowHeights.get(0)).toBe(30)
    expect(s.getValue(0, 0)).toBeNull()
    expect(t.get('A2')).toBe('head')
  })

  it('does not copy hidden state, and leaves unformatted neighbours unformatted', () => {
    const t = book({ A1: 1 })
    const s = t.wb.sheets[0]
    cmd.setHidden(t.wb, t.sheetId, 'row', 0, 0, true)
    cmd.insertRows(t.wb, t.sheetId, 1, 1)
    expect(s.hiddenRows.has(1)).toBe(false)
    expect(s.getCell(1, 0)).toBeUndefined()
    expect(s.rowHeights.has(1)).toBe(false)
  })

  it('a new column takes the column to the left (or the right at column A)', () => {
    const t = book({ A1: 'a', A2: 'b' })
    const s = t.wb.sheets[0]
    cmd.formatRange(t.wb, t.sheetId, R('A1:A1048576'), { numberFormat: '0.00' }) // whole column A
    cmd.formatRange(t.wb, t.sheetId, R('A2'), { fill: { color: '#00FF00' } })
    cmd.setColWidths(t.wb, t.sheetId, 0, 0, 120)
    const before = snap(t.wb, s)
    cmd.insertCols(t.wb, t.sheetId, 1, 1)
    expect(s.colStyles.get(1)).toBe(s.colStyles.get(0))
    expect(s.colWidths.get(1)).toBe(120)
    expect(t.wb.styles.get(s.styleIdAt(1, 1)).fill?.color).toBe('#00FF00')
    expect(t.wb.styles.get(s.styleIdAt(1, 1)).numberFormat).toBe('0.00')
    expect(s.getValue(0, 1)).toBeNull()
    expect(s.getValue(1, 1)).toBeNull()
    t.wb.undo()
    expect(snap(t.wb, s)).toBe(before)

    cmd.insertCols(t.wb, t.sheetId, 0, 1)
    expect(s.colWidths.get(0)).toBe(120)
    expect(t.wb.styles.get(s.styleIdAt(1, 0)).fill?.color).toBe('#00FF00')
    expect(t.get('B1')).toBe('a')
    expect(s.getValue(0, 0)).toBeNull()
  })

  it('only extends merges when the insert is strictly inside them', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.mergeCells(t.wb, t.sheetId, R('A1:B1'))
    cmd.mergeCells(t.wb, t.sheetId, R('D1:D3'))
    cmd.insertRows(t.wb, t.sheetId, 1, 1)
    expect(s.props.merges).toEqual([R('A1:B1'), R('D1:D4')])
  })
})

describe('sheet geometry follows inserted/deleted rows and columns', () => {
  it('moves the frozen split when inserting/deleting above or left of it', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.setSheetProps(t.wb, t.sheetId, { freeze: { rows: 3, cols: 2 } })
    cmd.insertRows(t.wb, t.sheetId, 1, 2)
    expect(s.props.freeze).toEqual({ rows: 5, cols: 2 })
    cmd.insertRows(t.wb, t.sheetId, 5, 1) // at the split: frozen area unchanged
    expect(s.props.freeze).toEqual({ rows: 5, cols: 2 })
    cmd.deleteRows(t.wb, t.sheetId, 4, 3) // deletes one frozen row
    expect(s.props.freeze).toEqual({ rows: 4, cols: 2 })
    cmd.deleteRows(t.wb, t.sheetId, 20, 5)
    expect(s.props.freeze).toEqual({ rows: 4, cols: 2 })
    cmd.insertCols(t.wb, t.sheetId, 0, 1)
    expect(s.props.freeze).toEqual({ rows: 4, cols: 3 })
    cmd.deleteCols(t.wb, t.sheetId, 0, 10)
    expect(s.props.freeze).toEqual({ rows: 4, cols: 0 })
    cmd.deleteRows(t.wb, t.sheetId, 0, 4)
    expect(s.props.freeze).toBeUndefined()
    t.wb.undo()
    expect(s.props.freeze).toEqual({ rows: 4, cols: 0 })
    t.wb.undo()
    t.wb.undo()
    expect(s.props.freeze).toEqual({ rows: 4, cols: 2 })
  })

  it('adjusts the print area and print titles like references, clearing them when deleted', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.setSheetProps(t.wb, t.sheetId, { print: { orientation: 'landscape', printArea: R('B2:D10'), printTitlesRows: [0, 1], printTitlesCols: [0, 0] } })
    cmd.insertRows(t.wb, t.sheetId, 0, 1)
    expect(s.props.print).toEqual({ orientation: 'landscape', printArea: R('B3:D11'), printTitlesRows: [1, 2], printTitlesCols: [0, 0] })
    cmd.insertRows(t.wb, t.sheetId, 5, 2) // inside the print area: it grows
    expect(s.props.print?.printArea).toEqual(R('B3:D13'))
    cmd.deleteCols(t.wb, t.sheetId, 0, 1) // removes the title column
    expect(s.props.print?.printTitlesCols).toBeUndefined()
    expect(s.props.print?.printArea).toEqual(R('A3:C13'))
    cmd.deleteRows(t.wb, t.sheetId, 2, 1) // first title row stays, second deleted
    expect(s.props.print?.printTitlesRows).toEqual([1, 1])
    const before = snap(t.wb, s)
    cmd.deleteRows(t.wb, t.sheetId, 1, 20) // deletes the whole print area and remaining titles
    expect(s.props.print).toEqual({ orientation: 'landscape' })
    t.wb.undo()
    expect(snap(t.wb, s)).toBe(before)
  })

  it('expands, shrinks, shifts and removes outline groups', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.setSheetProps(t.wb, t.sheetId, {
      rowGroups: [{ start: 2, end: 5, level: 1 }, { start: 10, end: 11, level: 1, collapsed: true }],
      colGroups: [{ start: 1, end: 2, level: 1 }]
    })
    const before = snap(t.wb, s)
    cmd.insertRows(t.wb, t.sheetId, 3, 2) // inside the first group
    expect(s.props.rowGroups).toEqual([{ start: 2, end: 7, level: 1 }, { start: 12, end: 13, level: 1, collapsed: true }])
    cmd.insertRows(t.wb, t.sheetId, 0, 1) // above both
    expect(s.props.rowGroups.map((g) => [g.start, g.end])).toEqual([[3, 8], [13, 14]])
    cmd.deleteRows(t.wb, t.sheetId, 7, 4) // tail of the first group
    expect(s.props.rowGroups.map((g) => [g.start, g.end])).toEqual([[3, 6], [9, 10]])
    cmd.deleteRows(t.wb, t.sheetId, 9, 2) // the whole second group
    expect(s.props.rowGroups).toEqual([{ start: 3, end: 6, level: 1 }])
    cmd.insertCols(t.wb, t.sheetId, 0, 1)
    expect(s.props.colGroups).toEqual([{ start: 2, end: 3, level: 1 }])
    cmd.deleteCols(t.wb, t.sheetId, 2, 2)
    expect(s.props.colGroups).toEqual([])
    for (let i = 0; i < 6; i++) t.wb.undo()
    expect(snap(t.wb, s)).toBe(before)
  })

  it('keeps whole-column ranges whole when rows are inserted', () => {
    expect(cmd.adjustRangeForBand(R('A1:A1048576'), 'row', 5, 3, true)).toEqual(R('A1:A1048576'))
    expect(cmd.adjustRangeForBand(R('A1048575:A1048576'), 'row', 0, 2, true)).toBeNull()
  })
})

describe('renaming a sheet updates internal hyperlinks', () => {
  it('rewrites #Sheet!Ref targets on every sheet with correct quoting; undo restores them', () => {
    const t = book({}, ['Sheet2', 'Other'])
    const s1 = t.wb.sheets[0]
    const s2 = t.wb.sheets[1]
    const id2 = t.sheet('Sheet2')
    t.wb.transact('links', () => {
      t.wb.setHyperlink(s1.id, 0, 0, { target: '#Sheet2!A1', tooltip: 'go' })
      t.wb.setHyperlink(s1.id, 1, 0, { target: "#'Sheet2'!B2:C3" })
      t.wb.setHyperlink(s1.id, 2, 0, { target: '#sheet2!D4' })
      t.wb.setHyperlink(s1.id, 3, 0, { target: '#Other!A1' })
      t.wb.setHyperlink(s1.id, 4, 0, { target: 'https://example.com/#Sheet2!A1' })
      t.wb.setHyperlink(s1.id, 5, 0, { target: '#A1' })
      t.wb.setHyperlink(s1.id, 6, 0, { target: '#Sheet22!A1' })
      t.wb.setHyperlink(s2.id, 0, 0, { target: '#Sheet2!C3' })
    })
    const link = (s: Sheet, row: number) => s.hyperlinks.get(row * 16384)
    cmd.renameSheet(t.wb, id2, 'My Data')
    expect(link(s1, 0)).toEqual({ target: "#'My Data'!A1", tooltip: 'go' })
    expect(link(s1, 1)?.target).toBe("#'My Data'!B2:C3")
    expect(link(s1, 2)?.target).toBe("#'My Data'!D4")
    expect(link(s1, 3)?.target).toBe('#Other!A1')
    expect(link(s1, 4)?.target).toBe('https://example.com/#Sheet2!A1')
    expect(link(s1, 5)?.target).toBe('#A1')
    expect(link(s1, 6)?.target).toBe('#Sheet22!A1')
    expect(link(s2, 0)?.target).toBe("#'My Data'!C3")

    cmd.renameSheet(t.wb, id2, "O'Brien")
    expect(link(s1, 0)?.target).toBe("#'O''Brien'!A1")
    cmd.renameSheet(t.wb, id2, 'Data2')
    expect(link(s1, 0)?.target).toBe('#Data2!A1')

    t.wb.undo()
    t.wb.undo()
    t.wb.undo()
    expect(link(s1, 0)).toEqual({ target: '#Sheet2!A1', tooltip: 'go' })
    expect(link(s1, 1)?.target).toBe("#'Sheet2'!B2:C3")
    expect(link(s2, 0)?.target).toBe('#Sheet2!C3')
  })

  it('parses quoted and unquoted internal link targets', () => {
    expect(cmd.parseInternalLink("#'It''s here'!A1")).toEqual({ sheet: "It's here", ref: 'A1' })
    expect(cmd.parseInternalLink('#Data!B2')).toEqual({ sheet: 'Data', ref: 'B2' })
    expect(cmd.parseInternalLink('#A1')).toBeNull()
    expect(cmd.parseInternalLink('https://x.y')).toBeNull()
  })

  it('deleting a sheet leaves links to it untouched (they just stop resolving)', () => {
    const t = book({}, ['Sheet2'])
    const s1 = t.wb.sheets[0]
    t.wb.transact('link', () => t.wb.setHyperlink(s1.id, 0, 0, { target: '#Sheet2!A1' }))
    cmd.deleteSheet(t.wb, t.sheet('Sheet2'))
    expect(s1.hyperlinks.get(0)?.target).toBe('#Sheet2!A1')
    t.wb.undo()
    expect(t.wb.sheets.length).toBe(2)
    expect(s1.hyperlinks.get(0)?.target).toBe('#Sheet2!A1')
  })
})

describe('copy/paste carries notes and hyperlinks', () => {
  function setup() {
    const t = book({ A1: 1, B1: 2 })
    const s = t.wb.sheets[0]
    t.wb.transact('notes', () => {
      t.wb.setComment(s.id, 0, 0, { author: 'me', text: 'note A1', replies: [{ text: 'reply' }] })
      t.wb.setHyperlink(s.id, 0, 1, { target: 'https://example.com', tooltip: 'ex' })
    })
    return { t, s }
  }

  it('Paste All copies notes and links; undo removes them', () => {
    const { t, s } = setup()
    const clip = cmd.snapshotRange(t.wb, s.id, R('A1:B1'))
    // The snapshot is independent of later edits.
    t.wb.transact('edit', () => t.wb.setComment(s.id, 0, 0, { text: 'changed' }))
    const before = snap(t.wb, s)
    cmd.pasteRange(t.wb, s.id, R('D3'), clip)
    expect(s.comments.get(2 * 16384 + 3)).toEqual({ author: 'me', text: 'note A1', replies: [{ text: 'reply' }] })
    expect(s.hyperlinks.get(2 * 16384 + 4)).toEqual({ target: 'https://example.com', tooltip: 'ex' })
    expect(t.get('D3')).toBe(1)
    // The source keeps its own (independent) objects.
    expect(s.comments.get(0)?.text).toBe('changed')
    expect(s.comments.get(2 * 16384 + 3)).not.toBe(clip.notes![0].comment)
    t.wb.undo()
    expect(snap(t.wb, s)).toBe(before)
  })

  it('Paste Values and Paste Formats do not copy notes and leave the destination notes alone', () => {
    const { t, s } = setup()
    t.wb.transact('dest', () => t.wb.setComment(s.id, 4, 0, { text: 'keep me' }))
    const clip = cmd.snapshotRange(t.wb, s.id, R('A1:B1'))
    cmd.pasteRange(t.wb, s.id, R('A5'), clip, 'values')
    cmd.pasteRange(t.wb, s.id, R('A6'), clip, 'formats')
    cmd.pasteRange(t.wb, s.id, R('A7'), clip, 'formulas')
    expect(s.comments.get(4 * 16384)?.text).toBe('keep me')
    expect([...s.comments.keys()].sort((a, b) => a - b)).toEqual([0, 4 * 16384])
    expect([...s.hyperlinks.keys()]).toEqual([1])
    expect(t.get('A5')).toBe(1)
  })

  it('Paste All replaces the notes in the pasted area, tiles them and transposes them', () => {
    const { t, s } = setup()
    t.wb.transact('dest', () => {
      t.wb.setComment(s.id, 9, 1, { text: 'old' })
      t.wb.setHyperlink(s.id, 9, 0, { target: '#Z1' })
    })
    const clip = cmd.snapshotRange(t.wb, s.id, R('A1:B1'))
    cmd.pasteRange(t.wb, s.id, R('A10'), clip)
    expect(s.comments.get(9 * 16384)?.text).toBe('note A1')
    expect(s.comments.has(9 * 16384 + 1)).toBe(false) // source B1 has no note
    expect(s.hyperlinks.has(9 * 16384)).toBe(false)
    expect(s.hyperlinks.get(9 * 16384 + 1)?.target).toBe('https://example.com')

    cmd.pasteRange(t.wb, s.id, R('A20:B22'), clip) // tiled three times
    for (const r of [19, 20, 21]) {
      expect(s.comments.get(r * 16384)?.text).toBe('note A1')
      expect(s.hyperlinks.get(r * 16384 + 1)?.target).toBe('https://example.com')
    }

    cmd.pasteRange(t.wb, s.id, R('F1'), clip, 'all', true) // A1:B1 -> F1:F2
    expect(s.comments.get(5)?.text).toBe('note A1')
    expect(s.hyperlinks.get(16384 + 5)?.target).toBe('https://example.com')
  })

  it('All except borders also carries notes', () => {
    const { t, s } = setup()
    cmd.pasteRange(t.wb, s.id, R('A3'), cmd.snapshotRange(t.wb, s.id, R('A1:B1')), 'noBorders')
    expect(s.comments.get(2 * 16384)?.text).toBe('note A1')
    expect(s.hyperlinks.get(2 * 16384 + 1)?.target).toBe('https://example.com')
  })

  it('snapshots without notes (older clipboard data) paste without touching notes', () => {
    const { t, s } = setup()
    t.wb.transact('dest', () => t.wb.setComment(s.id, 2, 0, { text: 'stay' }))
    const clip = cmd.snapshotRange(t.wb, s.id, R('B1'))
    delete clip.notes
    cmd.pasteRange(t.wb, s.id, R('A3'), clip)
    expect(s.comments.get(2 * 16384)?.text).toBe('stay')
  })
})

describe('duplicating a sheet copies its sheet-scoped names', () => {
  it('re-points local names at the copy; undo removes them', () => {
    const t = book({ A1: 7 })
    const id = t.sheetId
    t.wb.transact('names', () =>
      t.wb.setNames([
        { name: 'Rate', formula: 'Sheet1!$A$1', scopeSheetId: id, comment: 'c' },
        { name: 'Global', formula: 'Sheet1!$A$1' }
      ])
    )
    const copy = cmd.duplicateSheet(t.wb, id)
    expect(t.wb.names).toEqual([
      { name: 'Rate', formula: 'Sheet1!$A$1', scopeSheetId: id, comment: 'c' },
      { name: 'Global', formula: 'Sheet1!$A$1' },
      { name: 'Rate', formula: "'Sheet1 (2)'!$A$1", scopeSheetId: copy.id, comment: 'c' }
    ])
    t.wb.undo()
    expect(t.wb.names.length).toBe(2)
    expect(t.wb.sheets.length).toBe(1)
  })
})

describe('conditional formats survive deletion of their top-left row', () => {
  it('keeps the expression relative to the new top-left instead of #REF!', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.setSheetProps(t.wb, t.sheetId, {
      conditionalFormats: [
        { id: 'x', ranges: [R('A1:A10')], priority: 1, rules: [{ type: 'expression', formula: '=A1>5', style: {} }] },
        { id: 'y', ranges: [R('B1:B10')], priority: 2, rules: [{ type: 'cellIs', operator: 'greaterThan', values: ['C1'], style: {} }] },
        { id: 'z', ranges: [R('D1:D10')], priority: 3, rules: [{ type: 'expression', formula: '$A$1>0', style: {} }] }
      ],
      dataValidations: [{ id: 'v', ranges: [R('E1:E10')], type: 'custom', formulas: ['=E1>0'] }]
    })
    const before = snap(t.wb, s)
    cmd.deleteRows(t.wb, t.sheetId, 0, 1)
    const [x, y, z] = s.props.conditionalFormats
    expect(x.ranges).toEqual([R('A1:A9')])
    expect(x.rules[0]).toMatchObject({ formula: '=A1>5' })
    expect(y.rules[0]).toMatchObject({ values: ['C1'] })
    // An absolute reference to the deleted row really is gone, like Excel.
    expect(z.rules[0]).toMatchObject({ formula: '#REF!>0' })
    expect(s.props.dataValidations[0].formulas).toEqual(['=E1>0'])
    t.wb.undo()
    expect(snap(t.wb, s)).toBe(before)
  })

  it('also handles deleting the first column, and rows below the top-left still shift normally', () => {
    const t = book()
    const s = t.wb.sheets[0]
    cmd.setSheetProps(t.wb, t.sheetId, {
      conditionalFormats: [{ id: 'x', ranges: [R('B3:D5')], priority: 1, rules: [{ type: 'expression', formula: 'B3=""', style: {} }] }]
    })
    cmd.deleteCols(t.wb, t.sheetId, 1, 1)
    expect(s.props.conditionalFormats[0].ranges).toEqual([R('B3:C5')])
    expect(s.props.conditionalFormats[0].rules[0]).toMatchObject({ formula: 'B3=""' })
    cmd.deleteRows(t.wb, t.sheetId, 0, 1)
    expect(s.props.conditionalFormats[0].ranges).toEqual([R('B2:C4')])
    expect(s.props.conditionalFormats[0].rules[0]).toMatchObject({ formula: 'B2=""' })
  })
})

describe('whole-line formatting patches the format each existing cell displays (seed 102665)', () => {
  it('a spill cell inheriting a bold row stays bold when its column is filled, through undo / redo', () => {
    const t = book()
    const s = t.wb.getSheet(t.sheetId)!
    const shown = (a: string) => {
      const r = R(a).start
      return t.wb.styles.get(s.styleIdAt(r.row, r.col))
    }
    cmd.formatRange(t.wb, t.sheetId, R('A6:XFD6'), { font: { bold: true } }) // whole row 6
    t.set('B6', '=SEQUENCE(1,3)') // C6, D6: spill cells, no format of their own
    cmd.formatRange(t.wb, t.sheetId, R('C1:C1048576'), { fill: { color: '#C6EFCE' } }) // whole column C
    expect(shown('C6')).toEqual({ font: { bold: true }, fill: { color: '#C6EFCE' } })
    expect(shown('D6')).toEqual({ font: { bold: true } })
    expect(shown('C7')).toEqual({ fill: { color: '#C6EFCE' } })
    t.wb.undo()
    expect(shown('C6')).toEqual({ font: { bold: true } })
    t.wb.redo()
    expect(shown('C6')).toEqual({ font: { bold: true }, fill: { color: '#C6EFCE' } })
  })

  it('formatting a row keeps the column format an existing cell inherits', () => {
    const t = book({ C6: 'x' })
    const s = t.wb.getSheet(t.sheetId)!
    cmd.formatRange(t.wb, t.sheetId, R('C1:C1048576'), { fill: { color: '#C6EFCE' } })
    t.wb.setCell(t.sheetId, 6, 2, { value: 'y' }) // C7: a raw write, no format of its own
    cmd.formatRange(t.wb, t.sheetId, R('A7:XFD7'), { font: { bold: true } })
    expect(t.wb.styles.get(s.styleIdAt(6, 2))).toEqual({ fill: { color: '#C6EFCE' }, font: { bold: true } })
  })
})
