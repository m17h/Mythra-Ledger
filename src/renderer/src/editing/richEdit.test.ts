import { beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { parseRange } from '@core/model/address'
import * as cmd from '@core/commands'
import { useDoc } from '../state/doc'
import { useUi, type EditState } from '../state/ui'
import { registerActions } from '../commands/actions'
import { run } from '../commands/registry'
import { selectCell, selectRange } from '../commands/nav'
import { beginEdit, cancelEdit, commitEdit } from './session'
import { applyEditFont, undoEdit } from './richEdit'

registerActions()

let wb: Workbook
beforeEach(() => {
  wb = new Workbook()
  useDoc.getState().setWorkbook(wb)
  useUi.setState({ editing: null, dialog: null, clip: null })
})
const edit = () => useUi.getState().editing!
const select = (selStart: number, selEnd = selStart) => useUi.getState().patchEditing({ selStart, selEnd })
/** Type at the caret or over the selection, one letter at a time, as the editors report it. */
const type = (text: string) => { for (const ch of text) { const e = edit(); useUi.getState().patchEditing({ text: e.text.slice(0, e.selStart) + ch + e.text.slice(e.selEnd), selStart: e.selStart + 1, selEnd: e.selStart + 1 }) } }
const bold = (e: EditState = edit()) => [...e.text].map((_, i) => (e.runs?.filter((r) => r.at <= i).pop()?.font?.bold ? 'B' : '-')).join('')
const runsAt = (row: number, col: number) => cmd.cellRuns(wb, wb.sheets[0].id, row, col)
const styleAt = (row: number, col: number) => wb.styles.get(wb.sheets[0].styleIdAt(row, col))

describe('formatting while text is edited', () => {
  it('formats the selected characters, live and as part of the one step the edit becomes', async () => {
    beginEdit({ text: 'Hello big world', mode: 'edit' })
    expect(edit().runs).toBeUndefined()
    select(6, 9)
    run('format.bold')
    expect(bold()).toBe('------BBB------')
    expect(edit()).toMatchObject({ selStart: 6, selEnd: 9 })
    run('format.fontColor', 'theme:accent2')
    await commitEdit(null)
    expect(runsAt(0, 0)).toEqual([{ at: 0 }, { at: 6, font: { bold: true, color: 'theme:accent2' } }, { at: 9 }])
    expect(styleAt(0, 0).font).toBeUndefined()
    wb.undo()
    expect(wb.sheets[0].getValue(0, 0)).toBeNull()
    wb.redo()
    expect(runsAt(0, 0)).toHaveLength(3)
    // Again: the runs come back into the editor, and turning bold off leaves the colour.
    beginEdit()
    expect(bold()).toBe('------BBB------')
    select(6, 9)
    run('format.bold')
    await commitEdit(null)
    expect(runsAt(0, 0)?.[1].font).toMatchObject({ color: 'theme:accent2' })
    expect(runsAt(0, 0)?.[1].font?.bold).toBeFalsy()
  })

  it('typing in a run inherits it; a font chosen at the caret is for what comes next', () => {
    beginEdit({ text: 'abcd', mode: 'edit' })
    select(1, 3); applyEditFont({ bold: true })
    select(2); type('xy')
    expect([edit().text, bold()]).toEqual(['abxycd', '-BBBB-'])
    select(6); applyEditFont({ bold: true }); type('!!')
    expect(bold()).toBe('-BBBB-BB')
    applyEditFont({ bold: false }); type('?')
    expect(bold()).toBe('-BBBB-BB-')
    // Deleting takes the formatting of the deleted characters along.
    useUi.getState().patchEditing({ text: 'a?', selStart: 1, selEnd: 1 })
    expect(bold()).toBe('--')
  })

  it('has its own undo for typing and formatting', () => {
    beginEdit({ text: '', mode: 'edit' })
    type('one two')
    select(0, 3); applyEditFont({ bold: true })
    expect(undoEdit(-1)).toBe(true)
    expect([edit().text, bold()]).toEqual(['one two', '-------'])
    undoEdit(-1)
    expect(edit().text.trim()).toBe('one')
    undoEdit(1); undoEdit(1)
    expect([edit().text, bold()]).toEqual(['one two', 'BBB----'])
    expect(undoEdit(1)).toBe(false)
  })

  it('replacing the value, or escaping, does what it does for plain text', async () => {
    cmd.setCellRich(wb, wb.sheets[0].id, 0, 0, 'ab', [{ at: 0 }, { at: 1, font: { bold: true } }])
    const token = wb.historyToken
    beginEdit(); select(0, 1); applyEditFont({ italic: true }); cancelEdit()
    expect(wb.historyToken).toBe(token)
    beginEdit(); await commitEdit(null)
    expect(wb.historyToken).toBe(token)
    beginEdit({ text: 'c', mode: 'enter' }); await commitEdit(null)
    expect(runsAt(0, 0)).toBeUndefined()
    expect(styleAt(0, 0)).toEqual({})
  })

  it('formulas have no formatting inside them; numbers take the font typed', async () => {
    beginEdit({ text: '=1+2', mode: 'edit' })
    select(1, 2); applyEditFont({ bold: true })
    expect(edit().runs).toBeUndefined()
    await commitEdit(null)
    expect(wb.sheets[0].getValue(0, 0)).toBe(3)
    selectCell({ row: 1, col: 0 })
    beginEdit({ text: '42', mode: 'edit' })
    select(0, 2); applyEditFont({ bold: true })
    await commitEdit(null)
    expect(wb.sheets[0].getValue(1, 0)).toBe(42)
    expect(styleAt(1, 0).font).toMatchObject({ bold: true })
    expect(styleAt(1, 0).rich).toBeUndefined()
  })

  it('Ctrl+Enter fills the selection with the formatted text', async () => {
    selectRange(parseRange('A1:B2')!)
    beginEdit({ text: 'ab', mode: 'edit' })
    select(1, 2); applyEditFont({ vertAlign: 'superscript' })
    await commitEdit(null, { fill: true })
    for (const [r, c] of [[0, 0], [0, 1], [1, 0], [1, 1]]) expect(runsAt(r, c)?.[1].font).toEqual({ vertAlign: 'superscript' })
    wb.undo()
    expect(wb.sheets[0].getValue(1, 1)).toBeNull()
  })
})

describe('ribbon commands for styles and themes', () => {
  it('apply a cell style and switch the theme as one step each', () => {
    selectRange(parseRange('A1:A2')!)
    run('style.apply', 'Accent1')
    expect(styleAt(1, 0)).toMatchObject({ named: 'Accent1', fill: { color: 'theme:accent1' } })
    const was = wb.shownStyle(wb.sheets[0].styleIdAt(1, 0)).fill?.color
    run('theme.colors', { name: 'Mine', colors: { ...wb.theme.colors, accent1: '#010203' } })
    expect(wb.shownStyle(wb.sheets[0].styleIdAt(1, 0)).fill?.color).toBe('#010203')
    wb.undo()
    expect(wb.shownStyle(wb.sheets[0].styleIdAt(1, 0)).fill?.color).toBe(was)
    wb.undo()
    expect(styleAt(1, 0)).toEqual({})
  })
})
