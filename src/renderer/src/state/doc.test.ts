import { beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { useDoc } from './doc'

describe('document save points', () => {
  let wb: Workbook
  const dirty = () => useDoc.getState().dirty
  const edit = (text: string) => cmd.setCellInput(wb, wb.sheets[0].id, 0, 0, text)
  beforeEach(() => {
    wb = new Workbook()
    useDoc.getState().setWorkbook(wb)
  })

  it('clears dirty when undo returns a new document to its initial state', () => {
    edit('1')
    expect(dirty()).toBe(true)
    wb.undo()
    expect(dirty()).toBe(false)
    wb.redo()
    expect(dirty()).toBe(true)
  })

  it('recognizes the saved cursor on both undo and redo', () => {
    edit('1')
    useDoc.getState().markSaved('Book.xlsx')
    edit('2')
    expect(dirty()).toBe(true)
    wb.undo()
    expect(dirty()).toBe(false)
    wb.undo()
    expect(dirty()).toBe(true)
    wb.redo()
    expect(dirty()).toBe(false)
    expect(useDoc.getState().filePath).toBe('Book.xlsx')
  })

  it('does not confuse a new branch with a saved cursor at the same depth', () => {
    edit('1')
    useDoc.getState().markSaved('Book.xlsx')
    wb.undo()
    edit('2')
    expect(dirty()).toBe(true)
    expect(wb.canRedo).toBe(false)
  })

  it('retains non-undoable changes when undoing a later cell edit', () => {
    wb.withoutHistory(() => wb.setSheetProp(wb.sheets[0].id, 'zoom', 1.5), 'system')
    edit('1')
    wb.undo()
    expect(dirty()).toBe(true)
    useDoc.getState().markSaved('Book.xlsx')
    edit('2')
    wb.undo()
    expect(dirty()).toBe(false)
  })

  it('does not dirty a saved document for rolled-back edits', () => {
    expect(() => wb.transact('Failed edit', () => { edit('1'); throw new Error('cancel') })).toThrow('cancel')
    expect(dirty()).toBe(false)
  })

  it('captures the imported state, and detaches the previous workbook', () => {
    const old = wb
    wb = new Workbook()
    wb.withoutHistory(() => edit('42'))
    wb.clearHistory()
    useDoc.getState().setWorkbook(wb, 'Opened.xlsx')
    expect(dirty()).toBe(false)
    cmd.setCellInput(old, old.sheets[0].id, 0, 0, 'ignored')
    expect(dirty()).toBe(false)
    edit('43')
    wb.undo()
    expect(dirty()).toBe(false)
  })

  it('survives history truncation and clearHistory', () => {
    wb.maxHistory = 2
    edit('1')
    useDoc.getState().markSaved('Book.xlsx')
    edit('2')
    edit('3')
    wb.undo()
    wb.undo()
    expect(dirty()).toBe(false)
    wb.clearHistory()
    edit('4')
    wb.undo()
    expect(dirty()).toBe(false)
  })
})
