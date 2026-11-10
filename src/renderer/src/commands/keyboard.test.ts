import { beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import * as cmd from '@core/commands'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { commitEdit } from '../editing/session'
import { editorKeyDown, gridKeyDown } from './keyboard'
import { selectCell } from './nav'
import { registerActions } from './actions'

registerActions()

function key(key: string): void {
  gridKeyDown({ key, ctrlKey: false, metaKey: false, shiftKey: false, altKey: false, preventDefault() {} } as KeyboardEvent)
}

describe('Backspace replacement editing', () => {
  let wb: Workbook
  beforeEach(() => {
    wb = new Workbook()
    useDoc.getState().setWorkbook(wb)
    useUi.setState({ editing: null, dialog: null, clip: null })
    cmd.setCellInput(wb, wb.sheets[0].id, 0, 0, '123')
    wb.clearHistory()
    selectCell({ row: 0, col: 0 })
  })

  it('keeps the original value and history intact when cancelled', () => {
    key('Backspace')
    expect(useUi.getState().editing?.text).toBe('')
    expect(wb.sheets[0].getValue(0, 0)).toBe(123)
    editorKeyDown({ key: 'Escape', ctrlKey: false, metaKey: false, shiftKey: false, altKey: false } as KeyboardEvent,
      'cell', { open: false, move() {}, accept: () => false, close() {} }, () => ({ start: 0, end: 0 }))
    expect(useUi.getState().editing).toBeNull()
    expect(wb.sheets[0].getValue(0, 0)).toBe(123)
    expect(wb.canUndo).toBe(false)
  })

  it('commits replacement text in a single undo step', async () => {
    key('Backspace')
    useUi.getState().patchEditing({ text: '456' })
    await commitEdit(null)
    expect(wb.sheets[0].getValue(0, 0)).toBe(456)
    wb.undo()
    expect(wb.sheets[0].getValue(0, 0)).toBe(123)
    expect(wb.canUndo).toBe(false)
  })

  it('can commit a blank and undo it', async () => {
    key('Backspace')
    await commitEdit(null)
    expect(wb.sheets[0].getValue(0, 0)).toBeNull()
    wb.undo()
    expect(wb.sheets[0].getValue(0, 0)).toBe(123)
  })

  it('does not delete a locked cell when editing is refused', () => {
    cmd.setSheetProps(wb, wb.sheets[0].id, { protection: { enabled: true } })
    wb.clearHistory()
    key('Backspace')
    expect(useUi.getState().editing).toBeNull()
    expect(useUi.getState().dialog?.type).toBe('message')
    expect(wb.sheets[0].getValue(0, 0)).toBe(123)
    expect(wb.canUndo).toBe(false)
  })
})
