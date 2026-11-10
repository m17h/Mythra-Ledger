import { beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { parseRange } from '@core/model/address'
import * as cmd from '@core/commands'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { selectRange } from '../commands/nav'
import { copySelection, pasteClipboard, pasteExternal, pasteInternal } from './clipboard'

const R = (s: string) => parseRange(s)!
const key = (row: number, col: number) => row * 16384 + col

function fresh(): Workbook {
  const wb = new Workbook()
  useDoc.getState().setWorkbook(wb)
  useUi.setState({ editing: null, dialog: null, clip: null })
  return wb
}

describe('UI clipboard carries notes and hyperlinks (headless)', () => {
  let wb: Workbook
  beforeEach(() => {
    wb = fresh()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['a', 'b']])
    wb.transact('notes', () => {
      wb.setComment(s.id, 0, 0, { text: 'note' })
      wb.setHyperlink(s.id, 0, 1, { target: '#Sheet1!Z1' })
    })
  })

  it('copy then paste (all) brings notes and links; one undo step removes them', async () => {
    const s = wb.sheets[0]
    selectRange(R('A1:B1'))
    await copySelection(false)
    selectRange(R('A3'))
    await pasteClipboard() // no system clipboard access in tests -> in-app clipboard
    expect(s.getValue(2, 0)).toBe('a')
    expect(s.comments.get(key(2, 0))?.text).toBe('note')
    expect(s.hyperlinks.get(key(2, 1))?.target).toBe('#Sheet1!Z1')
    expect(wb.undoLabel).toBe('Paste')
    wb.undo()
    expect(s.comments.has(key(2, 0))).toBe(false)
    expect(s.hyperlinks.has(key(2, 1))).toBe(false)
    // Copy (not cut) keeps the source notes.
    expect(s.comments.get(0)?.text).toBe('note')
  })

  it('paste values does not copy notes; skip-blanks paste still copies the notes of non-blank cells', async () => {
    const s = wb.sheets[0]
    selectRange(R('A1:B1'))
    await copySelection(false)
    selectRange(R('A5'))
    pasteInternal({ mode: 'values' })
    expect(s.getValue(4, 0)).toBe('a')
    expect(s.comments.has(key(4, 0))).toBe(false)
    selectRange(R('A7'))
    pasteInternal({ skipBlanks: true })
    expect(s.comments.get(key(6, 0))?.text).toBe('note')
    expect(s.hyperlinks.get(key(6, 1))?.target).toBe('#Sheet1!Z1')
  })

  it('external (system clipboard) text paste still works', () => {
    const s = wb.sheets[0]
    selectRange(R('D1'))
    pasteExternal('1\t2\nx\t=D1+E1', '')
    expect(s.getValue(0, 3)).toBe(1)
    expect(s.getValue(0, 4)).toBe(2)
    expect(s.getValue(1, 3)).toBe('x')
    expect(s.getCell(1, 4)?.formula).toBe('D1+E1')
    expect(s.comments.size).toBe(1)
  })
})
