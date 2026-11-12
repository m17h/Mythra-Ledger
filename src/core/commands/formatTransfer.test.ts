import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { parseRange } from '../model/address'
import * as cmd from '.'
import { autoFill } from './fill'

const R = (a: string) => parseRange(a)!

/** Row 3 is bold (a row style); A1 holds an unformatted value. */
function book() {
  const wb = new Workbook()
  const s = wb.sheets[0]
  const bold = wb.styles.intern({ font: { bold: true } })
  cmd.setCellInput(wb, s.id, 0, 0, 'plain')
  wb.setRowStyle(s.id, 2, bold)
  const isBold = (row: number, col: number) => !!wb.styles.get(s.styleIdAt(row, col)).font?.bold
  return { wb, s, bold, isBold }
}

describe('transferring formats owns the effective style at the destination', () => {
  it('copy-filling an unformatted cell into a bold row does not make it bold', () => {
    const { wb, s, isBold } = book()
    autoFill(wb, s.id, R('A1'), R('A1:A4'), { mode: 'copy' })
    expect(s.getValue(2, 0)).toBe('plain')
    expect(isBold(2, 0)).toBe(false)
    expect(wb.styles.isExplicitDefault(s.cells.styleIdOf(2, 0))).toBe(true)
    expect(s.cells.styleIdOf(1, 0)).toBeUndefined() // no line style there: nothing to override
  })

  it('pasting (all, formats, values+formats) and cutting do the same', () => {
    for (const mode of ['all', 'formats', 'valuesAndFormats'] as const) {
      const { wb, s, isBold } = book()
      cmd.setCellInput(wb, s.id, 2, 1, 'was bold')
      cmd.pasteRange(wb, s.id, R('B3'), cmd.snapshotRange(wb, s.id, R('A1')), mode)
      expect(isBold(2, 1)).toBe(false)
    }
    const { wb, s, isBold } = book()
    cmd.moveRange(wb, s.id, R('A1'), s.id, { row: 2, col: 3 })
    expect(s.getValue(2, 3)).toBe('plain')
    expect(isBold(2, 3)).toBe(false)
  })

  it('a cell formatted only by its row pastes with that format elsewhere', () => {
    const { wb, s, isBold } = book()
    wb.setCell(s.id, 2, 0, { value: 'in bold row' }) // no own style: bold through row 3
    expect(isBold(2, 0)).toBe(true)
    cmd.pasteRange(wb, s.id, R('E10'), cmd.snapshotRange(wb, s.id, R('A3')))
    expect(isBold(9, 4)).toBe(true)
    cmd.moveRange(wb, s.id, R('A3'), s.id, { row: 20, col: 0 })
    expect(isBold(20, 0)).toBe(true)
  })
})
