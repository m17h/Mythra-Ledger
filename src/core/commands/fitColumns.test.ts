import { describe, expect, it } from 'vitest'
import { book } from '../engine/testutil'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { importXlsxFast } from '../io/fastImport'
import { exportLeanPackage } from '../io/save/prepare'
import { parseRange } from '../model/address'
import { fitNumberColumns } from './fitColumns'
import * as cmd from './index'

const width = (text: string) => text.length * 7 + 5
const typed = (cells: Parameters<typeof book>[0], prepare: (wb: ReturnType<typeof book>['wb'], id: string) => void = () => {}) => {
  const { wb } = book(), s = wb.sheets[0]
  prepare(wb, s.id)
  wb.transact('Typing', () => { for (const [a, v] of Object.entries(cells ?? {})) { const at = parseRange(a)!.start; cmd.setCellInput(wb, s.id, at.row, at.col, String(v)) } })
  fitNumberColumns(wb, s.id, [parseRange('A1:H9')!], width)
  return { wb, s, w: (c: number) => s.colWidths.get(c) }
}

describe('columns grow for numbers typed into them', () => {
  it('for dates, amounts and long whole numbers, but not for text or decimals', () => {
    const { w } = typed({ A1: '12/24/2026', B1: '$1,234,567.89', C1: '12345678901', D1: 'a long text that runs over', E1: '3.14159265358979', F1: '=1234567890*10', G1: '1234' })
    expect([0, 1, 2, 3, 4, 5, 6].map(w)).toEqual([75, 96, 82, undefined, undefined, 82, undefined])
  })
  it('in the same undo step, and again for a longer one', () => {
    const { wb, s, w } = typed({ A1: '12/24/2026' })
    cmd.setCellInput(wb, s.id, 1, 0, '$1,234,567.89')
    fitNumberColumns(wb, s.id, [parseRange('A2')!], width)
    expect(w(0)).toBe(96)
    wb.undo()
    expect([w(0), s.getValue(1, 0)]).toEqual([75, null])
    wb.undo()
    expect([w(0), s.getValue(0, 0), s.bestFit.size, wb.canUndo]).toEqual([undefined, null, 0, false])
    wb.redo()
    expect([w(0), s.bestFit.has(0)]).toEqual([75, true])
  })
  it('not when the width was set by hand, the text shrinks, or the sheet does not allow it', () => {
    expect(typed({ A1: '12/24/2026' }, (wb, id) => cmd.setColWidths(wb, id, 0, 0, 30)).w(0)).toBe(30)
    expect(typed({ A1: '12/24/2026' }, (wb, id) => cmd.formatRange(wb, id, parseRange('A1')!, { alignment: { shrinkToFit: true } })).w(0)).toBeUndefined()
    const { wb, s, w } = typed({ A1: '12/24/2026' })
    cmd.setColWidths(wb, s.id, 0, 0, 40)
    cmd.setCellInput(wb, s.id, 1, 0, '$1,234,567.89')
    fitNumberColumns(wb, s.id, [parseRange('A2')!], width)
    expect(w(0)).toBe(40)
  })
  it('and files say which widths may grow', async () => {
    const { wb, s } = typed({ A1: '12/24/2026', C1: '12345678901' })
    cmd.setColWidths(wb, s.id, 1, 1, 82)
    const copy = cmd.duplicateSheet(wb, s.id)
    cmd.insertCols(wb, copy.id, 0, 1)
    expect([...copy.bestFit].sort()).toEqual([0, 1, 3])
    const lean = await exportLeanPackage(wb)
    expect(new TextDecoder().decode((lean.find((p) => p.name === 'xl/worksheets/sheet1.xml')!.data as Uint8Array[])[0])).toMatch(/<col min="1" max="1" width="10.7\d*" bestFit="1" customWidth="1"\/><col min="2" max="2" width="11.7\d*" customWidth="1"\/>/)
    const bytes = await exportXlsx(wb)
    for (const read of [importXlsx, (b: Uint8Array) => importXlsxFast(b)]) {
      const next = await read(bytes)
      expect(next.sheets.map((x) => [...x.bestFit])).toEqual([[0, 2], [0, 1, 3]])
      expect(next.sheets[0].colWidths.get(1)).toBe(82)
    }
  })
})
