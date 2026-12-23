import { beforeEach, describe, expect, it } from 'vitest'
import { book } from '../engine/testutil'
import { parseRange, type RangeAddress } from '../model/address'
import type { Workbook } from '../model/workbook'
import { PART_OF_PIVOT } from './pivotGuard'
import * as cmd from './index'
import * as fill from './fill'

/** Every command that changes cell contents, aimed at part of a PivotTable report. */
let wb: Workbook, sid: string, out: RangeAddress
const R = (a: string) => parseRange(a)!
const cells = () => JSON.stringify([...wb.getSheet(sid)!.cellsInRange(R('A1:Z60'))].map(([a, c]) => [a.row, a.col, c.value, c.formula]))
const part = (): RangeAddress => ({ start: { row: out.start.row + 1, col: out.start.col }, end: { row: out.start.row + 2, col: out.start.col + 1 } })

beforeEach(() => {
  const b = book({ A1: 'Region', B1: 'Qty', A2: 'East', B2: 1, A3: 'West', B3: 2, A4: 'North', B4: 3, A5: 'South', B5: 4, H1: 7, H2: 9 })
  wb = b.wb
  sid = wb.sheets[0].id
  const { pivot } = cmd.createPivot(wb, { source: { sheetId: sid, range: R('A1:B5') }, sheetId: sid, location: { row: 2, col: 3 }, rows: [{ field: 'Region' }], values: [{ field: 'Qty', agg: 'sum' }], style: 'PivotStyleLight16' } as cmd.CreatePivotInput)
  out = cmd.findPivot(wb, pivot.id)!.pivot.output!
})

const attempts: Record<string, () => void> = {
  'sort of the report': () => cmd.sortRange(wb, sid, out, [{ col: out.start.col, descending: true }], true),
  'sort of a block that covers it': () => cmd.sortRange(wb, sid, R('D1:G20'), [{ col: 4, descending: true }]),
  'sort from left to right': () => cmd.sortRange(wb, sid, out, [{ col: out.start.row + 1, descending: true }], false, { leftToRight: true }),
  'drag-fill into it': () => fill.autoFill(wb, sid, R('D1:E1'), R('D1:E4')),
  'drag-fill that clears part of it': () => fill.autoFill(wb, sid, { ...out, end: { ...out.end } }, { start: out.start, end: { row: out.end.row - 1, col: out.end.col } }),
  'fill down': () => fill.fillDown(wb, sid, part()),
  'fill right': () => fill.fillRight(wb, sid, part()),
  'fill the selection': () => fill.fillSelectionInput(wb, sid, [part()], part().start, '5'),
  'paste': () => cmd.pasteSpecial(wb, sid, part(), cmd.copyRanges(wb, sid, [R('H1:H2')])),
  'paste with an operation': () => cmd.pasteSpecial(wb, sid, part(), cmd.copyRanges(wb, sid, [R('H1')]), { operation: 'multiply' }),
  'paste link': () => cmd.pasteLink(wb, sid, part(), cmd.copyRanges(wb, sid, [R('H1:H2')])),
  'subtotals': () => cmd.addSubtotals(wb, sid, out, { groupBy: out.start.col, fn: 'sum', columns: [out.start.col + 1] }),
  'advanced filter copied over it': () => cmd.advancedFilter(wb, sid, { range: R('A1:B5'), copyTo: { sheetId: sid, range: R('E1') } }),
  'clearing part of it': () => cmd.clearRange(wb, sid, part(), 'contents')
}

describe('part of a PivotTable report cannot be changed', () => {
  for (const [name, run] of Object.entries(attempts))
    it(name, () => {
      const before = cells()
      expect(run).toThrow(PART_OF_PIVOT)
      expect(cells()).toBe(before)
    })

  it('a whole report can be cleared, and its PivotTable goes with it', () => {
    cmd.advancedFilter(wb, sid, { range: R('A1:B5'), copyTo: { sheetId: sid, range: R('D1') } })
    expect(wb.sheets[0].props.pivots ?? []).toHaveLength(0)
    expect(wb.sheets[0].getValue(1, 3)).toBe('East')
    wb.undo()
    expect(wb.sheets[0].props.pivots).toHaveLength(1)
  })

  it('content beside a report still can', () => {
    cmd.sortRange(wb, sid, R('A2:B5'), [{ col: 1, descending: true }])
    expect(wb.sheets[0].getValue(1, 0)).toBe('South')
    fill.autoFill(wb, sid, R('H1:H2'), R('H1:H4'))
    expect(wb.sheets[0].getValue(3, 7)).toBe(13)
  })
})
