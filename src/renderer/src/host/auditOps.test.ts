/** The auditing, selection, sort and paste operations, run locally and through the DocumentHost. */
import { describe, expect, it } from 'vitest'
import * as cmd from '@core/commands'
import { createEngine } from '@core/engine'
import { parseAddress, parseRange, formatRange, type RangeAddress } from '@core/model/address'
import { Workbook } from '@core/model/workbook'
import { applyAutoFilter } from '@core/commands/filter'
import { DOC_OPS, DOC_QUERIES, type OpContext } from './docOps'
import type { ListSetup } from './auditOps'

const R = (a: string) => parseRange(a)!
const A = (a: string) => parseAddress(a)!

function doc(rows: (string | number | null)[][]) {
  const wb = new Workbook()
  createEngine(wb)
  const sheet = wb.sheets[0]
  cmd.setRangeInputs(wb, sheet.id, { row: 0, col: 0 }, rows)
  const at = (a: string): OpContext => ({ wb, sheet, sheetId: sheet.id, selection: { active: R(a).start, ranges: [R(a)] } })
  return { wb, sheet, at }
}
const col = (s: OpContext['sheet'], c: number, n: number) => Array.from({ length: n }, (_, r) => s.getValue(r, c))
const rules = cmd.DEFAULT_ERROR_RULES

describe('auditing operations', () => {
  it('lists, explains, fixes and ignores errors', () => {
    const { wb, sheet, at } = doc([["'12"], ['=1/0']])
    const first = DOC_QUERIES.nextError(at('A1'), { from: null, rules }) as { check: string; title: string; fixes: { fix: string }[]; content: string }
    expect([first.check, first.content, first.fixes.map((f) => f.fix)]).toEqual(['numberStoredAsText', expect.stringContaining('12'), ['convert']])
    DOC_OPS.fixError.run(at('A1'), { ranges: [R('A1')], fix: first.fixes[0].fix })
    expect(sheet.getValue(0, 0)).toBe(12)
    expect(DOC_QUERIES.errorMarks(at('A1'), { sheetId: sheet.id, ranges: [R('A1:C9')], rules })).toEqual([{ row: 1, col: 0, check: 'evalError' }])
    DOC_OPS.ignoreError.run(at('A2'), { ranges: [R('A2')], check: 'evalError' })
    expect(DOC_QUERIES.nextError(at('A1'), { from: null, rules })).toBeNull()
    DOC_OPS.resetIgnoredErrors.run(at('A1'), undefined)
    expect(DOC_QUERIES.nextError(at('A1'), { from: null, rules })).toMatchObject({ row: 1, col: 0 })
    expect(wb.undoLabel).toBeTruthy()
  })
  it('sorts and filters by the selected cell', () => {
    const { wb, sheet, at } = doc([['h', 'v'], ['a', 1], ['b', 2], ['c', 3]])
    cmd.formatRange(wb, sheet.id, R('A4'), { fill: { color: '#FF0000' } })
    DOC_OPS.sortBySelected.run(at('A4'), 'cellColor')
    expect(col(sheet, 0, 4)).toEqual(['h', 'c', 'a', 'b'])
    const s = DOC_QUERIES.listSetup(at('B3'), undefined) as ListSetup
    expect([formatRange(s.region!), s.header, s.keys]).toEqual(['A1:B4', true, [{ col: 0, by: 'cellColor', color: '#FF0000' }]])
    expect(DOC_QUERIES.sortLooks(at('A1'), { range: R('A1:B4'), col: 0, header: true })).toMatchObject({ fills: ['#FF0000', null] })
    DOC_OPS.filterBySelected.run(at('A2'), 'cell')
    expect([...sheet.hiddenRows].sort()).toEqual([2, 3])
    expect(DOC_OPS.filterBySelected.run(at('A2'), 'icon')).toMatchObject({ message: expect.stringContaining('no icon') })
    DOC_OPS.filterBySelected.run(at('B2'), 'value')
    expect(Object.keys(sheet.props.autoFilter!.columns)).toEqual(['0', '1'])
  })
  it('clears and reapplies an advanced filter with the usual commands', () => {
    const { sheet, at } = doc([['n', null, 'n'], [1, null, '>1'], [2], [3]])
    const r = DOC_OPS.advancedFilter.run(at('A1'), { range: R('A1:A4'), criteria: { range: R('C1:C2') } })
    expect(r).toMatchObject({ value: { found: 2, total: 3 } })
    cmd.setCellInput(at('A1').wb, sheet.id, 1, 0, '9')
    DOC_OPS.reapplyFilter.run(at('A1'), undefined)
    expect(sheet.hiddenRows.size).toBe(0)
    DOC_OPS.clearFilter.run(at('A1'), undefined)
    expect(sheet.props.advancedFilter).toBeUndefined()
  })
  it('pastes with an operation, as a link, and skips filtered rows', () => {
    const { wb, sheet, at } = doc([['h'], [1], [2], [3]])
    applyAutoFilter(wb, sheet.id, { range: R('A1:A4'), columns: { 0: { values: ['1', '3'] } } })
    const data = cmd.copyRanges(wb, sheet.id, [R('A2:A4')])
    const paste = (dest: string, o: object) => DOC_OPS.pasteClip.run(at('A1'), { data, dest: R(dest), ...o }) as { value: RangeAddress }
    expect(formatRange(paste('C10', {}).value)).toBe('C10:C11')
    paste('C10', { what: 'values', operation: 'multiply' })
    expect([sheet.getValue(9, 2), sheet.getValue(10, 2)]).toEqual([1, 9])
    expect(wb.undoLabel).toBe('Paste Special')
    paste('E10', { link: true })
    expect(sheet.getCell(10, 4)?.formula).toBe('A4')
    expect(A('A4').row).toBe(3)
  })
  it('steps through a formula and traces it', () => {
    const { sheet, at } = doc([[2], ['=A1*3']])
    let s = DOC_QUERIES.evalStart(at('A2'), A('A2')) as cmd.EvalState
    s = structuredClone(DOC_QUERIES.evalNext(at('A2'), structuredClone(s)) as cmd.EvalState)
    s = DOC_QUERIES.evalNext(at('A2'), s) as cmd.EvalState
    expect(s.frames[0]).toMatchObject({ next: null, result: '6' })
    const [t] = DOC_QUERIES.trace(at('A2'), [{ sheetId: sheet.id, ...A('A2'), kind: 'precedents', levels: 1 }]) as cmd.TraceResult[]
    expect(t.arrows).toHaveLength(1)
  })
})
