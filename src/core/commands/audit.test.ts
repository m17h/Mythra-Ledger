import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import { evaluateNext, evaluateStart, evaluateStepIn, evaluateStepOut, framePieces, type EvalState } from './evaluateSteps'
import { errorMarks, ErrorChecker, fixErrors, ignoreErrors, nextError, resetIgnoredErrors, type ErrorRules } from './errorCheck'
import { circularCells, traceArrows, traceError } from './trace'
import { createEngine } from '../engine'
import { formatAddress, formatRange, parseAddress, parseRange } from '../model/address'
import { Workbook } from '../model/workbook'

const R = (a: string) => parseRange(a)!
const A = (a: string) => parseAddress(a)!

function book(cells: Record<string, string | number>) {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  for (const [a, v] of Object.entries(cells)) cmd.setCellInput(wb, s.id, A(a).row, A(a).col, String(v))
  return { wb, s }
}
const text = (t: string) => "'" + t
const checks = (cells: Record<string, string | number>, rules?: ErrorRules) => {
  const { wb, s } = book(cells)
  return Object.fromEntries(errorMarks(wb, s, [R('A1:H20')], rules).map((m) => [formatAddress(m), m.check]))
}

describe('error indicators as the installed Excel reports them', () => {
  it('numbers and dates kept as text', () => {
    expect(checks({ A1: text('123'), A2: text('1,234'), A3: text('12%'), A4: text('$5'), A5: text('abc'), A6: text('1/2/24'), A7: text('1/2/2024'), A8: text(' 12 '), A9: text('1e5'), A10: text('12:30'), A11: text('-4.5'), A12: text('(5)'), A13: text('1/2/24 10:00'), A14: text('2-Jan-24'), A15: text('TRUE'), A16: text('5-') }))
      .toEqual({ A1: 'numberStoredAsText', A2: 'numberStoredAsText', A3: 'numberStoredAsText', A4: 'numberStoredAsText', A6: 'twoDigitTextYear', A8: 'numberStoredAsText', A9: 'numberStoredAsText', A11: 'numberStoredAsText', A12: 'numberStoredAsText', A14: 'twoDigitTextYear' })
  })
  it('a formula that differs from the equal ones on both sides', () => {
    expect(checks({ A1: '=E1*2', A2: '=E2*2', A3: '=E3*3', A4: '=E4*2', A5: '=E5*2' })).toEqual({ A3: 'formula' })
    expect(checks({ A1: '=E1*2', A2: '=E2*2', A3: '=E3*3' })).toEqual({})
    expect(checks({ A1: '=A9*2', B1: '=B9*3', C1: '=C9*2', B2: '=B10*3' })).toEqual({ B1: 'formula' })
    expect(checks({ B1: '=B9*2', B2: '=B10*3', B3: '=B11*2', A2: '=A10*3', C2: '=C10*3' })).toEqual({ B2: 'formula' })
    expect(checks({ A1: '=sum(D1:E1)', A2: '=SUM( D2:E2 )', A3: '=SUM(D3:E3)' })).toEqual({})
  })
  it('a range with more numbers next to it', () => {
    const col = { A1: 1, A2: 2, A3: 3, A4: 4 }
    const flagged = (f: string, cells: Record<string, string | number> = col) => 'D9' in checks({ ...cells, D9: f })
    expect(flagged('=SUM(A1:A3)')).toBe(true)
    expect(flagged('=SUM(A2:A4)*2')).toBe(true)
    expect(flagged('=IF(SUM(A1:A3)>1,1,2)')).toBe(true)
    expect(flagged('=SUM(A1:A4)')).toBe(false)
    expect(flagged('=SUM($A$1:$A$3)')).toBe(false)
    expect(flagged('=SUM(A$1:A3)')).toBe(true)
    expect(flagged('=SUM($A1:$A3)')).toBe(true)
    expect(flagged('=SUM(A1:A3,A4)')).toBe(false)
    expect(flagged('=SUM(A1:A2)+SUM(A3:A4)')).toBe(false)
    expect(flagged('=SUM(A1)')).toBe(false)
    expect(flagged('=SUM(A1:B2)', { ...col, B1: 1, B2: 2, B3: 3 })).toBe(false)
    expect(flagged('=SUM(A2:A3)', { A1: '=1+1', A2: 2, A3: 3 })).toBe(false)
    expect(flagged('=SUM(A2:A3)', { A1: 'TRUE', A2: 2, A3: 3 })).toBe(false)
    expect(flagged('=SUM(A1:C1)', { A1: 1, B1: 2, C1: 3, D1: 4 })).toBe(true)
  })
  it('error values, except where the formula asks for #N/A', () => {
    expect(checks({ A1: '=1/0', A2: '#N/A', A3: '=A1', A4: '=NA()', A5: '=MATCH(3,B1:B2,0)' })).toEqual({ A1: 'evalError', A3: 'evalError', A5: 'evalError' })
  })
  it('references to empty cells only when switched on; unlocked formulas', () => {
    const cells = { A1: '=Z1', A2: '=SUM(B3:B4)', A3: '=B3+1', B3: 1 }
    expect(checks(cells)).toEqual({})
    expect(checks(cells, { emptyCellReference: true })).toEqual({ A1: 'emptyCellReference', A2: 'emptyCellReference' })
    const { wb, s } = book({ A1: '=1', A2: 4 })
    cmd.formatRange(wb, s.id, R('A1:A2'), { protection: { locked: false } })
    expect(errorMarks(wb, s, [R('A1:A2')]).map((m) => [m.row, m.check])).toEqual([[0, 'unlockedFormula']])
  })
  it('exceptions in a calculated column, and restoring them', () => {
    const { wb, s } = book({ A1: 'a', B1: 'b', A2: 1, A3: 2, A4: 3 })
    const id = cmd.createTable(wb, s.id, R('A1:B4'))
    cmd.setCalculatedColumn(wb, id, 1, 'A2*2')
    cmd.setCellInput(wb, s.id, 2, 1, '9')
    expect(errorMarks(wb, s, [R('A1:B4')])).toEqual([{ row: 2, col: 1, check: 'calculatedColumn' }])
    expect(fixErrors(wb, s.id, [R('B3')], 'restoreColumn')).toBe(1)
    expect([s.getCell(2, 1)?.formula, s.getValue(2, 1)]).toEqual(['A3*2', 4])
  })
  it('ignoring is kept per cell, follows row edits, and undoes', () => {
    const { wb, s } = book({ A2: text('1'), A3: text('2') })
    const marks = () => errorMarks(wb, s, [R('A1:A9')]).map((m) => m.row)
    ignoreErrors(wb, s.id, [R('A2')], 'numberStoredAsText')
    expect(marks()).toEqual([2])
    cmd.insertRows(wb, s.id, 0, 2)
    expect([marks(), formatRange(s.props.ignoredErrors![0].ranges[0])]).toEqual([[4], 'A4'])
    expect(cmd.duplicateSheet(wb, s.id).props.ignoredErrors).toEqual(s.props.ignoredErrors)
    cmd.deleteRows(wb, s.id, 3, 1)
    expect(s.props.ignoredErrors).toBeUndefined()
    wb.undo(); wb.undo(); wb.undo()
    expect(marks()).toEqual([2])
    resetIgnoredErrors(wb)
    expect(marks()).toEqual([1, 2])
    wb.undo(); wb.undo()
    expect(s.props.ignoredErrors).toBeUndefined()
  })
  it('fixes: number, year, adjacent cells, copy from above', () => {
    const { wb, s } = book({ A1: text('12%'), A2: text('1/2/24'), C1: 1, C2: 2, C3: 3, C4: 4, D1: '=SUM(C1:C2)*SUM($C1:C3)', F1: '=E1*2', F2: '=E2', F3: '=E3*2' })
    cmd.formatRange(wb, s.id, R('A1:A2'), { numberFormat: '@' })
    fixErrors(wb, s.id, [R('A1:A9')], 'convert')
    fixErrors(wb, s.id, [R('A2')], 'year1900')
    expect([s.getValue(0, 0), typeof s.getValue(1, 0), new ErrorChecker(wb, s).check(1, 0)]).toEqual([0.12, 'number', null])
    fixErrors(wb, s.id, [R('D1')], 'includeCells')
    expect(s.getCell(0, 3)?.formula).toBe('SUM(C1:C2)*SUM($C1:C4)')
    fixErrors(wb, s.id, [R('F2')], 'copyAbove')
    expect(s.getCell(1, 5)?.formula).toBe('E2*2')
  })
  it('next and previous go round the sheet row by row', () => {
    const { wb, s } = book({ B1: '=1/0', A2: text('5'), A3: '=1/0' })
    expect(nextError(wb, s, null)).toMatchObject({ row: 0, col: 1 })
    expect(nextError(wb, s, A('B1'))).toMatchObject({ row: 1, col: 0, check: 'numberStoredAsText' })
    expect(nextError(wb, s, A('A3'))).toMatchObject({ row: 0 })
    expect(nextError(wb, s, A('B1'), undefined, true)).toMatchObject({ row: 2 })
  })
})

describe('tracing', () => {
  it('levels, errors, other sheets', () => {
    const { wb, s } = book({ A1: 1, B1: '=A1/0', C1: '=B1+A1', D1: '=SUM(A1:C1)' })
    const o = cmd.addSheet(wb, 'Two')
    cmd.setCellInput(wb, o.id, 0, 0, '=Sheet1!C1')
    const show = (r: ReturnType<typeof traceArrows>) => r.arrows.map((a) => `${wb.getSheet(a.from.sheetId)!.name}!${formatRange(a.from.range)}>${wb.getSheet(a.to.sheetId)!.name}!${formatAddress(a.to)}${a.error ? '!' : ''}${a.level}`)
    expect(show(traceArrows(wb, s.id, A('C1'), 'precedents'))).toEqual(['Sheet1!B1>Sheet1!C1!1', 'Sheet1!A1>Sheet1!C11'])
    const two = traceArrows(wb, s.id, A('C1'), 'precedents', 5)
    expect([two.levels, show(two)[2]]).toEqual([2, 'Sheet1!A1>Sheet1!B12'])
    expect(show(traceArrows(wb, s.id, A('C1'), 'dependents')).sort()).toEqual(['Sheet1!C1>Sheet1!D1!1', 'Sheet1!C1>Two!A1!1'])
    expect(traceArrows(wb, s.id, A('F9'), 'precedents')).toEqual({ arrows: [], levels: 0, more: false })
    expect(traceError(wb, s.id, A('D1')).map((a) => `${formatRange(a.from.range)}>${formatAddress(a.to)}`)).toEqual(['B1>D1', 'A1>B1'])
  })
  it('circular references, sheet at hand first', () => {
    const { wb, s } = book({ B2: '=C2', C2: '=B2' })
    const o = cmd.addSheet(wb, 'Two')
    cmd.setCellInput(wb, o.id, 0, 0, '=A1+1')
    expect(circularCells(wb, s.id).map((c) => formatAddress(c))).toEqual(['B2', 'C2', 'A1'])
    expect(circularCells(wb, o.id).map((c) => formatAddress(c))).toEqual(['A1', 'B2', 'C2'])
    wb.setWorkbookProps({ ...wb.props, iterativeCalc: { enabled: true, maxIterations: 10, maxChange: 0.001 } })
    expect(circularCells(wb)).toEqual([])
  })
})

describe('Evaluate Formula', () => {
  const run = (cells: Record<string, string | number>, at: string, prepare?: (wb: Workbook) => void) => {
    const { wb, s } = book(cells)
    prepare?.(wb)
    const seen: string[] = []
    let st = evaluateStart(wb, s.id, A(at).row, A(at).col)!
    const show = (x: EvalState) => framePieces(x.frames[x.frames.length - 1]).map((p) => (p.kind === 'next' ? `_${p.text}_` : p.text)).join('')
    seen.push(show(st))
    for (let i = 0; i < 30 && st.frames[0].next; i++) seen.push(show((st = evaluateNext(wb, st))))
    return seen
  }
  it('goes from the inside out, left to right', () => {
    expect(run({ A1: 2, B1: 3, C1: '=(A1+B1)*2-SUM(A1:B1)' }, 'C1')).toEqual(['(_A1_+B1)*2-SUM(A1:B1)', '(2+_B1_)*2-SUM(A1:B1)', '_(2+3)_*2-SUM(A1:B1)', '_5*2_-SUM(A1:B1)', '10-_SUM(A1:B1)_', '_10-5_', '5'])
  })
  it('only the branch taken, text, names and errors', () => {
    const steps = run({ A1: 5, B1: '=IF(A1>Limit,"big "&A1,1/0)' }, 'B1', (wb) => wb.setNames([{ name: 'Limit', formula: '3' }]))
    expect(steps).toEqual(['IF(_A1_>Limit,"big "&A1,1/0)', 'IF(5>_Limit_,"big "&A1,1/0)', 'IF(_5>3_,"big "&A1,1/0)', 'IF(TRUE,"big "&_A1_,1/0)', 'IF(TRUE,_"big "&5_,1/0)', '_IF(TRUE,"big 5",1/0)_', '"big 5"'])
    expect(run({ A1: '=IFERROR(1/0,"x")' }, 'A1')).toEqual(['IFERROR(_1/0_,"x")', '_IFERROR(#DIV/0!,"x")_', '"x"'])
  })
  it('blank cells do not change the outcome; arrays show their items', () => {
    expect(run({ A1: '=Z1&"x"' }, 'A1').at(-1)).toBe('"x"')
    expect(run({ A1: 1, A2: 2, B1: '=SUM(A1:A2*2)' }, 'B1')).toEqual(['SUM(_A1:A2_*2)', 'SUM(_{1;2}*2_)', '_SUM({2;4})_', '6'])
    expect(run({ A1: '=LET(x,2,x*3)' }, 'A1')).toEqual(['_LET(x,2,x*3)_', '6'])
  })
  it('steps into a referenced cell and back out with its value', () => {
    const { wb, s } = book({ A1: 4, B1: '=A1*2', C1: '=B1+1' })
    let st = evaluateStart(wb, s.id, 0, 2)!
    expect(st.frames[0].next?.stepInto).toBe(true)
    st = evaluateStepIn(wb, st)
    expect([st.frames.length, st.frames[1].reference, st.frames[1].formula]).toEqual([2, 'Sheet1!$B$1', 'A1*2'])
    st = evaluateStepIn(wb, st)
    expect([st.frames[2].formula, st.frames[2].result]).toEqual([null, '4'])
    st = evaluateStepOut(wb, evaluateStepOut(wb, st))
    expect(framePieces(st.frames[0]).map((p) => p.text).join('')).toBe('8+1')
    expect(evaluateStart(wb, s.id, 0, 0)).toBeNull()
  })
})
