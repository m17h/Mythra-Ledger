import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import type { SolverModel } from '.'
import { book, type TestBook } from '../engine/testutil'
import { parseAddress, parseRange } from '../model/address'

const A = (a: string) => parseAddress(a)!
const model = (m: Partial<Omit<SolverModel, 'options'>> & { options?: Partial<SolverModel['options']> }): SolverModel => {
  const e = cmd.emptyModel()
  return { ...e, ...m, options: { ...e.options, ...m.options } }
}

/** max 5x+4y; 6x+4y<=24, x+2y<=6, -x+y<=1 (x=3, y=1.5, 21). */
function lp(): { b: TestBook; m: SolverModel } {
  const b = book({ A1: 'x', B1: 0, A2: 'y', B2: 0, A3: 'Total', B3: '=5*B1+4*B2', A4: 'Wood', B4: '=6*B1+4*B2', C4: 24, A5: 'Work', B5: '=B1+2*B2', C5: 6, A6: 'Mix', B6: '=B2-B1', C6: 1 })
  return { b, m: model({ objective: '$B$3', changing: '$B$1:$B$2', constraints: [{ lhs: '$B$4:$B$6', kind: 1, rhs: '$C$4:$C$6' }], options: { engine: 'lp' } }) }
}
const sheetText = (b: TestBook, name: string) => {
  const s = b.wb.getSheetByName(name)!, rows: string[] = []
  for (let r = 0; r < 60; r++) { const row = Array.from({ length: 11 }, (_, c) => { const v = s.getValue(r, c); return v === null ? '' : typeof v === 'object' ? v.code : typeof v === 'number' ? String(Number(v.toPrecision(8))) : String(v) }).join('|').replace(/\|+$/, ''); if (row) rows.push(row) }
  return rows
}

describe('Solver on a workbook', () => {
  it('solves without touching the sheet, keeps the answer in one step', () => {
    const { b, m } = lp()
    const r = cmd.solveNow(b.wb, b.sheetId, m)
    expect(r).toMatchObject({ done: true, code: 0, feasible: true, reports: ['answer', 'sensitivity', 'limits'] })
    expect(r.objective).toMatchObject({ cell: '$B$3', name: 'Total', before: 0 })
    expect(r.objective!.after).toBeCloseTo(21)
    expect(b.get('B3')).toBe(0)
    cmd.finishSolver(b.wb, { keep: true, reports: ['answer', 'sensitivity', 'limits'], scenario: 'Best' })
    expect(b.wb.sheets.map((s) => s.name)).toEqual(['Answer Report 1', 'Sensitivity Report 1', 'Limits Report 1', 'Sheet1'])
    expect(b.get('Sheet1!B1')).toBeCloseTo(3)
    expect(b.wb.getSheet(b.sheetId)!.props.scenarios?.[0].name).toBe('Best')
    b.wb.undo()
    expect(b.wb.sheets.map((s) => s.name)).toEqual(['Sheet1'])
    expect(b.get('B1')).toBe(0)
    b.wb.redo()
    expect(b.get('Sheet1!B3')).toBeCloseTo(21)
  })

  it('writes the reports as Excel does', () => {
    const { b, m } = lp()
    cmd.solveNow(b.wb, b.sheetId, m)
    cmd.finishSolver(b.wb, { keep: false, reports: ['answer', 'sensitivity', 'limits'] })
    expect(b.get('Sheet1!B1')).toBe(0)
    const answer = sheetText(b, 'Answer Report 1')
    expect(answer).toContain('|$B$3|Total|0|21')
    expect(answer).toContain('|$B$1|x|0|3|Contin')
    expect(answer).toContain('|$B$4|Wood|24|$B$4<=$C$4|Binding|0')
    expect(answer).toContain('|$B$6|Mix|-1.5|$B$6<=$C$6|Not Binding|2.5')
    const sens = sheetText(b, 'Sensitivity Report 1')
    expect(sens).toContain('|$B$1|x|3|0|5|1|3')
    expect(sens).toContain('|$B$4|Wood|24|0.75|24|12|6.6666667')
    expect(sens).toContain('|$B$6|Mix|-1.5|0|1|1e+30|2.5')
    const lim = sheetText(b, 'Limits Report 1')
    expect(lim).toContain('|$B$1|x|3||0.5|8.5||3|21')
    expect(lim).toContain('|$B$2|y|1.5||0|15||1.5|21')
  })

  it('int, bin, dif, bounds on cells, value of, names and other sheets', () => {
    const { b, m } = lp()
    const whole = cmd.solveNow(b.wb, b.sheetId, { ...m, constraints: [...m.constraints, { lhs: '$B$1:$B$2', kind: 4 }] })
    expect(whole.objective!.after).toBe(20)
    expect(whole.reports).toEqual(['answer'])
    cmd.cancelSolver(b.wb)
    cmd.defineName(b.wb, { name: 'Goal', formula: 'Sheet1!$B$3' })
    cmd.addSheet(b.wb, 'Limits')
    b.set('Limits!A1', 2)
    const r = cmd.solveNow(b.wb, b.sheetId, { ...m, objective: 'Goal', constraints: [...m.constraints, { lhs: 'B1', kind: 1, rhs: 'Limits!A1' }] })
    expect(r.cells!.map((c) => Number(c.after.toFixed(6)))).toEqual([2, 2])
    const v = cmd.solveNow(b.wb, b.sheetId, { ...m, sense: 'value', target: 13, options: { ...m.options, engine: 'grg' } })
    expect(v.objective!.after).toBeCloseTo(13, 4)
    const t = book({ A1: 1, A2: 2, A3: 3, A4: '=A1*1+A2*5+A3*3' })
    const d = cmd.solveNow(t.wb, t.sheetId, model({ objective: 'A4', changing: 'A1:A3', constraints: [{ lhs: 'A1:A3', kind: 6 }], options: { engine: 'lp' } }))
    expect(d.cells!.map((c) => c.after)).toEqual([1, 3, 2])
    const bin = book({ A1: 0, A2: 0, A3: 0, B1: '=6*A1+10*A2+12*A3', B2: '=A1+2*A2+3*A3' })
    expect(cmd.solveNow(bin.wb, bin.sheetId, model({ objective: 'B1', changing: 'A1:A3', constraints: [{ lhs: 'A1:A3', kind: 5 }, { lhs: 'B2', kind: 1, rhs: '5' }], options: { engine: 'lp', integerTolerance: 0 } })).objective!.after).toBe(22)
  })

  it('says what is wrong', () => {
    const { b, m } = lp()
    const bad = (x: Partial<SolverModel>) => cmd.solverProblem(b.wb, b.sheetId, { ...m, ...x })
    expect(bad({})).toBeNull()
    expect(bad({ objective: '' })).toMatch(/Set Objective is empty/)
    expect(bad({ objective: 'C4' })).toMatch(/must contain a formula/)
    expect(bad({ changing: 'B1:B3' })).toMatch(/holds a formula/)
    expect(bad({ changing: 'nope!' })).toMatch(/not a valid reference/)
    expect(bad({ constraints: [{ lhs: 'B4', kind: 4 }] })).toMatch(/only be set for variable cells/)
    expect(bad({ constraints: [{ lhs: 'B4:B6', kind: 1, rhs: 'C4:C5' }] })).toMatch(/same number/)
    expect(bad({ constraints: [{ lhs: 'B4', kind: 1, rhs: 'abc' }] })).toMatch(/must be a number/)
    expect(cmd.solveNow(b.wb, b.sheetId, { ...m, constraints: [{ lhs: 'B5', kind: 1, rhs: '6' }, { lhs: 'B5', kind: 3, rhs: '7' }] })).toMatchObject({ code: 5, feasible: false, reports: [] })
    b.set('B3', '=B1*B2')
    expect(cmd.solveNow(b.wb, b.sheetId, m).code).toBe(7)
    b.set('B3', '=SQRT(B1-5)')
    expect(cmd.solveNow(b.wb, b.sheetId, { ...m, options: { ...m.options, engine: 'grg' } }).code).toBe(9)
    cmd.startSolver(b.wb, b.sheetId, m)
    b.set('D1', 1)
    expect(() => cmd.stepSolver(b.wb)).toThrow(/changed/)
  })

  it('stops when asked, with progress on the way', () => {
    const cells: Record<string, string | number> = {}
    for (let i = 1; i <= 12; i++) cells[`A${i}`] = 5
    cells.B1 = '=SUMPRODUCT((A1:A12-ROW(A1:A12))^2)+SUMPRODUCT(SIN(A1:A12*7))*10'
    const b = book(cells)
    let s = cmd.startSolver(b.wb, b.sheetId, model({ objective: 'B1', sense: 'min', changing: 'A1:A12', constraints: [{ lhs: 'A1:A12', kind: 1, rhs: '100' }], options: { engine: 'evolutionary', maxNoImprovement: 1000, convergence: 0, seed: 1 } }))
    expect(s.done).toBe(false)
    for (let i = 0; i < 5; i++) s = cmd.stepSolver(b.wb, 20)
    expect(s.done).toBe(false)
    expect(s.best).toBeLessThan(cells.B1 ? 1000 : 0)
    cmd.stopSolver(b.wb)
    while (!s.done) s = cmd.stepSolver(b.wb, 20)
    expect(s).toMatchObject({ code: 6, feasible: true })
    cmd.finishSolver(b.wb, { keep: true })
    expect(b.get('B1')).toBeCloseTo(s.best!, 6)
  })

  it('keeps the model in hidden names, and in cells', () => {
    const { b, m } = lp()
    const full = { ...m, target: 3, constraints: [...m.constraints, { lhs: '$B$1', kind: 4 as const }, { lhs: '$B$2', kind: 5 as const }, { lhs: '$B$1:$B$2', kind: 6 as const }, { lhs: '$B$4', kind: 3 as const, rhs: '2.5' }], options: { ...m.options, maxTime: 100, derivatives: 'central' as const, multistart: true, population: 50 } }
    cmd.setSolverModel(b.wb, b.sheetId, full)
    expect(cmd.solverModel(b.wb, b.sheetId)).toEqual(full)
    expect(b.wb.names.every((n) => n.hidden && n.scopeSheetId === b.sheetId)).toBe(true)
    expect(b.wb.names.find((n) => n.name === 'solver_rhs1')!.formula).toBe('Sheet1!$C$4:$C$6')
    cmd.insertRows(b.wb, b.sheetId, 0, 1)
    expect(cmd.solverModel(b.wb, b.sheetId)!.constraints[0]).toEqual({ lhs: '$B$5:$B$7', kind: 1, rhs: '$C$5:$C$7' })
    b.wb.undo(); b.wb.undo()
    expect(cmd.solverModel(b.wb, b.sheetId)).toBeNull()

    const range = cmd.saveSolverModel(b.wb, b.sheetId, A('F1'), full)
    expect(b.wb.getSheet(b.sheetId)!.getCell(0, 5)!.formula).toBe('MAX($B$3)')
    expect(b.get('F2')).toBe(2)
    expect(b.wb.getSheet(b.sheetId)!.getCell(7, 5)!.formula).toBe('{100,32767,0.000001,0.01,TRUE,FALSE,TRUE,1,2,1,0.0001,TRUE}')
    const { target: _t, ...rest } = full
    for (const r of [range, parseRange('F1')!]) expect(cmd.loadSolverModel(b.wb, b.sheetId, r)).toMatchObject(rest)
    expect(() => cmd.loadSolverModel(b.wb, b.sheetId, parseRange('A1:A6')!)).toThrow(/do not hold/)
  })
})
