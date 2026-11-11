import { describe, expect, it } from 'vitest'
import { book } from '../engine/testutil'
import { acceptGoalSeek, goalSeek, revertGoalSeek, validateGoalSeek, type GoalSeekRequest } from './goalSeek'

const A = (row: number, col: number) => ({ row, col })

describe('Goal Seek', () => {
  it('solves a linear model and commits as one undo step', () => {
    const t = book({ A1: 5, B1: '=A1*3+2' })
    const undoDepth = t.wb.undoLabel
    const req: GoalSeekRequest = { sheetId: t.sheetId, setCell: A(0, 1), target: 50, changingCell: A(0, 0) }
    const r = goalSeek(t.wb, req)
    expect(r.found).toBe(true)
    expect(r.value).toBeCloseTo(16, 6)
    expect(t.get('A1') as number).toBeCloseTo(16, 6) // previewed in the sheet
    expect(t.wb.undoLabel).toBe(undoDepth) // trials are not in history
    expect(r.message).toBe('Goal Seeking with Cell B1 found a solution.')
    acceptGoalSeek(t.wb, req, r)
    expect(t.wb.undoLabel).toBe('Goal Seek')
    t.wb.undo()
    expect(t.get('A1')).toBe(5)
    expect(t.get('B1')).toBe(17)
    t.wb.redo()
    expect(t.get('A1') as number).toBeCloseTo(16, 6)
  })

  it('cancel restores the original input', () => {
    const t = book({ A1: 5, B1: '=A1^2' })
    const req: GoalSeekRequest = { sheetId: t.sheetId, setCell: A(0, 1), target: 2, changingCell: A(0, 0) }
    const r = goalSeek(t.wb, req)
    expect(r.found).toBe(true)
    expect(r.value).toBeCloseTo(Math.SQRT2, 3)
    revertGoalSeek(t.wb, req, r)
    expect(t.get('A1')).toBe(5)
    expect(t.get('B1')).toBe(25)
  })

  it('handles non-linear finance models (PMT) and blank starting cells', () => {
    const t = book({ B1: 200000, B2: 360, B3: '=PMT(A1/12,B2,-B1)' })
    const req: GoalSeekRequest = { sheetId: t.sheetId, setCell: A(2, 1), target: 1200, changingCell: A(0, 0) }
    const r = goalSeek(t.wb, req)
    expect(r.found).toBe(true)
    expect(Math.abs((t.get('B3') as number) - 1200)).toBeLessThanOrEqual(0.001)
    expect(r.value).toBeGreaterThan(0.05)
    expect(r.value).toBeLessThan(0.07)
  })

  it('reports when no solution exists within the iteration limit', () => {
    const t = book({ A1: 1, B1: '=A1^2+1' })
    const req: GoalSeekRequest = { sheetId: t.sheetId, setCell: A(0, 1), target: 0, changingCell: A(0, 0) }
    const r = goalSeek(t.wb, req)
    expect(r.found).toBe(false)
    expect(r.iterations).toBeLessThanOrEqual(100)
    expect(r.message).toMatch(/may not have found a solution/)
  })

  it('works across sheets and with error regions', () => {
    const t = book({ 'Sheet2!A1': 10 }, ['Sheet2'])
    t.set('B1', '=SQRT(Sheet2!A1)-1')
    const req: GoalSeekRequest = { sheetId: t.sheetId, setCell: A(0, 1), target: 2, changingSheetId: t.sheet('Sheet2'), changingCell: A(0, 0) }
    const r = goalSeek(t.wb, req)
    expect(r.found).toBe(true)
    expect(Math.abs((t.get('B1') as number) - 2)).toBeLessThanOrEqual(0.001)
    expect(r.value).toBeCloseTo(9, 2)
  })

  it('validates its inputs with Excel’s messages', () => {
    const t = book({ A1: 1, B1: '=A1', C1: 5 })
    expect(validateGoalSeek(t.wb, { sheetId: t.sheetId, setCell: A(0, 2), target: 1, changingCell: A(0, 0) })).toBe('Cell must contain a formula.')
    expect(validateGoalSeek(t.wb, { sheetId: t.sheetId, setCell: A(0, 1), target: 1, changingCell: A(0, 1) })).toBe('Cell must contain a value.')
    expect(validateGoalSeek(t.wb, { sheetId: t.sheetId, setCell: A(0, 1), target: NaN, changingCell: A(0, 0) })).toMatch(/must be a number/)
    expect(() => goalSeek(t.wb, { sheetId: t.sheetId, setCell: A(0, 2), target: 1, changingCell: A(0, 0) })).toThrow('formula')
  })
})
