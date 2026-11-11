import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import * as cmd from '../commands'
import { addSparklines, clearSparklines, sparklineAt, splitSparklineSources, updateSparklineGroups } from '../commands/sparklines'
import { sparkBounds, sparkGeometry, sparklineValues, valueRange } from './sparkline'
import type { SparklineGroup } from '../model/types'

function wbWithData(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  const data = [
    [1, 3, 2, 5],
    [4, -2, 0, 1],
    [2, 2, 2, 2]
  ]
  wb.transact('seed', () => data.forEach((r, i) => r.forEach((v, j) => cmd.setCellInput(wb, s.id, i, j, String(v)))))
  return wb
}
const loc = { start: { row: 0, col: 4 }, end: { row: 2, col: 4 } }

describe('sparkline commands', () => {
  it('splits a data block per location cell like Excel', () => {
    const out = splitSparklineSources('Sheet1', { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } }, loc)
    expect(out.map((s) => s.source)).toEqual(['Sheet1!A1:D1', 'Sheet1!A2:D2', 'Sheet1!A3:D3'])
    const across = splitSparklineSources('Sheet1', { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } }, { start: { row: 4, col: 0 }, end: { row: 4, col: 3 } })
    expect(across[1]).toEqual({ location: { row: 4, col: 1 }, source: 'Sheet1!B1:B3' })
    expect(() => splitSparklineSources('Sheet1', { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } }, { start: { row: 0, col: 4 }, end: { row: 1, col: 5 } })).toThrow(/same column or same row/)
    expect(() => splitSparklineSources('Sheet1', { start: { row: 0, col: 0 }, end: { row: 4, col: 4 } }, loc)).toThrow(/not compatible/)
  })
  it('add / restyle / clear are undoable', () => {
    const wb = wbWithData()
    const s = wb.sheets[0]
    const id = addSparklines(wb, s.id, 'line', 'A1:D3', loc)
    expect(s.props.sparklines).toHaveLength(1)
    expect(sparklineAt(s, 1, 4)?.group.id).toBe(id)
    updateSparklineGroups(wb, s.id, [id], { type: 'column', highPoint: true })
    expect(s.props.sparklines![0].type).toBe('column')
    clearSparklines(wb, s.id, { start: { row: 1, col: 4 }, end: { row: 1, col: 4 } })
    expect(s.props.sparklines![0].sparklines).toHaveLength(2)
    expect(sparklineAt(s, 1, 4)).toBeNull()
    wb.undo()
    expect(sparklineAt(s, 1, 4)).not.toBeNull()
    wb.undo()
    expect(s.props.sparklines![0].type).toBe('line')
    wb.undo()
    expect(s.props.sparklines ?? []).toHaveLength(0)
  })
  it('replaces sparklines already in the location', () => {
    const wb = wbWithData()
    const s = wb.sheets[0]
    addSparklines(wb, s.id, 'line', 'A1:D3', loc)
    addSparklines(wb, s.id, 'winLoss', 'A2:D2', { start: { row: 1, col: 4 }, end: { row: 1, col: 4 } })
    expect(s.props.sparklines).toHaveLength(2)
    expect(sparklineAt(s, 1, 4)?.group.type).toBe('winLoss')
    expect(s.props.sparklines![0].sparklines).toHaveLength(2)
  })
  it('moves with inserted rows and follows its data; deleted rows remove it', () => {
    const wb = wbWithData()
    const s = wb.sheets[0]
    addSparklines(wb, s.id, 'line', 'A1:D3', loc)
    cmd.insertRows(wb, s.id, 0, 1)
    expect(sparklineAt(s, 1, 4)?.group.sparklines[0].source).toBe('Sheet1!A2:D2')
    expect(sparklineValues(wb, s.id, sparklineAt(s, 1, 4)!.group.sparklines[0].source)).toEqual([1, 3, 2, 5])
    cmd.deleteRows(wb, s.id, 2, 1)
    expect(s.props.sparklines![0].sparklines).toHaveLength(2)
    wb.undo()
    wb.undo()
    expect(sparklineAt(s, 0, 4)?.group.sparklines[0].source).toBe('Sheet1!A1:D1')
  })
})

describe('sparkline geometry', () => {
  const g = (over: Partial<SparklineGroup> = {}): SparklineGroup => ({ id: 'g', type: 'line', sparklines: [], color: '#000000', negativeColor: '#ff0000', highColor: '#00ff00', ...over })
  it('line spans the cell and marks high/low', () => {
    const vals = [1, 3, 2, 5]
    const geo = sparkGeometry(g({ highPoint: true, lowPoint: true }), vals, sparkBounds(g(), valueRange(vals), null), 100, 20)
    expect(geo.lines).toHaveLength(1)
    expect(geo.lines[0][0].x).toBe(2)
    expect(geo.lines[0][3].x).toBe(98)
    expect(geo.lines[0][3].y).toBe(2) // max at top
    expect(geo.marks.map((m) => m.index).sort()).toEqual([0, 3])
  })
  it('gaps split lines unless set to span/zero', () => {
    const vals = [1, null, 3]
    expect(sparkGeometry(g(), vals, { min: 1, max: 3 }, 100, 20).lines).toHaveLength(2)
    expect(sparkGeometry(g({ displayEmptyCellsAs: 'span' }), vals, { min: 1, max: 3 }, 100, 20).lines).toHaveLength(1)
    expect(sparkGeometry(g({ displayEmptyCellsAs: 'zero' }), vals, { min: 0, max: 3 }, 100, 20).lines[0]).toHaveLength(3)
  })
  it('columns grow from zero, negatives coloured; win/loss ignores magnitude', () => {
    const vals = [4, -2, 0, 1]
    const cols = sparkGeometry(g({ type: 'column', negativePoints: true }), vals, sparkBounds(g({ type: 'column' }), valueRange(vals), null), 80, 20)
    expect(cols.points).toHaveLength(4)
    expect(cols.points[1].color).toBe('#ff0000')
    expect(cols.points[0].barY + cols.points[0].barH).toBeCloseTo(cols.points[1].barY, 5)
    const wl = sparkGeometry(g({ type: 'winLoss' }), vals, { min: -2, max: 4 }, 80, 20)
    expect(wl.points).toHaveLength(3)
    expect(wl.points[0].barH).toBe(wl.points[2].barH)
  })
  it('group axis bounds', () => {
    const b = sparkBounds(g({ minAxis: 'group', maxAxis: 'group' }), { min: 2, max: 3 }, { min: -1, max: 9 })
    expect(b).toEqual({ min: -1, max: 9 })
    expect(sparkBounds(g({ minAxis: 0, maxAxis: 10 }), { min: 2, max: 3 }, null)).toEqual({ min: 0, max: 10 })
  })
})

describe('sparklines follow cut/paste', () => {
  it('moving the location cells moves the sparklines (and undo restores)', () => {
    const wb = wbWithData()
    const s = wb.sheets[0]
    addSparklines(wb, s.id, 'line', 'A1:D3', loc)
    cmd.moveRange(wb, s.id, { start: { row: 0, col: 4 }, end: { row: 2, col: 4 } }, s.id, { row: 5, col: 7 })
    expect(sparklineAt(s, 0, 4)).toBeNull()
    expect(sparklineAt(s, 6, 7)?.group.sparklines[1].source).toBe('Sheet1!A2:D2')
    wb.undo()
    expect(sparklineAt(s, 1, 4)).not.toBeNull()
    expect(sparklineAt(s, 6, 7)).toBeNull()
  })
  it('moving the data cells rewrites the sources; pasting over a sparkline replaces it', () => {
    const wb = wbWithData()
    const s = wb.sheets[0]
    addSparklines(wb, s.id, 'column', 'A1:D3', loc)
    cmd.moveRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } }, s.id, { row: 10, col: 0 })
    expect(sparklineAt(s, 0, 4)!.group.sparklines.map((x) => x.source)).toEqual(['Sheet1!A11:D11', 'Sheet1!A12:D12', 'Sheet1!A13:D13'])
    expect(sparklineValues(wb, s.id, sparklineAt(s, 0, 4)!.group.sparklines[0].source)).toEqual([1, 3, 2, 5])
    // paste some other cell over E2: its sparkline goes away
    cmd.setCellInput(wb, s.id, 20, 0, 'x')
    cmd.moveRange(wb, s.id, { start: { row: 20, col: 0 }, end: { row: 20, col: 0 } }, s.id, { row: 1, col: 4 })
    expect(sparklineAt(s, 1, 4)).toBeNull()
    expect(sparklineAt(s, 0, 4)).not.toBeNull()
  })
  it('moves to another sheet as a copy of the group', () => {
    const wb = wbWithData()
    const s = wb.sheets[0]
    const t = cmd.addSheet(wb, 'Other')
    addSparklines(wb, s.id, 'winLoss', 'A1:D3', loc)
    cmd.moveRange(wb, s.id, { start: { row: 1, col: 4 }, end: { row: 1, col: 4 } }, t.id, { row: 0, col: 0 })
    expect(sparklineAt(s, 1, 4)).toBeNull()
    expect(sparklineAt(s, 0, 4)).not.toBeNull()
    const moved = sparklineAt(t, 0, 0)!
    expect(moved.group.type).toBe('winLoss')
    expect(moved.group.sparklines[0].source).toBe('Sheet1!A2:D2')
  })
})
