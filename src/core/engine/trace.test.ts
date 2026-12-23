/** Direct precedents and dependents must not depend on whether formulas are grouped. */
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { MAX_COLS } from '../model/address'
import { Workbook } from '../model/workbook'
import { createEngine, getEngine, setFormulaGroups, GROUPS_DEFAULT } from '.'

const FORMULAS = [(r: number) => `=A${r}*2`, (r: number) => `=SUM($A$1:A${r})`, (r: number) => `=SUM($A$2:$A$5)+A${r}`, (r: number) => (r === 1 ? '=A1' : `=E${r - 1}+A${r}`), (r: number) => `=SUM(A${Math.max(1, r - 2)}:B${r})*Two!A${r}`]

function build(groups: boolean) {
  setFormulaGroups(groups)
  const wb = new Workbook()
  const s = wb.sheets[0]
  cmd.addSheet(wb, 'Two')
  const n = 80
  for (let r = 1; r <= n; r++) cmd.setRangeInputs(wb, s.id, { row: r - 1, col: 0 }, [[r, ...FORMULAS.map((f) => f(r))]])
  createEngine(wb)
  const eng = getEngine(wb)!
  expect((eng as unknown as { groupSet: Set<unknown> }).groupSet.size > 0).toBe(groups)
  const name = (id: string) => wb.getSheet(id)!.name
  const cells: string[] = []
  for (let r = 0; r < n; r++) for (let c = 0; c < 6; c++) {
    const p = eng.getPrecedents(s.id, r, c).map((x) => `${name(x.sheetId)}!${x.range.start.row},${x.range.start.col}:${x.range.end.row},${x.range.end.col}`).sort()
    const d = eng.getDependents(s.id, r, c).map((x) => `${name(x.sheetId)}!${x.row * MAX_COLS + x.col}`).sort()
    cells.push(`${r},${c} <- ${p.join(' ')} -> ${d.join(' ')}`)
  }
  return cells
}

describe('trace with formula groups', () => {
  it('members of a group report the same precedents and dependents as single formulas', () => {
    try {
      const plain = build(false)
      expect(build(true)).toEqual(plain)
      expect(plain[1]).toBe('0,1 <- Sheet1!0,0:0,0 -> Sheet1!16389 Sheet1!32773 Sheet1!5')
    } finally {
      setFormulaGroups(GROUPS_DEFAULT)
    }
  })
})
