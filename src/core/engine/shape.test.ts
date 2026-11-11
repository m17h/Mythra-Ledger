/**
 * Formula shapes (engine/shape.ts) must agree exactly with the real tokenizer and parser: the
 * engine shares one parse per shape, and reference adjustment for insert/delete rows skips the
 * tokenizer for verified shapes. These tests fuzz the scanner against both, and check the
 * structural fast path (no full recalculation after insert/delete rows/columns) against a full
 * rebuild, including undo and redo.
 */
import { describe, expect, it } from 'vitest'
import { parseFormula, type Node } from './parser'
import { tokenize } from './tokenizer'
import { isVerifiedShape, parseShaped, scanShape } from './shape'
import { FNode } from './engine'
import { adjustFormulaText, adjustFormulaTokens } from './adjust'
import { book, seeded } from './testutil'
import * as cmd from '../commands'
import type { StructuralChange } from '../model/types'
import type { Workbook } from '../model/workbook'

/** AST without source offsets (shared templates keep the first formula's offsets). */
function strip(n: Node): unknown {
  return JSON.parse(JSON.stringify(n, (k, v) => (k === 's' || k === 'e' || k === 'def' ? undefined : v)))
}

const PIECES = [
  'A1', 'b2', '$C$3', 'D$4', '$E5', 'AA10', 'xfd1048576', 'XFE1', 'A0', 'A1048577', 'A1:B2', 'B9:A1', '$A$1:A5', 'A1:B', 'A:A',
  '1:3', 'Sheet2!A1', "'My Sheet'!B2", 'A1#', 'SUM(A1:A3)', 'LOG10(100)', 'LOG10', 'Sales2024', '_x1', '\\y', 'R1C1', 'A1B',
  'A1.5', 'A1.:A3', 'A1:.A3', 'Table1[Col]', '[@Col]', '"A1"', '"say ""B2"""', '1.5E3', '.5', '2.', '1e', '10%', 'TRUE', 'false',
  '#REF!', '#N/A', 'Sheet1!#REF!', '{1,2;3,4}', '-A1', '@A1:A3', 'IF(A1>0,B1,C1)', 'INDEX(A1:C3,2,2)', 'ROW(A7)', 'A1 B1:B3',
  'é1', 'X1(', 'TAN(A1)^2', 'SUM(A1,B2,C3)', 'LAMBDA(x,x+A1)(B2)', 'LET(v,A1,v*2)', 'A1:A3 A2:C2', '2024!A1', '$A', 'A$', 'ATAN2(A1,B1)'
]
const OPS = ['+', '-', '*', '/', '^', '&', '=', '<>', '<=', '>=', ',', ' ', ':', '']

function formulas(count: number): string[] {
  const rnd = seeded(7)
  const pick = <T>(xs: T[]) => xs[Math.floor(rnd() * xs.length)]
  const out = [...PIECES]
  for (let i = 0; i < count; i++) {
    const n = 1 + Math.floor(rnd() * 5)
    let f = pick(PIECES)
    for (let j = 1; j < n; j++) f += pick(OPS) + pick(PIECES)
    out.push(rnd() < 0.3 ? `SUM(${f})` : f)
  }
  return out
}

describe('formula shapes', () => {
  it('find exactly the plain references the tokenizer finds (or decline)', () => {
    let accepted = 0
    for (const f of formulas(4000)) {
      const shape = scanShape(f)
      if (!shape) continue
      accepted++
      const refs = tokenize(f).filter((t) => t.type === 'ref')
      expect(refs.map((t) => [t.start, t.end]).flat(), f).toEqual(shape.spans)
      expect(refs.map((t) => t.ref), f).toEqual(shape.refs)
    }
    expect(accepted).toBeGreaterThan(1000)
  })

  it('share one parse per shape without changing any AST', () => {
    const all = formulas(4000)
    // Shuffle so templates come from varying first formulas.
    const rnd = seeded(11)
    for (let i = all.length - 1; i > 0; i--) {
      const j = Math.floor(rnd() * (i + 1))
      ;[all[i], all[j]] = [all[j], all[i]]
    }
    for (const f of all) {
      let want: unknown
      try {
        want = strip(parseFormula(f))
      } catch (e) {
        expect(() => parseShaped(f), f).toThrow((e as Error).message)
        continue
      }
      expect(strip(parseShaped(f)), f).toEqual(want)
    }
  })

  it('formulas differing only in references share a shape', () => {
    const a = scanShape('A1+SUM(B1:C9)*2')!
    const b = scanShape('$Z$70+SUM(c3:A1)*2')!
    expect(a.key).toBe(b.key)
    expect(scanShape('A1+SUM(B1:C9)*3')!.key).not.toBe(a.key)
    expect(scanShape('Sheet2!A1')).toBeNull()
    expect(scanShape('A:A')).toBeNull()
    expect(scanShape('Table1[Col]')).toBeNull()
  })

  it('rewrite references for structural changes exactly like the tokenizer path', () => {
    const t = book({}, ['Other'])
    const wb = t.wb
    const s1 = wb.sheets[0].id
    const s2 = wb.sheets[1].id
    const changes: StructuralChange[] = [
      { kind: 'insertRows', sheetId: s1, at: 2, count: 3 },
      { kind: 'deleteRows', sheetId: s1, at: 1, count: 2 },
      { kind: 'insertCols', sheetId: s1, at: 1, count: 1 },
      { kind: 'deleteCols', sheetId: s1, at: 0, count: 2 },
      { kind: 'insertRows', sheetId: s2, at: 0, count: 1 },
      { kind: 'moveRange', sheetId: s1, from: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } }, toSheetId: s1, dRow: 5, dCol: 1 },
      { kind: 'moveRange', sheetId: s1, from: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } }, toSheetId: s2, dRow: 0, dCol: 0 },
      { kind: 'renameSheet', sheetId: s1, oldName: 'Sheet1', newName: 'Renamed' },
      { kind: 'deleteSheet', sheetId: s2, name: 'Other' }
    ]
    let fast = 0
    for (const f of formulas(1500)) {
      const shape = scanShape(f)
      if (!shape) continue
      try {
        parseShaped(f) // verifies the shape, enabling the fast path
      } catch {
        continue
      }
      if (!isVerifiedShape(shape)) continue
      fast++
      for (const ch of changes) expect(adjustFormulaText(f, s1, ch, wb), `${f} ${ch.kind}`).toBe(adjustFormulaTokens(f, s1, ch, wb))
    }
    expect(fast).toBeGreaterThan(300)
  })
})

describe('dependency plans', () => {
  it('register the same precedents and flags as the general AST walk', () => {
    const t = book({}, ['Other'])
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const eng = t.eng as any
    const ss = eng.states.get(t.sheetId)
    const deps = (n: FNode) => {
      const cells: number[] = []
      for (let i = 0; i < (n.cellDeps?.length ?? 0); i += 2) cells.push(n.cellDeps![i + 1] as number)
      const groups: string[] = []
      for (let i = 0; i < (n.groups?.length ?? 0); i += 2) groups.push((n.groups![i + 1] as { key: string }).key)
      return { cells, groups, flags: [n.volatile, n.usesHidden, n.positional, n.errRef, n.parseError] }
    }
    let checked = 0
    let k = 0
    for (const f of [...formulas(2000), 'ROW(A5)+ROWS(A1:B9)', 'NOW()+A1', 'SUBTOTAL(9,A1:A5)', 'IFERROR(#REF!,A2)', 'OFFSET(A1,1,1)']) {
      const row = 2000 + k++
      const fast: FNode = eng.createNode(ss, row * 16384 + 40, row, 40, { value: null, formula: f })
      const slow = new FNode(ss, row * 16384 + 41, row, 41, f)
      try {
        slow.ast = parseFormula(f)
      } catch (e) {
        slow.parseError = (e as Error).message
      }
      if (slow.ast) eng.collectDeps(slow, slow.ast, ss.id, 0)
      expect(deps(fast), f).toEqual(deps(slow))
      expect(fast.ast && strip(fast.ast), f).toEqual(slow.ast && strip(slow.ast))
      eng.removeNode(fast)
      eng.removeNode(slow)
      checked++
    }
    expect(checked).toBeGreaterThan(2000)
  })
})

// ---------------------------------------------------------------------------
// Structural fast path vs full rebuild
// ---------------------------------------------------------------------------

function snapshot(wb: Workbook): string[] {
  const out: string[] = []
  for (const s of wb.sheets) for (const [k, c] of s.cells) if (c.value !== null || c.formula !== undefined) out.push(`${s.name}!${k}=${c.formula ?? ''}|${JSON.stringify(c.value)}`)
  return out.sort()
}

describe('structural fast path', () => {
  function scenario() {
    const cells: Record<string, string | number> = {}
    for (let r = 1; r <= 30; r++) {
      cells['A' + r] = r
      cells['B' + r] = r * 10
      cells['E' + r] = `=A${r}+B${r}`
      cells['F' + r] = `=SUM($A$1:A${r})`
    }
    Object.assign(cells, {
      G1: '=SUM(A:A)',
      G2: '=COUNTBLANK(A1:A40)',
      G3: '=ROWS(A5:A20)',
      G4: '=ROW(A10)',
      G5: '=FORMULATEXT(E5)',
      G6: '=INDEX(A1:A30,7)',
      G7: '=OFFSET(A1,5,0)',
      G8: '=INDIRECT("A6")',
      G9: '=IFERROR(A12,"gone")',
      G11: '=MATCH(15,A1:A30,0)',
      G12: '=COLUMN(C1)',
      G13: '=A12*2',
      G14: '=SUMPRODUCT(A1:A30,B1:B30)',
      G15: '=Other!A1*2',
      G17: '=SUM(10:12)',
      G18: '=SUM(B:B)',
      G19: '=CELL("row",A15)',
      G20: '=SUM(Data)',
      G21: '=COUNTA(A11:A13)',
      H1: '=SEQUENCE(4)',
      I1: '=SUM(H1#)',
      J5: '=A1+A2+A3+A4+A5+A6',
      J6: '=SUM(A3:B8)'
    })
    const t = book(cells, ['Other'])
    t.set('Other!A1', '=Sheet1!A5+1')
    t.set('Other!A2', '=SUM(Sheet1!A1:A10)')
    t.set('Other!A3', '=Sheet1!G4')
    t.wb.transact('names', () => t.wb.setNames([{ name: 'Data', formula: '=Sheet1!$A$1:$A$30' }]))
    return t
  }

  it('matches a full recalculation after inserts, deletes, undo and redo', () => {
    const t = scenario()
    const id = t.sheetId
    const steps: [string, () => void][] = [
      ['insert rows', () => cmd.insertRows(t.wb, id, 4, 2)],
      ['delete rows', () => cmd.deleteRows(t.wb, id, 10, 3)],
      ['insert col', () => cmd.insertCols(t.wb, id, 1, 1)],
      ['delete col', () => cmd.deleteCols(t.wb, id, 2, 1)],
      ['delete rows into refs', () => cmd.deleteRows(t.wb, id, 0, 1)],
      ['insert rows above all', () => cmd.insertRows(t.wb, id, 0, 3)]
    ]
    const check = (label: string) => {
      const fast = snapshot(t.wb)
      t.eng.rebuild()
      expect(fast, label).toEqual(snapshot(t.wb))
    }
    for (const [label, run] of steps) {
      run()
      check(label)
    }
    for (const [label] of [...steps].reverse()) {
      t.wb.undo()
      check('undo ' + label)
    }
    for (const [label] of steps) {
      t.wb.redo()
      check('redo ' + label)
    }
  })

  it('restores values that depended on deleted rows when the delete is undone', () => {
    const t = scenario()
    expect(t.get('G9')).toBe(12)
    cmd.deleteRows(t.wb, t.sheetId, 11, 1) // row 12
    expect(t.get('G9')).toBe('gone')
    expect(t.get('G12')).toEqual({ type: 'error', code: '#REF!' }) // =A12*2 moved up a row
    t.wb.undo()
    expect(t.get('G9')).toBe(12)
    expect(t.get('G13')).toBe(24)
    expect(t.wb.sheets[0].getCell(12, 6)?.formula).toBe('A12*2')
  })

  it('only recalculates what an insert can change', () => {
    const cells: Record<string, string | number> = {}
    for (let r = 1; r <= 3000; r++) {
      cells['A' + r] = r
      cells['B' + r] = `=A${r}*2`
      cells['C' + r] = r === 1 ? '=B1' : `=C${r - 1}+B${r}`
    }
    cells.D1 = '=SUM(A1:A3000)'
    const t = book(cells)
    const before = t.eng.evaluations
    cmd.insertRows(t.wb, t.sheetId, 100, 1)
    // The SUM grew to include the new row; nothing else needs evaluating.
    expect(t.eng.evaluations - before).toBeLessThan(20)
    expect(t.get('D1')).toBe((3000 * 3001) / 2)
    expect(t.get('C3001')).toBe(3000 * 3001)
    expect(t.wb.sheets[0].getCell(3000, 2)?.formula).toBe('C3000+B3001')
    t.wb.undo()
    expect(t.wb.sheets[0].getCell(2999, 2)?.formula).toBe('C2999+B3000')
    expect(t.get('C3000')).toBe(3000 * 3001)
  })
})
