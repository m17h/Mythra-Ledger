import { describe, expect, it } from 'vitest'
import { parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { createEngine, getEngine, listFunctions, tokenize } from '.'
import { book, err } from './testutil'

describe('recalculation', () => {
  it('recomputes dependents incrementally through the command layer', () => {
    const t = book({ A1: 1, A2: 2, A3: 3, B1: '=SUM(A1:A3)', C1: '=B1*2', D1: '=A1+1' })
    expect(t.get('B1')).toBe(6)
    expect(t.get('C1')).toBe(12)
    const before = t.eng.evaluations
    t.set('A2', 10)
    expect(t.get('B1')).toBe(14)
    expect(t.get('C1')).toBe(28)
    expect(t.get('D1')).toBe(2)
    // only B1 and C1 were dirty (D1 depends on A1 only)
    expect(t.eng.evaluations - before).toBe(2)
  })

  it('handles long dependency chains without recursion limits', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    s.cells.set(0, { value: 1 })
    for (let r = 1; r < 20000; r++) s.cells.set(r * 16384, { value: null, formula: `A${r}+1` })
    createEngine(wb)
    expect(s.getValue(19999, 0)).toBe(20000)
    cmd.setCellInput(wb, s.id, 0, 0, '5')
    expect(s.getValue(19999, 0)).toBe(20004)
  })

  it('tracks whole-column and cross-sheet references', () => {
    const t = book({ B1: '=SUM(A:A)', 'Sheet2!A1': '=Sheet1!B1*10', C1: '=SUM(Sheet2!A:A)' }, ['Sheet2'])
    t.set('A500', 7)
    expect(t.get('B1')).toBe(7)
    expect(t.get('Sheet2!A1')).toBe(70)
    expect(t.get('C1')).toBe(70)
    t.set('A1000000', 3)
    expect(t.get('B1')).toBe(10)
  })

  it('supports 3D references', () => {
    const t = book({ 'Jan!A1': 1, 'Feb!A1': 2, 'Mar!A1': 3, A1: '=SUM(Jan:Mar!A1)' }, ['Jan', 'Feb', 'Mar'])
    expect(t.get('A1')).toBe(6)
    t.set('Feb!A1', 20)
    expect(t.get('A1')).toBe(24)
  })

  it('recalculates on undo and redo', () => {
    const t = book({ A1: 5, B1: '=A1*2' })
    t.set('A1', 7)
    expect(t.get('B1')).toBe(14)
    t.wb.undo()
    expect(t.get('B1')).toBe(10)
    t.wb.redo()
    expect(t.get('B1')).toBe(14)
    t.set('B1', '=A1*3')
    expect(t.get('B1')).toBe(21)
    t.wb.undo()
    expect(t.get('B1')).toBe(14)
  })

  it('shows 0 for blank references and keeps "" results', () => {
    const t = book({ A1: '=B1', A2: '=""', A3: '=IF(TRUE,)' })
    expect(t.get('A1')).toBe(0)
    expect(t.get('A2')).toBe('')
    expect(t.get('A3')).toBe(0)
  })

  it('returns #NAME? for unknown functions and syntax errors', () => {
    const t = book({ A1: '=NOSUCHFN(1)', A2: '=1+', A3: '=undefined_name' })
    expect(t.get('A1')).toEqual(err('#NAME?'))
    expect(t.get('A2')).toEqual(err('#NAME?'))
    expect(t.get('A3')).toEqual(err('#NAME?'))
    expect(t.eng.getParseError(t.sheetId, 1, 0)).toBeTruthy()
  })

  it('propagates errors and recovers when the cause is fixed', () => {
    const t = book({ A1: 0, B1: '=1/A1', C1: '=B1+1' })
    expect(t.get('C1')).toEqual(err('#DIV/0!'))
    t.set('A1', 4)
    expect(t.get('C1')).toBe(1.25)
  })

  it('applies Excel coercion and comparison rules', () => {
    const t = book({ A1: '5', A2: 'abc', A3: true })
    expect(t.ev('A1+1')).toBe(6)
    expect(t.ev('"3"+"4"')).toBe(7)
    expect(t.ev('A2+1')).toEqual(err('#VALUE!'))
    expect(t.ev('A3+1')).toBe(2)
    expect(t.ev('SUM(A1:A3)')).toBe(5)
    expect(t.ev('SUM("5",TRUE)')).toBe(6)
    expect(t.ev('"a"="A"')).toBe(true)
    expect(t.ev('"b">"a"')).toBe(true)
    expect(t.ev('1<"a"')).toBe(true)
    expect(t.ev('"z"<TRUE')).toBe(true)
    expect(t.ev('B9=0')).toBe(true)
    expect(t.ev('B9=""')).toBe(true)
    expect(t.ev('0.1+0.2=0.3')).toBe(true)
    expect(t.ev('1&2')).toBe('12')
    expect(t.ev('1/3&""')).toBe('0.333333333333333')
    expect(t.ev('TRUE&"x"')).toBe('TRUEx')
    expect(t.ev('-2^2')).toBe(4)
    expect(t.ev('2^-1')).toBe(0.5)
    expect(t.ev('(-8)^(1/3)')).toBeCloseTo(-2)
    expect(t.ev('0^0')).toEqual(err('#NUM!'))
    expect(t.ev('50%')).toBe(0.5)
    expect(t.ev('{1,2;3,4}*10')).toEqual([[10, 20], [30, 40]])
    expect(t.ev('{1,2,3}+{10;20}')).toEqual([[11, 12, 13], [21, 22, 23]])
    expect(t.ev('{1,2}+{1,2,3}')).toEqual([[2, 4, err('#N/A')]])
  })

  it('evaluates reference operators', () => {
    const t = book({ A1: 1, A2: 2, B1: 10, B2: 20 })
    expect(t.ev('SUM(A1:B2 B1:B2)')).toBe(30)
    expect(t.ev('SUM((A1,B2))')).toBe(21)
    expect(t.ev('A1:A2 B1:B2')).toEqual(err('#NULL!'))
    expect(t.ev('SUM(A1:INDEX(B:B,2))')).toBe(33)
    expect(t.ev('ROWS(A1:A2:B5)')).toBe(5)
    expect(t.ev('@A1:A2', 'C2')).toBe(2)
    expect(t.ev('@A1:A2', 'C5')).toEqual(err('#VALUE!'))
  })
})

describe('dynamic arrays and spilling', () => {
  it('spills into neighbouring cells and sets spillParent', () => {
    const t = book({ A1: '=SEQUENCE(3,2)' })
    expect(t.range('A1:B3')).toEqual([[1, 2], [3, 4], [5, 6]])
    const s = t.wb.sheets[0]
    expect(s.getCell(2, 1)!.spillParent).toEqual({ row: 0, col: 0 })
    expect(t.eng.getSpillRange(t.sheetId, 0, 0)).toEqual(parseRange('A1:B3'))
  })

  it('reports #SPILL! when blocked and recovers when unblocked', () => {
    const t = book({ B2: 'x', A1: '=SEQUENCE(3,2)' })
    expect(t.get('A1')).toEqual(err('#SPILL!'))
    expect(t.get('A2')).toBe(null)
    expect(t.eng.getBlockedSpill(t.sheetId, 0, 0)).toEqual(parseRange('A1:B3'))
    t.set('B2', null)
    expect(t.get('A1')).toBe(1)
    expect(t.get('B2')).toBe(4)
  })

  it('blocks when a user types into a spilled cell; undo restores the spill', () => {
    const t = book({ A1: '=SEQUENCE(3)' })
    t.set('A2', 99)
    expect(t.get('A1')).toEqual(err('#SPILL!'))
    expect(t.get('A2')).toBe(99)
    t.wb.undo()
    expect(t.range('A1:A3')).toEqual([[1], [2], [3]])
  })

  it('shrinks and grows spills, updating dependents of spilled cells', () => {
    const t = book({ C1: 3, A1: '=SEQUENCE(C1)', D1: '=A3*10', E1: '=SUM(A1#)', F1: '=A5' })
    expect(t.get('D1')).toBe(30)
    expect(t.get('E1')).toBe(6)
    t.set('C1', 5)
    expect(t.range('A1:A5')).toEqual([[1], [2], [3], [4], [5]])
    expect(t.get('E1')).toBe(15)
    expect(t.get('F1')).toBe(5)
    t.set('C1', 2)
    expect(t.get('A3')).toBe(null)
    expect(t.get('D1')).toBe(0)
    expect(t.get('F1')).toBe(0)
    expect(t.get('E1')).toBe(3)
  })

  it('removes spilled values when the formula is deleted', () => {
    const t = book({ A1: '=SEQUENCE(4)' })
    t.set('A1', null)
    expect(t.range('A1:A4')).toEqual([[null], [null], [null], [null]])
    expect(t.wb.sheets[0].cells.size).toBe(0)
  })

  it('spills range results and blocks on merged cells', () => {
    const t = book({ A1: 1, A2: 2, C1: '=A1:A2*2' })
    expect(t.range('C1:C2')).toEqual([[2], [4]])
    cmd.mergeCells(t.wb, t.sheetId, parseRange('E2:F3')!)
    t.set('E1', '=SEQUENCE(3)')
    expect(t.get('E1')).toEqual(err('#SPILL!'))
  })

  it('evaluates legacy CSE array formulas into their array range', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    createEngine(wb)
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [[1], [2], [3]])
    wb.transact('array', () => wb.setCell(s.id, 0, 1, { value: null, formula: 'A1:A3*10', arrayRange: parseRange('B1:B4')! }))
    expect([0, 1, 2, 3].map((r) => s.getValue(r, 1))).toEqual([10, 20, 30, err('#N/A')])
    cmd.setCellInput(wb, s.id, 1, 0, '5')
    expect(s.getValue(1, 1)).toBe(50)
  })
})

describe('circular references', () => {
  it('flags cycles with 0 and clears them when broken', () => {
    const t = book({ A1: '=B1+1', B1: '=A1' })
    expect(t.get('A1')).toBe(0)
    expect(t.get('B1')).toBe(0)
    const circ = t.eng.getCircularReferences().map((c) => `${c.row},${c.col}`).sort()
    expect(circ).toEqual(['0,0', '0,1'])
    t.set('B1', 5)
    expect(t.get('A1')).toBe(6)
    expect(t.eng.getCircularReferences()).toEqual([])
  })

  it('detects self references through ranges', () => {
    const t = book({ A1: 1, A2: 2, A3: '=SUM(A1:A3)' })
    expect(t.get('A3')).toBe(0)
    expect(t.eng.getCircularReferences()).toHaveLength(1)
  })

  it('does not flag static cycles that are not taken at runtime', () => {
    const t = book({ A1: '=IF(FALSE,B1,1)', B1: '=A1+1' })
    expect(t.get('A1')).toBe(1)
    expect(t.get('B1')).toBe(2)
    expect(t.eng.getCircularReferences()).toEqual([])
  })

  it('iterates when iterative calculation is enabled', () => {
    const t = book()
    t.wb.setWorkbookProps({ ...t.wb.props, iterativeCalc: { enabled: true, maxIterations: 100, maxChange: 0.000001 } })
    t.set('A1', '=(A1+10)/2')
    expect(t.get('A1') as number).toBeCloseTo(10, 4)
    expect(t.eng.getCircularReferences()).toEqual([])
  })
})

describe('calculation modes and volatility', () => {
  it('defers propagation in manual mode until recalculate()', () => {
    const t = book({ A1: 1, B1: '=A1*2' })
    t.wb.setWorkbookProps({ ...t.wb.props, calcMode: 'manual' })
    t.set('A1', 5)
    expect(t.get('B1')).toBe(2)
    t.set('C1', '=A1+1')
    expect(t.get('C1')).toBe(6) // newly entered formulas calculate immediately
    t.eng.recalculate()
    expect(t.get('B1')).toBe(10)
  })

  it('recalculates volatile functions on every change', () => {
    const t = book({ A1: '=RAND()', B1: '=NOW()', C1: '=TODAY()' })
    const r1 = t.get('A1')
    t.set('Z1', 1)
    expect(t.get('A1')).not.toBe(r1)
    expect(t.get('B1')).toBe(45000.5)
    expect(t.get('C1')).toBe(45000)
  })

  it('tracks INDIRECT targets dynamically', () => {
    const t = book({ A1: 'B', B2: 7, C2: 8, D1: '=INDIRECT(A1&"2")' })
    expect(t.get('D1')).toBe(7)
    t.set('A1', 'C')
    expect(t.get('D1')).toBe(8)
    t.set('C2', 80)
    expect(t.get('D1')).toBe(80)
  })
})

describe('names and tables', () => {
  it('resolves workbook and sheet-scoped names (sheet scope wins)', () => {
    const t = book({ A1: 10, 'Sheet2!A1': 20, B1: '=Rate*2', 'Sheet2!B1': '=Rate*2' }, ['Sheet2'])
    t.wb.setNames([
      { name: 'Rate', formula: 'Sheet1!$A$1' },
      { name: 'Rate', formula: 'Sheet2!$A$1', scopeSheetId: t.sheet('Sheet2') }
    ])
    expect(t.get('B1')).toBe(20)
    expect(t.get('Sheet2!B1')).toBe(40)
    t.set('A1', 11)
    expect(t.get('B1')).toBe(22)
  })

  it('supports named LAMBDAs including recursion', () => {
    const t = book()
    t.wb.setNames([
      { name: 'ADDTWO', formula: 'LAMBDA(x,x+2)' },
      { name: 'FACTR', formula: 'LAMBDA(n,IF(n<=1,1,n*FACTR(n-1)))' }
    ])
    expect(t.ev('ADDTWO(3)')).toBe(5)
    expect(t.ev('FACTR(5)')).toBe(120)
    expect(t.ev('MAP({1,2},ADDTWO)')).toEqual([[3, 4]])
    // ADD2 looks like a cell address (column ADD), so it is a reference, not a name
    expect(t.ev('ADD2')).toBe(0)
  })

  it('evaluates structured table references', () => {
    const t = book()
    t.fill('A1', [['Item', 'Qty', 'Price', 'Total'], ['a', 2, 10], ['b', 3, 20], ['c', 5, 1]])
    cmd.setSheetProps(t.wb, t.sheetId, {
      tables: [{ id: 't1', name: 'Sales', range: parseRange('A1:D4')!, columns: [{ name: 'Item' }, { name: 'Qty' }, { name: 'Price' }, { name: 'Total' }], headerRow: true, totalsRow: false }]
    })
    t.set('D2', '=[@Qty]*[@Price]')
    t.set('D3', '=Sales[@Qty]*Sales[@Price]')
    expect(t.get('D2')).toBe(20)
    expect(t.get('D3')).toBe(60)
    expect(t.ev('SUM(Sales[Qty])')).toBe(10)
    expect(t.ev('ROWS(Sales)')).toBe(3)
    expect(t.ev('[@Qty]', 'E2')).toEqual(err('#REF!'))
    expect(t.ev('ROWS(Sales[#All])')).toBe(4)
    expect(t.ev('Sales[[#Headers],[Price]]')).toBe('Price')
    expect(t.ev('COLUMNS(Sales[[Qty]:[Price]])')).toBe(2)
    expect(t.ev('SUMPRODUCT(Sales[Qty],Sales[Price])')).toBe(85)
    t.set('B4', 6)
    t.set('E1', '=SUM(Sales[Qty])')
    expect(t.get('E1')).toBe(11)
    t.set('B2', 1)
    expect(t.get('E1')).toBe(10)
  })
})

describe('structural changes', () => {
  it('adjusts references when rows are inserted and deleted', () => {
    const t = book({ A1: 1, A2: 2, A3: 3, B1: '=SUM(A1:A3)', B2: '=A3*2', C1: '=$A$2' })
    cmd.insertRows(t.wb, t.sheetId, 1, 2) // insert 2 rows before row 2
    const s = t.wb.sheets[0]
    expect(s.getCell(0, 1)!.formula).toBe('SUM(A1:A5)')
    expect(s.getCell(3, 1)!.formula).toBe('A5*2')
    expect(s.getCell(0, 2)!.formula).toBe('$A$4')
    expect(t.get('B1')).toBe(6)
    t.set('A2', 10)
    expect(t.get('B1')).toBe(16)
    cmd.deleteRows(t.wb, t.sheetId, 4, 1) // delete row 5 (old A3)
    expect(s.getCell(0, 1)!.formula).toBe('SUM(A1:A4)')
    expect(s.getCell(3, 1)!.formula).toBe('#REF!*2')
    expect(t.get('B4')).toEqual(err('#REF!'))
    t.wb.undo()
    expect(s.getCell(3, 1)!.formula).toBe('A5*2')
    expect(t.get('B4')).toBe(6)
  })

  it('adjusts columns and other sheets', () => {
    const t = book({ C1: 5, 'Sheet2!A1': '=Sheet1!C1+1', A1: '=C1' }, ['Sheet2'])
    cmd.insertCols(t.wb, t.sheetId, 0, 1)
    expect(t.wb.getSheet(t.sheet('Sheet2'))!.getCell(0, 0)!.formula).toBe('Sheet1!D1+1')
    expect(t.wb.sheets[0].getCell(0, 1)!.formula).toBe('D1')
    expect(t.get('Sheet2!A1')).toBe(6)
    cmd.deleteCols(t.wb, t.sheetId, 3, 1)
    expect(t.wb.getSheet(t.sheet('Sheet2'))!.getCell(0, 0)!.formula).toBe('Sheet1!#REF!+1')
    expect(t.get('Sheet2!A1')).toEqual(err('#REF!'))
  })

  it('rewrites references on sheet rename and delete', () => {
    const t = book({ 'Data!A1': 4, A1: '=Data!A1*2', A2: "=SUM('Data'!A1:A3)" }, ['Data'])
    cmd.renameSheet(t.wb, t.sheet('Data'), 'My Data')
    const s = t.wb.sheets[0]
    expect(s.getCell(0, 0)!.formula).toBe("'My Data'!A1*2")
    expect(s.getCell(1, 0)!.formula).toBe("SUM('My Data'!A1:A3)")
    expect(t.get('A1')).toBe(8)
    cmd.deleteSheet(t.wb, t.sheet('My Data'))
    expect(s.getCell(0, 0)!.formula).toBe('#REF!*2')
    expect(t.get('A1')).toEqual(err('#REF!'))
    t.wb.undo()
    expect(t.get('A1')).toBe(8)
  })

  it('updates references to moved cells', () => {
    const t = book({ A1: 3, B1: '=A1*2', C1: '=SUM(A1:A2)' })
    cmd.moveRange(t.wb, t.sheetId, parseRange('A1:A2')!, t.sheetId, { row: 4, col: 3 })
    const s = t.wb.sheets[0]
    expect(s.getCell(0, 1)!.formula).toBe('D5*2')
    expect(s.getCell(0, 2)!.formula).toBe('SUM(D5:D6)')
    expect(t.get('B1')).toBe(6)
  })

  it('adjustFormula handles ranges, whole columns and pushes off-sheet', () => {
    const e = book().eng
    const sid = e.workbook.sheets[0].id
    const ins = (f: string, at: number, count = 1) => e.adjustFormula(f, sid, { kind: 'insertRows', sheetId: sid, at, count })
    const del = (f: string, at: number, count = 1) => e.adjustFormula(f, sid, { kind: 'deleteRows', sheetId: sid, at, count })
    expect(ins('SUM(A2:A5)', 0)).toBe('SUM(A3:A6)')
    expect(ins('SUM(A2:A5)', 2)).toBe('SUM(A2:A6)')
    expect(ins('SUM(A2:A5)', 5)).toBe('SUM(A2:A5)')
    expect(ins('SUM(A:A)+  $B$3', 0)).toBe('SUM(A:A)+  $B$4')
    expect(ins('SUM(2:4)', 1)).toBe('SUM(3:5)')
    expect(ins('SUM(2:4)', 2)).toBe('SUM(2:5)')
    expect(ins('A1048576', 0)).toBe('#REF!')
    expect(del('SUM(A2:A5)', 1, 2)).toBe('SUM(A2:A3)')
    expect(del('SUM(A2:A5)', 0, 10)).toBe('SUM(#REF!)')
    expect(del('A3+A4', 2)).toBe('#REF!+A3')
    expect(e.adjustFormula('Other!A5', sid, { kind: 'insertRows', sheetId: sid, at: 0, count: 1 })).toBe('Other!A5')
  })
})

describe('translateFormula (copy / fill)', () => {
  const e = book().eng
  const tr = (f: string, from: string, to: string) => {
    const a = parseRange(from)!.start
    const b = parseRange(to)!.start
    return e.translateFormula(f, a, b)
  }
  it('shifts relative references and keeps absolute ones', () => {
    expect(tr('A1+$B$1+B$2+$C3', 'D1', 'E3')).toBe('B3+$B$1+C$2+$C5')
    expect(tr('SUM(A1:A3)', 'B1', 'B2')).toBe('SUM(A2:A4)')
    expect(tr('SUM(A:A)', 'B1', 'C9')).toBe('SUM(B:B)')
    expect(tr('SUM(1:1)', 'B1', 'C9')).toBe('SUM(9:9)')
    expect(tr('Sheet2!A1*2', 'B1', 'B2')).toBe('Sheet2!A2*2')
    expect(tr('"A1"&A1', 'B1', 'B2')).toBe('"A1"&A2')
    expect(tr('Table1[Qty]*A1', 'B1', 'C1')).toBe('Table1[Qty]*B1')
  })
  it('produces #REF! for references pushed off the sheet', () => {
    expect(tr('A1+1', 'B2', 'A2')).toBe('#REF!+1')
    expect(tr('Sheet2!A1', 'B2', 'B1')).toBe('Sheet2!#REF!')
  })
})

describe('engine API', () => {
  it('createEngine attaches itself and getEngine returns it', () => {
    const wb = new Workbook()
    const e = createEngine(wb)
    expect(wb.engine).toBe(e)
    expect(getEngine(wb)).toBe(e)
  })

  it('evaluate() works in a cell context and returns arrays', () => {
    const t = book({ A1: 5, A2: 6 })
    expect(t.ev('A1>3', 'B1')).toBe(true)
    expect(t.ev('ROW()', 'C7')).toBe(7)
    expect(t.ev('A1:A2*2')).toEqual([[10], [12]])
    expect(t.ev('=A1+A2')).toBe(11)
    expect(t.ev('1+')).toEqual(err('#NAME?'))
  })

  it('evaluateRelative() applies rule formulas relative to their anchor (CF / validation)', () => {
    const t = book({ A1: 5, A2: 15, A3: 25 })
    const anchor = { row: 0, col: 0 }
    expect([0, 1, 2].map((r) => t.eng.evaluateRelative('A1>10', t.sheetId, anchor, { row: r, col: 0 }))).toEqual([false, true, true])
    expect(t.eng.evaluateRelative('=A1>AVERAGE($A$1:$A$3)', t.sheetId, anchor, { row: 2, col: 0 })).toBe(true)
  })

  it('understands xlsx file-format forms (_xlfn.SINGLE, ANCHORARRAY, _xlpm. params)', () => {
    const t = book({ A1: 1, A2: 2, A3: 3, C1: '=SEQUENCE(3)' })
    expect(t.ev('_xlfn.SINGLE(A1:A3)', 'B2')).toBe(2)
    expect(t.ev('SUM(_xlfn.ANCHORARRAY(C1))')).toBe(6)
    expect(t.ev('_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)(4)')).toBe(8)
    expect(t.ev('_xlfn.LET(_xlpm.v,3,_xlpm.v+1)')).toBe(4)
    expect(t.ev('_xlfn._xlws.SORT({3;1;2})')).toEqual([[1], [2], [3]])
    expect(t.ev('PERCENTOF(A1:A2,A1:A3)')).toBe(0.5)
    expect(t.ev('ENCODEURL("a b&c")')).toBe('a%20b%26c')
  })

  it('validate() reports syntax errors', () => {
    const e = book().eng
    expect(e.validate('SUM(A1:A3)')).toBeNull()
    expect(e.validate('SUM(A1:A3')).toMatch(/Missing|Expected|end/)
    expect(e.validate('1+*2')).toMatch(/character 3/)
  })

  it('exposes precedents and dependents for trace arrows', () => {
    const t = book({ A1: 1, B1: 2, C1: '=A1+SUM(B1:B5)', D1: '=C1' })
    expect(t.eng.getPrecedents(t.sheetId, 0, 2)).toEqual([
      { sheetId: t.sheetId, range: parseRange('A1')! },
      { sheetId: t.sheetId, range: parseRange('B1:B5')! }
    ])
    expect(t.eng.getDependents(t.sheetId, 1, 1)).toEqual([{ sheetId: t.sheetId, row: 0, col: 2 }])
    expect(t.eng.getDependents(t.sheetId, 0, 2)).toEqual([{ sheetId: t.sheetId, row: 0, col: 3 }])
  })

  it('lists function metadata', () => {
    const fns = listFunctions()
    expect(fns.length).toBeGreaterThan(400)
    const sum = fns.find((f) => f.name === 'SUM')!
    expect(sum).toMatchObject({ category: 'Math & Trig', signature: 'SUM(number1, [number2], ...)', minArgs: 1, maxArgs: 255 })
    expect(fns.find((f) => f.name === 'XLOOKUP')!.minArgs).toBe(3)
    expect(new Set(fns.map((f) => f.name)).size).toBe(fns.length)
    for (const f of fns) expect(f.description.length).toBeGreaterThan(5)
  })

  it('tokenize exposes reference ranges for formula-bar colouring', () => {
    const refs = tokenize('A1+Sheet2!B2:C3').filter((t) => t.type === 'ref')
    expect(refs.map((r) => [r.text, r.sheet, r.range])).toEqual([
      ['A1', undefined, parseRange('A1')],
      ['Sheet2!B2:C3', 'Sheet2', parseRange('B2:C3')]
    ])
  })
})

describe('performance', () => {
  it('fully recalculates 100k simple formulas in under a second', () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const N = 100_000
    for (let r = 0; r < N; r++) {
      s.cells.set(r * 16384, { value: r })
      s.cells.set(r * 16384 + 1, { value: null, formula: r ? `A${r + 1}*2+B${r}` : 'A1*2' })
      s.cells.set(r * 16384 + 2, { value: null, formula: `B${r + 1}/SUM($A$1:$A$10)` })
    }
    const t0 = performance.now()
    const e = createEngine(wb)
    const buildMs = performance.now() - t0
    // Load-robust (parallel test workers): an over-limit timing is measured once more before failing.
    const timed = (fn: () => void) => {
      const t = performance.now()
      fn()
      return performance.now() - t
    }
    let recalcMs = timed(() => e.recalculate(true))
    if (recalcMs >= 1000) recalcMs = timed(() => e.recalculate(true))
    expect(e.formulaCount).toBe(2 * N)
    expect(s.getValue(2, 1)).toBe(6)
    expect(recalcMs).toBeLessThan(1000)
    expect(buildMs).toBeLessThan(5000)
    let editMs = timed(() => cmd.setCellInput(wb, s.id, N - 1, 0, '1'))
    if (editMs >= 100) {
      wb.undo()
      editMs = timed(() => cmd.setCellInput(wb, s.id, N - 1, 0, '1'))
    }
    expect(editMs).toBeLessThan(100)
  })
})
