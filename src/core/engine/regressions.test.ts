/** Regression tests for Excel-compatibility bugs found in the engine audit. */
import { describe, expect, it } from 'vitest'
import { book } from './testutil'
import { fromFileFormula, toFileFormula } from './fileformat'

describe('engine regressions', () => {
  it('COUNTIF/COUNTIFS "<>" counts formulas returning "" as non-empty ("" still counts them as blank)', () => {
    const t = book({ A1: 'x', A2: '=""', A4: 3 })
    expect(t.ev('COUNTIF(A1:A4,"<>")')).toBe(3)
    expect(t.ev('COUNTIF(A1:A4,"")')).toBe(2)
    expect(t.ev('COUNTIFS(A1:A4,"<>")')).toBe(3)
    expect(t.ev('COUNTA(A1:A4)')).toBe(3)
    expect(t.ev('COUNTBLANK(A1:A4)')).toBe(2)
  })

  it('YEAR/MONTH/DAY of serial 0 (a blank cell) are 1900/1/0, like Excel', () => {
    const t = book()
    expect(t.ev('YEAR(B1)')).toBe(1900)
    expect(t.ev('MONTH(B1)')).toBe(1)
    expect(t.ev('DAY(B1)')).toBe(0)
    expect(t.ev('YEAR(0.5)')).toBe(1900)
    expect(t.ev('YEAR(1)')).toBe(1900)
    expect(t.ev('MONTH(1)')).toBe(1)
    expect(t.ev('DAY(1)')).toBe(1)
  })

  it('a rolled-back edit of a formula cell leaves it calculated (the restored data carries no value)', () => {
    const t = book({ A1: '=1+1', B2: 1, B3: 2 })
    const s = t.wb.sheets[0]
    const ar = { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }
    t.wb.transact('array', () => {
      t.wb.setCell(s.id, 1, 0, { value: null, formula: 'B2:B3*10', arrayRange: ar })
      t.wb.setCell(s.id, 2, 0, { value: null, formula: 'B2:B3*10', arrayRange: ar })
    })
    const boom = (edit: () => void) => expect(() => t.wb.transact('x', () => { edit(); throw new Error('boom') })).toThrow('boom')
    boom(() => t.set('A1', '5'))
    expect(t.get('A1')).toBe(2)
    boom(() => t.wb.setCell(s.id, 1, 0, { value: 5 })) // the array's anchor (a raw write: typing into it is refused)
    expect([t.get('A2'), t.get('A3')]).toEqual([10, 20])
    boom(() => t.wb.setCell(s.id, 2, 0, undefined)) // a member
    expect([t.get('A2'), t.get('A3')]).toEqual([10, 20])
  })

  describe('xlsx file-format formulas', () => {
    it('prefixes post-2007 functions with _xlfn. (FILTER/SORT also _xlws.)', () => {
      expect(toFileFormula('XLOOKUP(1,A:A,B:B)+IFS(A1>0,1,TRUE,2)')).toBe('_xlfn.XLOOKUP(1,A:A,B:B)+_xlfn.IFS(A1>0,1,TRUE,2)')
      expect(toFileFormula('TEXTJOIN(",",TRUE,A1:A3)&CONCAT("x","y")')).toBe('_xlfn.TEXTJOIN(",",TRUE,A1:A3)&_xlfn.CONCAT("x","y")')
      expect(toFileFormula('SORT(FILTER(A1:A9,B1:B9>0))')).toBe('_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A9,B1:B9>0))')
      expect(toFileFormula('stdev.s(A1:A3)+MAXIFS(A:A,B:B,">1")')).toBe('_xlfn.stdev.s(A1:A3)+_xlfn.MAXIFS(A:A,B:B,">1")')
      // legacy functions, strings, and sheet names are left alone
      expect(toFileFormula('SUM(A1)+VLOOKUP(1,A:B,2,0)&"XLOOKUP(1)"')).toBe('SUM(A1)+VLOOKUP(1,A:B,2,0)&"XLOOKUP(1)"')
      expect(toFileFormula("'IFS('!A1+1")).toBe("'IFS('!A1+1")
      // already-prefixed text is not double-prefixed
      expect(toFileFormula('_xlfn.XLOOKUP(1,A:A,B:B)')).toBe('_xlfn.XLOOKUP(1,A:A,B:B)')
    })

    it('marks LET/LAMBDA parameters with _xlpm.', () => {
      expect(toFileFormula('LET(x,2,y,x*3,x+y)')).toBe('_xlfn.LET(_xlpm.x,2,_xlpm.y,_xlpm.x*3,_xlpm.x+_xlpm.y)')
      expect(toFileFormula('MAP(A1:A3,LAMBDA(v,v*2))')).toBe('_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))')
      // a defined name that is not a parameter is untouched
      expect(toFileFormula('LET(x,Rate,x*2)')).toBe('_xlfn.LET(_xlpm.x,Rate,_xlpm.x*2)')
    })

    it('strips the prefixes on import', () => {
      expect(fromFileFormula('_xlfn.LET(_xlpm.x,2,_xlpm.x+1)')).toBe('LET(x,2,x+1)')
      expect(fromFileFormula('_xlfn._xlws.SORT(A1:A3)&"_xlfn.X("')).toBe('SORT(A1:A3)&"_xlfn.X("')
      for (const f of ['LET(x,2,y,x*3,x+y)', 'XLOOKUP(1,A:A,B:B)', 'SORT(FILTER(A1:A9,B1:B9>0))', 'SUM(A1:A3)'])
        expect(fromFileFormula(toFileFormula(f))).toBe(f)
    })

    it('file-format formulas still evaluate', () => {
      const t = book({ A1: 1, A2: 2 })
      expect(t.ev(toFileFormula('LET(x,A1,LAMBDA(v,v*10)(x)+XLOOKUP(2,A1:A2,A1:A2))'))).toBe(12)
    })
  })
})

describe('open-ended references INDEX picks from (seed 100730)', () => {
  it('INDEX(E:G,4,0) spills E4:G4 even into its own open-ended reference: it never consults E:G\'s extent', () => {
    // Excel: C2 shows 0, 0, 0 over C2:E2. E2 lies in E:G, but INDEX only reads E4:G4, so the spill
    // is not circular (engine rule 5); it used to be flagged circular (0, no spill).
    const t = book({ F2: 2, C2: '=INDEX(E:G,4,0)', E4: 7 })
    expect([t.get('C2'), t.get('D2'), t.get('E2')]).toEqual([7, 0, 0])
    expect((t.wb.engine as unknown as { getCircularReferences(): unknown[] }).getCircularReferences()).toEqual([])
  })

  it('a spill into an open-ended range the formula materialises stays circular (rule 2)', () => {
    // D1 =TRANSPOSE(2:2) reads A2:B2 (row 2 up to its last used cell); its spill D1:D2 would extend row 2.
    const t = book({ A2: 1, B2: 2, D1: '=TRANSPOSE(2:2)' })
    expect([t.get('D1'), t.get('D2')]).toEqual([0, null])
    expect((t.wb.engine as unknown as { getCircularReferences(): unknown[] }).getCircularReferences().length).toBe(1)
  })
})
