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
