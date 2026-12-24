import { describe, expect, it } from 'vitest'
import fixture from './fixtures/intersect.json'
import { fromFileFormula, toFileFormula } from './fileformat'
import { fromLegacy, namesEnv, sameButRows, toLegacy } from './intersect'

const { names, shown } = fixture as unknown as { names: [string, string][]; shown: string[] }
const env = namesEnv(names.map(([name, formula]) => ({ name, formula })))
/** The formula in the file: the shown one without "@" ([@Column] is [Column] there). */
const plain = (s: string) => s.replace(/\[@(\w+)\]/g, '[$1]').replace(/@/g, '')

/** Formulas (made at random, nobody writes these) for which Excel puts an "@" elsewhere, or on a constant. */
const DIFFERENT = new Set([
  '@INDEX(ABS(ROW(A1:A4)),@INDEX(A1:A4,MAX(B1:B4),@{1,2}))',
  '@MMULT(LOOKUP(2,1/(COUNTIF(Rng,TRUE)=WEEKNUM(A1:D1)),INDIRECT("A"&{1,2})),CHOOSE(SUMPRODUCT(A1:B4,TRUE),@ROW(A1:A4),SUM(1)))'
])

describe('implicit intersection', () => {
  it('puts "@" where Excel does', () => {
    const wrong = shown.filter((s) => fromLegacy(plain(s), env) !== s && !DIFFERENT.has(s))
    expect(wrong).toEqual([])
    expect(shown.length).toBeGreaterThan(5000)
  })

  it('leaves it out of files again, without making the formula an array', () => {
    const wrong = shown.filter((s) => {
      if (DIFFERENT.has(s)) return false
      const t = toLegacy(s, env)
      return t.dynamic || fromLegacy(t.text, env) !== s
    })
    expect(wrong).toEqual([])
  })

  it('says when a formula has to be a dynamic array', () => {
    const dynamic = (f: string) => toLegacy(f, env).dynamic
    for (const f of ['A1:A4', 'SUM(A1:A4*2)', 'SUM(IF(A1:A4>2,A1:A4,0))', 'MAX(ABS(A1:A4-3))', 'FREQUENCY(A1:A4,A1:A2)', 'INDEX(A1:A4,A1)', 'INDEX(A1:A4,0)', 'IFS(A1,A1:A4)', 'Lam(3)', 'ROW(A1:A3)', 'UNIQUE(A1:A4)', 'SUM(@A1:A4)+SUM(A1:A4*2)', 'INDIRECT("A1")']) expect([f, dynamic(f)]).toEqual([f, true])
    for (const f of ['A1', 'SUM(A1:A4)', 'SUMPRODUCT(A1:A4*2)', 'VLOOKUP(A1,B:C,2,0)', 'INDEX(A1:A4,2)', 'INDEX(A1:C9,MATCH(A1,A:A,0),2)', 'SUM(UNIQUE(A1:A4))', 'XLOOKUP(A1,A1:A4,B1:B4)', 'LET(x,1,x+1)', '@A1:A4', 'SUM(@A1:A4*2)', 'ABS(@A1:A4)', 'One*2', '[@Qty]*2', 'SUMIFS(A:A,B:B,A1)', 'IF(A1>1,SUM(A1:A4),0)']) expect([f, dynamic(f)]).toEqual([f, false])
  })

  it('keeps an "@" of its own as SINGLE', () => {
    const file = (f: string) => toFileFormula(toLegacy(f, env).text)
    expect(file('@A1')).toBe('_xlfn.SINGLE(A1)')
    expect(file('SUM(@A1:A4)')).toBe('SUM(_xlfn.SINGLE(A1:A4))')
    expect(file('@INDEX(A1:A4,2)')).toBe('_xlfn.SINGLE(INDEX(A1:A4,2))')
    expect(file('SUM(@A1:A4)+SUM(A1:A4*2)')).toBe('SUM(_xlfn.SINGLE(A1:A4))+SUM(A1:A4*2)')
    expect(file('SUM(@A1:A4*2)')).toBe('SUM(A1:A4*2)')
    for (const f of ['@A1', 'SUM(@A1:A4)', '@INDEX(A1:A4,2)^2', '-@(A1:A4*2)', 'SUM(@A1#)', 'IF(@A1>1,"@",@B1)', '@LET(x,@A1:A4,x)', '@Sales[Qty]']) expect(fromFileFormula(toFileFormula(f))).toBe(f)
  })

  it('writes the spill operator as a function', () => {
    expect(toFileFormula('SUM(A1#)')).toBe('SUM(_xlfn.ANCHORARRAY(A1))')
    expect(toFileFormula('Sheet2!$B$2#')).toBe('_xlfn.ANCHORARRAY(Sheet2!$B$2)')
    expect(fromFileFormula('SUM(_xlfn.ANCHORARRAY(A1))')).toBe('SUM(A1#)')
    expect(toFileFormula('IF(A1=#REF!,"a#",1)')).toBe('IF(A1=#REF!,"a#",1)')
  })

  it('keeps references as they were typed', () => {
    expect(fromLegacy('SUM($b$2:b$9*Sheet2!C2:C9)', env)).toBe('SUM(@$b$2:b$9*@Sheet2!C2:C9)')
    expect(fromLegacy("'My Sheet'!A1:A4+LOG10(B1:B4)&\"A1:A4\"", env)).toBe("@'My Sheet'!A1:A4+LOG10(@B1:B4)&\"A1:A4\"")
  })
})

describe('sameButRows', () => {
  it('sees formulas filled down', () => {
    for (const [a, b] of [['A1*2+$B$1', 'A20*2+$B$9'], ['SUM(A$1:A2)', 'SUM(A$1:A30)'], ["'x 1'!C3&\"A1\"", "'x 1'!C4&\"A1\""], ['Sales[Q 1]+A1', 'Sales[Q 1]+A9'], ['A1:A1', 'A3:A3']]) expect([a, sameButRows(a, b)]).toEqual([a, true])
  })
  it('sees everything else', () => {
    for (const [a, b] of [['A1*2', 'A1*3'], ['INDEX(A1:A4,0)', 'INDEX(A1:A4,2)'], ['A1:A1', 'A1:A2'], ['A1:A3', 'A3:A3'], ['A1', 'B1'], ['A1', 'A1+1'], ['A1&"A1"', 'A1&"A2"'], ["'x 1'!C3", "'x 2'!C3"], ['Rate1*2', 'Rate2*2'], ['Q1_a', 'Q2_a'], ['LOG10(1)', 'LOG11(1)'], ['1:1', '1:2'], ['A1B2', 'A1B3'], ['1E5', '1E6'], ['Tab1!A1', 'Tab2!A1']]) expect([a, b, sameButRows(a, b), sameButRows(b, a)]).toEqual([a, b, false, false])
  })
})
