import { describe, expect, it } from 'vitest'
import { toFileFormula, fromFileFormula, needsFilePrefix } from '../engine/fileformat'
import { toFileFormula as refTo, fromFileFormula as refFrom } from '../../reference/v1/core/engine/fileformat'

const corpus = [
  'SUM(A1:A3)', 'A1+B1', 'XLOOKUP(A1,B:B,C:C)', 'xlookup(A1,B:B,C:C)', 'IFERROR(XLOOKUP(1,A:A,B:B),0)',
  'LET(x,1,y,2,x+y)', 'LAMBDA(a,b,a+b)(1,2)', 'FILTER(A1:A9,B1:B9>0)', 'SORT(A1:A3)', '_xlfn.XLOOKUP(1,A:A,B:B)',
  'A1:.A9', 'SUM(A1.:.A9)', 'Sheet1!A1.:A9', '"XLOOKUP("&A1', "'My Sheet'!A1*2", 'CONCAT(A1,"x")', 'MY.FUNC(1)',
  'T.TEST(A1:A4,B1:B4,2,1)', 'STDEV.S(A:A)', 'ABC.XLOOKUP(1)', 'SUM (A1)', 'IFS(A1>0,1,TRUE,0)', 'TEXTJOIN(",",TRUE,A1:A4)',
  '_xlfn._xlws.FILTER(A1:A9,B1:B9)', '_xlfn._TRO_ALL(A1:A9)', '_xlpm.x+1', 'LET(_xlpm.x,1,_xlpm.x)', '"unterminated', '((', '', 'TRUE',
  'Table1[Col]', 'SUMIFS(C:C,A:A,"<>",B:B,">"&D1)', 'é(1)', 'NOW()'
]

function randomFormula(rand: () => number): string {
  const pieces = ['SUM(', 'XLOOKUP(', 'LET(', 'x', ',', ')', 'A1', ':', '.', '"s"', '+', '(', 'IFS(', 'Sheet1!', 'B2:C9', ' ', '_xlfn.', 'T.TEST(', 'MAX(', '1', 'LAMBDA(', 'y']
  let s = ''
  const n = 1 + Math.floor(rand() * 12)
  for (let i = 0; i < n; i++) s += pieces[Math.floor(rand() * pieces.length)]
  return s
}

// (v1 wrote the operators # and @ into files, where they are functions: intersect.test.ts covers those)
describe('file-formula fast path', () => {
  it('matches the full tokenizing conversion exactly', () => {
    let seed = 42
    const rand = () => ((seed = (seed * 1103515245 + 12345) >>> 0) / 2 ** 32)
    const all = [...corpus, ...Array.from({ length: 5000 }, () => randomFormula(rand))]
    for (const f of all) {
      expect(toFileFormula(f), f).toBe(refTo(f))
      expect(fromFileFormula(f), f).toBe(refFrom(f))
    }
  })
  it('skips plain formulas', () => {
    expect(needsFilePrefix('SUM(A1:A3)*2')).toBe(false)
    expect(needsFilePrefix('A1+B1')).toBe(false)
    expect(needsFilePrefix('XLOOKUP(1,A:A,B:B)')).toBe(true)
  })
})
