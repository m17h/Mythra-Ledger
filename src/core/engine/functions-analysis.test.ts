import { describe, expect, it } from 'vitest'
import { book, err } from './testutil'
import { listFunctions, tokenize } from '.'
import { fromFileFormula, toFileFormula } from './fileformat'
import * as cmd from '../commands'
import { bahtText, euroConvert } from './functions/intl'

const SALES: Record<string, string | number> = {
  A1: 'Region', B1: 'Product', C1: 'Sales',
  A2: 'East', B2: 'Apple', C2: 10,
  A3: 'West', B3: 'Apple', C3: 20,
  A4: 'East', B4: 'Pear', C4: 5,
  A5: 'West', B5: 'Pear', C5: 15,
  A6: 'east', B6: 'Apple', C6: 1
}

describe('GROUPBY', () => {
  // The expected values are Excel's.
  it('groups, aggregates and adds a grand total; headers are auto-detected but not shown', () => {
    const t = book(SALES)
    expect(t.ev('GROUPBY(A1:A6,C1:C6,SUM)')).toEqual([['East', 16], ['West', 35], ['Total', 51]])
    expect(t.ev('GROUPBY(A1:A6,C1:C6,SUM,3)')).toEqual([['Region', 'Sales'], ['East', 16], ['West', 35], ['Total', 51]])
    expect((t.ev('GROUPBY(A1:B6,C1:C6,SUM)') as unknown[][])[0]).toEqual(['East', 'Apple', 11])
    expect((t.ev('GROUPBY(A1:A6,C1:C6,SUM,1)') as unknown[][])[0]).toEqual(['East', 16])
    expect(t.ev('GROUPBY(A2:A6,C2:C6,SUM)')).toEqual([['East', 16], ['West', 35], ['Total', 51]])
  })

  it('adds subtotals for multi-level row fields when asked', () => {
    const t = book(SALES)
    expect(t.ev('GROUPBY(A2:B6,C2:C6,SUM)')).toEqual([
      ['East', 'Apple', 11], ['East', 'Pear', 5], ['West', 'Apple', 20], ['West', 'Pear', 15], ['Total', '', 51]
    ])
    expect(t.ev('GROUPBY(A2:B6,C2:C6,SUM,,2)')).toEqual([
      ['East', 'Apple', 11], ['East', 'Pear', 5], ['East', '', 16],
      ['West', 'Apple', 20], ['West', 'Pear', 15], ['West', '', 35],
      ['Grand Total', '', 51]
    ])
    // totals at the top
    expect(t.ev('GROUPBY(A2:B6,C2:C6,SUM,,-2)')).toEqual([
      ['Grand Total', '', 51],
      ['East', '', 16], ['East', 'Apple', 11], ['East', 'Pear', 5],
      ['West', '', 35], ['West', 'Apple', 20], ['West', 'Pear', 15]
    ])
    // grand total only
    expect((t.ev('GROUPBY(A2:B6,C2:C6,SUM,,1)') as unknown[]).length).toBe(5)
  })

  it('sorts by a value column, filters rows and supports no totals', () => {
    const t = book(SALES)
    expect(t.ev('GROUPBY(A2:A6,C2:C6,SUM,,0,-2)')).toEqual([['West', 35], ['East', 16]])
    expect(t.ev('GROUPBY(A2:A6,C2:C6,SUM,,0,-1)')).toEqual([['West', 35], ['East', 16]])
    expect(t.ev('GROUPBY(A2:A6,C2:C6,SUM,,,,B2:B6="Apple")')).toEqual([['East', 11], ['West', 20], ['Total', 31]])
    expect(t.ev('GROUPBY(A2:A6,C2:C6,SUM,,,5)')).toEqual(err('#VALUE!'))
  })

  it('takes LAMBDAs, eta-reduced functions and two-argument functions like PERCENTOF', () => {
    const t = book(SALES)
    expect(t.ev('GROUPBY(A2:A6,C2:C6,LAMBDA(x,MAX(x)),,0)')).toEqual([['East', 10], ['West', 20]])
    expect(t.ev('GROUPBY(A2:A6,C2:C6,COUNT,,0)')).toEqual([['East', 3], ['West', 2]])
    const p = t.ev('GROUPBY(A2:A6,C2:C6,PERCENTOF,,0)') as number[][]
    expect(p[0][1]).toBeCloseTo(16 / 51, 12)
    expect(p[1][1]).toBeCloseTo(35 / 51, 12)
  })

  it('table relationship lists distinct tuples without subtotals', () => {
    const t = book(SALES)
    expect(t.ev('GROUPBY(A2:B6,C2:C6,SUM,,,,,1)')).toEqual([
      ['East', 'Apple', 11], ['East', 'Pear', 5], ['West', 'Apple', 20], ['West', 'Pear', 15], ['Total', '', 51]
    ])
  })

  it('validates shapes and the function argument', () => {
    const t = book(SALES)
    expect(t.ev('GROUPBY(A2:A6,C2:C5,SUM)')).toEqual(err('#VALUE!'))
    expect(t.ev('GROUPBY(A2:A6,C2:C6,5)')).toEqual(err('#VALUE!'))
    expect(t.ev('GROUPBY(A2:A6,C2:C6,SUM,,,,A2:A6="none")')).toEqual(err('#VALUE!'))
  })

  it('spills into the sheet', () => {
    const t = book(SALES)
    t.set('E1', '=GROUPBY(A2:A6,C2:C6,SUM)')
    expect(t.range('E1:F3')).toEqual([['East', 16], ['West', 35], ['Total', 51]])
  })
})

describe('GROUPBY / PIVOTBY function vectors', () => {
  it('lays HSTACK(SUM,AVERAGE) out as columns and VSTACK as rows', () => {
    const t = book(SALES)
    expect(t.ev('GROUPBY(A2:A6,C2:C6,HSTACK(SUM,MAX),,0)')).toEqual([['', 'SUM', 'MAX'], ['East', 16, 10], ['West', 35, 20]])
    expect(t.ev('GROUPBY(A2:A6,C2:C6,VSTACK(SUM,MAX),,0)')).toEqual([['East', 'SUM', 16], ['East', 'MAX', 10], ['West', 'SUM', 35], ['West', 'MAX', 20]])
    expect(t.ev('GROUPBY(A2:A6,C2:C6,HSTACK(SUM,LAMBDA(x,COUNT(x))),,1)')).toEqual([['', 'SUM', 'CUSTOM'], ['East', 16, 3], ['West', 35, 2], ['Total', 51, 5]])
    expect(t.ev('PIVOTBY(A2:A6,B2:B6,C2:C6,HSTACK(SUM,COUNT),,0,,0)')).toEqual([
      ['', 'Apple', 'Apple', 'Pear', 'Pear'],
      ['', 'SUM', 'COUNT', 'SUM', 'COUNT'],
      ['East', 11, 2, 5, 1],
      ['West', 20, 1, 15, 1]
    ])
    expect(t.ev('PIVOTBY(A2:A6,B2:B6,C2:C6,VSTACK(SUM,COUNT),,0,,0)')).toEqual([
      ['', '', 'Apple', 'Pear'],
      ['East', 'SUM', 11, 5], ['East', 'COUNT', 2, 1],
      ['West', 'SUM', 20, 15], ['West', 'COUNT', 1, 1]
    ])
    expect(t.ev('GROUPBY(A2:A6,C2:C6,HSTACK(5,SUM))')).toEqual(err('#VALUE!'))
    expect(t.ev('GROUPBY(A2:A6,C2:C6,HSTACK(SUM,5),,0)')).toEqual([['East', 5, 16], ['West', 5, 35]])
  })

  it('builds comparison sets only for two-argument functions (fast on large inputs)', () => {
    const cells: Record<string, number | string> = {}
    for (let i = 1; i <= 20000; i++) {
      cells['A' + i] = 'g' + (i % 500)
      cells['B' + i] = 'c' + (i % 10)
      cells['C' + i] = i
    }
    const t = book(cells)
    const t0 = performance.now()
    const r = t.ev('PIVOTBY(A1:A20000,B1:B20000,C1:C20000,SUM)') as unknown[][]
    const ms = performance.now() - t0
    expect(r.length).toBe(502)
    expect(ms).toBeLessThan(3000)
    const p = t.ev('PIVOTBY(A1:A20000,B1:B20000,C1:C20000,PERCENTOF,,0,,0,,,2)') as number[][]
    expect(p.slice(1).flat().reduce((a, b) => a + (typeof b === 'number' ? b : 0), 0)).toBeCloseTo(1, 9)
  })
})

describe('PIVOTBY', () => {
  it('cross-tabulates with row and column totals', () => {
    const t = book(SALES)
    expect(t.ev('PIVOTBY(A2:A6,B2:B6,C2:C6,SUM)')).toEqual([
      ['', 'Apple', 'Pear', 'Total'],
      ['East', 11, 5, 16],
      ['West', 20, 15, 35],
      ['Total', 31, 20, 51]
    ])
  })

  it('shows field headers, honours total depths and relative_to for PERCENTOF', () => {
    const t = book(SALES)
    expect(t.ev('PIVOTBY(A1:A6,B1:B6,C1:C6,SUM,,0,,0)')).toEqual([['', 'Apple', 'Pear'], ['East', 11, 5], ['West', 20, 15]])
    expect(t.ev('PIVOTBY(A1:A6,B1:B6,C1:C6,SUM,3,0,,0)')).toEqual([
      ['', 'Product', ''], ['', 'Apple', 'Pear'], ['Region', 'Sales', 'Sales'], ['East', 11, 5], ['West', 20, 15]
    ])
    const pct = t.ev('PIVOTBY(A2:A6,B2:B6,C2:C6,PERCENTOF,,0,,0,,,2)') as number[][]
    expect(pct[1][1]).toBeCloseTo(11 / 51, 12)
    const byRow = t.ev('PIVOTBY(A2:A6,B2:B6,C2:C6,PERCENTOF,,0,,0,,,1)') as number[][]
    expect(byRow[1][1]).toBeCloseTo(11 / 16, 12)
    const byCol = t.ev('PIVOTBY(A2:A6,B2:B6,C2:C6,PERCENTOF,,0,,0)') as number[][]
    expect(byCol[1][1]).toBeCloseTo(11 / 31, 12)
  })

  it('leaves empty intersections blank', () => {
    const t = book({ A1: 'x', B1: 'p', C1: 1, A2: 'y', B2: 'q', C2: 2 })
    expect(t.ev('PIVOTBY(A1:A2,B1:B2,C1:C2,SUM,0,0,,0)')).toEqual([['', 'p', 'q'], ['x', 1, ''], ['y', '', 2]])
  })
})

describe('TRIMRANGE and trim-range references', () => {
  const data = { E2: 1, E3: 2, E4: 3, F3: 'x' }

  it('trims blank edges of references and arrays', () => {
    const t = book(data)
    expect(t.ev('ROWS(TRIMRANGE(E:E))')).toBe(3)
    expect(t.ev('SUM(TRIMRANGE(E:E))')).toBe(6)
    expect(t.ev('ROWS(TRIMRANGE(E1:E10,2))')).toBe(4)
    expect(t.ev('ROWS(TRIMRANGE(E1:E10,0))')).toBe(10)
    expect(t.ev('COLUMNS(TRIMRANGE(D1:H10))')).toBe(2)
    expect(t.ev('TRIMRANGE({0,1;2,3})')).toEqual([[0, 1], [2, 3]])
    expect(t.ev('TRIMRANGE(Z1:Z5)')).toEqual(err('#REF!'))
    // nothing to trim: the original range, even when blank
    expect(t.ev('ROWS(TRIMRANGE(Z1:Z5,0,0))')).toBe(5)
    expect(t.ev('COLUMNS(TRIMRANGE(Z1:AB5,0,0))')).toBe(3)
    expect(t.ev('ROWS(TRIMRANGE({1;2},0,0))')).toBe(2)
    expect(t.ev('TRIMRANGE(E1:E5,4)')).toEqual(err('#VALUE!'))
  })

  it('parses .: :. and .:. operators', () => {
    const t = book(data)
    expect(t.ev('ROWS(E1:.E10)')).toBe(4)
    expect(t.ev('ROWS(E1.:E10)')).toBe(9)
    expect(t.ev('ROWS(E1.:.E10)')).toBe(3)
    expect(t.ev('SUM(E:.E)')).toBe(6)
    expect(t.ev('ROWS(1:.10)')).toBe(4)
    const tok = tokenize('SUM(E1:.E10)')[2]
    expect(tok.type).toBe('ref')
    expect(tok.text).toBe('E1:.E10')
    expect(tok.ref?.trim).toBe('trailing')
    expect(tokenize('A.:.C')[0].ref?.trim).toBe('all')
  })

  it('keeps the operator when references are adjusted', () => {
    const t = book(data)
    t.set('G1', '=SUM(E1:.E10)')
    cmd.insertRows(t.wb, t.sheetId, 0, 1)
    expect(t.wb.sheets[0].getCell(1, 6)?.formula).toBe('SUM(E2:.E11)')
    expect(t.get('G2')).toBe(6)
  })

  it('round-trips through the xlsx _TRO_ form', () => {
    expect(toFileFormula('SUM(A:.A)')).toBe('SUM(_xlfn._TRO_TRAILING(A:A))')
    expect(toFileFormula('SUM(Sheet2!A1.:.B5)')).toBe('SUM(_xlfn._TRO_ALL(Sheet2!A1:B5))')
    expect(toFileFormula('ROWS(A1.:A9)')).toBe('ROWS(_xlfn._TRO_LEADING(A1:A9))')
    expect(fromFileFormula('SUM(_xlfn._TRO_TRAILING(A:A))')).toBe('SUM(A:.A)')
    expect(fromFileFormula('SUM(_xlfn._TRO_ALL(Sheet2!A1:B5))')).toBe('SUM(Sheet2!A1.:.B5)')
    expect(toFileFormula('GROUPBY(A2:A6,C2:C6,SUM)+TRIMRANGE(A:A)')).toBe('_xlfn.GROUPBY(A2:A6,C2:C6,SUM)+_xlfn.TRIMRANGE(A:A)')
    expect(toFileFormula('PY("1+1",0)')).toBe('_xlfn._xlws.PY("1+1",0)')
    expect(toFileFormula('TRANSLATE(A1)&COPILOT("x")')).toBe('_xlfn.TRANSLATE(A1)&_xlfn.COPILOT("x")')
  })
})

describe('FORECAST.ETS family', () => {
  const linear: Record<string, number> = {}
  for (let i = 1; i <= 10; i++) {
    linear['A' + i] = i
    linear['B' + i] = 2 * i + 1
  }
  const seasonal: Record<string, number> = {}
  const pattern = [0, 5, 0, -5]
  for (let i = 1; i <= 24; i++) {
    seasonal['A' + i] = i
    seasonal['B' + i] = 10 + i + pattern[(i - 1) % 4]
  }

  it('extrapolates a linear trend', () => {
    const t = book(linear)
    expect(t.ev('FORECAST.ETS(12,B1:B10,A1:A10)') as number).toBeCloseTo(25, 6)
    expect(t.ev('FORECAST.ETS(11,B1:B10,A1:A10,0)') as number).toBeCloseTo(23, 6)
    expect(t.ev('FORECAST.ETS.STAT(B1:B10,A1:A10,8)')).toBe(1)
    expect(t.ev('FORECAST.ETS.STAT(B1:B10,A1:A10,7)') as number).toBeCloseTo(0, 6)
  })

  it('detects and forecasts seasonality', () => {
    const t = book(seasonal)
    expect(t.ev('FORECAST.ETS.SEASONALITY(B1:B24,A1:A24)')).toBe(4)
    expect(t.ev('FORECAST.ETS(25,B1:B24,A1:A24)') as number).toBeCloseTo(35, 0)
    expect(t.ev('FORECAST.ETS(26,B1:B24,A1:A24,4)') as number).toBeCloseTo(41, 0)
    const a = t.ev('FORECAST.ETS.STAT(B1:B24,A1:A24,1)') as number
    expect(a).toBeGreaterThanOrEqual(0)
    expect(a).toBeLessThanOrEqual(1)
    expect(t.ev('FORECAST.ETS.CONFINT(30,B1:B24,A1:A24)') as number).toBeGreaterThanOrEqual(0)
  })

  it('handles unsorted timelines, gaps and duplicates', () => {
    const t = book({ A1: 3, B1: 7, A2: 1, B2: 3, A3: 5, B3: 11, A4: 4, B4: 9, A5: 5, B5: 11 })
    // timeline 1,3,4,5(x2): step 1, point 2 missing (completed by interpolation), duplicates averaged
    expect(t.ev('FORECAST.ETS(6,B1:B5,A1:A5,0)') as number).toBeCloseTo(13, 4)
    expect(t.ev('FORECAST.ETS.STAT(B1:B5,A1:A5,8)')).toBe(1)
  })

  it('supports calendar-month timelines (DATE(2024, SEQUENCE(12), 1)) and end-of-month dates', () => {
    const t = book()
    t.set('A1', '=DATE(2024,SEQUENCE(12),1)')
    t.set('B1', '=SEQUENCE(12)*10+5')
    expect(t.ev('FORECAST.ETS(DATE(2025,1,1),B1:B12,A1:A12,0)') as number).toBeCloseTo(135, 4)
    expect(t.ev('FORECAST.ETS(DATE(2025,3,1),B1:B12,A1:A12,0)') as number).toBeCloseTo(155, 4)
    expect(t.ev('FORECAST.ETS.STAT(B1:B12,A1:A12,8)')).toBe(1)
    t.set('C1', '=EOMONTH(DATE(2023,12,1),SEQUENCE(6))')
    expect(t.ev('FORECAST.ETS(EOMONTH(DATE(2024,6,1),1),B1:B6,C1:C6,0)') as number).toBeCloseTo(75, 4)
    // quarterly
    t.set('D1', '=DATE(2020,SEQUENCE(8,1,1,3),15)')
    expect(t.ev('FORECAST.ETS(DATE(2022,1,15),B1:B8,D1:D8,0)') as number).toBeCloseTo(95, 4)
  })

  it('rejects sparse timelines before allocating them and validates arguments first', () => {
    const t = book({ A1: 1, B1: 1, A2: 2, B2: 2, A3: 1e9, B3: 3 })
    const t0 = performance.now()
    expect(t.ev('FORECAST.ETS(2e9,B1:B3,A1:A3)')).toEqual(err('#NUM!'))
    expect(performance.now() - t0).toBeLessThan(500)
    const u = book({ A1: 1, B1: 3, A2: 2, B2: 5, A3: 3, B3: 7, A4: 4, B4: 9 })
    expect(u.ev('FORECAST.ETS(5,B1:B4,A1:A4,-0.5)')).toEqual(err('#NUM!'))
    expect(u.ev('FORECAST.ETS.STAT(B1:B4,A1:A4,8,-1)')).toEqual(err('#NUM!'))
    expect(u.ev('FORECAST.ETS.STAT(B1:B4,A1:A4,8,9000)')).toEqual(err('#NUM!'))
    expect(u.ev('FORECAST.ETS.STAT(B1:B4,A1:A4,8)')).toBe(1)
    expect(u.ev('FORECAST.ETS(5,B1:B4,A1:A4,0.5)') as number).toBeCloseTo(11, 4)
  })

  it('returns Excel errors for bad arguments', () => {
    const t = book(linear)
    expect(t.ev('FORECAST.ETS(5,B1:B10,A1:A10)')).toEqual(err('#NUM!'))
    expect(t.ev('FORECAST.ETS(12,B1:B10,A1:A9)')).toEqual(err('#N/A'))
    expect(t.ev('FORECAST.ETS(12,B1:B10,A1:A10,1,2)')).toEqual(err('#NUM!'))
    expect(t.ev('FORECAST.ETS(12,B1:B10,A1:A10,1,1,8)')).toEqual(err('#NUM!'))
    expect(t.ev('FORECAST.ETS.CONFINT(12,B1:B10,A1:A10,1)')).toEqual(err('#NUM!'))
    expect(t.ev('FORECAST.ETS.STAT(B1:B10,A1:A10,9)')).toEqual(err('#NUM!'))
    const irregular = book({ A1: 1, B1: 1, A2: 2, B2: 2, A3: 3.5, B3: 3 })
    expect(irregular.ev('FORECAST.ETS(5,B1:B3,A1:A3)')).toEqual(err('#NUM!'))
  })
})

describe('FILTERXML', () => {
  const t = book({ A1: '<a><b x="p">1</b><b>2</b><c>hi &amp; bye</c></a>' })
  it('selects nodes with XPath', () => {
    expect(t.ev('FILTERXML(A1,"//b")')).toEqual([[1], [2]])
    expect(t.ev('FILTERXML(A1,"/a/b[2]")')).toBe(2)
    expect(t.ev('FILTERXML(A1,"//b/@x")')).toBe('p')
    expect(t.ev('FILTERXML(A1,"//b[@x=\'p\']")')).toBe(1)
    expect(t.ev('FILTERXML(A1,"//b[.>1]")')).toBe(2)
    expect(t.ev('FILTERXML(A1,"//c")')).toBe('hi & bye')
    // only nodes: an expression with a number is an error in Excel
    expect(t.ev('FILTERXML(A1,"count(//b)")')).toEqual(err('#VALUE!'))
    expect(t.ev('FILTERXML(A1,"sum(//b) * 2")')).toEqual(err('#VALUE!'))
    expect(t.ev('FILTERXML(A1,"(//*)[last()]")')).toBe('hi & bye')
  })
  it('supports the classic split trick', () => {
    expect(t.ev('FILTERXML("<t><s>"&SUBSTITUTE("a,b,c",",","</s><s>")&"</s></t>","//s")')).toEqual([['a'], ['b'], ['c']])
    expect(t.ev('FILTERXML("<t><s>"&SUBSTITUTE("a,b,c",",","</s><s>")&"</s></t>","//s[position()>1]")')).toEqual([['b'], ['c']])
  })
  it('returns #VALUE! for bad XML, bad XPath or no match', () => {
    expect(t.ev('FILTERXML("<a>","//a")')).toEqual(err('#VALUE!'))
    expect(t.ev('FILTERXML(A1,"//nothing")')).toEqual(err('#VALUE!'))
    expect(t.ev('FILTERXML(A1,"//b[")')).toEqual(err('#VALUE!'))
  })
})

describe('BAHTTEXT and EUROCONVERT', () => {
  it('spells Thai baht', () => {
    expect(bahtText(1234)).toBe('หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน')
    expect(bahtText(0)).toBe('ศูนย์บาทถ้วน')
    expect(bahtText(11)).toBe('สิบเอ็ดบาทถ้วน')
    expect(bahtText(101)).toBe('หนึ่งร้อยเอ็ดบาทถ้วน')
    expect(bahtText(21.25)).toBe('ยี่สิบเอ็ดบาทยี่สิบห้าสตางค์')
    expect(bahtText(0.5)).toBe('ห้าสิบสตางค์')
    expect(bahtText(-10)).toBe('ลบสิบบาทถ้วน')
    expect(bahtText(1000000)).toBe('หนึ่งล้านบาทถ้วน')
    expect(bahtText(12000000)).toBe('สิบสองล้านบาทถ้วน')
    expect(book().ev('BAHTTEXT(1)')).toBe('หนึ่งบาทถ้วน')
  })
  it('converts euro member currencies like Excel', () => {
    expect(euroConvert(1.2, 'DEM', 'EUR')).toBe(0.61)
    expect(euroConvert(1, 'FRF', 'EUR', true, 3)).toBe(0.152)
    expect(euroConvert(1, 'FRF', 'EUR', false, 3)).toBe(0.15)
    expect(euroConvert(1, 'FRF', 'DEM', true, 3)).toBeCloseTo(0.29728616, 10)
    expect(euroConvert(100, 'eur', 'itl')).toBe(193627)
    const t = book()
    expect(t.ev('EUROCONVERT(1,"DEM","DEM")')).toBe(1)
    expect(t.ev('EUROCONVERT(1,"USD","EUR")')).toEqual(err('#VALUE!'))
    expect(t.ev('EUROCONVERT(1,"FRF","DEM",TRUE,2)')).toEqual(err('#VALUE!'))
    // triangulation precision must be a whole number ≥ 3 (not truncated first)
    expect(t.ev('EUROCONVERT(1,"FRF","DEM",TRUE,3.5)')).toEqual(err('#VALUE!'))
    expect(t.ev('EUROCONVERT(1,"FRF","DEM",TRUE,3)')).toBeCloseTo(0.29728616, 10)
    expect(t.ev('EUROCONVERT(1,"FRF","DEM",TRUE,"3")')).toBeCloseTo(0.29728616, 10)
  })
})

describe('connected-service functions', () => {
  it('are recognised and return the unavailable error', () => {
    const t = book()
    expect(t.ev('WEBSERVICE("https://example.com")')).toEqual(err('#VALUE!'))
    expect(t.ev('STOCKHISTORY("MSFT",45000)')).toEqual(err('#BLOCKED!'))
    expect(t.ev('TRANSLATE("hello","en","fr")')).toEqual(err('#BLOCKED!'))
    expect(t.ev('DETECTLANGUAGE("hello")')).toEqual(err('#BLOCKED!'))
    expect(t.ev('COPILOT("Summarize",A1:A3)')).toEqual(err('#BLOCKED!'))
    expect(t.ev('PY("1+1",0)')).toEqual(err('#BLOCKED!'))
    expect(t.ev('IMAGE("https://example.com/a.png")')).toEqual(err('#BLOCKED!'))
    expect(t.ev('RTD("prog","","topic")')).toEqual(err('#N/A'))
    expect(t.ev('CUBEVALUE("conn","[Measures].[Sales]")')).toEqual(err('#N/A'))
    expect(t.ev('CUBESETCOUNT(A1)')).toEqual(err('#N/A'))
    expect(t.ev('ERROR.TYPE(STOCKHISTORY("MSFT",1))')).toBe(11)
    expect(t.ev('ERROR.TYPE(#CONNECT!)')).toBe(10)
  })

  it('keep the value saved in the file while the formula is unchanged', () => {
    const t = book()
    t.wb.transact('load', () => t.wb.setCell(t.sheetId, 0, 0, { formula: 'WEBSERVICE("https://example.com")', value: 42 }))
    expect(t.get('A1')).toBe(42)
    t.set('A2', '=CUBEVALUE("conn")')
    expect(t.get('A2')).toEqual(err('#N/A'))
  })

  it('never feeds a cached value back through a larger expression', () => {
    const t = book({ B1: 1 })
    t.wb.transact('load', () => t.wb.setCell(t.sheetId, 0, 0, { formula: 'CUBEVALUE("conn")+B1', value: 42 }))
    expect(t.get('A1')).toEqual(err('#N/A'))
    t.set('B1', 2)
    t.eng.recalculate(true)
    expect(t.get('A1')).toEqual(err('#N/A'))
    t.wb.transact('load', () => t.wb.setCell(t.sheetId, 1, 0, { formula: 'IF(TRUE,WEBSERVICE("u"))', value: 7 }))
    expect(t.get('A2')).toEqual(err('#VALUE!'))
    // whole-cell call: stable across recalculations
    t.wb.transact('load', () => t.wb.setCell(t.sheetId, 2, 0, { formula: '_xlfn.STOCKHISTORY("X",1)', value: 5 }))
    t.eng.recalculate(true)
    t.eng.recalculate(true)
    expect(t.get('A3')).toBe(5)
  })
})

describe('function metadata', () => {
  it('lists every new function with a signature and description', () => {
    const all = new Map(listFunctions().map((f) => [f.name, f]))
    for (const n of ['GROUPBY', 'PIVOTBY', 'TRIMRANGE', 'FORECAST.ETS', 'FORECAST.ETS.CONFINT', 'FORECAST.ETS.SEASONALITY', 'FORECAST.ETS.STAT', 'FILTERXML', 'BAHTTEXT', 'EUROCONVERT', 'WEBSERVICE', 'STOCKHISTORY', 'TRANSLATE', 'DETECTLANGUAGE', 'COPILOT', 'PY', 'IMAGE', 'RTD', 'CUBEKPIMEMBER', 'CUBEMEMBER', 'CUBEMEMBERPROPERTY', 'CUBERANKEDMEMBER', 'CUBESET', 'CUBESETCOUNT', 'CUBEVALUE']) {
      const f = all.get(n)
      expect(f, n).toBeDefined()
      expect(f!.signature.startsWith(n + '(')).toBe(true)
      expect(f!.description.length).toBeGreaterThan(10)
    }
    expect(all.get('GROUPBY')!.minArgs).toBe(3)
    expect(all.get('GROUPBY')!.maxArgs).toBe(8)
    expect(all.get('PIVOTBY')!.maxArgs).toBe(11)
  })
})
