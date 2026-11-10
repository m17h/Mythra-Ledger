/** Lookup & Reference and dynamic-array functions. */
import { describe, expect, it } from 'vitest'
import { book, err } from './testutil'

function data() {
  const b = book({}, ['Sheet2'])
  b.fill('A1', [
    ['ID', 'Name', 'Dept', 'Salary'],
    [101, 'Ann', 'Sales', 5000],
    [102, 'Bob', 'IT', 6000],
    [103, 'Cat', 'Sales', 5500],
    [104, 'Dan', 'HR', 4000],
    [105, 'Eve', 'IT', 7000]
  ])
  b.set('Sheet2!B2', 42)
  return b
}

describe('classic lookups', () => {
  const b = data()
  const ev = (f: string, at?: string) => b.ev(f, at)

  it('VLOOKUP / HLOOKUP', () => {
    expect(ev('VLOOKUP(103,A2:D6,2,FALSE)')).toBe('Cat')
    expect(ev('VLOOKUP(103,A2:D6,4,0)')).toBe(5500)
    expect(ev('VLOOKUP(103.5,A2:D6,2)')).toBe('Cat')
    expect(ev('VLOOKUP(100,A2:D6,2)')).toEqual(err('#N/A'))
    expect(ev('VLOOKUP(999,A2:D6,2,FALSE)')).toEqual(err('#N/A'))
    expect(ev('VLOOKUP(101,A2:D6,5,FALSE)')).toEqual(err('#REF!'))
    expect(ev('VLOOKUP(101,A2:D6,0,FALSE)')).toEqual(err('#VALUE!'))
    expect(ev('VLOOKUP("c*",B2:D6,3,FALSE)')).toBe(5500)
    expect(ev('VLOOKUP("bob",B2:D6,2,FALSE)')).toBe('IT')
    expect(ev('VLOOKUP({102;105},A2:D6,2,FALSE)')).toEqual([['Bob'], ['Eve']])
    expect(ev('HLOOKUP("Dept",A1:D6,3,FALSE)')).toBe('IT')
    expect(ev('HLOOKUP("Salary",A1:D6,6,0)')).toBe(7000)
    expect(ev('HLOOKUP(3,{1,2,3;"a","b","c"},2,TRUE)')).toBe('c')
  })

  it('MATCH / XMATCH', () => {
    expect(ev('MATCH(39,{25,38,40,41},1)')).toBe(2)
    expect(ev('MATCH(41,{25,38,40,41},0)')).toBe(4)
    expect(ev('MATCH(40,{25,38,40,41},-1)')).toEqual(err('#N/A'))
    expect(ev('MATCH(40,{41,40,38,25},-1)')).toBe(2)
    expect(ev('MATCH(39,{41,40,38,25},-1)')).toBe(2)
    expect(ev('MATCH("b*",{"apple","banana"},0)')).toBe(2)
    expect(ev('MATCH("Dan",B1:B6,0)')).toBe(5)
    expect(ev('MATCH(1,A1:D2,0)')).toEqual(err('#N/A'))
    expect(ev('XMATCH(4,{5,4,3,2,1})')).toBe(2)
    expect(ev('XMATCH(4.5,{5,4,3,2,1},1)')).toBe(1)
    expect(ev('XMATCH(4.5,{5,4,3,2,1},-1)')).toBe(2)
    expect(ev('XMATCH("Gra??",{"Apple","Grape","Pear","Banana","Cherry"},2)')).toBe(2)
    expect(ev('XMATCH("IT",C2:C6,0,-1)')).toBe(5)
    expect(ev('XMATCH(25,{10,20,30,40},1,2)')).toBe(3)
  })

  it('XLOOKUP', () => {
    expect(ev('XLOOKUP("Cat",B2:B6,D2:D6)')).toBe(5500)
    expect(ev('XLOOKUP("Zed",B2:B6,D2:D6)')).toEqual(err('#N/A'))
    expect(ev('XLOOKUP("Zed",B2:B6,D2:D6,"missing")')).toBe('missing')
    expect(ev('XLOOKUP(4500,D2:D6,B2:B6,,-1)')).toBe('Dan')
    expect(ev('XLOOKUP(4500,D2:D6,B2:B6,,1)')).toBe('Ann')
    expect(ev('XLOOKUP("IT",C2:C6,B2:B6,,0,-1)')).toBe('Eve')
    expect(ev('XLOOKUP("c?t",B2:B6,A2:A6,,2)')).toBe(103)
    expect(ev('XLOOKUP(104,A2:A6,B2:D6)')).toEqual([['Dan', 'HR', 4000]])
    expect(ev('XLOOKUP("Salary",A1:D1,A2:D6)')).toEqual([[5000], [6000], [5500], [4000], [7000]])
    expect(ev('SUM(XLOOKUP(102,A2:A6,D2:D6):XLOOKUP(104,A2:A6,D2:D6))')).toBe(15500)
    expect(ev('XLOOKUP(103,A2:A6,B2:B4)')).toEqual(err('#VALUE!'))
    expect(ev('XLOOKUP(30,{10,20,30,40},{"a","b","c","d"},,0,2)')).toBe('c')
    expect(ev('XLOOKUP({101,105},A2:A6,B2:B6)')).toEqual([['Ann', 'Eve']])
  })

  it('LOOKUP', () => {
    const v = '{4.14,4.19,5.17,5.77,6.39}'
    const r = '{"red","orange","yellow","green","blue"}'
    expect(ev(`LOOKUP(4.19,${v},${r})`)).toBe('orange')
    expect(ev(`LOOKUP(5,${v},${r})`)).toBe('orange')
    expect(ev(`LOOKUP(7.66,${v},${r})`)).toBe('blue')
    expect(ev(`LOOKUP(0,${v},${r})`)).toEqual(err('#N/A'))
    expect(ev('LOOKUP("C",{"a","b","c","d";1,2,3,4})')).toBe(3)
    expect(ev('LOOKUP("bump",{"a",1;"b",2;"c",3})')).toBe(2)
  })

  it('INDEX / OFFSET / INDIRECT', () => {
    expect(ev('INDEX({1,2;3,4},2,2)')).toBe(4)
    expect(ev('INDEX({1,2;3,4},0,2)')).toEqual([[2], [4]])
    expect(ev('INDEX({1,2;3,4},1,0)')).toEqual([[1, 2]])
    expect(ev('INDEX({1,2,3},2)')).toBe(2)
    expect(ev('INDEX(B2:B6,3)')).toBe('Cat')
    expect(ev('INDEX(A2:D6,2,4)')).toBe(6000)
    expect(ev('SUM(INDEX(A2:D6,0,4))')).toBe(27500)
    expect(ev('INDEX(A2:D6,9,1)')).toEqual(err('#REF!'))
    expect(ev('INDEX((A2:A3,D2:D3),2,1,2)')).toBe(6000)
    expect(ev('OFFSET(A1,2,1)')).toBe('Bob')
    expect(ev('SUM(OFFSET(D1,1,0,5,1))')).toBe(27500)
    expect(ev('OFFSET(A1,-1,0)')).toEqual(err('#REF!'))
    expect(ev('ROWS(OFFSET(A1,0,0,3,2))')).toBe(3)
    expect(ev('INDIRECT("B3")')).toBe('Bob')
    expect(ev('INDIRECT("Sheet2!B2")')).toBe(42)
    expect(ev('INDIRECT("R3C2",FALSE)')).toBe('Bob')
    expect(ev('INDIRECT("R[1]C[1]",FALSE)', 'A2')).toBe('Bob')
    expect(ev('SUM(INDIRECT("D2:D"&6))')).toBe(27500)
    expect(ev('INDIRECT("bad ref")')).toEqual(err('#REF!'))
    expect(ev('INDIRECT("NoSheet!A1")')).toEqual(err('#REF!'))
  })

  it('ROW / COLUMN / ROWS / COLUMNS / ADDRESS / AREAS / TRANSPOSE / CHOOSE', () => {
    expect(ev('ROW()', 'C7')).toBe(7)
    expect(ev('ROW(C10)')).toBe(10)
    expect(ev('ROW(A1:A3)')).toEqual([[1], [2], [3]])
    expect(ev('COLUMN()', 'D3')).toBe(4)
    expect(ev('COLUMN(B1:D1)')).toEqual([[2, 3, 4]])
    expect(ev('ROWS(A1:C5)')).toBe(5)
    expect(ev('COLUMNS({1,2,3;4,5,6})')).toBe(3)
    expect(ev('ROWS(A:A)')).toBe(1048576)
    expect(ev('AREAS((A1:B2,C3,D4))')).toBe(3)
    expect(ev('ADDRESS(2,3)')).toBe('$C$2')
    expect(ev('ADDRESS(2,3,2)')).toBe('C$2')
    expect(ev('ADDRESS(2,3,2,FALSE)')).toBe('R2C[3]')
    expect(ev('ADDRESS(2,3,1,FALSE,"[Book1]Sheet1")')).toBe("'[Book1]Sheet1'!R2C3")
    expect(ev('ADDRESS(2,3,1,FALSE,"EXCEL SHEET")')).toBe("'EXCEL SHEET'!R2C3")
    expect(ev('ADDRESS(1,28,4)')).toBe('AB1')
    expect(ev('TRANSPOSE({1,2,3})')).toEqual([[1], [2], [3]])
    expect(ev('CHOOSE(2,"a","b","c")')).toBe('b')
    expect(ev('CHOOSE(4,"a","b")')).toEqual(err('#VALUE!'))
    expect(ev('SUM(CHOOSE(2,A2:A6,D2:D6))')).toBe(27500)
    expect(ev('CHOOSE({1,2},"x","y")')).toEqual([['x', 'y']])
    expect(ev('FORMULATEXT(A1)')).toEqual(err('#N/A'))
    expect(ev('HYPERLINK("http://x.com","site")')).toBe('site')
  })
})

describe('exact-match index cache', () => {
  it('stays correct when the looked-up table changes', () => {
    const b = book()
    const rows = Array.from({ length: 40 }, (_, i) => [`k${i}`, i])
    b.fill('A1', rows)
    b.set('D1', '=MATCH("k30",A1:A40,0)')
    b.set('D2', '=VLOOKUP("k5",A1:B40,2,FALSE)')
    b.set('D3', '=XLOOKUP("new",A1:A40,B1:B40,"none")')
    expect(b.get('D1')).toBe(31)
    expect(b.get('D2')).toBe(5)
    expect(b.get('D3')).toBe('none')
    b.set('A30', 'k30') // earlier duplicate now wins
    expect(b.get('D1')).toBe(30)
    b.set('A10', 'new')
    expect(b.get('D3')).toBe(9)
    b.wb.undo()
    expect(b.get('D3')).toBe('none')
  })

  it('sees values of formulas and spills inside the table', () => {
    const b = book({ E1: 1 })
    b.set('A1', '="key"&SEQUENCE(30)') // spills key1..key30 down column A
    b.set('B1', '=SEQUENCE(30)*E1')
    b.set('D1', '=XLOOKUP("key20",A1:A30,B1:B30)')
    b.set('D2', '=MATCH("key25",A1:A30,0)')
    expect(b.get('D1')).toBe(20)
    expect(b.get('D2')).toBe(25)
    b.set('E1', 10)
    expect(b.get('D1')).toBe(200)
    b.set('A1', '="id"&SEQUENCE(30)')
    expect(b.get('D2')).toEqual(err('#N/A'))
  })

  it('makes many lookups over a large table fast', () => {
    const b = book()
    const n = 20000
    const s = b.wb.sheets[0]
    for (let r = 0; r < n; r++) {
      s.cells.set(r * 16384, { value: `id${r}` })
      s.cells.set(r * 16384 + 1, { value: r * 2 })
      s.cells.set(r * 16384 + 3, { value: null, formula: `XLOOKUP("id"&${n - 1 - r},$A$1:$A$${n},$B$1:$B$${n})` })
      s.cells.set(r * 16384 + 4, { value: null, formula: `MATCH(B${r + 1},$B$1:$B$${n},1)` })
    }
    const t0 = performance.now()
    b.eng.rebuild()
    expect(performance.now() - t0).toBeLessThan(3000)
    expect(s.getValue(0, 3)).toBe((n - 1) * 2)
    expect(s.getValue(n - 1, 4)).toBe(n)
  })
})

describe('dynamic array functions', () => {
  const b = data()
  const ev = (f: string) => b.ev(f)

  it('FILTER', () => {
    expect(ev('FILTER(B2:B6,C2:C6="IT")')).toEqual([['Bob'], ['Eve']])
    expect(ev('FILTER(A2:D6,D2:D6>5500)')).toEqual([[102, 'Bob', 'IT', 6000], [105, 'Eve', 'IT', 7000]])
    expect(ev('FILTER(B2:B6,(C2:C6="Sales")*(D2:D6>5000))')).toBe('Cat')
    expect(ev('FILTER(B2:B6,C2:C6="None")')).toEqual(err('#CALC!'))
    expect(ev('FILTER(B2:B6,C2:C6="None","none")')).toBe('none')
    expect(ev('FILTER({1,2,3},{TRUE,FALSE,TRUE})')).toEqual([[1, 3]])
    expect(ev('FILTER(B2:B6,C2:C4="IT")')).toEqual(err('#VALUE!'))
  })

  it('SORT / SORTBY / UNIQUE', () => {
    expect(ev('SORT({3;1;2})')).toEqual([[1], [2], [3]])
    expect(ev('SORT({3;1;2},1,-1)')).toEqual([[3], [2], [1]])
    expect(ev('SORT({"b",2;"a",1;"c",3},2)')).toEqual([['a', 1], ['b', 2], ['c', 3]])
    expect(ev('SORT({3,1,2},1,1,TRUE)')).toEqual([[1, 2, 3]])
    expect(ev('SORT({1;"b";TRUE;"A"})')).toEqual([[1], ['A'], ['b'], [true]])
    expect(ev('SORT(B2:B6,,-1)')).toEqual([['Eve'], ['Dan'], ['Cat'], ['Bob'], ['Ann']])
    expect(ev('SORTBY(B2:B6,D2:D6,-1)')).toEqual([['Eve'], ['Bob'], ['Cat'], ['Ann'], ['Dan']])
    expect(ev('SORTBY(B2:B6,C2:C6,1,D2:D6,-1)')).toEqual([['Dan'], ['Eve'], ['Bob'], ['Cat'], ['Ann']])
    expect(ev('UNIQUE(C2:C6)')).toEqual([['Sales'], ['IT'], ['HR']])
    expect(ev('UNIQUE(C2:C6,,TRUE)')).toBe('HR')
    expect(ev('UNIQUE({"a","A","b"},TRUE)')).toEqual([['a', 'b']])
    expect(ev('UNIQUE({1,1;2,2;1,1})')).toEqual([[1, 1], [2, 2]])
    expect(ev('ROWS(UNIQUE(C2:C6))')).toBe(3)
  })

  it('shaping functions', () => {
    const m = '{1,2,3;4,5,6;7,8,9}'
    expect(ev(`CHOOSECOLS(${m},1,3)`)).toEqual([[1, 3], [4, 6], [7, 9]])
    expect(ev(`CHOOSECOLS(${m},-1)`)).toEqual([[3], [6], [9]])
    expect(ev(`CHOOSECOLS(${m},4)`)).toEqual(err('#VALUE!'))
    expect(ev(`CHOOSEROWS(${m},2)`)).toEqual([[4, 5, 6]])
    expect(ev(`TAKE(${m},2)`)).toEqual([[1, 2, 3], [4, 5, 6]])
    expect(ev(`TAKE(${m},-1,-2)`)).toEqual([[8, 9]])
    expect(ev(`DROP(${m},1,1)`)).toEqual([[5, 6], [8, 9]])
    expect(ev(`DROP(${m},-2)`)).toEqual([[1, 2, 3]])
    expect(ev(`DROP(${m},3)`)).toEqual(err('#CALC!'))
    expect(ev('VSTACK({1,2},{3,4;5,6})')).toEqual([[1, 2], [3, 4], [5, 6]])
    expect(ev('VSTACK({1},{2,3})')).toEqual([[1, err('#N/A')], [2, 3]])
    expect(ev('HSTACK({1;2},{3;4})')).toEqual([[1, 3], [2, 4]])
    expect(ev(`TOCOL(${m})`)).toEqual([[1], [2], [3], [4], [5], [6], [7], [8], [9]])
    expect(ev(`TOROW({1,2;3,4},,TRUE)`)).toEqual([[1, 3, 2, 4]])
    expect(ev('TOCOL({1,#N/A,3},2)')).toEqual([[1], [3]])
    expect(ev('WRAPROWS({1,2,3,4,5},2)')).toEqual([[1, 2], [3, 4], [5, err('#N/A')]])
    expect(ev('WRAPCOLS({1,2,3,4,5},2,0)')).toEqual([[1, 3, 5], [2, 4, 0]])
    expect(ev('EXPAND({1,2},2,3,"-")')).toEqual([[1, 2, '-'], ['-', '-', '-']])
    expect(ev('EXPAND({1,2},1)')).toEqual([[1, 2]])
  })

  it('spills dynamic array results into the grid', () => {
    const d = data()
    d.set('F1', '=SORT(UNIQUE(C2:C6))')
    expect(d.range('F1:F3')).toEqual([['HR'], ['IT'], ['Sales']])
    d.set('G1', '=COUNTIF(C2:C6,F1#)')
    expect(d.range('G1:G3')).toEqual([[1], [2], [2]])
    d.set('C6', 'Ops')
    expect(d.range('F1:F4')).toEqual([['HR'], ['IT'], ['Ops'], ['Sales']])
    expect(d.range('G1:G4')).toEqual([[1], [1], [1], [2]])
  })
})
