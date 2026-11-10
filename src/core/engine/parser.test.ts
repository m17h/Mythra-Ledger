import { describe, expect, it } from 'vitest'
import { tokenize } from './tokenizer'
import { FormulaSyntaxError, parseFormula, tryParse, type Node } from './parser'

/** Compact S-expression rendering of an AST for assertions. */
function sx(n: Node): string {
  switch (n.type) {
    case 'num':
      return String(n.value)
    case 'str':
      return JSON.stringify(n.value)
    case 'bool':
      return n.value ? 'TRUE' : 'FALSE'
    case 'err':
      return n.code
    case 'ref': {
      const r = n.ref
      const sheet = r.sheet ? `${r.sheet}${r.sheet2 ? ':' + r.sheet2 : ''}!` : ''
      return `ref(${sheet}${r.kind}:${r.r1},${r.c1},${r.r2},${r.c2})`
    }
    case 'name':
      return `name(${n.sheet ? n.sheet + '!' : ''}${n.name})`
    case 'struct':
      return `struct(${JSON.stringify(n.spec)})`
    case 'func':
      return `${n.name}(${n.args.map(sx).join(' ')})`
    case 'call':
      return `call(${sx(n.callee)} ${n.args.map(sx).join(' ')})`
    case 'unary':
      return `(${n.op}u ${sx(n.arg)})`
    case 'postfix':
      return `(% ${sx(n.arg)})`
    case 'spill':
      return `(# ${sx(n.arg)})`
    case 'bin':
      return `(${n.op === ' ' ? '∩' : n.op} ${sx(n.left)} ${sx(n.right)})`
    case 'union':
      return `(union ${n.items.map(sx).join(' ')})`
    case 'array':
      return `{${n.rows.map((r) => r.map((v) => (typeof v === 'object' && v ? v.code : JSON.stringify(v))).join(',')).join(';')}}`
    case 'missing':
      return '_'
  }
}

const p = (f: string) => sx(parseFormula(f))

describe('tokenizer', () => {
  it('is lossless and reports offsets', () => {
    const f = "SUM(A1:B2, 'My Sheet'!$C$3) & \"x\"\"y\""
    const toks = tokenize(f)
    expect(toks.map((t) => t.text).join('')).toBe(f)
    const refs = toks.filter((t) => t.type === 'ref')
    expect(refs.map((t) => [t.text, t.start, t.end])).toEqual([
      ['A1:B2', 4, 9],
      ["'My Sheet'!$C$3", 11, 26]
    ])
    expect(refs[1].sheet).toBe('My Sheet')
    expect(refs[1].range).toEqual({ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } })
    expect(toks.find((t) => t.type === 'string')!.value).toBe('x"y')
  })

  it('classifies functions, names, booleans and errors', () => {
    const types = (f: string) => tokenize(f).filter((t) => t.type !== 'whitespace').map((t) => t.type)
    expect(types('LOG10(A1)')).toEqual(['function', 'open', 'ref', 'close'])
    expect(types('TRUE+FALSE')).toEqual(['bool', 'operator', 'bool'])
    expect(types('TRUE()')).toEqual(['function', 'open', 'close'])
    expect(types('Tax_Rate*2')).toEqual(['name', 'operator', 'number'])
    expect(types('#N/A')).toEqual(['error'])
    expect(types('A1#')).toEqual(['ref', 'operator'])
    expect(types('_xlfn.XLOOKUP(1,A:A,B:B)')).toEqual(['function', 'open', 'number', 'comma', 'ref', 'comma', 'ref', 'close'])
    expect(types('Table1[[#Headers],[Col A]]')).toEqual(['structured'])
    expect(types('[@Qty]*2')).toEqual(['structured', 'operator', 'number'])
  })

  it('parses reference kinds', () => {
    const ref = (f: string) => tokenize(f).find((t) => t.type === 'ref')!.ref!
    expect(ref('$B$3')).toMatchObject({ kind: 'cell', r1: 2, c1: 1, ar1: true, ac1: true })
    expect(ref('B$3')).toMatchObject({ kind: 'cell', ar1: true, ac1: false })
    expect(ref('A:C')).toMatchObject({ kind: 'cols', c1: 0, c2: 2, r1: 0, r2: 1048575 })
    expect(ref('$2:5')).toMatchObject({ kind: 'rows', r1: 1, r2: 4, ar1: true, ar2: false })
    expect(ref('B2:A1')).toMatchObject({ kind: 'range', r1: 0, c1: 0, r2: 1, c2: 1 })
    expect(ref('Sheet1:Sheet3!A1')).toMatchObject({ sheet: 'Sheet1', sheet2: 'Sheet3', kind: 'cell' })
    expect(ref("'Jan:Mar'!B2")).toMatchObject({ sheet: 'Jan', sheet2: 'Mar' })
    expect(ref('2024!A1')).toMatchObject({ sheet: '2024', kind: 'cell' })
    expect(ref('Sheet2!#REF!')).toMatchObject({ sheet: 'Sheet2', kind: 'error' })
    expect(ref('XFD1048576')).toMatchObject({ r1: 1048575, c1: 16383 })
    // out of bounds is not a reference
    expect(tokenize('XFE1')[0].type).toBe('name')
  })
})

describe('parser', () => {
  it('honours Excel operator precedence', () => {
    expect(p('1+2*3')).toBe('(+ 1 (* 2 3))')
    expect(p('-2^2')).toBe('(^ (-u 2) 2)')
    expect(p('2^3^2')).toBe('(^ (^ 2 3) 2)')
    expect(p('50%^2')).toBe('(^ (% 50) 2)')
    expect(p('1&2=12')).toBe('(= (& 1 2) 12)')
    expect(p('-A1:A3')).toBe('(-u (: ref(cell:0,0,0,0) ref(cell:2,0,2,0)))'.replace('(: ref(cell:0,0,0,0) ref(cell:2,0,2,0))', 'ref(range:0,0,2,0)'))
    expect(p('A1:B2 B2:C3')).toBe('(∩ ref(range:0,0,1,1) ref(range:1,1,2,2))')
    expect(p('SUM((A1,B2))')).toBe('SUM((union ref(cell:0,0,0,0) ref(cell:1,1,1,1)))')
    expect(p('1<>2')).toBe('(<> 1 2)')
    expect(p('A1:INDEX(B:B,3)')).toBe('(: ref(cell:0,0,0,0) INDEX(ref(cols:0,1,1048575,1) 3))')
    expect(p('@A1:A10')).toBe('(@u ref(range:0,0,9,0))')
  })

  it('parses functions, missing args, arrays and lambdas', () => {
    expect(p('IF(A1,,1)')).toBe('IF(ref(cell:0,0,0,0) _ 1)')
    expect(p('NOW()')).toBe('NOW()')
    expect(p('_xlfn.XLOOKUP(1,A1:A3,B1:B3)')).toBe('XLOOKUP(1 ref(range:0,0,2,0) ref(range:0,1,2,1))')
    expect(p('{1,2;3,-4}')).toBe('{1,2;3,-4}')
    expect(p('{"a",TRUE,#N/A}')).toBe('{"a",true,#N/A}')
    expect(p('LAMBDA(x,x+1)(5)')).toBe('call(LAMBDA(name(x) (+ name(x) 1)) 5)')
    expect(p('LET(x,1,x*2)')).toBe('LET(name(x) 1 (* name(x) 2))')
    expect(p('SEQUENCE(3)#')).toBe('(# SEQUENCE(3))')
    expect(p('A1#')).toBe('(# ref(cell:0,0,0,0))')
    expect(p('Sheet2!Total')).toBe('name(Sheet2!Total)')
  })

  it('parses structured references', () => {
    const spec = (f: string) => (parseFormula(f) as Extract<Node, { type: 'struct' }>).spec
    expect(spec('Table1[Qty]')).toEqual({ table: 'Table1', specials: [], col1: 'Qty' })
    expect(spec('Table1[[#Headers],[Qty]]')).toEqual({ table: 'Table1', specials: ['#Headers'], col1: 'Qty' })
    expect(spec('Table1[@Qty]')).toEqual({ table: 'Table1', specials: ['#This Row'], col1: 'Qty' })
    expect(spec('[@[Unit Price]]')).toEqual({ table: undefined, specials: ['#This Row'], col1: 'Unit Price' })
    expect(spec('Table1[[Qty]:[Price]]')).toEqual({ table: 'Table1', specials: [], col1: 'Qty', col2: 'Price' })
    expect(spec('Table1[#All]')).toEqual({ table: 'Table1', specials: ['#All'] })
    expect(spec('Table1[]')).toEqual({ table: 'Table1', specials: [] })
  })

  it('reports syntax errors with positions', () => {
    const err = (f: string) => {
      const r = tryParse(f)
      expect(r.error).toBeInstanceOf(FormulaSyntaxError)
      return [r.error!.message, r.error!.position]
    }
    expect(err('SUM(1,2')[1]).toBe(7)
    expect(err('1+')[1]).toBe(2)
    expect(err('1+*2')).toEqual(["Unexpected operator '*'", 2])
    expect(err('(1')[1]).toBe(2)
    expect(err('"abc')[0]).toBe('Unterminated string')
    expect(err('{1,2;3}')[0]).toMatch(/same number/)
    expect(err('{A1}')[0]).toMatch(/Array constants/)
    expect(err('1 2')[1]).toBe(2)
    expect(err('')[0]).toBe('Empty formula')
    expect(tryParse('SUM(A1:A3)').ast).toBeDefined()
  })
})
