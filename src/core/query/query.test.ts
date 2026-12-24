import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { exportXlsx } from '../io/xlsx'
import { dateToSerial } from '../model/dates'
import type { CellValue } from '../model/types'
import { Workbook } from '../model/workbook'
import { applyStep, choices, fits, firstSteps, formulaProblem, QueryRunner, readContent, toText, toType, type QueryDef, type QueryTable, type QueryType, type SourceReader, type StepBody } from '.'

const D = (y: number, m: number, d: number) => dateToSerial(y, m, d)
const bytes = (s: string) => new TextEncoder().encode(s)
function T(heads: string[], rows: CellValue[][], types: QueryType[] = []): QueryTable { return { columns: heads.map((name, i) => ({ name, type: types[i] ?? 'any' })), rows } }
const none = { query: () => { throw new Error('no other query') } }
const code = (v: CellValue) => (v && typeof v === 'object' ? v.code : v)
/** Header names and rows after some steps. */
function go(t: QueryTable, ...steps: StepBody[]): [string[], CellValue[][]] {
  const r = steps.reduce((x, s) => applyStep(x, s, none), t)
  return [r.columns.map((c) => c.name), r.rows.map((row) => row.map(code))]
}
const sales = T(['Region', 'Amount', 'Day'], [['North', 10, D(2024, 1, 5)], ['South', 5, D(2024, 2, 29)], ['North', null, D(2023, 12, 31)], ['east', 2.5, null]], ['text', 'number', 'date'])

describe('reading text as values', () => {
  it('knows numbers and dates in the way of a locale', () => {
    const n = (s: string, l?: string) => code(toType(s, 'number', 'any', l))
    expect(['1,234.5', ' 12 ', '(3)', '5%', '$1.50', '-2e3', '1,5', 'x', '', '1,23,456'].map((s) => n(s))).toEqual([1234.5, 12, -3, 0.05, 1.5, -2000, '#VALUE!', '#VALUE!', null, 123456])
    expect(['1.234,5', '3,5', '1.234.567'].map((s) => n(s, 'de-DE'))).toEqual([1234.5, 3.5, 1234567])
    expect(n('1\u202f234,5', 'fr-FR')).toBe(1234.5)
    const d = (s: string, l?: string, t: QueryType = 'date') => code(toType(s, t, 'any', l))
    expect(['2/3/2024', '2024-02-03', 'Feb 3, 2024', '3 February 2024', '20240203', '2024-02-03T10:00:00Z'].map((s) => d(s))).toEqual(Array(6).fill(D(2024, 2, 3)))
    expect(['3.2.2024', '03.02.24', '3. Februar 2024', '3. Feb. 2024'].map((s) => d(s, 'de-DE'))).toEqual(Array(4).fill(D(2024, 2, 3)))
    expect(d('3/2/2024', 'en-GB')).toBe(D(2024, 2, 3))
    expect(['31/12/2024', '2/30/2024', 'hello', '12'].map((s) => d(s))).toEqual(['#VALUE!', '#VALUE!', '#VALUE!', 12])
    expect(d('2/3/2024 6:00 PM', undefined, 'datetime')).toBe(D(2024, 2, 3) + 0.75)
    expect(d('18:00', undefined, 'time')).toBe(0.75)
    expect([toType(2.5, 'integer'), toType(3.5, 'integer'), toType(1.23456, 'currency'), toType('TRUE', 'logical'), code(toType('yes', 'logical'))]).toEqual([2, 4, 1.2346, true, '#VALUE!'])
    expect([toText(D(2024, 2, 3), 'date', 'de-DE'), toText(1.5, 'number', 'de-DE'), toText(D(2024, 2, 3) + 0.75, 'datetime')]).toEqual(['3.2.2024', '1,5', '2/3/2024 6:00:00 PM'])
  })
})

describe('steps', () => {
  it('rows and headers', () => {
    const raw = T(['Column1', 'Column2'], [['a', 'a'], ['1', ''], ['2', '3']])
    expect(go(raw, { op: 'headers' })).toEqual([['a', 'a.1'], [['1', ''], ['2', '3']]])
    expect(go(raw, { op: 'headers' }, { op: 'demote' })).toEqual([['Column1', 'Column2'], [['a', 'a.1'], ['1', ''], ['2', '3']]])
    const n = T(['n'], [[1], [2], [3], [4], [5]]), rows = (s: StepBody) => go(n, s)[1].flat()
    expect(rows({ op: 'rows', how: 'skip', count: 2 })).toEqual([3, 4, 5])
    expect(rows({ op: 'rows', how: 'skipLast', count: 2 })).toEqual([1, 2, 3])
    expect(rows({ op: 'rows', how: 'keep', count: 9 })).toEqual([1, 2, 3, 4, 5])
    expect(rows({ op: 'rows', how: 'keepLast', count: 1 })).toEqual([5])
    expect(rows({ op: 'rows', how: 'keepRange', from: 2, count: 2 })).toEqual([2, 3])
    expect(rows({ op: 'reverse' })).toEqual([5, 4, 3, 2, 1])
    expect(go(T(['a', 'b'], [[null, ''], [1, null]]), { op: 'removeBlank' })[1]).toEqual([[1, null]])
    const dup = T(['a', 'b'], [[1, 'x'], [1, 'X'], [1, 'x'], [2, 'x']])
    expect(go(dup, { op: 'distinct' })[1]).toHaveLength(3)
    expect(go(dup, { op: 'distinct', columns: ['a'] })[1]).toEqual([[1, 'x'], [2, 'x']])
    expect(go(dup, { op: 'distinct', columns: ['a', 'b'], keepDuplicates: true })[1]).toEqual([[1, 'x'], [1, 'x']])
  })
  it('columns', () => {
    expect(go(sales, { op: 'select', columns: ['Day', 'Region'] })[0]).toEqual(['Day', 'Region'])
    expect(go(sales, { op: 'remove', columns: ['Amount'] })[0]).toEqual(['Region', 'Day'])
    expect(go(sales, { op: 'reorder', columns: ['Day', 'Region'] })[0]).toEqual(['Day', 'Amount', 'Region'])
    expect(go(sales, { op: 'rename', names: [['Amount', 'Sum'], ['Region', 'Amount']] })[0]).toEqual(['Amount', 'Sum', 'Day'])
    expect(() => go(sales, { op: 'rename', names: [['Amount', 'Day']] })).toThrow(/twice/)
    expect(() => go(sales, { op: 'remove', columns: ['Nope'] })).toThrow('The column “Nope” was not found.')
    expect(go(sales, { op: 'duplicate', column: 'Region', name: 'Copy' })[1][0]).toEqual(['North', 10, D(2024, 1, 5), 'North'])
  })
  it('filter, sort and errors', () => {
    const f = (test: never, value?: CellValue, column = 'Region') => go(sales, { op: 'filter', conditions: [{ column, test, value }] })[1].map((r) => r[0])
    expect(f('contains' as never, 'or')).toEqual(['North', 'North'])
    expect(f('notBegins' as never, 'N')).toEqual(['South', 'east'])
    expect(f('greaterOrEqual' as never, 5, 'Amount')).toEqual(['North', 'South'])
    expect(f('blank' as never, undefined, 'Amount')).toEqual(['North'])
    expect(f('notEquals' as never, 5, 'Amount')).toEqual(['North', 'North', 'east'])
    expect(go(sales, { op: 'filter', or: true, conditions: [{ column: 'Amount', test: 'less', value: 3 }, { column: 'Region', test: 'equals', value: 'South' }] })[1]).toHaveLength(2)
    expect(go(sales, { op: 'pick', column: 'Amount', values: [null, 5] })[1].map((r) => r[1])).toEqual([5, null])
    expect(go(sales, { op: 'pick', column: 'Amount', values: [null, 5], not: true })[1].map((r) => r[1])).toEqual([10, 2.5])
    expect(go(sales, { op: 'sort', keys: [{ column: 'Region' }, { column: 'Amount', desc: true }] })[1].map((r) => [r[0], r[1]])).toEqual([['North', 10], ['North', null], ['South', 5], ['east', 2.5]])
    const bad = T(['a', 'b'], [['1', 'x'], ['q', 'y']]), typed: StepBody = { op: 'types', types: [['a', 'number']] }
    expect(go(bad, typed)[1]).toEqual([[1, 'x'], ['#VALUE!', 'y']])
    expect(go(bad, typed, { op: 'errors', how: 'remove' })[1]).toEqual([[1, 'x']])
    expect(go(bad, typed, { op: 'errors', how: 'keep', columns: ['a'] })[1]).toEqual([['#VALUE!', 'y']])
    expect(go(bad, typed, { op: 'replaceErrors', columns: ['a'], value: 0 })[1]).toEqual([[1, 'x'], [0, 'y']])
  })
  it('changes values', () => {
    const t = T(['s', 'n'], [['  ann o’neil-smith\u0007 ', 2.345], [null, -7]], ['text', 'number'])
    const s = (how: never, text?: string) => go(t, { op: 'text', columns: ['s'], how, text })[1][0][0]
    expect([s('trim' as never), s('proper' as never), s('length' as never), s('prefix' as never, '>')]).toEqual(['ann o’neil-smith\u0007', '  Ann O’Neil-Smith\u0007 ', 20, '>  ann o’neil-smith\u0007 '])
    const n = (how: never, by?: number) => go(t, { op: 'number', columns: ['n'], how, by })[1].map((r) => r[1])
    expect([n('round' as never, 2), n('roundUp' as never, 0), n('divide' as never, 0), n('abs' as never)]).toEqual([[2.34, -7], [3, -7], ['#DIV/0!', '#DIV/0!'], [2.345, 7]])
    expect(go(t, { op: 'replace', columns: ['s'], find: 'n', with: 'N' })[1][0][0]).toBe('  aNN o’Neil-smith\u0007 ')
    expect(go(t, { op: 'replace', columns: ['s'], find: null, with: '-' })[1][1][0]).toBe('-')
    const d = (how: never) => go(sales, { op: 'date', columns: ['Day'], how })[1].map((r) => r[2])
    expect([d('quarter' as never), d('monthName' as never), d('endOfMonth' as never), d('week' as never), d('weekdayName' as never)]).toEqual([[1, 1, 4, null], ['January', 'February', 'December', null], [D(2024, 1, 31), D(2024, 2, 29), D(2023, 12, 31), null], [1, 9, 53, null], ['Friday', 'Thursday', 'Sunday', null]])
    const x = T(['v'], [['a-b-c'], ['xyz'], [null]])
    const e = (o: object) => go(x, { op: 'extract', columns: ['v'], ...o } as StepBody)[1].flat()
    expect([e({ how: 'first', count: 2 }), e({ how: 'last', count: 1 }), e({ how: 'range', start: 1, count: 2 }), e({ how: 'before', before: '-' }), e({ how: 'after', before: '-' }), e({ how: 'between', before: '-', after: '-' })]).toEqual([['a-', 'xy', null], ['c', 'z', null], ['-b', 'yz', null], ['a', 'xyz', null], ['b-c', '', null], ['b', '', null]])
    expect(go(T(['a'], [[null], [1], [null], [2], [null]]), { op: 'fill', columns: ['a'] })[1].flat()).toEqual([null, 1, 1, 2, 2])
    expect(go(T(['a'], [[null], [1], [null], [2], [null]]), { op: 'fill', columns: ['a'], up: true })[1].flat()).toEqual([1, 1, 2, 2, null])
  })
  it('splits, merges and adds columns', () => {
    const x = T(['id', 'v', 'z'], [[1, 'a,b,c', 0], [2, 'd', 0], [3, null, 0]], ['any', 'text', 'any'])
    expect(go(x, { op: 'split', column: 'v', by: 'delimiter', delimiter: ',' })).toEqual([['id', 'v.1', 'v.2', 'v.3', 'z'], [[1, 'a', 'b', 'c', 0], [2, 'd', null, null, 0], [3, null, null, null, 0]]])
    expect(go(x, { op: 'split', column: 'v', by: 'delimiter', delimiter: ',', at: 'last', into: ['p', 'q'] })[1]).toEqual([[1, 'a,b', 'c', 0], [2, 'd', null, 0], [3, null, null, 0]])
    expect(go(x, { op: 'split', column: 'v', by: 'delimiter', delimiter: ',', rows: true })[1].map((r) => r[1])).toEqual(['a', 'b', 'c', 'd', null])
    expect(go(x, { op: 'split', column: 'v', by: 'positions', positions: [1, 3] })[1][0]).toEqual([1, 'a', ',b', ',c', 0])
    expect(go(x, { op: 'split', column: 'v', by: 'length', length: 2 })[1][0]).toEqual([1, 'a,', 'b,', 'c', 0])
    expect(go(sales, { op: 'merge', columns: ['Amount', 'Region'], separator: '/', name: 'Both' })).toEqual([['Both', 'Day'], [['10/North', D(2024, 1, 5)], ['5/South', D(2024, 2, 29)], ['/North', D(2023, 12, 31)], ['2.5/east', null]]])
    expect(go(sales, { op: 'index', name: 'i', from: 1, step: 2 })[1].map((r) => r[3])).toEqual([1, 3, 5, 7])
    expect(go(sales, { op: 'custom', name: 'c', formula: '=IF([Amount]>4,[@Region]&"!",ROUND([Amount]*2,0))' })[1].map((r) => r[3])).toEqual(['North!', 'South!', 0, 5])
    expect(go(sales, { op: 'custom', name: 'c', formula: '1/[Amount]' })[1].map((r) => r[3])).toEqual([0.1, 0.2, '#DIV/0!', 0.4])
    expect(formulaProblem('[Price]*2', ['Amount'])).toMatch(/Price/)
    expect(formulaProblem('A1*2', [])).toMatch(/cannot use cells/)
    expect(formulaProblem('SUM(', [])).toBeTruthy()
    expect(go(sales, { op: 'conditional', name: 'c', rules: [{ column: 'Amount', test: 'greater', value: 9, then: 'big' }, { column: 'Amount', test: 'blank', then: null, thenColumn: 'Region' }], otherwise: 'small' })[1].map((r) => r[3])).toEqual(['big', 'small', 'North', 'small'])
  })
  it('groups, pivots and unpivots', () => {
    expect(go(sales, { op: 'group', by: ['Region'], values: [{ name: 'n', how: 'count' }, { name: 'sum', how: 'sum', column: 'Amount' }, { name: 'avg', how: 'average', column: 'Amount' }, { name: 'max', how: 'max', column: 'Day' }, { name: 'd', how: 'distinct', column: 'Amount' }] }))
      .toEqual([['Region', 'n', 'sum', 'avg', 'max', 'd'], [['North', 2, 10, 10, D(2024, 1, 5), 2], ['South', 1, 5, 5, D(2024, 2, 29), 1], ['east', 1, 2.5, 2.5, null, 1]]])
    expect(go(sales, { op: 'group', by: [], values: [{ name: 'n', how: 'count' }, { name: 'm', how: 'median', column: 'Amount' }] })[1]).toEqual([[4, 5]])
    const long = T(['who', 'what', 'n'], [['a', 'x', 1], ['a', 'y', 2], ['b', 'x', 3], ['a', 'x', 4]])
    const wide: StepBody = { op: 'pivot', column: 'what', values: 'n', how: 'sum' }
    expect(go(long, wide)).toEqual([['who', 'x', 'y'], [['a', 5, 2], ['b', 3, null]]])
    expect(go(long, wide, { op: 'unpivot', columns: ['who'], others: true, attribute: 'what', value: 'n' })).toEqual([['who', 'what', 'n'], [['a', 'x', 5], ['a', 'y', 2], ['b', 'x', 3]]])
    expect(go(T(['a', 'b'], [[1, 2], [3, 4]]), { op: 'transpose' })).toEqual([['Column1', 'Column2'], [[1, 3], [2, 4]]])
  })
  it('joins of every kind', () => {
    const right = T(['Region', 'Boss'], [['North', 'Ann'], ['West', 'Bo'], ['North', 'Cy']])
    const j = (kind: never) => { const r = applyStep(applyStep(sales, { op: 'remove', columns: ['Day'] }, none), { op: 'join', query: 'r', left: ['Region'], right: ['Region'], kind, take: ['Boss'] }, { query: () => right }); return r.rows.map((x) => x.join('|')) }
    expect(j('left' as never)).toEqual(['North|10|Ann', 'North|10|Cy', 'South|5|', 'North||Ann', 'North||Cy', 'east|2.5|'])
    expect(j('inner' as never)).toHaveLength(4)
    expect(j('leftAnti' as never)).toEqual(['South|5', 'east|2.5'])
    expect(j('rightAnti' as never)).toEqual(['||Bo'])
    expect(j('right' as never)).toEqual(['North|10|Ann', 'North|10|Cy', 'North||Ann', 'North||Cy', '||Bo'])
    expect(j('full' as never)).toHaveLength(7)
  })
})

describe('sources', () => {
  const read = async (text: string, content: object, type?: string) => { const t = await readContent({ bytes: bytes(text), name: 'x', type }, content as never); return [t.columns.map((c) => c.name), t.rows] }
  it('delimited text', async () => {
    expect(await read('a;b\r\n"1;2";"say ""hi"""\r\n3\r\n', { as: 'csv' })).toEqual([['Column1', 'Column2'], [['a', 'b'], ['1;2', 'say "hi"'], ['3', null]]])
    expect((await read('a||b||c\n1||2||3', { as: 'csv', csv: { delimiter: '||' } }))[1]).toEqual([['a', 'b', 'c'], ['1', '2', '3']])
    expect((await read('"a,b\n1,2', { as: 'csv', csv: { delimiter: ',', noQuotes: true } }))[1]).toEqual([['"a', 'b'], ['1', '2']])
    expect((await readContent({ bytes: new Uint8Array([0xe4, 0x3b, 0x31]), name: 'x' }, { as: 'csv', csv: { encoding: 'windows-1252' } })).rows).toEqual([['ä', '1']])
    expect((await read('', { as: 'csv' }))[1]).toEqual([])
  })
  it('JSON, flattened', async () => {
    const text = '{"meta":{"n":2},"items":[{"id":1,"who":{"name":"Ann","tags":["a","b"]}},{"id":2,"extra":true}]}'
    expect(await read(text, { as: 'json', path: ['items'] })).toEqual([['id', 'who.name', 'who.tags', 'extra'], [[1, 'Ann', '["a","b"]', null], [2, null, null, true]]])
    expect((await choices({ bytes: bytes(text), name: 'x.json' })).map((c) => c.label)).toEqual(['items', 'The whole record'])
    expect((await read('{"a":1}\n{"a":2}', { as: 'json' }))[1]).toEqual([[1], [2]])
    await expect(read('{', { as: 'json' })).rejects.toThrow(/not valid JSON/)
    await expect(read(text, { as: 'json', path: ['gone'] })).rejects.toThrow(/not found/)
  })
  it('tables of a web page, without running anything', async () => {
    const page = '<!doctype html><title>x</title><script>document.write("<table><tr><td>no")</script><h2>Prices &amp; more</h2><table><tr><th>Item<th>Price</tr><tr><td rowspan=2>Pear<td>1&nbsp;000</tr><tr><td><b>2</b><br>3</table><table><caption>Second</caption><tr><td colspan="2">a</td></tr><tr><td>b<td>c</table><!-- <table> -->'
    expect(await read(page, { as: 'html' })).toEqual([['Item', 'Price'], [['Pear', '1 000'], ['Pear', '2 3']]])
    expect(await read(page, { as: 'html', table: 1 })).toEqual([['Column1', 'Column2'], [['a', 'a'], ['b', 'c']]])
    expect((await choices({ bytes: bytes(page), name: 'p', type: 'text/html' })).map((c) => c.label)).toEqual(['Prices & more', 'Second'])
    await expect(read('<p>nothing', { as: 'html' })).rejects.toThrow(/no tables/)
  })
  it('workbooks: sheets, tables, names and ranges, with their dates', async () => {
    const wb = new Workbook()
    createEngine(wb)
    const id = wb.sheets[0].id
    cmd.setRangeInputs(wb, id, { row: 1, col: 1 }, [['Item', 'When', 'N'], ['a', '1/5/2024', '=1+1'], ['b', '2/6/2024', '3']])
    cmd.createTable(wb, id, { start: { row: 1, col: 1 }, end: { row: 3, col: 3 } }, { name: 'Things' })
    cmd.defineName(wb, { name: 'Area', formula: 'Sheet1!$B$3:$C$4' })
    const raw = { bytes: await exportXlsx(wb), name: 'b.xlsx' }
    expect((await choices(raw)).map((c) => `${c.label}: ${c.detail}`)).toEqual(['Things: Table, 2 × 3', 'Sheet1: Sheet, 3 × 3', 'Area: Name, Sheet1!B3:C4'])
    const t = await readContent(raw, { as: 'excel', item: { kind: 'table', name: 'things' } })
    expect([t.columns, t.rows]).toEqual([[{ name: 'Item', type: 'any' }, { name: 'When', type: 'date' }, { name: 'N', type: 'any' }], [['a', D(2024, 1, 5), 2], ['b', D(2024, 2, 6), 3]]])
    expect((await readContent(raw, { as: 'excel', item: { kind: 'name', name: 'Area' } })).rows).toEqual([['a', D(2024, 1, 5)], ['b', D(2024, 2, 6)]])
    expect((await readContent(raw, { as: 'excel', item: { kind: 'sheet', name: 'Sheet1' }, range: 'D2:D3' })).rows).toEqual([['N'], [2]])
    await expect(readContent(raw, { as: 'excel', item: { kind: 'table', name: 'x' } })).rejects.toThrow(/not found/)
  })
  it('proposes headers and types', async () => {
    const t = await readContent({ bytes: bytes('Code,When,Price,Share\n007,1/2/2024,1.5,5%\n012,2/3/2024,2,10%'), name: 'x' }, { as: 'csv' })
    expect(firstSteps(t, false, 'en-US')).toEqual([{ op: 'headers' }, { op: 'types', types: [['Code', 'text'], ['When', 'date'], ['Price', 'number'], ['Share', 'percent']], locale: 'en-US' }])
    expect(firstSteps(T(['Column1'], [['1'], ['2']]), false)).toEqual([{ op: 'types', types: [['Column1', 'integer']] }])
  })
})

describe('running queries', () => {
  const q = (id: string, source: QueryDef['source'], steps: StepBody[] = []): QueryDef => ({ id, name: id.toUpperCase(), source, steps, load: {} })
  const file = (path: string): QueryDef['source'] => ({ kind: 'file', path, content: { as: 'csv' } })
  const disk: Record<string, string> = { a: 'k,v\n1,x\n2,y', b: 'k,w\n2,z' }
  let reads: string[] = []
  const reader: SourceReader = async (s) => {
    if (s.kind === 'folder') return { files: [{ name: 'jan.csv', bytes: bytes('k,v\n1,x') }, { name: 'feb.csv', bytes: bytes('v,k,n\ny,2,7') }] }
    const path = (s as { path: string }).path
    reads.push(path)
    if (!(path in disk)) throw new Error(`“${path}” was not found.`)
    return { raw: { bytes: bytes(disk[path]), name: path } }
  }
  it('reads each source once, reuses steps, and lets queries use each other', async () => {
    reads = []
    const defs = [q('a', file('a'), [{ op: 'headers' }]), q('b', file('b'), [{ op: 'headers' }]), q('c', { kind: 'query', id: 'a' }, [{ op: 'join', query: 'b', left: ['k'], right: ['k'], kind: 'left', take: ['w'] }, { op: 'append', queries: ['a'] }])]
    const r = new QueryRunner(defs, reader)
    expect((await r.run('c')).rows).toEqual([['1', 'x', null], ['2', 'y', 'z'], ['1', 'x', null], ['2', 'y', null]])
    expect((await r.run('c', 0)).rows).toHaveLength(2)
    expect(reads).toEqual(['a', 'b'])
    r.forget()
    await r.run('a')
    expect(reads).toEqual(['a', 'b', 'a'])
  })
  it('says which step fails, and does not turn in circles', async () => {
    const defs = [q('a', file('a'), [{ op: 'headers' }, { op: 'remove', columns: ['zz'] }]), q('x', { kind: 'query', id: 'y' }), q('y', { kind: 'query', id: 'x' }), q('m', file('gone'))]
    const r = new QueryRunner(defs, reader)
    await expect(r.run('a')).rejects.toMatchObject({ step: 1, query: 'a', message: 'The column “zz” was not found.' })
    await expect(r.run('x')).rejects.toThrow(/own result/)
    await expect(r.run('m')).rejects.toMatchObject({ step: -1, message: '“gone” was not found.' })
  })
  it('puts the files of a folder below each other', async () => {
    const r = new QueryRunner([q('f', { kind: 'folder', path: 'd', content: { as: 'csv' }, headers: true })], reader)
    expect(await r.run('f')).toEqual({ columns: [{ name: 'Source.Name', type: 'text' }, { name: 'k', type: 'any' }, { name: 'v', type: 'any' }, { name: 'n', type: 'any' }], rows: [['jan.csv', '1', 'x', null], ['feb.csv', '2', 'y', '7']] })
    expect(['a.csv', 'b.CSV', 'c.txt', 'a.csv.bak'].filter((n) => fits(n, '*.csv; ?.txt'))).toEqual(['a.csv', 'b.CSV', 'c.txt'])
  })
  it('takes 100,000 rows', async () => {
    const lines = ['id,name,amount']
    for (let i = 0; i < 100_000; i++) lines.push(`${i},"n ${i % 100}",${i / 4}`)
    disk.big = lines.join('\n')
    const r = new QueryRunner([q('g', file('big'), [{ op: 'headers' }, { op: 'types', types: [['id', 'integer'], ['amount', 'number']] }, { op: 'custom', name: 'double', formula: '[amount]*2' }, { op: 'sort', keys: [{ column: 'amount', desc: true }] }, { op: 'group', by: ['name'], values: [{ name: 's', how: 'sum', column: 'double' }] }])], reader)
    const t = await r.run('g')
    expect(t.rows).toHaveLength(100)
    expect(t.rows.reduce((n, x) => n + (x[1] as number), 0)).toBeCloseTo(99_999 * 100_000 / 4)
  })
})
