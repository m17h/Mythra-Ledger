import { describe, expect, it } from 'vitest'
import { dateToSerial } from '../../model/dates'
import type { QueryDef, QuerySource, StepBody } from '../types'
import { fromM, readMashup, toM, writeMashup } from '.'
import { parseSection } from './parse'

const ctx = { name: (id: string) => ({ o: 'Other', x: 'Two words' })[id] }
const ids = (name: string) => ({ Other: 'o', 'Two words': 'x' })[name]
const file: QuerySource = { kind: 'file', path: 'C:\\a "b"\\d#(x).csv', content: { as: 'csv', csv: { delimiter: ';', encoding: 'windows-1252' } } }
const plain = (q: Pick<QueryDef, 'source' | 'steps'>) => ({ source: q.source, steps: q.steps.map(({ label: _l, ...s }) => s) })
const there = (source: QuerySource, steps: StepBody[] = []) => { const m = toM({ source, steps }, ctx), back = fromM(m, ids); return 'why' in back ? back.why + '\n' + m : plain(back) }
const D = dateToSerial(2024, 2, 3)

describe('queries in M', () => {
  it('sources come back as they were', () => {
    const sources: QuerySource[] = [
      file,
      { kind: 'file', path: '/Users/x/b.xlsx', content: { as: 'excel', item: { kind: 'sheet', name: 'Sheet 1' } } },
      { kind: 'file', path: 'b.xlsx', content: { as: 'excel' } },
      { kind: 'web', url: 'https://example.com/a?b="1"', content: { as: 'json', path: ['data', 0, 'the rows'], columns: [['id'], ['a b', 'c']] } },
      { kind: 'web', url: 'https://example.com/t', content: { as: 'html', table: 2 } },
      { kind: 'folder', path: 'C:\\in', content: { as: 'csv', csv: { delimiter: ',' } }, headers: true, pattern: 's*.csv;t.txt' },
      { kind: 'folder', path: 'C:\\in', content: { as: 'excel', item: { kind: 'table', name: 'T' } }, deep: true },
      { kind: 'folder', path: 'C:\\in', content: { as: 'json', columns: [['a']] }, pattern: '*.json' },
      { kind: 'workbook', ref: 'Table1' }, { kind: 'query', id: 'x' }
    ]
    for (const s of sources) expect(there(s)).toEqual({ source: s, steps: [] })
  })
  it('steps come back as they were', () => {
    const steps: StepBody[] = [
      { op: 'headers' }, { op: 'types', types: [['A', 'text'], ['N', 'number'], ['D', 'date'], ['T', 'datetime'], ['P', 'percent'], ['a "q"', 'currency']], locale: 'de-DE' }, { op: 'types', types: [['I', 'integer'], ['L', 'logical'], ['Z', 'time'], ['Y', 'any']] },
      { op: 'rows', how: 'skip', count: 2 }, { op: 'rows', how: 'skipLast', count: 2 }, { op: 'rows', how: 'keep', count: 2 }, { op: 'rows', how: 'keepLast', count: 2 }, { op: 'rows', how: 'keepRange', from: 3, count: 2 },
      { op: 'removeBlank' }, { op: 'distinct' }, { op: 'distinct', columns: ['A'] }, { op: 'distinct', columns: ['A', 'N'], keepDuplicates: true }, { op: 'errors', how: 'remove', columns: ['A'] }, { op: 'errors', how: 'keep' }, { op: 'replaceErrors', columns: ['A', 'N'], value: 0 },
      { op: 'reorder', columns: ['N', 'A'] }, { op: 'duplicate', column: 'A', name: 'A2' },
      { op: 'filter', conditions: [{ column: 'N', test: 'greater', value: 4 }] }, { op: 'filter', conditions: [{ column: 'D', test: 'lessOrEqual', value: D }, { column: 'T', test: 'greaterOrEqual', value: D + 0.5 }, { column: 'A', test: 'notBlank' }, { column: 'A', test: 'notContains', value: 'x' }] },
      { op: 'filter', conditions: [{ column: 'A', test: 'blank' }, { column: 'N', test: 'begins', value: '4' }, { column: 'A', test: 'ends', value: 'z' }], or: true }, { op: 'filter', conditions: [{ column: 'A', test: 'equals', value: 'x "y"' }] }, { op: 'filter', conditions: [{ column: 'A', test: 'notEquals', value: null }, { column: 'N', test: 'greater', value: 1 }] },
      { op: 'pick', column: 'A', values: ['a', null, 'b'] }, { op: 'pick', column: 'N', values: [1, 2.5], not: true },
      { op: 'sort', keys: [{ column: 'A' }, { column: 'N', desc: true }] }, { op: 'reverse' }, { op: 'replace', columns: ['A'], find: 'a', with: 'b' }, { op: 'replace', columns: ['A', 'N'], find: null, with: 0, whole: true },
      { op: 'text', columns: ['A', 'N'], how: 'trim' }, { op: 'text', columns: ['A'], how: 'length' }, { op: 'text', columns: ['A'], how: 'prefix', text: 'n° ' }, { op: 'text', columns: ['A'], how: 'suffix', text: '\n' },
      { op: 'number', columns: ['N'], how: 'multiply', by: 1.5 }, { op: 'number', columns: ['N'], how: 'roundUp', by: 2 }, { op: 'number', columns: ['N'], how: 'abs' }, { op: 'number', columns: ['N'], how: 'subtract', by: -2 },
      ...(['date', 'year', 'quarter', 'week', 'weekday', 'endOfMonth', 'monthName'] as const).map((how): StepBody => ({ op: 'date', columns: ['T'], how, ...(how === 'monthName' ? { locale: 'fr-FR' } : {}) })),
      { op: 'extract', columns: ['A'], how: 'first', count: 3 }, { op: 'extract', columns: ['A'], how: 'range', start: 1, count: 3 }, { op: 'extract', columns: ['A'], how: 'between', before: '(', after: ')' }, { op: 'extract', columns: ['N'], how: 'after', before: '.' },
      { op: 'split', column: 'A', by: 'delimiter', delimiter: ',', into: ['A.1', 'A.2'] }, { op: 'split', column: 'N', by: 'delimiter', delimiter: '.', at: 'last', into: ['A.3', 'A.4'] }, { op: 'split', column: 'A', by: 'positions', positions: [2, 5], into: ['q', 'r', 's'] }, { op: 'split', column: 'A', by: 'length', length: 3, into: ['q', 'r'] }, { op: 'split', column: 'A', by: 'delimiter', delimiter: ' ', rows: true },
      { op: 'merge', columns: ['A', 'N'], separator: ' - ', name: 'M' }, { op: 'fill', columns: ['A'] }, { op: 'fill', columns: ['A'], up: true }, { op: 'index', name: 'i', from: 1, step: 1 }, { op: 'custom', name: 'c', formula: '([P]*2)+(1-[P])', blank: true, type: 'number' },
      { op: 'conditional', name: 'c', rules: [{ column: 'N', test: 'greater', value: 9, then: 'big' }, { column: 'A', test: 'blank', then: null, thenColumn: 'N' }], otherwise: 0 },
      { op: 'group', by: ['A'], values: [{ name: 'n', how: 'count' }, { name: 's', how: 'sum', column: 'N' }, { name: 'd', how: 'distinct', column: 'N' }, { name: 'j', how: 'join', column: 'Unit Price' }, { name: 'f', how: 'first', column: 'N' }, { name: 'v', how: 'countValues', column: 'N' }] },
      { op: 'pivot', column: 'A', values: 'N', how: 'sum' }, { op: 'unpivot', columns: ['A'], others: true, attribute: 'Attribute', value: 'Value' }, { op: 'unpivot', columns: ['A'], attribute: 'k', value: 'v' }, { op: 'transpose' }, { op: 'demote' },
      { op: 'append', queries: ['o', 'x'] }, { op: 'join', query: 'x', left: ['A'], right: ['B'], kind: 'full', take: ['C', 'D'], names: ['C', 'x.D'] }, { op: 'join', query: 'o', left: ['A', 'N'], right: ['B', 'M'], kind: 'leftAnti' },
      { op: 'select', columns: ['A', 'N'] }, { op: 'remove', columns: ['A'] }, { op: 'rename', names: [['A', 'let'], ['N', 'b']] }
    ]
    const typed: StepBody[] = [{ op: 'types', types: [['A', 'text'], ['N', 'number'], ['D', 'date'], ['T', 'datetime'], ['P', 'percent']] }]
    for (const s of steps) expect(there(file, [...typed, s]), JSON.stringify(s)).toEqual({ source: file, steps: [...typed, s] })
    // all of them in one query: step names stay apart
    expect(there(file, steps.filter((s) => !['custom', 'date'].includes(s.op)))).toEqual({ source: file, steps: steps.filter((s) => !['custom', 'date'].includes(s.op)) })
  })
  it('says what cannot be written', () => {
    const why = (source: QuerySource, ...steps: StepBody[]) => { try { return toM({ source, steps }, ctx) } catch (e) { return (e as Error).message } }
    expect(why({ kind: 'sqlite', path: 'a.db', table: 't' })).toMatch(/SQLite/)
    expect(why({ kind: 'workbook', ref: 'Sheet1!A1:C9' })).toMatch(/plain ranges/)
    expect(why({ kind: 'query', id: 'gone' })).toMatch(/cannot be written/)
    const t: StepBody = { op: 'types', types: [['Price', 'number'], ['Name', 'text']] }, f = (formula: string) => /each (.*)\)\nin/.exec(why(file, t, { op: 'custom', name: 'c', formula }))?.[1] ?? why(file, t, { op: 'custom', name: 'c', formula })
    expect(f('=[Price]*2')).toBe('([Price] ?? 0) * 2')
    expect(f('=IF([Price]>=10,"big",UPPER([Name])&"!")')).toBe('if (([Price] ?? 0) >= 10) then "big" else (Text.Upper(([Name] ?? "")) & "!")')
    expect(f('=VLOOKUP([Name],{"a",1},2)')).toMatch(/VLOOKUP/)
    expect(f('=[Unknown]*2')).toMatch(/type is not a number/)
  })
  it('knows the steps Excel’s own editor writes', () => {
    const m = `let
    Source = Json.Document(Web.Contents("https://example.com/x")),
    data = Source[data],
    #"Converted to Table" = Table.FromList(data, Splitter.SplitByNothing(), null, null, ExtraValues.Error),
    #"Expanded Column1" = Table.ExpandRecordColumn(#"Converted to Table", "Column1", {"id", "who"}, {"Column1.id", "Column1.who"}),
    #"Expanded who" = Table.ExpandRecordColumn(#"Expanded Column1", "Column1.who", {"name"}, {"name"}),
    #"Sorted Rows" = Table.Sort(#"Expanded who",{{"name", Order.Ascending}}),
    #"Trimmed" = Table.TransformColumns(#"Sorted Rows",{{"name", Text.Trim, type text}, {"Column1.id", each _ * 2, type number}}),
    #"Filtered Rows" = Table.SelectRows(Trimmed, each ([name] = "a" or [name] = "b")),
    #"Added Custom" = Table.AddColumn(#"Filtered Rows", "x", each [Column1.id]*[Column1.id])
in
    #"Added Custom"`
    expect(fromM(m, ids)).toEqual({ source: { kind: 'web', url: 'https://example.com/x', content: { as: 'json', path: ['data'], columns: [['id'], ['who', 'name']] } }, steps: [
      { op: 'rename', names: [['id', 'Column1.id'], ['who.name', 'name']] }, { op: 'sort', keys: [{ column: 'name' }], label: 'Sorted Rows' }, { op: 'text', columns: ['name'], how: 'trim' }, { op: 'number', columns: ['Column1.id'], how: 'multiply', by: 2, label: 'Trimmed' },
      { op: 'pick', column: 'name', values: ['a', 'b'], label: 'Filtered Rows' }, { op: 'custom', name: 'x', formula: '[Column1.id]*[Column1.id]', blank: true, label: 'Added Custom' }] })
    expect(fromM('let Source = Excel.Workbook(File.Contents("C:\\a.xlsx"), null, true), S = Source{[Item="S",Kind="Sheet"]}[Data] in S', ids)).toEqual({ source: { kind: 'file', path: 'C:\\a.xlsx', content: { as: 'excel', item: { kind: 'sheet', name: 'S' } } }, steps: [] })
  })
  it('says what it does not know, and never guesses', () => {
    const why = (m: string) => { const r = fromM(m, ids); return 'why' in r ? r.why : 'known' }
    expect(why('Sql.Database("srv", "db")')).toMatch(/Sql.Database/)
    expect(why('let S = Csv.Document(File.Contents("a" & "b")) in S')).toMatch(/calculated/)
    expect(why('let S = Web.Contents("http://x", [Headers=[A="1"]]) in Json.Document(S)')).toMatch(/options/)
    expect(why('(x) => x')).toMatch(/function/)
    expect(why('let S = Other, T = Table.SelectRows(S, each Date.IsInCurrentYear([D])) in T')).toMatch(/condition/)
    expect(why('let S = Other, T = Table.AddColumn(S, "x", each Text.Trim([a])) in T')).toMatch(/functions/)
    expect(why('let S = S in S')).toMatch(/itself/)
    expect(why('let S = ')).toMatch(/not be read/)
    expect(why('('.repeat(5000))).toMatch(/not be read|unusual/)
    expect(why('let A = Other, B = Table.SelectColumns(A, {"x"}, MissingField.Ignore) in B')).toMatch(/missing/)
  })
  it('goes through the container and back', async () => {
    const m = toM({ source: file, steps: [{ op: 'headers' }] }, ctx)
    const queries = [{ name: 'Säles & "more"', m, description: 'What; it is', table: 'Sales', id: 'a' }, { name: 'let', m: '"a;b"', id: 'b' }]
    const back = (await readMashup(await writeMashup(queries)))!
    expect(back.queries.map((q) => ({ ...q, m: q.m.replace(/\r/g, '') }))).toEqual([{ name: 'Säles & "more"', m, description: 'What; it is' }, { name: 'let', m: '"a;b"' }])
    const again = (await readMashup(await writeMashup([{ ...queries[0], m: back.queries[0].m }], back)))!
    expect(again.entries.size).toBe(3)
    expect(await readMashup(new TextEncoder().encode('<DataMashup xmlns="http://schemas.microsoft.com/DataMashup">AAAA</DataMashup>'))).toBeNull()
    expect(await readMashup(new TextEncoder().encode('<other/>'))).toBeNull()
    expect(parseSection('section S; shared a = 1; b = "x;" ;').map((q) => q.name)).toEqual(['a', 'b'])
  })
})
