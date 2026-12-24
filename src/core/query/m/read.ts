/** Steps out of the M that Excel's query editor writes. Whatever is not recognised is said to be so; nothing is guessed. */
import { dateToSerial } from '../../model/dates'
import type { CellValue } from '../../model/types'
import type { Aggregate, Condition, FileContent, JoinKind, QueryDef, QuerySource, QueryType, Step, StepBody } from '../types'
import { MError, parseM, type M } from './parse'
import { DATES, identifier, JOINS, M_TYPES, PAGES, PIVOTS, quote } from './write'

/** Why the M has no counterpart here. */
class Unknown extends Error {}
const no = (what: string): never => { throw new Unknown(what) }

interface Part { source: QuerySource; steps: Step[] }
/** JSON on its way to a table: the list, and what each column takes out of a record. */
interface Json { json: true; content: { bytes: Bytes; path: (string | number)[] }; columns?: { name: string; path: string[] }[] }
type Bytes = { file: string } | { url: string }

const show = (x: M): string => (x.t === 'call' ? show(x.fn) : x.t === 'name' ? x.v : x.t === 'field' || x.t === 'item' || x.t === 'project' ? (x.of ? show(x.of) : 'a field') : x.t === 'op' ? x.op : x.t === 'fn' ? 'a function of its own' : x.t)
const callOf = (x: M): [string, M[]] | null => (x.t === 'call' && x.fn.t === 'name' ? [x.fn.v, x.args] : null)
const text = (x: M | undefined): string => (x?.t === 'text' ? x.v : no('text that is calculated'))
const number = (x: M | undefined): number => (x?.t === 'number' ? x.v : no('a number that is calculated'))
const items = (x: M | undefined): M[] => (x?.t === 'list' ? x.items : no('a list that is calculated'))
const names = (x: M | undefined): string[] => (x?.t === 'text' ? [x.v] : items(x).map(text))
/** {{a, b}, {c, d}} or a single {a, b} */
const pairs = (x: M | undefined): M[][] => { const l = items(x); return l.length && l.every((i) => i.t === 'list') ? l.map(items) : l.length ? [l] : [] }
const option = (x: M | undefined, name: string): M | undefined => (x?.t === 'record' ? x.fields.find(([k]) => k === name)?.[1] : undefined)
const same = (a: M, b: M): boolean => JSON.stringify(a) === JSON.stringify(b)

const TYPES = new Map<string, QueryType>([...(Object.entries(M_TYPES) as [QueryType, string][]).map(([k, v]): [string, QueryType] => [v.replace(/^type /, ''), k]), ['Decimal.Type', 'number'], ['Double.Type', 'number'], ['Int32.Type', 'integer'], ['Int16.Type', 'integer'], ['Text.Type', 'text'], ['Number.Type', 'number'], ['Date.Type', 'date'], ['DateTime.Type', 'datetime'], ['Time.Type', 'time'], ['Logical.Type', 'logical'], ['Any.Type', 'any'], ['datetimezone', 'datetime'], ['anynonnull', 'any']])
const typeOf = (x: M | undefined): QueryType => { const n = x?.t === 'type' || x?.t === 'name' ? (x.t === 'type' ? x.name : x.v) : ''; return TYPES.get(n) ?? no(`the type ${n || 'given'}`) }

function value(x: M | undefined): CellValue {
  if (x?.t === 'text' || x?.t === 'number' || x?.t === 'logical') return x.v
  if (x?.t === 'null') return null
  const c = x && callOf(x)
  if (c) {
    const n = c[1].map(number), clock = (h = 0, m = 0, s = 0) => (h * 3600 + m * 60 + s) / 86400
    if (c[0] === '#date') return dateToSerial(n[0], n[1], n[2])
    if (c[0] === '#datetime') return dateToSerial(n[0], n[1], n[2]) + clock(n[3], n[4], n[5])
    if (c[0] === '#time') return clock(n[0], n[1], n[2])
  }
  return no('a value that is calculated')
}

// ----- conditions ---------------------------------------------------------------------

const unfold = (x: M, op: string): M[] => (x.t === 'op' && x.op === op ? [...unfold(x.a, op), ...unfold(x.b, op)] : [x])
/** [A], or Text.From([A], …) */
const column = (x: M): string | null => { const c = callOf(x); return x.t === 'field' && !x.of ? x.name : c?.[0] === 'Text.From' && c[1][0].t === 'field' && !c[1][0].of ? c[1][0].name : null }
const OPS: Record<string, Condition['test']> = { '=': 'equals', '<>': 'notEquals', '>': 'greater', '>=': 'greaterOrEqual', '<': 'less', '<=': 'lessOrEqual' }
const TEXTS: Record<string, [Condition['test'], Condition['test']]> = { 'Text.Contains': ['contains', 'notContains'], 'Text.StartsWith': ['begins', 'notBegins'], 'Text.EndsWith': ['ends', 'notEnds'] }

function oneTest(x: M, not = false): Condition {
  if (x.t === 'unary' && x.op === 'not') return oneTest(x.a, !not)
  const c = callOf(x)
  if (c && Object.hasOwn(TEXTS, c[0]) && c[1].length === 2) { const col = column(c[1][0]); if (col !== null) return { column: col, test: TEXTS[c[0]][Number(not)], value: text(c[1][1]) } }
  if (x.t === 'op' && Object.hasOwn(OPS, x.op) && !not) { const col = x.a.t === 'field' ? column(x.a) : null; if (col !== null) return { column: col, test: OPS[x.op], value: value(x.b) } }
  return no('a condition of its own')
}
/** One condition of ours: also the pairs that stand for "is blank" and "is there and …". */
function condition(x: M): Condition {
  if (x.t === 'op' && (x.op === 'and' || x.op === 'or')) {
    const [a, b] = [x.a, x.b].map((y) => (y.t === 'op' && (y.op === 'and' || y.op === 'or') ? null : oneTest(y)))
    if (a && b && a.column === b.column) {
      const nil = (c: Condition, v: CellValue) => c.value === v
      if (x.op === 'or' && a.test === 'equals' && b.test === 'equals' && ((nil(a, null) && nil(b, '')) || (nil(a, '') && nil(b, null)))) return { column: a.column, test: 'blank' }
      if (x.op === 'and' && a.test === 'notEquals' && nil(a, null)) return b.test === 'notEquals' && nil(b, '') ? { column: a.column, test: 'notBlank' } : b.test === 'equals' || b.test === 'notEquals' ? no('a condition of its own') : b
    }
    return no('a condition of its own')
  }
  return oneTest(x)
}
const tryCondition = (x: M): Condition | null => { try { return condition(x) } catch { return null } }

function filter(x: M): StepBody {
  if (x.t === 'logical') return { op: 'filter', conditions: x.v ? [] : no('a condition that is never true') }
  const single = tryCondition(x)
  if (single) return { op: 'filter', conditions: [single] }
  for (const op of ['and', 'or'] as const) {
    if (x.t !== 'op' || x.op !== op) continue
    const flat = unfold(x, op).map(tryCondition), list: Condition[] = []
    if (flat.every((c) => c !== null)) {
      const l = flat as Condition[], test = op === 'or' ? 'equals' : 'notEquals'
      if (l.length > 1 && l.every((c) => c.column === l[0].column && c.test === test)) return { op: 'pick', column: l[0].column, values: l.map((c) => c.value ?? null), ...(op === 'and' ? { not: true } : {}) }
      for (let i = 0; i < l.length; i++) {
        const c = l[i], next = l[i + 1]
        // [A] <> null and [A] > 4
        if (op === 'and' && c.test === 'notEquals' && c.value === null && next?.column === c.column && next.test !== 'equals' && !(next.test === 'notEquals' && next.value !== '')) { if (next.test === 'notEquals') { list.push({ column: c.column, test: 'notBlank' }); i++ } continue }
        // [A] = null or [A] = ""
        if (op === 'or' && c.test === 'equals' && c.value === null && next?.column === c.column && next.test === 'equals' && next.value === '') { list.push({ column: c.column, test: 'blank' }); i++; continue }
        list.push(c)
      }
      return { op: 'filter', conditions: list, ...(op === 'or' ? { or: true } : {}) }
    }
  }
  return no('a condition of its own')
}

// ----- custom columns --------------------------------------------------------------------

const structured = (name: string): string => `[${name.replace(/([[\]#'])/g, "'$1")}]`
/** An expression as a formula of the app. Only arithmetic and joining text: there blank rows stay blank in both. */
function formula(x: M, inner = false): string {
  switch (x.t) {
    case 'number': return String(x.v)
    case 'text': return `"${x.v.replace(/"/g, '""')}"`
    case 'field': return x.of || x.optional ? no('a custom column with functions') : structured(x.name)
    case 'unary': return x.op === '-' ? `-${formula(x.a, true)}` : no('a custom column with functions')
    case 'op': { if (!['+', '-', '*', '/', '&'].includes(x.op)) return no('a custom column with functions'); const f = `${formula(x.a, true)}${x.op}${formula(x.b, true)}`; return inner ? `(${f})` : f }
    default: {
      const c = callOf(x)
      if (c && c[1].length === 1) { const fn = { 'Text.Upper': 'UPPER', 'Text.Lower': 'LOWER', 'Text.Length': 'LEN', 'Number.Abs': 'ABS', 'Date.Year': 'YEAR', 'Date.Month': 'MONTH', 'Date.Day': 'DAY', 'Text.From': '' }[c[0]]; if (fn !== undefined) return fn ? `${fn}(${formula(c[1][0])})` : `(${formula(c[1][0], true)}&"")` }
      return no('a custom column with functions')
    }
  }
}
/** if … then … else if … else … */
function rules(x: M): Omit<Extract<StepBody, { op: 'conditional' }>, 'op' | 'name'> {
  const out = (m: M): { v: CellValue; col?: string } => (m.t === 'field' && !m.of ? { v: null, col: m.name } : { v: value(m) })
  const list: Extract<StepBody, { op: 'conditional' }>['rules'] = []
  while (x.t === 'if') { const o = out(x.then); list.push({ ...condition(x.test), then: o.v, ...(o.col !== undefined ? { thenColumn: o.col } : {}) }); x = x.else }
  const last = out(x)
  return { rules: list, otherwise: last.v, ...(last.col !== undefined ? { otherwiseColumn: last.col } : {}) }
}

/** The change a function of one value makes: Text.Trim, or each Text.Start(_, 3). */
function change(fn: M, columns: string[]): StepBody {
  const body = fn.t === 'each' ? fn.body : fn.t === 'name' ? { t: 'call' as const, fn, args: [{ t: 'name' as const, v: '_' }] } : no('a function of its own')
  const self = (x: M | undefined): boolean => { const c = x && callOf(x); return (x?.t === 'name' && x.v === '_') || (c?.[0] === 'Text.From' && self(c[1][0])) || (c?.[0] === 'DateTime.Date' && self(c[1][0])) }
  if (body.t === 'op') {
    if (body.op === '&') return self(body.b) ? { op: 'text', columns, how: 'prefix', text: text(body.a) } : self(body.a) ? { op: 'text', columns, how: 'suffix', text: text(body.b) } : no('a function of its own')
    const how = ({ '+': 'add', '-': 'subtract', '*': 'multiply', '/': 'divide' } as const)[body.op as '+']
    return how && self(body.a) ? { op: 'number', columns, how, by: number(body.b) } : no('a function of its own')
  }
  const c = callOf(body)
  if (!c || !self(c[1][0])) return no('a function of its own')
  const [name, args] = c, n = args.length
  const texts = { 'Text.Trim': 'trim', 'Text.Clean': 'clean', 'Text.Upper': 'upper', 'Text.Lower': 'lower', 'Text.Proper': 'proper', 'Text.Length': 'length' } as const
  if (Object.hasOwn(texts, name) && n === 1) return { op: 'text', columns, how: texts[name as 'Text.Trim'] }
  const numbers = { 'Number.Round': 'round', 'Number.RoundUp': 'roundUp', 'Number.RoundDown': 'roundDown', 'Number.Mod': 'remainder' } as const
  if (Object.hasOwn(numbers, name) && n <= 2) return { op: 'number', columns, how: numbers[name as 'Number.Round'], by: args[1] ? number(args[1]) : 0 }
  if (name === 'Number.Abs') return { op: 'number', columns, how: 'abs' }
  if (name === 'Date.From' || name === 'Time.From') return { op: 'date', columns, how: name === 'Date.From' ? 'date' : 'time' }
  const date = (Object.entries(DATES) as [Extract<StepBody, { op: 'date' }>['how'], [string, QueryType]][]).find(([, d]) => d[0] === name)
  if (date) {
    if (date[0] === 'weekday' && n === 2 && !(args[1].t === 'name' && args[1].v === 'Day.Sunday')) return no('weeks that begin on another day')
    return { op: 'date', columns, how: date[0], ...(n === 2 && date[1][1] === 'text' ? { locale: text(args[1]) } : n > 1 && date[0] !== 'weekday' ? no('a function of its own') : {}) }
  }
  switch (name) {
    case 'Text.Start': return { op: 'extract', columns, how: 'first', count: number(args[1]) }
    case 'Text.End': return { op: 'extract', columns, how: 'last', count: number(args[1]) }
    case 'Text.Middle': case 'Text.Range': return { op: 'extract', columns, how: 'range', start: number(args[1]), count: number(args[2]) }
  }
  if (name === 'Text.BeforeDelimiter' && n === 2) return { op: 'extract', columns, how: 'before', before: text(args[1]) }
  if (name === 'Text.AfterDelimiter' && n === 2) return { op: 'extract', columns, how: 'after', before: text(args[1]) }
  if (name === 'Text.BetweenDelimiters' && n === 3) return { op: 'extract', columns, how: 'between', before: text(args[1]), after: text(args[2]) }
  return no(name)
}

function splitter(x: M): Omit<Extract<StepBody, { op: 'split' }>, 'op' | 'column'> {
  const c = callOf(x) ?? no('a way to split of its own')
  switch (c[0]) {
    case 'Splitter.SplitTextByDelimiter': return { by: 'delimiter', delimiter: text(c[1][0]) }
    case 'Splitter.SplitTextByEachDelimiter': { const d = names(c[1][0]); if (d.length !== 1) return no('several delimiters'); return { by: 'delimiter', delimiter: d[0], at: c[1][2]?.t === 'logical' && c[1][2].v ? 'last' : 'first' } }
    case 'Splitter.SplitTextByPositions': { const p = items(c[1][0]).map(number); if (p[0] !== 0 || (c[1][1]?.t === 'logical' && c[1][1].v)) return no('positions from the end'); return { by: 'positions', positions: p.slice(1) } }
    case 'Splitter.SplitTextByRepeatedLengths': return { by: 'length', length: number(c[1][0]) }
    default: return no(c[0])
  }
}

function aggregate(x: M): { how: Aggregate; column?: string } {
  const c = callOf(x.t === 'each' ? x.body : x.t === 'name' ? { t: 'call', fn: x, args: [{ t: 'name', v: '_' }] } : no('a calculation of its own'))
  if (!c) return no('a calculation of its own')
  const col = (m: M | undefined): string => (m?.t === 'field' && !m.of ? m.name : no('a calculation of its own'))
  if (c[0] === 'Table.RowCount') return { how: 'count' }
  if (c[0] === 'List.Count') { const d = c[1][0] && callOf(c[1][0]); return d?.[0] === 'List.Distinct' ? { how: 'distinct', column: col(d[1][0]) } : no('a calculation of its own') }
  if (c[0] === 'List.First' || c[0] === 'List.Last') return { how: c[0] === 'List.First' ? 'first' : 'last', column: col(c[1][0]) }
  if (c[0] === 'Text.Combine' && c[1][1]?.t === 'text' && c[1][1].v === ', ') {
    const l = callOf(c[1][0]), r = l?.[0] === 'List.Transform' ? callOf(l[1][0]) : null
    return { how: 'join', column: col(r?.[0] === 'List.RemoveNulls' ? r[1][0] : c[1][0]) }
  }
  const how = (Object.entries(PIVOTS) as [Aggregate, string][]).find(([, f]) => f === c[0])?.[0]
  return how ? { how, column: col(c[1][0]) } : no(c[0])
}

// ----- the whole ------------------------------------------------------------------------------

class Reader {
  private done = new Map<string, Part | Json>()
  private open = new Set<string>()
  constructor(private env: Map<string, M>, private query: (name: string) => string | undefined, private locale?: string) {}

  /** The value a name stands for, looked through. */
  at(x: M): M { for (let i = 0; i < 50 && x.t === 'name' && this.env.has(x.v); i++) x = this.env.get(x.v)!; return x }
  bytes(x: M | undefined): Bytes {
    const c = x && callOf(this.at(x))
    if (c?.[0] === 'File.Contents') return { file: text(c[1][0]) }
    if (c?.[0] === 'Web.Contents') return c[1].length === 1 ? { url: text(c[1][0]) } : no('a web address with options')
    return no(c?.[0] ?? 'a source that is calculated')
  }
  from(b: Bytes, content: FileContent): Part { return { source: 'file' in b ? { kind: 'file', path: b.file, content } : { kind: 'web', url: b.url, content }, steps: [] } }
  part(x: M): Part { const r = this.read(x); return 'json' in r ? this.table(r) : r }
  table(j: Json): Part {
    const own = j.columns?.map((c) => c.path.join('.'))
    const p = this.from(j.content.bytes, { as: 'json', ...(j.content.path.length ? { path: j.content.path } : {}), ...(j.columns ? { columns: j.columns.map((c) => c.path) } : {}) })
    const renamed = (j.columns ?? []).map((c, i): [string, string] => [own![i], c.name]).filter(([a, b]) => a !== b)
    if (renamed.length) p.steps.push({ op: 'rename', names: renamed })
    return p
  }

  read(x: M): Part | Json {
    if (x.t === 'name') {
      const known = this.done.get(x.v)
      if (known) return known
      const own = this.env.get(x.v)
      if (own) {
        if (this.open.has(x.v)) return no('a step that uses itself')
        this.open.add(x.v)
        const before = this.read(own)
        let r = before
        if (!('json' in r)) { const last = r.steps.at(-1); if (last && !last.label) r = { source: r.source, steps: [...r.steps.slice(0, -1), { ...last, label: x.v }] } }
        this.open.delete(x.v)
        this.done.set(x.v, r)
        return r
      }
      const id = this.query(x.v)
      return id !== undefined ? { source: { kind: 'query', id }, steps: [] } : no(x.v)
    }
    return this.source(x) ?? this.step(x)
  }

  source(x: M): Part | Json | null {
    const c = callOf(x)
    if (c?.[0] === 'Csv.Document') {
      const o = c[1][1]
      if (o && o.t !== 'record') return no('the older way to read a text file')
      const d = option(o, 'Delimiter'), page = option(o, 'Encoding'), code = page ? number(page) : 65001
      const encoding = Object.keys(PAGES).find((k) => PAGES[k] === code) ?? no(`the encoding ${code}`)
      const known = (o?.t === 'record' ? o.fields : []).find(([k]) => !['Delimiter', 'Encoding', 'Columns', 'QuoteStyle', 'CsvStyle'].includes(k))
      if (known) return no(`the option ${known[0]}`)
      return this.from(this.bytes(c[1][0]), { as: 'csv', csv: { delimiter: d ? (callOf(d) ? no('a calculated delimiter') : text(d)) : ',', ...(code === 65001 ? {} : { encoding }) } })
    }
    // Excel.Workbook(…){[Item="Sheet1",Kind="Sheet"]}[Data], Excel.CurrentWorkbook(){[Name="T"]}[Content], Web.Page(…){0}[Data]
    if (x.t === 'field' && x.of && (x.name === 'Data' || x.name === 'Content')) {
      const pick = this.at(x.of)
      if (pick.t === 'item') {
        const base = this.at(pick.of), b = callOf(base), key = pick.at
        if (b?.[0] === 'Excel.CurrentWorkbook' && key.t === 'record') return { source: { kind: 'workbook', ref: text(option(key, 'Name')) }, steps: [] }
        if (b?.[0] === 'Excel.Workbook') {
          if (b[1][1] && !(b[1][1].t === 'null' || (b[1][1].t === 'logical' && !b[1][1].v))) return no('a workbook read with its own headers')
          const kind = key.t === 'record' ? { Sheet: 'sheet' as const, Table: 'table' as const, DefinedName: 'name' as const }[text(option(key, 'Kind'))] : undefined
          return kind ? this.from(this.bytes(b[1][0]), { as: 'excel', item: { kind, name: text(option(key, 'Item')) } }) : no('a sheet chosen in its own way')
        }
        if (b?.[0] === 'Web.Page' && key.t === 'number') return this.from(this.bytes(b[1][0]), { as: 'html', table: key.v })
        if (b?.[0] === 'Table.SelectRows' && key.t === 'number' && key.v === 0) {
          const book = callOf(b[1][0])
          if (book?.[0] === 'Excel.Workbook' && same(b[1][1], parseM('each [Kind] = "Sheet" and [Hidden] = false'))) return this.from(this.bytes(book[1][0]), { as: 'excel' })
        }
      }
    }
    const json = this.json(x)
    if (json) return json
    if (c?.[0] === 'Table.FromRecords' && c[1].length === 1) { const j = this.json(this.at(c[1][0])); if (j) return j }
    if (c?.[0] === 'Table.FromList') {
      const j = this.json(this.at(c[1][0])), s = c[1][1] && callOf(c[1][1])
      return j && s?.[0] === 'Splitter.SplitByNothing' ? { ...j, columns: [{ name: 'Column1', path: [] }] } : no('Table.FromList')
    }
    if (c?.[0] === 'Table.FromRows') {
      const l = c[1][0] && callOf(c[1][0]), j = l?.[0] === 'List.Transform' ? this.json(this.at(l[1][0])) : null, row = l?.[1][1]
      if (!j || row?.t !== 'each' || row.body.t !== 'list') return no('Table.FromRows')
      const path = (m: M): string[] => (m.t === 'field' ? [...(m.of ? path(m.of) : []), m.name] : no('Table.FromRows'))
      const head = names(c[1][1])
      return { ...j, columns: row.body.items.map((m, i) => ({ name: head[i], path: path(m) })) }
    }
    if (c?.[0] === 'Table.ExpandRecordColumn') {
      const j = this.read(c[1][0])
      if (!('json' in j) || !j.columns) return no('columns that hold records')
      const i = j.columns.findIndex((k) => k.name === text(c[1][1])), from = names(c[1][2]), to = c[1][3] ? names(c[1][3]) : from
      if (i < 0) return no('Table.ExpandRecordColumn')
      return { ...j, columns: j.columns.flatMap((k, n) => (n === i ? from.map((f, m) => ({ name: to[m], path: [...k.path, f] })) : [k])) }
    }
    return this.folder(x)
  }
  /** Json.Document(…) and the way into it. */
  json(x: M): Json | null {
    const path: (string | number)[] = []
    for (let i = 0; i < 100; i++) {
      x = this.at(x)
      if (x.t === 'field' && x.of) { path.unshift(x.name); x = x.of } else if (x.t === 'item' && x.at.t === 'number') { path.unshift(x.at.v); x = x.of } else break
    }
    const c = callOf(x)
    return c?.[0] === 'Json.Document' && c[1].length === 1 ? { json: true, content: { bytes: this.bytes(c[1][0]), path } } : null
  }
  /** The folder queries this app writes itself; Excel's own use a function for each of them. */
  folder(x: M): Part | null {
    const c = callOf(x), col = c?.[0] === 'Table.Combine' && c[1][0].t === 'field' && c[1][0].name === 'Table' && c[1][0].of ? callOf(c[1][0].of) : null
    if (col?.[0] !== 'Table.AddColumn' || col[1][2]?.t !== 'each' || col[1][2].body.t !== 'let') return null
    const [, data] = col[1][2].body.steps
    let files = this.at(col[1][0]), test: M | undefined, one = data[1], headers = false
    let f = callOf(files)
    if (f?.[0] === 'Table.SelectRows') { test = f[1][1]; files = this.at(f[1][0]); f = callOf(files) }
    if (f?.[0] !== 'Folder.Files') return null
    const h = callOf(one)
    if (h?.[0] === 'Table.PromoteHeaders') { headers = true; one = h[1][0] }
    // The content is that of a file of this name; only the way it is read counts.
    const inner = new Reader(new Map(), () => undefined).source(JSON.parse(JSON.stringify(one).replaceAll('{"t":"field","name":"Content"}', '{"t":"call","fn":{"t":"name","v":"File.Contents"},"args":[{"t":"text","v":"*"}]}')) as M)
    const part = inner && ('json' in inner ? this.table(inner) : inner)
    if (!part || part.source.kind !== 'file' || part.steps.length) return null
    let deep = true
    const patterns: string[] = []
    for (const t of test?.t === 'each' ? unfold(test.body, 'and') : []) {
      if (t.t === 'op' && t.op === '=' && t.a.t === 'field' && t.a.name === 'Folder Path') { deep = false; continue }
      patterns.push(...unfold(t, 'or').map(function one(p): string {
        const k = callOf(p)
        if (p.t === 'op' && p.op === 'and') { const [a, b] = [one(p.a), one(p.b)]; return a.endsWith('*') && b.startsWith('*') ? a + b.slice(1) : no('a choice of files of its own') }
        return p.t === 'op' && p.op === '=' ? text(p.b) : k?.[0] === 'Text.EndsWith' ? `*${text(k[1][1])}` : k?.[0] === 'Text.StartsWith' ? `${text(k[1][1])}*` : k?.[0] === 'Text.Contains' ? `*${text(k[1][1])}*` : no('a choice of files of its own')
      }))
    }
    // begins and ends: two tests that belong together
    const both = patterns.length === 2 && test?.t === 'each' && unfold(test.body, 'or').length === 1 && patterns[0].endsWith('*') && patterns[1].startsWith('*') ? [patterns[0] + patterns[1].slice(1)] : patterns
    return { source: { kind: 'folder', path: text(f[1][0]), content: part.source.content, ...(both.length ? { pattern: both.join(';') } : {}), ...(deep ? { deep } : {}), ...(headers ? { headers } : {}) }, steps: [] }
  }

  step(x: M): Part {
    if (x.t === 'let' && x.steps[0]?.[0] === 'columnNames') return this.duplicates(x)
    const c = callOf(x)
    if (!c) { while ((x.t === 'field' || x.t === 'item') && x.of) x = this.at(x.of); return no(show(x)) }
    const [name, a] = c
    // The first argument is the table so far, except where lists of tables stand.
    if (name === 'Table.Combine') {
      const [first, ...rest] = items(a[0]), p = this.part(first)
      return { source: p.source, steps: [...p.steps, { op: 'append', queries: rest.map((r) => (r.t === 'name' && !this.env.has(r.v) ? this.query(r.v) : undefined) ?? no('tables made in between')) }] }
    }
    const on = (p: Part, ...s: StepBody[]): Part => ({ source: p.source, steps: [...p.steps, ...s] })
    if (!name.startsWith('Table.')) return no(name)
    const nested = this.joined(name, a)
    if (nested) return nested
    if (name === 'Table.ExpandListColumn') {
      const t = callOf(this.at(a[0]))
      if (t?.[0] !== 'Table.TransformColumns') return no('columns that hold lists')
      const [[col, by]] = pairs(t[1][1])
      return on(this.typed(t[1][0], [text(col)]), { op: 'split', column: text(col), ...splitter(by), rows: true })
    }
    if (name === 'Table.SplitColumn' || name === 'Table.CombineColumns' || name === 'Table.Pivot') {
      const cols = name === 'Table.Pivot' ? [text(a[2])] : names(a[1]), p = this.typed(a[0], cols)
      if (name === 'Table.SplitColumn') return on(p, { op: 'split', column: cols[0], ...splitter(a[2]), into: a[3]?.t === 'list' ? names(a[3]) : no('a calculated number of columns') })
      if (name === 'Table.CombineColumns') { const k = callOf(a[2]); return k?.[0] === 'Combiner.CombineTextByDelimiter' ? on(p, { op: 'merge', columns: cols, separator: text(k[1][0]), name: text(a[3]) }) : no('a way to merge of its own') }
      const l = callOf(a[1]), how = a[4] ? (Object.entries(PIVOTS) as [Aggregate, string][]).find(([, f]) => a[4].t === 'name' && a[4].v === f)?.[0] : no('Pivot Column without a calculation')
      return l?.[0] === 'List.Distinct' && how ? on(p, { op: 'pivot', column: cols[0], values: text(a[3]), how }) : no('Table.Pivot')
    }
    const p = this.part(a[0]), done = (s: StepBody) => on(p, s), n = a.length
    switch (name) {
      case 'Table.PromoteHeaders': return done({ op: 'headers' })
      case 'Table.DemoteHeaders': return done({ op: 'demote' })
      case 'Table.Skip': case 'Table.RemoveFirstN': return done({ op: 'rows', how: 'skip', count: n > 1 ? number(a[1]) : 1 })
      case 'Table.RemoveLastN': return done({ op: 'rows', how: 'skipLast', count: n > 1 ? number(a[1]) : 1 })
      case 'Table.FirstN': return done({ op: 'rows', how: 'keep', count: number(a[1]) })
      case 'Table.LastN': return done({ op: 'rows', how: 'keepLast', count: number(a[1]) })
      case 'Table.Range': return done({ op: 'rows', how: 'keepRange', from: number(a[1]) + 1, count: number(a[2]) })
      case 'Table.Distinct': return done({ op: 'distinct', ...(a[1] ? { columns: names(a[1]) } : {}) })
      case 'Table.RemoveRowsWithErrors': case 'Table.SelectRowsWithErrors': return done({ op: 'errors', how: name === 'Table.RemoveRowsWithErrors' ? 'remove' : 'keep', ...(a[1] ? { columns: names(a[1]) } : {}) })
      case 'Table.ReplaceErrorValues': { const l = pairs(a[1]), v = value(l[0][1]); return l.every((i) => value(i[1]) === v) ? done({ op: 'replaceErrors', columns: l.map((i) => text(i[0])), value: v }) : on(p, ...l.map((i): StepBody => ({ op: 'replaceErrors', columns: [text(i[0])], value: value(i[1]) }))) }
      case 'Table.SelectColumns': return n === 2 ? done({ op: 'select', columns: names(a[1]) }) : no('columns that may be missing')
      case 'Table.RemoveColumns': return n === 2 ? done({ op: 'remove', columns: names(a[1]) }) : no('columns that may be missing')
      case 'Table.ReorderColumns': return n === 2 ? done({ op: 'reorder', columns: names(a[1]) }) : no('columns that may be missing')
      case 'Table.RenameColumns': return n === 2 ? done({ op: 'rename', names: pairs(a[1]).map((i): [string, string] => [text(i[0]), text(i[1])]) }) : no('columns that may be missing')
      case 'Table.DuplicateColumn': return done({ op: 'duplicate', column: text(a[1]), name: text(a[2]) })
      case 'Table.TransformColumnTypes': { const l = a[2] ? text(a[2]) : this.locale; return done({ op: 'types', types: pairs(a[1]).map((i): [string, QueryType] => [text(i[0]), typeOf(i[1])]), ...(l ? { locale: l } : {}) }) }
      case 'Table.SelectRows': {
        if (a[1]?.t !== 'each') return no('a condition of its own')
        if (same(a[1], parseM('each not List.IsEmpty(List.RemoveMatchingItems(Record.FieldValues(_), {"", null}))'))) return done({ op: 'removeBlank' })
        return done(filter(a[1].body))
      }
      case 'Table.Sort': {
        const l = a[1]?.t === 'text' ? [a[1]] : items(a[1]), keys = l.some((i) => i.t !== 'text' && i.t !== 'list') ? [a[1]] : l
        return done({ op: 'sort', keys: keys.map((k) => { const [col, order] = k.t === 'list' ? k.items : [k]; if (order && !(order.t === 'name' && /^Order\.(?:Ascending|Descending)$/.test(order.v))) return no('an order of its own'); return { column: text(col), ...(order?.t === 'name' && order.v === 'Order.Descending' ? { desc: true } : {}) } }) })
      }
      case 'Table.ReverseRows': return done({ op: 'reverse' })
      case 'Table.ReplaceValue': {
        const whole = a[3]?.t === 'name' && a[3].v === 'Replacer.ReplaceValue'
        if (!whole && !(a[3]?.t === 'name' && a[3].v === 'Replacer.ReplaceText')) return no('a replacement of its own')
        return done({ op: 'replace', columns: names(a[4]), find: value(a[1]), with: value(a[2]), ...(whole ? { whole: true } : {}) })
      }
      case 'Table.TransformColumns': {
        if (n !== 2) return no('Table.TransformColumns')
        // The same change of several columns is one step, as the buttons make it.
        const steps: StepBody[] = []
        for (const [col, fn] of pairs(a[1])) {
          const s = change(fn, []), last = steps.at(-1), body = JSON.stringify({ ...s, columns: [] })
          if (last && JSON.stringify({ ...last, columns: [] }) === body) (last as { columns: string[] }).columns.push(text(col))
          else steps.push({ ...s, columns: [text(col)] } as StepBody)
        }
        return on(p, ...steps)
      }
      case 'Table.FillDown': case 'Table.FillUp': return done({ op: 'fill', columns: names(a[1]), ...(name === 'Table.FillUp' ? { up: true } : {}) })
      case 'Table.AddIndexColumn': return done({ op: 'index', name: text(a[1]), from: a[2] ? number(a[2]) : 0, step: a[3] ? number(a[3]) : 1 })
      case 'Table.AddColumn': {
        if (a[2]?.t !== 'each') return no('a function of its own')
        const type = a[3] && typeOf(a[3])
        if (a[2].body.t === 'if') return on(p, { op: 'conditional', name: text(a[1]), ...rules(a[2].body) }, ...(type && type !== 'any' ? [{ op: 'types' as const, types: [[text(a[1]), type]] as [string, QueryType][] }] : []))
        return done({ op: 'custom', name: text(a[1]), formula: formula(a[2].body), blank: true, ...(type && type !== 'any' ? { type } : {}) })
      }
      case 'Table.Group': return n === 3 ? done({ op: 'group', by: names(a[1]), values: pairs(a[2]).map((v) => ({ name: text(v[0]), ...aggregate(v[1]) })) }) : no('grouping of neighbours only')
      case 'Table.UnpivotOtherColumns': case 'Table.Unpivot': return done({ op: 'unpivot', columns: names(a[1]), ...(name === 'Table.Unpivot' ? {} : { others: true }), attribute: text(a[2]), value: text(a[3]) })
      case 'Table.Transpose': return done({ op: 'transpose' })
      default: return no(name)
    }
  }
  /** Splitting, merging and pivoting make the columns text first; here that is part of the step. */
  typed(x: M, columns: string[]): Part {
    const c = callOf(x)
    if (c?.[0] === 'Table.TransformColumnTypes' && pairs(c[1][1]).every((i) => columns.includes(text(i[0])) && typeOf(i[1]) === 'text')) return this.part(c[1][0])
    return this.part(x)
  }
  joined(name: string, a: M[]): Part | null {
    if (name !== 'Table.ExpandTableColumn' && name !== 'Table.RemoveColumns') return null
    const j = callOf(this.at(a[0]))
    if (j?.[0] !== 'Table.NestedJoin') return name === 'Table.RemoveColumns' ? null : no('columns that hold tables')
    const [t, left, o, right, as, how] = j[1], col = text(as)
    const kind = how ? (Object.entries(JOINS) as [JoinKind, string][]).find(([, k]) => how.t === 'name' && how.v === k)?.[0] : 'left'
    const id = o.t === 'name' && !this.env.has(o.v) ? this.query(o.v) : undefined
    if (!kind || id === undefined || j[1].length > 6) return no('a merge of its own')
    const base = this.part(t), common = { op: 'join' as const, query: id, left: names(left), right: names(right), kind }
    if (name === 'Table.RemoveColumns') { const gone = names(a[1]); return gone.length === 1 && gone[0] === col && kind === 'leftAnti' ? { source: base.source, steps: [...base.steps, common] } : null }
    return text(a[1]) === col ? { source: base.source, steps: [...base.steps, { ...common, take: names(a[2]), names: a[3] ? names(a[3]) : names(a[2]) }] } : no('columns that hold tables')
  }
  /** Kept Duplicates, as Excel writes it. */
  duplicates(x: Extract<M, { t: 'let' }>): Part {
    const by = x.steps[0][1], c = callOf(x.result), t = c?.[0] === 'Table.Join' ? c[1][0] : no('Table.Join')
    const columns = by.t === 'list' ? names(by) : undefined
    const want = parseM(`let columnNames = ${columns ? `{${columns.map(quote).join(', ')}}` : `Table.ColumnNames(${t.t === 'name' ? identifier(t.v) : 'x'})`}, addCount = Table.Group(x, columnNames, {{"Count", Table.RowCount, type number}}), selectDuplicates = Table.SelectRows(addCount, each [Count] > 1), removeCount = Table.RemoveColumns(selectDuplicates, "Count") in 0`)
    if (want.t !== 'let' || x.steps.length !== 4 || !same(x.steps[2][1], want.steps[2][1]) || !same(x.steps[3][1], want.steps[3][1]) || (!columns && !same(by, want.steps[0][1]))) return no('a calculation of its own')
    const p = this.part(t)
    return { source: p.source, steps: [...p.steps, { op: 'distinct', ...(columns ? { columns } : {}), keepDuplicates: true }] }
  }
}

/** The source and steps of a query in M, or why they cannot be used here. `query`: the id of a query by its name; `locale`: how the file reads numbers and dates where a step does not say. */
export function fromM(m: string, query: (name: string) => string | undefined, locale?: string): Pick<QueryDef, 'source' | 'steps'> | { why: string } {
  try {
    const x = parseM(m)
    const env = new Map<string, M>(x.t === 'let' && x.steps[0]?.[0] !== 'columnNames' ? x.steps : [])
    const r = new Reader(env, query, locale && !/^en-US$/i.test(locale) ? locale : undefined), top = x.t === 'let' && env.size ? x.result : x
    const p = r.part(top)
    return { source: p.source, steps: p.steps }
  } catch (e) {
    if (e instanceof Unknown) return { why: `It uses ${e.message}.` }
    if (e instanceof MError) return { why: 'Its text could not be read.' }
    if (e instanceof TypeError || e instanceof RangeError) return { why: 'It is written in an unusual way.' }
    throw e
  }
}
