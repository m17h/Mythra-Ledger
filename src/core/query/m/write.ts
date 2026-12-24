/** Queries written in M, so that Excel can refresh and edit them. What M cannot say the same way is not written. */
import { serialToParts } from '../../model/dates'
import type { CellValue } from '../../model/types'
import { tryParse, type Node } from '../../engine/parser'
import { formulaParts } from '../formula'
import { clockOf, isError } from '../values'
import type { Aggregate, Condition, CsvOptions, FileContent, QueryDef, QueryType, Step } from '../types'

/** Why a query cannot be written: shown to the user. */
export class NoM extends Error {}
const no = (why: string): never => { throw new NoM(why) }

export const quote = (s: string): string => `"${s.replace(/#\(/g, '#(#)(').replace(/"/g, '""').replace(/\r/g, '#(cr)').replace(/\n/g, '#(lf)').replace(/\t/g, '#(tab)')}"`
const PLAIN = /^[\p{L}_][\p{L}\p{N}_]*$/u
const WORDS = new Set('and as each else error false if in is let meta not null or otherwise section shared then true try type'.split(' '))
export const identifier = (s: string): string => (PLAIN.test(s) && !WORDS.has(s) ? s : `#${quote(s)}`)
const field = (s: string): string => (/^[\p{L}\p{N}_]+(?: [\p{L}\p{N}_]+)*$/u.test(s) && /^[\p{L}_]/u.test(s) ? `[${s}]` : `[#${quote(s)}]`)
const list = (l: string[]): string => `{${l.join(', ')}}`
const texts = (l: string[]): string => list(l.map(quote))

export const M_TYPES: Record<QueryType, string> = { any: 'type any', text: 'type text', number: 'type number', integer: 'Int64.Type', currency: 'Currency.Type', percent: 'Percentage.Type', date: 'type date', time: 'type time', datetime: 'type datetime', logical: 'type logical' }

/** Code pages of the encodings the Encoding standard knows. */
export const PAGES: Record<string, number> = { 'utf-8': 65001, 'utf-16le': 1200, 'utf-16be': 1201, macintosh: 10000, 'shift_jis': 932, gbk: 936, gb18030: 54936, 'euc-kr': 949, big5: 950, 'euc-jp': 51932, 'koi8-r': 20866, 'koi8-u': 21866, ibm866: 866, 'windows-874': 874, ...Object.fromEntries([1250, 1251, 1252, 1253, 1254, 1255, 1256, 1257, 1258].map((n) => [`windows-${n}`, n])), ...Object.fromEntries([2, 3, 4, 5, 6, 7, 8, 13, 15].map((n) => [`iso-8859-${n}`, 28590 + n])) }

export function literal(v: CellValue, type: QueryType = 'any'): string {
  if (v === null) return 'null'
  if (isError(v)) return no('An error value cannot be written.')
  if (typeof v === 'string') return quote(v)
  if (typeof v === 'boolean') return String(v)
  if (typeof v !== 'number') return no('This value cannot be written.')
  const p = serialToParts(Math.floor(v)), c = clockOf(v)
  if (type === 'date') return `#date(${p.year}, ${p.month}, ${p.day})`
  if (type === 'datetime') return `#datetime(${p.year}, ${p.month}, ${p.day}, ${c.h}, ${c.m}, ${c.s})`
  if (type === 'time') return `#time(${c.h}, ${c.m}, ${c.s})`
  return String(v).replace(/e\+/, 'e')
}

// ----- sources ---------------------------------------------------------------

function csv(o: CsvOptions = {}): string {
  if (!o.delimiter) return no('The delimiter is found out at every refresh.')
  if (o.noQuotes) return no('Quotation marks are read as ordinary characters.')
  const page = PAGES[(o.encoding ?? 'utf-8').toLowerCase()] ?? no(`Excel does not know the encoding “${o.encoding}”.`)
  return `[Delimiter=${quote(o.delimiter)}, Encoding=${page}, QuoteStyle=QuoteStyle.Csv]`
}
function content(c: FileContent, bytes: string): string {
  switch (c.as) {
    case 'csv': return `Csv.Document(${bytes},${csv(c.csv)})`
    case 'excel': {
      if (c.range) return no('Excel queries read whole sheets, tables and names, not a range.')
      const book = `Excel.Workbook(${bytes}, null, true)`
      if (!c.item) return `Table.SelectRows(${book}, each [Kind] = "Sheet" and [Hidden] = false){0}[Data]`
      return `${book}{[Item=${quote(c.item.name)},Kind=${quote({ sheet: 'Sheet', table: 'Table', name: 'DefinedName' }[c.item.kind])}]}[Data]`
    }
    case 'json': {
      if (!c.columns) return no('The columns of the data are found out at every refresh.')
      const path = (c.path ?? []).map((p) => (typeof p === 'number' ? `{${p}}` : field(p))).join('')
      const get = (p: string[]) => p.map((k) => `${field(k)}?`).join('')
      return `Table.FromRows(List.Transform(Json.Document(${bytes})${path}, each ${list(c.columns.map(get))}), ${texts(c.columns.map((p) => p.join('.')))})`
    }
    case 'html': return `Web.Page(${bytes}){${c.table ?? 0}}[Data]`
  }
}
/** "sales*.csv" as a test of the file name. */
function namePattern(pattern: string | undefined): string {
  const parts = (pattern ?? '').split(';').map((p) => p.trim().toLowerCase()).filter((p) => p && p !== '*' && p !== '*.*')
  if (!parts.length) return ''
  const test = parts.map((p) => {
    const at = p.split('*')
    if (p.includes('?') || at.length > 3 || (at.length === 3 && (at[0] || at[2]))) return no('This pattern of file names has no counterpart in Excel.')
    if (at.length === 1) return `Text.Lower([Name]) = ${quote(p)}`
    if (at.length === 3) return `Text.Contains(Text.Lower([Name]), ${quote(at[1])})`
    return [at[0] && `Text.StartsWith(Text.Lower([Name]), ${quote(at[0])})`, at[1] && `Text.EndsWith(Text.Lower([Name]), ${quote(at[1])})`].filter(Boolean).join(' and ')
  })
  return test.length === 1 ? test[0] : test.map((t) => `(${t})`).join(' or ')
}

// ----- conditions ---------------------------------------------------------------

type Types = Map<string, QueryType>
const OPS: Partial<Record<Condition['test'], string>> = { equals: '=', notEquals: '<>', greater: '>', greaterOrEqual: '>=', less: '<', lessOrEqual: '<=' }
const asText = (x: string, type: QueryType | undefined, locale: string): string => (type === 'text' ? x : `Text.From(${x}, ${quote(locale)})`)

function condition(c: Condition, types: Types, locale: string): string {
  const x = field(c.column), type = types.get(c.column), v = c.value ?? null
  if (c.test === 'blank') return `(${x} = null or ${x} = "")`
  if (c.test === 'notBlank') return `(${x} <> null and ${x} <> "")`
  const op = OPS[c.test]
  if (op) return op === '=' || op === '<>' ? `${x} ${op} ${literal(v, type)}` : `(${x} <> null and ${x} ${op} ${literal(v, type)})`
  const not = c.test.startsWith('not'), kind = c.test.replace(/^not/, '').toLowerCase()
  const fn = kind === 'contains' ? 'Text.Contains' : kind === 'begins' ? 'Text.StartsWith' : 'Text.EndsWith'
  return `(${x} <> null and ${not ? 'not ' : ''}${fn}(${asText(x, type, locale)}, ${quote(String(v ?? ''))}))`
}
const bare = (s: string): string => (/^\([^()]*\)$/.test(s) ? s.slice(1, -1) : s)

// ----- formulas of custom columns ----------------------------------------------------

interface Made { m: string; is: 'number' | 'text' | 'logical' | 'any' }
/** A formula of the app in M: arithmetic and the functions that mean the same in both. */
export function formulaM(formula: string, types: Types, locale: string, blank = false): string {
  const { text, columns } = formulaParts(formula, null)
  // The columns stand in the parsed text as cells A1, A2, …
  const r = tryParse(text.map((x, i) => x + (i < columns.length ? `$A$${i + 1}` : '')).join(''))
  if (!r.ast) return no('There is a problem with the formula.')
  const kind = (t: QueryType | undefined): Made['is'] => (t === 'text' ? 'text' : t === 'logical' ? 'logical' : t === 'number' || t === 'integer' || t === 'currency' || t === 'percent' ? 'number' : 'any')
  const bad = (what: string): never => no(`${what} in the formula of a custom column has no counterpart in Excel’s queries.`)
  const num = (n: Node): string => { const x = make(n); if (x.is === 'text' || x.is === 'logical') return bad('Calculating with text or TRUE/FALSE'); if (x.is === 'any') return bad('A column whose type is not a number'); return n.type === 'ref' && !blank ? `(${x.m} ?? 0)` : x.m }
  const str = (n: Node): string => { const x = make(n); if (x.is === 'logical' || x.is === 'any') return bad('Joining values of unknown type'); const t = x.is === 'text' ? x.m : `Text.From(${x.m}, ${quote(locale)})`; return n.type === 'ref' && !blank ? `(${t} ?? "")` : t }
  const FUNCS: Record<string, (a: Node[]) => Made> = {
    IF: (a) => { if (a.length !== 3) return bad('IF without a third part'); const x = make(a[1]), y = make(a[2]); return { m: `(if ${bool(a[0])} then ${x.m} else ${y.m})`, is: x.is === y.is ? x.is : 'any' } },
    AND: (a) => ({ m: `(${a.map(bool).join(' and ')})`, is: 'logical' }),
    OR: (a) => ({ m: `(${a.map(bool).join(' or ')})`, is: 'logical' }),
    NOT: (a) => ({ m: `(not ${bool(a[0])})`, is: 'logical' }),
    ISBLANK: (a) => (a[0].type === 'ref' ? { m: `(${make(a[0]).m} = null)`, is: 'logical' } : bad('ISBLANK of a calculation')),
    ABS: (a) => ({ m: `Number.Abs(${num(a[0])})`, is: 'number' }),
    INT: (a) => ({ m: `Number.RoundDown(${num(a[0])})`, is: 'number' }),
    SQRT: (a) => ({ m: `Number.Sqrt(${num(a[0])})`, is: 'number' }),
    ROUND: (a) => ({ m: `Number.Round(${num(a[0])}, ${a[1] ? num(a[1]) : '0'}, RoundingMode.AwayFromZero)`, is: 'number' }),
    UPPER: (a) => ({ m: `Text.Upper(${str(a[0])})`, is: 'text' }),
    LOWER: (a) => ({ m: `Text.Lower(${str(a[0])})`, is: 'text' }),
    LEN: (a) => ({ m: `Text.Length(${str(a[0])})`, is: 'number' }),
    LEFT: (a) => ({ m: `Text.Start(${str(a[0])}, ${a[1] ? num(a[1]) : '1'})`, is: 'text' }),
    RIGHT: (a) => ({ m: `Text.End(${str(a[0])}, ${a[1] ? num(a[1]) : '1'})`, is: 'text' }),
    YEAR: (a) => day(a, 'Date.Year'), MONTH: (a) => day(a, 'Date.Month'), DAY: (a) => day(a, 'Date.Day')
  }
  const day = (a: Node[], fn: string): Made => {
    const col = a[0]?.type === 'ref' ? columns[a[0].ref.r1] : undefined, t = col === undefined ? undefined : types.get(col)
    return t === 'date' || t === 'datetime' ? { m: blank ? `${fn}(${field(col!)})` : `(${fn}(${field(col!)}) ?? ${{ 'Date.Year': 1900, 'Date.Month': 1, 'Date.Day': 0 }[fn]})`, is: 'number' } : bad('A date function on a column that is no date')
  }
  const bool = (n: Node): string => { const x = make(n); return x.is === 'logical' ? x.m : bad('A test that is not TRUE or FALSE') }
  function make(n: Node): Made {
    switch (n.type) {
      case 'num': return { m: literal(n.value), is: 'number' }
      case 'str': return { m: quote(n.value), is: 'text' }
      case 'bool': return { m: String(n.value), is: 'logical' }
      case 'ref': { const c = columns[n.ref.r1]; return { m: field(c), is: kind(types.get(c)) } }
      case 'unary': return n.op === '@' ? make(n.arg) : { m: `${n.op === '-' ? '-' : ''}${num(n.arg)}`, is: 'number' }
      case 'postfix': return { m: `(${num(n.arg)} / 100)`, is: 'number' }
      case 'func': { const f = Object.hasOwn(FUNCS, n.name) ? FUNCS[n.name] : bad(n.name); return f(n.args) }
      case 'bin': {
        if ('+-*/'.includes(n.op)) return { m: `(${num(n.left)} ${n.op} ${num(n.right)})`, is: 'number' }
        if (n.op === '^') return { m: `Number.Power(${num(n.left)}, ${num(n.right)})`, is: 'number' }
        if (n.op === '&') return { m: `(${str(n.left)} & ${str(n.right)})`, is: 'text' }
        // Text is compared without regard to capitals on a sheet.
        const l = make(n.left), r2 = make(n.right)
        if (l.is === 'text' && r2.is === 'text' && (n.op === '=' || n.op === '<>')) return { m: `(Text.Upper(${str(n.left)}) ${n.op} Text.Upper(${str(n.right)}))`, is: 'logical' }
        return { m: `(${num(n.left)} ${n.op} ${num(n.right)})`, is: 'logical' }
      }
      default: return bad('This')
    }
  }
  const m = make(r.ast).m
  return /^\((.*)\)$/.test(m) && balanced(m.slice(1, -1)) ? m.slice(1, -1) : m
}
function balanced(s: string): boolean {
  let n = 0
  for (const c of s.replace(/"(?:[^"]|"")*"/g, '')) { if (c === '(') n++; else if (c === ')' && --n < 0) return false }
  return n === 0
}

// ----- steps ---------------------------------------------------------------------------

/** What Excel's buttons call the step. */
export function stepLabel(s: Step): string {
  if (s.label) return s.label
  switch (s.op) {
    case 'headers': return 'Promoted Headers'
    case 'demote': return 'Demoted Headers'
    case 'rows': return { skip: 'Removed Top Rows', skipLast: 'Removed Bottom Rows', keep: 'Kept First Rows', keepLast: 'Kept Last Rows', keepRange: 'Kept Range of Rows' }[s.how]
    case 'removeBlank': return 'Removed Blank Rows'
    case 'distinct': return s.keepDuplicates ? 'Kept Duplicates' : 'Removed Duplicates'
    case 'errors': return s.how === 'keep' ? 'Kept Errors' : 'Removed Errors'
    case 'replaceErrors': return 'Replaced Errors'
    case 'select': return 'Removed Other Columns'
    case 'remove': return 'Removed Columns'
    case 'reorder': return 'Reordered Columns'
    case 'rename': return 'Renamed Columns'
    case 'duplicate': return 'Duplicated Column'
    case 'types': return s.locale ? 'Changed Type with Locale' : 'Changed Type'
    case 'filter': case 'pick': return 'Filtered Rows'
    case 'sort': return 'Sorted Rows'
    case 'reverse': return 'Reversed Rows'
    case 'replace': return 'Replaced Value'
    case 'text': return { trim: 'Trimmed Text', clean: 'Cleaned Text', upper: 'Uppercased Text', lower: 'Lowercased Text', proper: 'Capitalized Each Word', length: 'Calculated Text Length', prefix: 'Added Prefix', suffix: 'Added Suffix' }[s.how]
    case 'number': return { add: 'Added to Column', subtract: 'Subtracted from Column', multiply: 'Multiplied Column', divide: 'Divided Column', round: 'Rounded Off', roundUp: 'Rounded Up', roundDown: 'Rounded Down', abs: 'Calculated Absolute Value', remainder: 'Calculated Modulo' }[s.how]
    case 'date': return { date: 'Extracted Date', time: 'Extracted Time', year: 'Extracted Year', quarter: 'Calculated Quarter', month: 'Extracted Month', monthName: 'Extracted Month Name', week: 'Calculated Week of Year', day: 'Extracted Day', weekday: 'Calculated Day of Week', weekdayName: 'Extracted Day Name', hour: 'Extracted Hour', minute: 'Extracted Minute', startOfMonth: 'Calculated Start of Month', endOfMonth: 'Calculated End of Month', startOfYear: 'Calculated Start of Year' }[s.how]
    case 'extract': return { first: 'Extracted First Characters', last: 'Extracted Last Characters', range: 'Extracted Text Range', before: 'Extracted Text Before Delimiter', after: 'Extracted Text After Delimiter', between: 'Extracted Text Between Delimiters' }[s.how]
    case 'split': return { delimiter: 'Split Column by Delimiter', positions: 'Split Column by Positions', length: 'Split Column by Position' }[s.by]
    case 'merge': return 'Merged Columns'
    case 'fill': return s.up ? 'Filled Up' : 'Filled Down'
    case 'index': return 'Added Index'
    case 'custom': return 'Added Custom'
    case 'conditional': return 'Added Conditional Column'
    case 'group': return 'Grouped Rows'
    case 'pivot': return 'Pivoted Column'
    case 'unpivot': return s.others ? 'Unpivoted Other Columns' : 'Unpivoted Columns'
    case 'transpose': return 'Transposed Table'
    case 'append': return 'Appended Query'
    case 'join': return 'Merged Queries'
  }
}

export const JOINS = { left: 'JoinKind.LeftOuter', right: 'JoinKind.RightOuter', full: 'JoinKind.FullOuter', inner: 'JoinKind.Inner', leftAnti: 'JoinKind.LeftAnti', rightAnti: 'JoinKind.RightAnti' } as const
/** Functions of a group's values, by the column's name. */
const groupM = (how: Aggregate, x: string, locale: string): string => {
  switch (how) {
    case 'sum': return `List.Sum(${x})`
    case 'average': return `List.Average(${x})`
    case 'median': return `List.Median(${x})`
    case 'min': return `List.Min(${x})`
    case 'max': return `List.Max(${x})`
    case 'count': return 'Table.RowCount(_)'
    case 'countValues': return `List.NonNullCount(${x})`
    case 'distinct': return `List.Count(List.Distinct(${x}))`
    case 'first': return `List.First(${x})`
    case 'last': return `List.Last(${x})`
    case 'join': return `Text.Combine(List.Transform(List.RemoveNulls(${x}), each Text.From(_, ${quote(locale)})), ", ")`
  }
}
const PIVOTS: Partial<Record<Aggregate, string>> = { sum: 'List.Sum', average: 'List.Average', median: 'List.Median', min: 'List.Min', max: 'List.Max', count: 'List.Count', countValues: 'List.NonNullCount' }
const DATES: Record<Extract<Step, { op: 'date' }>['how'], [fn: string, type: QueryType]> = {
  date: ['DateTime.Date', 'date'], time: ['DateTime.Time', 'time'], year: ['Date.Year', 'integer'], quarter: ['Date.QuarterOfYear', 'integer'], month: ['Date.Month', 'integer'], monthName: ['Date.MonthName', 'text'], week: ['Date.WeekOfYear', 'integer'], day: ['Date.Day', 'integer'],
  weekday: ['Date.DayOfWeek', 'integer'], weekdayName: ['Date.DayOfWeekName', 'text'], hour: ['Time.Hour', 'integer'], minute: ['Time.Minute', 'integer'], startOfMonth: ['Date.StartOfMonth', 'date'], endOfMonth: ['Date.EndOfMonth', 'date'], startOfYear: ['Date.StartOfYear', 'date']
}
export { DATES, PIVOTS }

/** One step as one or two expressions on `p`, the name of the step before. */
function stepM(s: Step, p: string, types: Types, other: (id: string) => string, locale: string): (string | [string, string])[] {
  const t = (c: string) => types.get(c)
  const transform = (columns: string[], fn: (c: string) => string, type: (c: string) => QueryType) => `Table.TransformColumns(${p},${list(columns.map((c) => `{${quote(c)}, ${fn(c)}, ${M_TYPES[type(c)]}}`))})`
  /** f(_) of text columns, of the value's text elsewhere. */
  const ofText = (columns: string[], fn: string, args: string[], type: QueryType = 'text') => transform(columns, (c) => (t(c) === 'text' && !args.length ? fn : `each ${fn}(${[asText('_', t(c), locale), ...args].join(', ')})`), () => type)
  switch (s.op) {
    case 'headers': return [`Table.PromoteHeaders(${p}, [PromoteAllScalars=true])`]
    case 'demote': return [`Table.DemoteHeaders(${p})`]
    case 'rows': return [s.how === 'skip' ? `Table.Skip(${p},${s.count})` : s.how === 'skipLast' ? `Table.RemoveLastN(${p},${s.count})` : s.how === 'keep' ? `Table.FirstN(${p},${s.count})` : s.how === 'keepLast' ? `Table.LastN(${p}, ${s.count})` : `Table.Range(${p},${Math.max(0, (s.from ?? 1) - 1)},${s.count})`]
    case 'removeBlank': return [`Table.SelectRows(${p}, each not List.IsEmpty(List.RemoveMatchingItems(Record.FieldValues(_), {"", null})))`]
    case 'distinct': {
      const by = s.columns ? texts(s.columns) : ''
      if (!s.keepDuplicates) return [`Table.Distinct(${p}${by && `, ${by}`})`]
      return [`let columnNames = ${by || `Table.ColumnNames(${p})`}, addCount = Table.Group(${p}, columnNames, {{"Count", Table.RowCount, type number}}), selectDuplicates = Table.SelectRows(addCount, each [Count] > 1), removeCount = Table.RemoveColumns(selectDuplicates, "Count") in Table.Join(${p}, columnNames, removeCount, columnNames, JoinKind.Inner)`]
    }
    case 'errors': return [`Table.${s.how === 'keep' ? 'SelectRowsWithErrors' : 'RemoveRowsWithErrors'}(${p}${s.columns ? `, ${texts(s.columns)}` : ''})`]
    case 'replaceErrors': return [`Table.ReplaceErrorValues(${p}, ${list(s.columns.map((c) => `{${quote(c)}, ${literal(s.value, t(c))}}`))})`]
    case 'select': return [`Table.SelectColumns(${p},${texts(s.columns)})`]
    case 'remove': return [`Table.RemoveColumns(${p},${texts(s.columns)})`]
    case 'reorder': return [`Table.ReorderColumns(${p},${texts(s.columns)})`]
    case 'rename': return [`Table.RenameColumns(${p},${list(s.names.map(([a, b]) => texts([a, b])))})`]
    case 'duplicate': return [`Table.DuplicateColumn(${p}, ${quote(s.column)}, ${quote(s.name)})`]
    case 'types': return [`Table.TransformColumnTypes(${p},${list(s.types.map(([c, type]) => `{${quote(c)}, ${M_TYPES[type]}}`))}${s.locale ? `, ${quote(s.locale)}` : ''})`]
    case 'filter': return [`Table.SelectRows(${p}, each ${s.conditions.length === 1 ? bare(condition(s.conditions[0], types, locale)) : s.conditions.length ? s.conditions.map((c) => condition(c, types, locale)).join(s.or ? ' or ' : ' and ') : 'true'})`]
    case 'pick': return [`Table.SelectRows(${p}, each ${s.values.length ? `(${s.values.map((v) => `${field(s.column)} ${s.not ? '<>' : '='} ${literal(v, t(s.column))}`).join(s.not ? ' and ' : ' or ')})` : String(!!s.not)})`]
    case 'sort': return [`Table.Sort(${p},${list(s.keys.map((k) => `{${quote(k.column)}, Order.${k.desc ? 'Descending' : 'Ascending'}}`))})`]
    case 'reverse': return [`Table.ReverseRows(${p})`]
    case 'replace': {
      const text = !s.whole && typeof s.find === 'string' && s.find !== ''
      const type = s.columns.map(t).every((x, _, all) => x === all[0]) ? t(s.columns[0]) : undefined
      return [`Table.ReplaceValue(${p},${literal(s.find, type)},${literal(text ? String(s.with ?? '') : s.with, type)},Replacer.${text ? 'ReplaceText' : 'ReplaceValue'},${texts(s.columns)})`]
    }
    case 'text': {
      const affix = quote(s.text ?? '')
      if (s.how === 'prefix' || s.how === 'suffix') return [transform(s.columns, (c) => { const x = asText('_', t(c), locale); return `each ${s.how === 'prefix' ? `${affix} & ${x}` : `${x} & ${affix}`}` }, () => 'text')]
      return [ofText(s.columns, `Text.${{ trim: 'Trim', clean: 'Clean', upper: 'Upper', lower: 'Lower', proper: 'Proper', length: 'Length' }[s.how]}`, [], s.how === 'length' ? 'integer' : 'text')]
    }
    case 'number': {
      const by = String(s.by ?? 0), op = { add: '+', subtract: '-', multiply: '*', divide: '/' }[s.how as 'add']
      const fn = op ? `each _ ${op} ${by}` : s.how === 'abs' ? 'Number.Abs' : s.how === 'remainder' ? `each Number.Mod(_, ${by})` : `each Number.${{ round: 'Round', roundUp: 'RoundUp', roundDown: 'RoundDown' }[s.how as 'round']}(_, ${by})`
      return [transform(s.columns, () => fn, (c) => { const x = t(c) ?? 'number'; return x === 'integer' && s.how !== 'abs' ? 'number' : x === 'any' ? 'number' : x })]
    }
    case 'date': {
      const [fn, type] = DATES[s.how], loc = s.locale ?? (locale === 'en-US' ? undefined : locale)
      if ((s.how === 'date' || s.how === 'time') && s.columns.some((c) => t(c) !== 'datetime')) return [transform(s.columns, () => `each ${s.how === 'date' ? 'Date' : 'Time'}.From(_)`, () => type)]
      if (s.how === 'weekday') return [transform(s.columns, () => 'each Date.DayOfWeek(_, Day.Sunday)', () => type)]
      if (type === 'text' && loc) return [transform(s.columns, () => `each ${fn}(_, ${quote(loc)})`, () => type)]
      return [transform(s.columns, (c) => (type === 'date' && t(c) === 'datetime' ? `each ${fn}(DateTime.Date(_))` : fn), () => type)]
    }
    case 'extract': {
      const n = String(Math.max(0, s.count ?? 0)), a = quote(s.before ?? '')
      if (!s.before && ['before', 'after', 'between'].includes(s.how)) return no('Extracting without a delimiter cannot be written.')
      return [ofText(s.columns, `Text.${{ first: 'Start', last: 'End', range: 'Middle', before: 'BeforeDelimiter', after: 'AfterDelimiter', between: 'BetweenDelimiters' }[s.how]}`, s.how === 'range' ? [String(s.start ?? 0), n] : s.how === 'before' || s.how === 'after' ? [a] : s.how === 'between' ? [a, quote(s.after ?? '')] : [n])]
    }
    case 'split': {
      const d = quote(s.delimiter ?? ',')
      const by = s.by === 'positions' ? `Splitter.SplitTextByPositions({${[0, ...(s.positions ?? []).filter((x) => x > 0)].join(', ')}})` : s.by === 'length' ? `Splitter.SplitTextByRepeatedLengths(${Math.max(1, s.length ?? 1)})` : s.at === 'first' || s.at === 'last' ? `Splitter.SplitTextByEachDelimiter({${d}}, QuoteStyle.None, ${s.at === 'last'})` : `Splitter.SplitTextByDelimiter(${d}, QuoteStyle.None)`
      const from = t(s.column) === 'text' ? p : `Table.TransformColumnTypes(${p}, {{${quote(s.column)}, type text}}, ${quote(locale)})`
      if (s.rows) return [`Table.ExpandListColumn(Table.TransformColumns(${from}, {{${quote(s.column)}, ${by}, let itemType = (type nullable text) meta [Serialized.Text = true] in type {itemType}}}), ${quote(s.column)})`]
      if (!s.into) return no('The number of new columns is found out at every refresh.')
      return [`Table.SplitColumn(${from}, ${quote(s.column)}, ${by}, ${texts(s.into)})`]
    }
    case 'merge': {
      const other2 = s.columns.filter((c) => t(c) !== 'text')
      return [`Table.CombineColumns(${other2.length ? `Table.TransformColumnTypes(${p}, ${list(other2.map((c) => `{${quote(c)}, type text}`))}, ${quote(locale)})` : p},${texts(s.columns)},Combiner.CombineTextByDelimiter(${quote(s.separator)}, QuoteStyle.None),${quote(s.name)})`]
    }
    case 'fill': return [`Table.${s.up ? 'FillUp' : 'FillDown'}(${p},${texts(s.columns)})`]
    case 'index': return [`Table.AddIndexColumn(${p}, ${quote(s.name)}, ${s.from}, ${s.step}, ${Number.isInteger(s.from) && Number.isInteger(s.step) ? 'Int64.Type' : 'type number'})`]
    case 'custom': return [`Table.AddColumn(${p}, ${quote(s.name)}, each ${formulaM(s.formula, types, locale, s.blank)}${s.type && s.type !== 'any' ? `, ${M_TYPES[s.type]}` : ''})`]
    case 'conditional': return [`Table.AddColumn(${p}, ${quote(s.name)}, each ${s.rules.map((r) => `if ${bare(condition(r, types, locale))} then ${r.thenColumn === undefined ? literal(r.then) : field(r.thenColumn)} else `).join('')}${s.otherwiseColumn === undefined ? literal(s.otherwise) : field(s.otherwiseColumn)})`]
    case 'group': return [`Table.Group(${p}, ${texts(s.by)}, ${list(s.values.map((v) => { const type = v.how === 'count' || v.how === 'countValues' || v.how === 'distinct' ? 'Int64.Type' : v.how === 'join' ? 'type text' : M_TYPES[(v.column !== undefined && t(v.column)) || 'any'].replace(/^type (?!any)/, 'type nullable '); return `{${quote(v.name)}, each ${groupM(v.how, field(v.column ?? ''), locale)}, ${v.how === 'average' || v.how === 'median' ? type.replace('Int64.Type', 'type nullable number') : type}}` }))})`]
    case 'pivot': {
      const fn = PIVOTS[s.how] ?? no('This way to combine the values of a pivoted column has no counterpart in Excel.')
      const src = t(s.column) === 'text' ? p : `Table.TransformColumnTypes(${p}, {{${quote(s.column)}, type text}}, ${quote(locale)})`
      return [`Table.Pivot(${src}, List.Distinct(${src}${field(s.column)}), ${quote(s.column)}, ${quote(s.values)}, ${fn})`]
    }
    case 'unpivot': return [`Table.${s.others ? 'UnpivotOtherColumns' : 'Unpivot'}(${p}, ${texts(s.columns)}, ${quote(s.attribute)}, ${quote(s.value)})`]
    case 'transpose': return [`Table.Transpose(${p})`]
    case 'append': return [`Table.Combine({${[p, ...s.queries.map(other)].join(', ')}})`]
    case 'join': {
      const o = other(s.query), nested = `Table.NestedJoin(${p}, ${texts(s.left)}, ${o}, ${texts(s.right)}, "Joined", ${JOINS[s.kind]})`
      if (s.kind === 'leftAnti') return [`Table.RemoveColumns(${nested},{"Joined"})`]
      if (!s.take || !s.names) return no('The columns taken from the other query are found out at every refresh.')
      return [nested, ['Expanded Joined', `Table.ExpandTableColumn(${identifier('\u0000')}, "Joined", ${texts(s.take)}, ${texts(s.names)})`]]
    }
  }
}

/** The columns' types after a step, as far as the steps tell them. */
function follow(types: Types, s: Step): Types {
  const next = new Map(types), all = (type: QueryType | undefined) => { for (const c of (s as { columns: string[] }).columns) if (type) next.set(c, type); else next.delete(c) }
  switch (s.op) {
    case 'headers': case 'demote': case 'transpose': return new Map()
    case 'select': return new Map(s.columns.map((c) => [c, types.get(c) ?? 'any']))
    case 'remove': for (const c of s.columns) next.delete(c); return next
    case 'rename': { const to = new Map(s.names); return new Map([...types].map(([c, t]) => [to.get(c) ?? c, t])) }
    case 'duplicate': next.set(s.name, types.get(s.column) ?? 'any'); return next
    case 'types': for (const [c, t] of s.types) next.set(c, t); return next
    case 'text': all(s.how === 'length' ? 'integer' : 'text'); return next
    case 'number': for (const c of s.columns) { const t = types.get(c) ?? 'number'; next.set(c, (t === 'integer' && s.how !== 'abs') || t === 'any' ? 'number' : t) } return next
    case 'date': all(DATES[s.how][1]); return next
    case 'extract': all('text'); return next
    case 'split': if (s.rows) { next.set(s.column, 'text'); return next } next.delete(s.column); for (const c of s.into ?? []) next.set(c, 'text'); return next
    case 'merge': for (const c of s.columns) next.delete(c); next.set(s.name, 'text'); return next
    case 'index': next.set(s.name, 'integer'); return next
    case 'custom': next.set(s.name, s.type ?? 'any'); return next
    case 'conditional': next.set(s.name, 'any'); return next
    case 'group': return new Map([...s.by.map((c): [string, QueryType] => [c, types.get(c) ?? 'any']), ...s.values.map((v): [string, QueryType] => [v.name, v.how === 'count' || v.how === 'countValues' || v.how === 'distinct' ? 'integer' : v.how === 'join' ? 'text' : (v.column !== undefined && types.get(v.column)) || 'any'])])
    case 'pivot': next.delete(s.column); next.delete(s.values); return next
    case 'unpivot': { const kept = s.others ? s.columns : [...types.keys()].filter((c) => !s.columns.includes(c)); return new Map([...kept.map((c): [string, QueryType] => [c, types.get(c) ?? 'any']), [s.attribute, 'text'], [s.value, 'any']]) }
    case 'append': return new Map()
    case 'join': for (const [k] of (s.names ?? []).entries()) next.set(s.names![k], 'any'); return next
    default: return next
  }
}

export interface MContext {
  /** Name of another query, by its id. */
  name(id: string): string | undefined
}

/** The query in M. Throws NoM when Excel could not calculate it. */
export function toM(q: Pick<QueryDef, 'source' | 'steps'>, ctx: MContext): string {
  const s = q.source, locale = q.steps.reduce<string | undefined>((l, x) => l ?? (x.op === 'types' ? x.locale : undefined), undefined) ?? 'en-US'
  const other = (id: string): string => { const n = ctx.name(id); return n === undefined ? no('It uses a query that cannot be written.') : identifier(n) }
  const lines: [string, string][] = [], taken = new Set<string>()
  const add = (label: string, m: string) => { let name = label, i = 1; while (taken.has(name)) name = `${label}${i++}`; taken.add(name); lines.push([name, m]); return identifier(name) }
  let p: string
  switch (s.kind) {
    case 'file': p = add('Source', content(s.content, `File.Contents(${quote(s.path)})`)); break
    case 'web': p = add('Source', content(s.content, `Web.Contents(${quote(s.url)})`)); break
    case 'workbook': if (/[!:]/.test(s.ref)) return no('Excel’s queries read tables and names of the workbook, not plain ranges.'); p = add('Source', `Excel.CurrentWorkbook(){[Name=${quote(s.ref)}]}[Content]`); break
    case 'query': p = add('Source', other(s.id)); break
    case 'sqlite': return no('Excel has no reader for SQLite databases.')
    case 'folder': {
      const dir = /[\\/]$/.test(s.path) ? s.path : `${s.path}${s.path.includes('/') && !s.path.includes('\\') ? '/' : '\\'}`
      const test = [!s.deep && `[Folder Path] = ${quote(dir)}`, namePattern(s.pattern)].filter(Boolean) as string[]
      p = add('Source', `Folder.Files(${quote(s.path)})`)
      if (test.length) p = add('Filtered Files', `Table.SelectRows(${p}, each ${test.length > 1 && test[1].includes(' or ') ? `${test[0]} and (${test[1]})` : test.join(' and ')})`)
      const one = content(s.content, '[Content]')
      p = add('Combined Files', `Table.Combine(Table.AddColumn(${p}, "Table", each let name = [Name], data = ${s.headers ? `Table.PromoteHeaders(${one}, [PromoteAllScalars=true])` : one} in Table.ReorderColumns(Table.AddColumn(data, "Source.Name", each name, type text), {"Source.Name"} & Table.ColumnNames(data)))[Table])`)
      break
    }
  }
  let types: Types = new Map()
  for (const step of q.steps) {
    const [first, second] = stepM(step, p, types, other, locale)
    p = add(stepLabel(step), first as string)
    if (second) p = add(second[0], (second[1] as string).replace(identifier('\u0000'), () => p))
    types = follow(types, step)
  }
  return `let\n${lines.map(([n, m]) => `    ${identifier(n)} = ${m}`).join(',\n')}\nin\n    ${p}`
}

/** The text of all queries together, as the file holds it. */
export const section = (queries: { name: string; m: string; description?: string }[]): string =>
  `section Section1;\r\n${queries.map((q) => `\r\n${q.description ? `[ Description = ${quote(q.description)} ]\r\n` : ''}shared ${identifier(q.name)} = ${q.m.replace(/\r?\n/g, '\r\n')};\r\n`).join('')}`
