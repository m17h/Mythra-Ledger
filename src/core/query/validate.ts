/** Definitions read from a file (or given by a tool) checked for their shape: nothing malformed reaches the steps or the window. */
import type { QueryDef, QuerySource, Step } from './types'

type Kind = 'text' | 'number' | 'flag' | 'value' | 'texts' | 'numbers' | 'pairs' | 'types' | 'conditions' | 'values' | 'sorts' | 'groups' | string[]
type Shape = Record<string, Kind | [Kind, '?']>
const opt = (k: Kind): [Kind, '?'] => [k, '?']

const TYPES = ['any', 'text', 'number', 'integer', 'currency', 'percent', 'date', 'time', 'datetime', 'logical']
const TESTS = ['equals', 'notEquals', 'greater', 'greaterOrEqual', 'less', 'lessOrEqual', 'contains', 'notContains', 'begins', 'notBegins', 'ends', 'notEnds', 'blank', 'notBlank']
const TOTALS = ['sum', 'average', 'median', 'min', 'max', 'count', 'countValues', 'distinct', 'first', 'last', 'join']

const STEPS: Record<Step['op'], Shape> = {
  headers: {}, demote: {}, removeBlank: {}, reverse: {}, transpose: {},
  rows: { how: ['skip', 'skipLast', 'keep', 'keepLast', 'keepRange'], count: 'number', from: opt('number') },
  distinct: { columns: opt('texts'), keepDuplicates: opt('flag') },
  errors: { how: ['remove', 'keep'], columns: opt('texts') },
  replaceErrors: { columns: 'texts', value: 'value' },
  select: { columns: 'texts' }, remove: { columns: 'texts' }, reorder: { columns: 'texts' },
  rename: { names: 'pairs' }, duplicate: { column: 'text', name: 'text' },
  types: { types: 'types', locale: opt('text') },
  filter: { conditions: 'conditions', or: opt('flag') },
  pick: { column: 'text', values: 'values', not: opt('flag') },
  sort: { keys: 'sorts' },
  replace: { columns: 'texts', find: 'value', with: 'value', whole: opt('flag') },
  text: { columns: 'texts', how: ['trim', 'clean', 'upper', 'lower', 'proper', 'length', 'prefix', 'suffix'], text: opt('text') },
  number: { columns: 'texts', how: ['add', 'subtract', 'multiply', 'divide', 'round', 'roundUp', 'roundDown', 'abs', 'remainder'], by: opt('number') },
  date: { columns: 'texts', how: ['date', 'time', 'year', 'quarter', 'month', 'monthName', 'week', 'day', 'weekday', 'weekdayName', 'hour', 'minute', 'startOfMonth', 'endOfMonth', 'startOfYear'], locale: opt('text') },
  extract: { columns: 'texts', how: ['first', 'last', 'range', 'before', 'after', 'between'], count: opt('number'), start: opt('number'), before: opt('text'), after: opt('text') },
  split: { column: 'text', by: ['delimiter', 'positions', 'length'], delimiter: opt('text'), at: opt(['each', 'first', 'last']), positions: opt('numbers'), length: opt('number'), rows: opt('flag'), into: opt('texts') },
  merge: { columns: 'texts', separator: 'text', name: 'text' },
  fill: { columns: 'texts', up: opt('flag') },
  index: { name: 'text', from: 'number', step: 'number' },
  custom: { name: 'text', formula: 'text', type: opt(TYPES), blank: opt('flag') },
  conditional: { name: 'text', rules: 'conditions', otherwise: 'value', otherwiseColumn: opt('text') },
  group: { by: 'texts', values: 'groups' },
  pivot: { column: 'text', values: 'text', how: TOTALS },
  unpivot: { columns: 'texts', others: opt('flag'), attribute: 'text', value: 'text' },
  append: { queries: 'texts' },
  join: { query: 'text', left: 'texts', right: 'texts', kind: ['left', 'right', 'full', 'inner', 'leftAnti', 'rightAnti'], take: opt('texts'), names: opt('texts'), prefix: opt('text') }
}
const CONTENT: Record<string, Shape> = { csv: { csv: opt('text') }, excel: { range: opt('text') }, json: {}, html: { table: opt('number') } }

type Any = Record<string, unknown>
const isObject = (x: unknown): x is Any => typeof x === 'object' && x !== null && !Array.isArray(x)
const isText = (x: unknown): x is string => typeof x === 'string'
const isNumber = (x: unknown): x is number => typeof x === 'number' && Number.isFinite(x)
const isValue = (x: unknown): boolean => x === null || isText(x) || isNumber(x) || typeof x === 'boolean'
const all = (x: unknown, ok: (y: unknown) => boolean): boolean => Array.isArray(x) && x.length <= 20_000 && x.every(ok)
const maybe = (x: unknown, ok: (y: unknown) => boolean): boolean => x === undefined || ok(x)

function fits(v: unknown, kind: Kind): boolean {
  if (Array.isArray(kind)) return isText(v) && kind.includes(v)
  switch (kind) {
    case 'text': return isText(v)
    case 'number': return isNumber(v)
    case 'flag': return typeof v === 'boolean'
    case 'value': return isValue(v)
    case 'texts': return all(v, isText)
    case 'numbers': return all(v, isNumber)
    case 'values': return all(v, isValue)
    case 'pairs': return all(v, (p) => Array.isArray(p) && p.length === 2 && p.every(isText))
    case 'types': return all(v, (p) => Array.isArray(p) && p.length === 2 && isText(p[0]) && TYPES.includes(p[1] as string))
    case 'sorts': return all(v, (k) => isObject(k) && isText(k.column) && maybe(k.desc, (d) => typeof d === 'boolean'))
    case 'conditions': return all(v, (c) => isObject(c) && isText(c.column) && TESTS.includes(c.test as string) && maybe(c.value, isValue) && maybe(c.then, isValue) && maybe(c.thenColumn, isText))
    case 'groups': return all(v, (g) => isObject(g) && isText(g.name) && TOTALS.includes(g.how as string) && maybe(g.column, isText))
    default: return false
  }
}
const shaped = (x: Any, shape: Shape): boolean => Object.entries(shape).every(([k, kind]) => {
  const optional = Array.isArray(kind) && kind[1] === '?' && kind.length === 2
  return optional ? maybe(x[k], (v) => fits(v, (kind as [Kind, '?'])[0])) : fits(x[k], kind as Kind)
})

export const isStep = (x: unknown): x is Step => isObject(x) && isText(x.op) && Object.hasOwn(STEPS, x.op) && maybe(x.label, isText) && shaped(x, STEPS[x.op as Step['op']])

function isContent(c: unknown): boolean {
  if (!isObject(c) || !isText(c.as) || !Object.hasOwn(CONTENT, c.as)) return false
  if (c.as === 'csv') return maybe(c.csv, (o) => isObject(o) && maybe(o.delimiter, isText) && maybe(o.encoding, isText) && maybe(o.noQuotes, (b) => typeof b === 'boolean'))
  if (c.as === 'excel') return maybe(c.range, isText) && maybe(c.item, (i) => isObject(i) && isText(i.name) && ['sheet', 'table', 'name'].includes(i.kind as string))
  if (c.as === 'json') return maybe(c.path, (p) => all(p, (k) => isText(k) || isNumber(k))) && maybe(c.columns, (p) => all(p, (k) => all(k, isText)))
  return shaped(c, CONTENT[c.as])
}
export function isSource(s: unknown): s is QuerySource {
  if (!isObject(s)) return false
  switch (s.kind) {
    case 'file': return isText(s.path) && isContent(s.content)
    case 'web': return isText(s.url) && isContent(s.content)
    case 'folder': return isText(s.path) && isContent(s.content) && maybe(s.pattern, isText) && maybe(s.deep, (b) => typeof b === 'boolean') && maybe(s.headers, (b) => typeof b === 'boolean')
    case 'sqlite': return isText(s.path) && isText(s.table)
    case 'workbook': return isText(s.ref)
    case 'query': return isText(s.id)
    default: return false
  }
}

/** The definitions among `raw` that can be used. */
export function checkQueries(raw: unknown): QueryDef[] {
  if (!Array.isArray(raw)) return []
  const seen = new Set<string>()
  return raw.slice(0, 1000).filter((q): q is QueryDef => {
    const ok = isObject(q) && isText(q.id) && isText(q.name) && !!q.name && maybe(q.description, isText) && isSource(q.source) && all(q.steps, isStep) && isObject(q.load) && maybe(q.load.tableId, isText) &&
      maybe(q.refreshOnOpen, (b) => typeof b === 'boolean') && maybe(q.every, (n) => isNumber(n) && n >= 1) && maybe(q.last, (l) => isObject(l) && isNumber(l.at) && isNumber(l.rows) && isNumber(l.errors)) && maybe(q.excel, (e) => isObject(e) && isText(e.m) && maybe(e.why, isText))
    if (!ok || seen.has(q.id as string)) return false
    seen.add(q.id as string)
    return true
  })
}
