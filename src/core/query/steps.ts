/** The clean-up steps, one function each. Tables are never changed in place: earlier steps stay valid for the preview. */
import { serialToParts, dateToSerial } from '../model/dates'
import type { CellValue } from '../model/types'
import { clockOf, compare, err, identity, isError, readNumber, toText, toType } from './values'
import { evaluateColumn } from './formula'
import { MAX_QUERY_COLUMNS, QueryError, type Aggregate, type Condition, type QueryColumn, type QueryTable, type QueryType, type Step } from './types'

export interface StepContext {
  locale?: string
  /** Results of the other queries a step names, already calculated. */
  query(id: string): QueryTable
}

const fail = (message: string): never => { throw new QueryError(message) }
function at(t: QueryTable, name: string): number {
  const i = t.columns.findIndex((c) => c.name === name)
  return i >= 0 ? i : fail(`The column “${name}” was not found.`)
}
const where = (t: QueryTable, names: string[]): number[] => names.map((n) => at(t, n))
/** `name`, or name.1, name.2 … when it is taken. */
export function freeName(taken: Iterable<string>, name: string): string {
  const all = new Set(taken)
  if (!all.has(name)) return name
  let i = 1
  while (all.has(`${name}.${i}`)) i++
  return `${name}.${i}`
}
function withColumns(columns: QueryColumn[], rows: CellValue[][]): QueryTable {
  if (columns.length > MAX_QUERY_COLUMNS) fail('The result has too many columns for a sheet.')
  const seen = new Set<string>()
  for (const c of columns) { if (seen.has(c.name)) fail(`The column “${c.name}” is there twice.`); seen.add(c.name) }
  return { columns, rows }
}
/** The same table with some columns calculated anew. */
function change(t: QueryTable, cols: number[], fn: (v: CellValue, type: QueryType, row: CellValue[]) => CellValue, type?: QueryType | ((from: QueryType) => QueryType)): QueryTable {
  const set = [...new Set(cols)], from = t.columns.map((c) => c.type)
  const columns = t.columns.map((c, i) => (set.includes(i) && type ? { ...c, type: typeof type === 'function' ? type(c.type) : type } : c))
  return { columns, rows: t.rows.map((r) => { const out = r.slice(); for (const i of set) out[i] = isError(r[i]) ? r[i] : fn(r[i], from[i], r); return out }) }
}
function addColumn(t: QueryTable, name: string, type: QueryType, values: (row: CellValue[], i: number) => CellValue, before = t.columns.length): QueryTable {
  const columns = t.columns.slice()
  columns.splice(before, 0, { name, type })
  return withColumns(columns, t.rows.map((r, i) => { const out = r.slice(); out.splice(before, 0, values(r, i)); return out }))
}

const isBlank = (v: CellValue): boolean => v === null || v === ''

function tester(t: QueryTable, c: Condition, locale?: string): (row: CellValue[]) => boolean {
  const i = at(t, c.column), type = t.columns[i].type, want = c.value ?? null, text = toText(want)
  switch (c.test) {
    case 'blank': return (r) => isBlank(r[i])
    case 'notBlank': return (r) => !isBlank(r[i])
    case 'equals': return (r) => !isError(r[i]) && compare(r[i], want) === 0
    case 'notEquals': return (r) => !isError(r[i]) && compare(r[i], want) !== 0
    case 'greater': case 'greaterOrEqual': case 'less': case 'lessOrEqual': {
      const ok = { greater: (n: number) => n > 0, greaterOrEqual: (n: number) => n >= 0, less: (n: number) => n < 0, lessOrEqual: (n: number) => n <= 0 }[c.test]
      return (r) => { const v = r[i]; return v !== null && typeof v === typeof want && !isError(v) && ok(compare(v, want)) }
    }
    default: {
      const not = c.test.startsWith('not'), kind = c.test.replace(/^not/, '').toLowerCase()
      const hit = kind === 'contains' ? (s: string) => s.includes(text) : kind === 'begins' ? (s: string) => s.startsWith(text) : (s: string) => s.endsWith(text)
      return (r) => { const v = r[i]; return !isError(v) && (v === null ? false : hit(toText(v, type, locale)) !== not) }
    }
  }
}

function aggregate(how: Aggregate, values: CellValue[], rows: number): CellValue {
  if (how === 'count') return rows
  if (how === 'first') return values[0] ?? null
  if (how === 'last') return values[values.length - 1] ?? null
  const bad = values.find(isError)
  if (bad !== undefined) return bad
  const some = values.filter((v) => v !== null)
  if (how === 'countValues') return some.length
  if (how === 'distinct') return new Set(values.map(identity)).size
  if (how === 'join') return some.length ? some.map((v) => toText(v)).join(', ') : null
  if (!some.length) return null
  if (how === 'min' || how === 'max') return some.reduce((a, b) => ((how === 'min' ? compare(b, a) < 0 : compare(b, a) > 0) ? b : a))
  if (some.some((v) => typeof v !== 'number')) return err()
  const n = some as number[]
  if (how === 'median') { const s = [...n].sort((a, b) => a - b), m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2 }
  const sum = n.reduce((a, b) => a + b, 0)
  return how === 'sum' ? sum : sum / n.length
}
const aggregateType = (how: Aggregate, from: QueryType): QueryType => (how === 'count' || how === 'countValues' || how === 'distinct' ? 'integer' : how === 'join' ? 'text' : how === 'average' || how === 'median' ? (from === 'integer' ? 'number' : from) : from)

/** Rows with the same values in `by`, in order of first appearance. */
function groups(rows: CellValue[][], by: number[]): CellValue[][][] {
  const found = new Map<string, CellValue[][]>()
  for (const r of rows) {
    const k = by.map((i) => identity(r[i])).join('\u0001'), g = found.get(k)
    if (g) g.push(r)
    else found.set(k, [r])
  }
  return [...found.values()]
}

const proper = (s: string): string => s.toLowerCase().replace(/(^|[^\p{L}\p{M}])(\p{L})/gu, (_, a: string, b: string) => a + b.toUpperCase())
const away = (n: number, digits: number, how: 'round' | 'roundUp' | 'roundDown'): number => {
  const shift = (x: number, d: number) => { const [a, b = '0'] = String(x).split('e'); return Number(`${a}e${Number(b) + d}`) }
  const x = shift(n, digits)
  if (!Number.isFinite(x)) return n
  // to the nearest, halves to the even neighbour, as in the query editor
  const f = Math.floor(x), half = x - f === 0.5
  return shift(how === 'roundUp' ? Math.ceil(x) : how === 'roundDown' ? f : half ? (f % 2 === 0 ? f : f + 1) : Math.round(x), -digits)
}

function datePart(v: number, how: Extract<Step, { op: 'date' }>['how'], locale?: string): CellValue {
  const day = Math.floor(v), p = serialToParts(day), utc = Date.UTC(p.year, p.month - 1, p.day)
  const name = (o: Intl.DateTimeFormatOptions) => new Intl.DateTimeFormat(locale ?? 'en-US', { ...o, timeZone: 'UTC' }).format(utc)
  switch (how) {
    case 'date': return day
    case 'time': return v - day
    case 'year': return p.year
    case 'quarter': return Math.ceil(p.month / 3)
    case 'month': return p.month
    case 'monthName': return name({ month: 'long' })
    // the week of 1 January is the first one, weeks begin on Sunday
    case 'week': { const first = dateToSerial(p.year, 1, 1); return Math.floor((day - first + serialToParts(first).weekday) / 7) + 1 }
    case 'day': return p.day
    case 'weekday': return p.weekday
    case 'weekdayName': return name({ weekday: 'long' })
    case 'hour': return clockOf(v).h
    case 'minute': return clockOf(v).m
    case 'startOfMonth': return dateToSerial(p.year, p.month, 1)
    case 'endOfMonth': return dateToSerial(p.year, p.month + 1, 0)
    case 'startOfYear': return dateToSerial(p.year, 1, 1)
  }
}
const DATE_RESULT: Record<string, QueryType> = { date: 'date', time: 'time', monthName: 'text', weekdayName: 'text', startOfMonth: 'date', endOfMonth: 'date', startOfYear: 'date' }

function pieces(s: Extract<Step, { op: 'split' }>, text: string): string[] {
  if (s.by === 'positions') { const p = [0, ...(s.positions ?? []).filter((x) => x > 0)]; return p.map((from, i) => text.slice(from, p[i + 1])) }
  if (s.by === 'length') { const n = Math.max(1, s.length ?? 1), out: string[] = []; for (let i = 0; i < text.length; i += n) out.push(text.slice(i, i + n)); return out }
  const d = s.delimiter ?? ','
  if (!d) return [text]
  if (s.at === 'first') { const i = text.indexOf(d); return i < 0 ? [text] : [text.slice(0, i), text.slice(i + d.length)] }
  if (s.at === 'last') { const i = text.lastIndexOf(d); return i < 0 ? [text] : [text.slice(0, i), text.slice(i + d.length)] }
  return text.split(d)
}

function join(t: QueryTable, other: QueryTable, s: Extract<Step, { op: 'join' }>): QueryTable {
  if (!s.left.length || s.left.length !== s.right.length) fail('Choose the matching columns of both queries.')
  const li = where(t, s.left), ri = where(other, s.right)
  const key = (r: CellValue[], idx: number[]) => idx.map((i) => identity(r[i])).join('\u0001')
  const index = new Map<string, number[]>()
  other.rows.forEach((r, n) => { const k = key(r, ri), l = index.get(k); if (l) l.push(n); else index.set(k, [n]) })
  if (s.kind === 'leftAnti') return { columns: t.columns, rows: t.rows.filter((r) => !index.has(key(r, li))) }
  const take = s.take ? where(other, s.take) : other.columns.map((_, i) => i)
  const names = t.columns.map((c) => c.name), added: QueryColumn[] = []
  for (const [k, i] of take.entries()) { const c = other.columns[i], name = s.names?.[k] ?? freeName(names, s.prefix ? `${s.prefix}.${c.name}` : c.name); names.push(name); added.push({ name, type: c.type }) }
  const blankL = t.columns.map(() => null), used = new Set<number>(), rows: CellValue[][] = []
  const both = s.kind === 'left' || s.kind === 'full'
  for (const r of t.rows) {
    const hits = index.get(key(r, li))
    if (hits) for (const n of hits) { used.add(n); if (s.kind !== 'rightAnti') rows.push([...r, ...take.map((i) => other.rows[n][i])]) }
    else if (both) rows.push([...r, ...take.map(() => null)])
  }
  if (s.kind === 'right' || s.kind === 'full' || s.kind === 'rightAnti') other.rows.forEach((r, n) => { if (!used.has(n)) rows.push([...blankL, ...take.map((i) => r[i])]) })
  return withColumns([...t.columns, ...added], rows)
}

export function applyStep(t: QueryTable, s: Step, ctx: StepContext): QueryTable {
  switch (s.op) {
    case 'headers': {
      const [first, ...rows] = t.rows
      if (!first) return t
      const names: string[] = []
      const columns = t.columns.map((c, i): QueryColumn => { const raw = toText(first[i], c.type, ctx.locale), name = freeName(names, raw === '' ? `Column${i + 1}` : raw); names.push(name); return { name, type: c.type === 'date' || c.type === 'time' || c.type === 'datetime' ? c.type : 'any' } })
      return { columns, rows }
    }
    case 'demote': return { columns: t.columns.map((_, i) => ({ name: `Column${i + 1}`, type: 'any' })), rows: [t.columns.map((c) => c.name), ...t.rows] }
    case 'rows': {
      const n = Math.max(0, s.count), len = t.rows.length
      const rows = s.how === 'skip' ? t.rows.slice(n) : s.how === 'skipLast' ? t.rows.slice(0, Math.max(0, len - n)) : s.how === 'keep' ? t.rows.slice(0, n) : s.how === 'keepLast' ? t.rows.slice(Math.max(0, len - n)) : t.rows.slice(Math.max(0, (s.from ?? 1) - 1), Math.max(0, (s.from ?? 1) - 1) + n)
      return { columns: t.columns, rows }
    }
    case 'removeBlank': return { columns: t.columns, rows: t.rows.filter((r) => r.some((v) => !isBlank(v))) }
    case 'distinct': {
      const by = s.columns ? where(t, s.columns) : t.columns.map((_, i) => i)
      if (s.keepDuplicates) { const keep = new Set(groups(t.rows, by).filter((g) => g.length > 1).flat()); return { columns: t.columns, rows: t.rows.filter((r) => keep.has(r)) } }
      return { columns: t.columns, rows: groups(t.rows, by).map((g) => g[0]) }
    }
    case 'errors': {
      const by = s.columns ? where(t, s.columns) : t.columns.map((_, i) => i)
      return { columns: t.columns, rows: t.rows.filter((r) => by.some((i) => isError(r[i])) === (s.how === 'keep')) }
    }
    case 'replaceErrors': { const by = where(t, s.columns); return { columns: t.columns, rows: t.rows.map((r) => (by.some((i) => isError(r[i])) ? r.map((v, i) => (isError(v) && by.includes(i) ? s.value : v)) : r)) } }
    case 'select': { const by = where(t, s.columns); return withColumns(by.map((i) => t.columns[i]), t.rows.map((r) => by.map((i) => r[i]))) }
    case 'remove': { const gone = new Set(where(t, s.columns)), by = t.columns.map((_, i) => i).filter((i) => !gone.has(i)); return { columns: by.map((i) => t.columns[i]), rows: t.rows.map((r) => by.map((i) => r[i])) } }
    case 'reorder': {
      // Columns the list does not know (new in the source) keep their places.
      const by = where(t, s.columns), all = t.columns.map((_, i) => i), places = [...by].sort((a, b) => a - b)
      places.forEach((p, k) => { all[p] = by[k] })
      return withColumns(all.map((i) => t.columns[i]), t.rows.map((r) => all.map((i) => r[i])))
    }
    case 'rename': {
      const to = new Map(s.names)
      for (const [from] of s.names) at(t, from)
      return withColumns(t.columns.map((c) => ({ ...c, name: to.get(c.name) ?? c.name })), t.rows)
    }
    case 'duplicate': { const i = at(t, s.column); return addColumn(t, s.name, t.columns[i].type, (r) => r[i]) }
    case 'types': {
      let out = t
      for (const type of new Set(s.types.map((x) => x[1]))) out = change(out, where(t, s.types.filter((x) => x[1] === type).map((x) => x[0])), (v, from) => toType(v, type, from, s.locale ?? ctx.locale), type)
      return out
    }
    case 'filter': {
      const tests = s.conditions.map((c) => tester(t, c, ctx.locale))
      return { columns: t.columns, rows: t.rows.filter((r) => (s.or ? tests.some((f) => f(r)) : tests.every((f) => f(r)))) }
    }
    case 'pick': { const i = at(t, s.column), set = new Set(s.values.map(identity)); return { columns: t.columns, rows: t.rows.filter((r) => set.has(identity(r[i])) !== !!s.not) } }
    case 'sort': {
      const keys = s.keys.map((k) => ({ i: at(t, k.column), sign: k.desc ? -1 : 1 }))
      const order = t.rows.map((_, i) => i).sort((a, b) => { for (const { i, sign } of keys) { const d = compare(t.rows[a][i], t.rows[b][i]); if (d) return d * sign } return a - b })
      return { columns: t.columns, rows: order.map((i) => t.rows[i]) }
    }
    case 'reverse': return { columns: t.columns, rows: [...t.rows].reverse() }
    case 'replace': {
      const by = where(t, s.columns), find = s.find
      if (s.whole || typeof find !== 'string' || find === '') return change(t, by, (v) => (identity(v) === identity(find) || (find === '' && v === '') ? s.with : v))
      const to = toText(s.with)
      return change(t, by, (v, type) => (v === null ? v : typeof v === 'string' ? v.split(find).join(to) : type === 'text' ? toText(v).split(find).join(to) : v))
    }
    case 'text': {
      const extra = s.text ?? ''
      const fn = { trim: (x: string) => x.trim(), clean: (x: string) => x.replace(/[\u0000-\u001f\u007f-\u009f]/g, ''), upper: (x: string) => x.toUpperCase(), lower: (x: string) => x.toLowerCase(), proper, length: (x: string) => x.length, prefix: (x: string) => extra + x, suffix: (x: string) => x + extra }[s.how]
      return change(t, where(t, s.columns), (v, type) => (v === null ? null : fn(toText(v, type, ctx.locale))), s.how === 'length' ? 'integer' : 'text')
    }
    case 'number': {
      const by = s.by ?? 0
      const fn = (n: number): number => {
        switch (s.how) {
          case 'add': return n + by
          case 'subtract': return n - by
          case 'multiply': return n * by
          case 'divide': return n / by
          case 'abs': return Math.abs(n)
          case 'remainder': return n % by
          default: return away(n, by, s.how)
        }
      }
      return change(t, where(t, s.columns), (v) => { if (v === null) return null; const r = typeof v === 'number' ? fn(v) : NaN; return Number.isFinite(r) ? r : err(typeof v === 'number' ? '#DIV/0!' : '#VALUE!') }, (from) => (from === 'integer' && !(s.how === 'abs' || (Number.isInteger(by) && ['add', 'subtract', 'multiply'].includes(s.how))) ? 'number' : from))
    }
    case 'date': return change(t, where(t, s.columns), (v) => (v === null ? null : typeof v === 'number' && v >= 0 && v < 2958466 ? datePart(v, s.how, s.locale ?? ctx.locale) : err()), DATE_RESULT[s.how] ?? 'integer')
    case 'extract': return change(t, where(t, s.columns), (v, type) => {
      if (v === null) return null
      const x = toText(v, type, ctx.locale), n = Math.max(0, s.count ?? 0), a = s.before ?? '', b = s.after ?? ''
      if (s.how === 'first') return x.slice(0, n)
      if (s.how === 'last') return n ? x.slice(-n) : ''
      if (s.how === 'range') return x.slice(s.start ?? 0, (s.start ?? 0) + n)
      if (s.how === 'before') { const i = x.indexOf(a); return i < 0 ? x : x.slice(0, i) }
      const i = x.indexOf(a)
      if (i < 0) return ''
      const rest = x.slice(i + a.length)
      if (s.how === 'after') return rest
      const j = rest.indexOf(b)
      return j < 0 ? '' : rest.slice(0, j)
    }, 'text')
    case 'split': {
      const i = at(t, s.column), type = t.columns[i].type
      const parts = t.rows.map((r) => (r[i] === null || isError(r[i]) ? [r[i]] : pieces(s, toText(r[i], type, ctx.locale)) as CellValue[]))
      if (s.rows) return { columns: t.columns.map((c, k) => (k === i ? { ...c, type: 'text' } : c)), rows: t.rows.flatMap((r, n) => parts[n].map((p) => { const out = r.slice(); out[i] = p; return out })) }
      const n = s.into?.length ?? parts.reduce((m, p) => Math.max(m, p.length), 1)
      const taken = t.columns.filter((_, k) => k !== i).map((c) => c.name)
      const names = s.into ?? Array.from({ length: n }, (_, k) => { const name = freeName(taken, `${s.column}.${k + 1}`); taken.push(name); return name })
      const columns = [...t.columns.slice(0, i), ...names.map((name): QueryColumn => ({ name, type: 'text' })), ...t.columns.slice(i + 1)]
      return withColumns(columns, t.rows.map((r, k) => [...r.slice(0, i), ...Array.from({ length: n }, (_, p) => (isError(r[i]) ? r[i] : parts[k][p] ?? null)), ...r.slice(i + 1)]))
    }
    case 'merge': {
      // The new column stands where the last one named was.
      const by = where(t, s.columns), last = by[by.length - 1], gone = new Set(by)
      const text = (r: CellValue[]): CellValue => by.map((i) => r[i]).find(isError) ?? by.map((i) => toText(r[i], t.columns[i].type, ctx.locale)).join(s.separator)
      const keep = t.columns.map((_, i) => i).filter((i) => !gone.has(i)), place = keep.filter((i) => i < last).length
      return addColumn({ columns: keep.map((i) => t.columns[i]), rows: t.rows.map((r) => keep.map((i) => r[i])) }, s.name, 'text', (_r, k) => text(t.rows[k]), place)
    }
    case 'fill': {
      const by = where(t, s.columns), last: CellValue[] = by.map(() => null), rows = new Array<CellValue[]>(t.rows.length)
      const n = t.rows.length
      for (let k = 0; k < n; k++) {
        const at = s.up ? n - 1 - k : k, r = t.rows[at]
        let out = r
        by.forEach((i, j) => { if (r[i] === null) { if (last[j] !== null) { if (out === r) out = r.slice(); out[i] = last[j] } } else last[j] = r[i] })
        rows[at] = out
      }
      return { columns: t.columns, rows }
    }
    case 'index': return addColumn(t, s.name, 'integer', (_r, i) => s.from + i * s.step)
    case 'custom': { const values = evaluateColumn(t, s.formula, s.blank); return addColumn(t, s.name, s.type ?? 'any', (_r, i) => (s.type ? toType(values[i], s.type, 'any', ctx.locale) : values[i])) }
    case 'conditional': {
      const rules = s.rules.map((r) => ({ test: tester(t, r, ctx.locale), then: r.then, from: r.thenColumn === undefined ? -1 : at(t, r.thenColumn) }))
      const other = s.otherwiseColumn === undefined ? -1 : at(t, s.otherwiseColumn)
      return addColumn(t, s.name, 'any', (row) => { const r = rules.find((x) => x.test(row)); return r ? (r.from >= 0 ? row[r.from] : r.then) : other >= 0 ? row[other] : s.otherwise })
    }
    case 'group': {
      const by = where(t, s.by), values = s.values.map((v) => ({ ...v, i: v.how === 'count' || v.column === undefined ? -1 : at(t, v.column) }))
      const list = by.length ? groups(t.rows, by) : [t.rows]
      return withColumns([...by.map((i) => t.columns[i]), ...values.map((v): QueryColumn => ({ name: v.name, type: aggregateType(v.how, v.i < 0 ? 'integer' : t.columns[v.i].type) }))],
        list.map((g) => [...by.map((i) => g[0][i]), ...values.map((v) => aggregate(v.how, v.i < 0 ? [] : g.map((r) => r[v.i]), g.length))]))
    }
    case 'pivot': {
      const c = at(t, s.column), v = at(t, s.values), keep = t.columns.map((_, i) => i).filter((i) => i !== c && i !== v)
      if (c === v) fail('Choose two different columns for Pivot Column.')
      const heads: string[] = [], known = new Map<string, number>()
      for (const r of t.rows) { const h = toText(r[c], t.columns[c].type, ctx.locale); if (r[c] !== null && !known.has(h)) { known.set(h, heads.length); heads.push(h); if (heads.length > MAX_QUERY_COLUMNS) fail('Pivot Column would make too many columns.') } }
      const type = aggregateType(s.how, t.columns[v].type), names = keep.map((i) => t.columns[i].name)
      const columns = [...keep.map((i) => t.columns[i]), ...heads.map((h): QueryColumn => { const name = freeName(names, h); names.push(name); return { name, type } })]
      // Sorted by the columns that stay, as in the query editor.
      const list = groups(t.rows, keep).sort(([a], [b]) => { for (const i of keep) { const n = compare(a[i], b[i]); if (n) return n } return 0 })
      const rows = list.map((g) => {
        const cells: CellValue[][] = heads.map(() => [])
        for (const r of g) if (r[c] !== null) cells[known.get(toText(r[c], t.columns[c].type, ctx.locale))!].push(r[v])
        return [...keep.map((i) => g[0][i]), ...cells.map((l) => (l.length ? aggregate(s.how, l, l.length) : s.how === 'count' || s.how === 'countValues' ? 0 : null))]
      })
      return withColumns(columns, rows)
    }
    case 'unpivot': {
      const named = where(t, s.columns), all = t.columns.map((_, i) => i), turn = s.others ? all.filter((i) => !named.includes(i)) : all.filter((i) => named.includes(i)), keep = all.filter((i) => !turn.includes(i))
      const types = new Set(turn.map((i) => t.columns[i].type)), names = keep.map((i) => t.columns[i].name)
      const attribute = freeName(names, s.attribute), value = freeName([...names, attribute], s.value)
      return withColumns([...keep.map((i) => t.columns[i]), { name: attribute, type: 'text' }, { name: value, type: types.size === 1 ? [...types][0] : 'any' }],
        t.rows.flatMap((r) => turn.filter((i) => r[i] !== null).map((i) => [...keep.map((k) => r[k]), t.columns[i].name, r[i]])))
    }
    case 'transpose': {
      if (t.rows.length > MAX_QUERY_COLUMNS) fail('The table has too many rows to be transposed.')
      return { columns: t.rows.map((_, i) => ({ name: `Column${i + 1}`, type: 'any' })), rows: t.columns.map((_, i) => t.rows.map((r) => r[i])) }
    }
    case 'append': {
      const tables = [t, ...s.queries.map((id) => ctx.query(id))], columns: QueryColumn[] = []
      for (const x of tables) for (const c of x.columns) { const k = columns.findIndex((o) => o.name === c.name); if (k < 0) columns.push(c); else if (columns[k].type !== c.type) columns[k] = { name: c.name, type: 'any' } }
      const rows: CellValue[][] = []
      for (const x of tables) { const by = columns.map((c) => x.columns.findIndex((o) => o.name === c.name)); for (const r of x.rows) rows.push(by.map((i) => (i < 0 ? null : r[i]))) }
      return withColumns(columns, rows)
    }
    case 'join': return join(t, ctx.query(s.query), s)
    default: return fail(`Unknown step “${(s as { op: string }).op}”.`)
  }
}

/** A new step with the columns it makes from the data as it is now: they stay the same at every refresh, as in Excel. */
export function completeStep(t: QueryTable, s: Step, ctx: StepContext): Step {
  if (s.op === 'split' && !s.rows && !s.into) {
    const i = at(t, s.column), n = applyStep(t, s, ctx).columns
    return { ...s, into: n.slice(i, i + n.length - t.columns.length + 1).map((c) => c.name) }
  }
  if (s.op === 'join' && !s.names && s.kind !== 'leftAnti') {
    const other = ctx.query(s.query), take = s.take ?? other.columns.map((c) => c.name)
    const none = { columns: t.columns, rows: [] }, names = applyStep(none, { ...s, take }, { ...ctx, query: () => ({ columns: other.columns, rows: [] }) }).columns.slice(t.columns.length).map((c) => c.name)
    return { ...s, take, names }
  }
  return s
}

/** Text typed into a box for a value of a column: a number where the column has numbers. */
export function valueFor(text: string, type: QueryType, locale?: string): CellValue {
  if (text === '') return type === 'text' ? '' : null
  if (type === 'text') return text
  if (type === 'any') { const n = readNumber(text, locale); return n ?? (/^true$/i.test(text) ? true : /^false$/i.test(text) ? false : text) }
  const v = toType(text, type, 'any', locale)
  return isError(v) ? fail(`“${text}” does not fit the type of the column.`) : v
}
