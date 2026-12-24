/** The settings of one step of a query, for a new step and for changing one. */
import { boxNumber } from '@core/commands/boxText'
import { useEffect, useState } from 'react'
import { ArrowDown, ArrowUp, Plus, X } from 'lucide-react'
import { formulaProblem, freeName, toText, valueFor, type Condition, type QueryColumn, type QueryDef, type QueryType, type Step } from '@core/query'
import type { CellValue } from '@core/model/types'
import { Field, Modal } from '../dialogs/Modal'
import { errorText } from '../audit/parts'
import { Check, Problem } from '../whatif/parts'
import { DATE_NAMES, DELIMITER_NAMES, EXTRACT_NAMES, formTitle, JOIN_NAMES, LOCALES, needsNumber, needsValue, NUMBER_NAMES, stepProblem, TEST_NAMES, TEXT_NAMES, TOTAL_NAMES, TYPE_NAMES } from './stepText'

export interface FormHelp {
  columns: QueryColumn[]
  /** Queries that can be appended or merged here. */
  queries: QueryDef[]
  locale?: string
  columnsOf: (query: string) => Promise<QueryColumn[]>
  valuesOf: (column: string) => Promise<{ values: CellValue[]; more: boolean }>
  /** For a new query made of others: the first one, which can still be changed. */
  first?: { id: string; set: (id: string) => void }
}
type Of<O extends Step['op']> = Extract<Step, { op: O }>
type Set1<S> = (patch: Partial<S>) => void

const Pick = ({ value, options, onChange, label, disabled }: { value: string; options: [string, string][]; onChange: (v: string) => void; label?: string; disabled?: boolean }) => (
  <select value={value} aria-label={label} disabled={disabled} onChange={(e) => onChange(e.target.value)}>
    {!options.some(([v]) => v === value) && <option value={value}>{value || 'Choose…'}</option>}
    {options.map(([v, text]) => <option key={v} value={v}>{text}</option>)}
  </select>
)
const names = (h: FormHelp): [string, string][] => h.columns.map((c) => [c.name, c.name])
const typeOf = (h: FormHelp, name: string): QueryType => h.columns.find((c) => c.name === name)?.type ?? 'any'

/** A number that may be half typed; NaN until it is one. */
function Num({ value, onChange, label, width = 90 }: { value: number | undefined; onChange: (n: number) => void; label?: string; width?: number }): React.JSX.Element {
  const [text, setText] = useState(value === undefined || Number.isNaN(value) ? '' : boxNumber(value))
  return <input aria-label={label} inputMode="decimal" style={{ width }} value={text} onChange={(e) => { setText(e.target.value); onChange(e.target.value.trim() ? Number(e.target.value.replace(',', '.')) : NaN) }} />
}

/** Columns with a tick; `ordered`: they are kept in the order they were ticked in. */
export function Columns({ all, value, onChange, ordered, height = 170 }: { all: string[]; value: string[]; onChange: (v: string[]) => void; ordered?: boolean; height?: number }): React.JSX.Element {
  const [find, setFind] = useState(''), shown = all.filter((n) => n.toLowerCase().includes(find.toLowerCase()))
  const set = (n: string, on: boolean) => { const next = on ? [...value, n] : value.filter((x) => x !== n); onChange(ordered ? next : all.filter((x) => next.includes(x))) }
  const every = shown.length > 0 && shown.every((n) => value.includes(n))
  return (
    <div className="gd-columns">
      {all.length > 10 && <input type="search" aria-label="Search columns" placeholder="Search columns" value={find} onChange={(e) => setFind(e.target.value)} />}
      <div className="list-box gd-checks" role="group" aria-label="Columns" style={{ height }}>
        {!ordered && shown.length > 1 && <Check label="(Select All)" checked={every} onChange={(on) => onChange(on ? all.filter((n) => value.includes(n) || shown.includes(n)) : value.filter((n) => !shown.includes(n)))} />}
        {shown.slice(0, 2000).map((n) => <label key={n} className="check"><input type="checkbox" checked={value.includes(n)} onChange={(e) => set(n, e.target.checked)} /> <span className="gd-cut">{n}</span>{ordered && value.includes(n) && <span className="muted small">{value.indexOf(n) + 1}</span>}</label>)}
      </div>
    </div>
  )
}

const Remove = ({ onClick, label = 'Remove' }: { onClick: () => void; label?: string }) => <button type="button" className="icon-btn" aria-label={label} title={label} onClick={onClick}><X size={14} /></button>
const Add = ({ onClick, children }: { onClick: () => void; children: string }) => <button type="button" className="btn gd-add" onClick={onClick}><Plus size={13} /> {children}</button>

/** Values are texts while the form is open; `text` and `value` go between the two. */
const shown = (h: FormHelp, v: CellValue | undefined, type: QueryType): string => (v === undefined || v === null ? '' : toText(v, type, h.locale))
type Texts = Map<object, string>

function Conditions<C extends Condition>({ list, set, h, texts, extra }: { list: C[]; set: (l: C[]) => void; h: FormHelp; texts: Texts; extra?: (c: C, change: (p: Partial<C>) => void) => React.ReactNode }): React.JSX.Element {
  return (
    <div className="gd-rows">
      {list.map((c, i) => {
        const change = (p: Partial<C>) => { const next = { ...c, ...p }; texts.set(next, texts.get(c) ?? shown(h, c.value, typeOf(h, c.column))); set(list.map((x) => (x === c ? next : x))) }
        return (
          <div key={i} className="gd-row">
            {extra && <span className="muted">If</span>}
            <Pick label="Column" value={c.column} options={names(h)} onChange={(column) => change({ column } as Partial<C>)} />
            <Pick label="Test" value={c.test} options={TEST_NAMES} onChange={(test) => change({ test } as Partial<C>)} />
            {needsValue(c) ? <input aria-label="Value" value={texts.get(c) ?? shown(h, c.value, typeOf(h, c.column))} onChange={(e) => { const next = { ...c }; texts.set(next, e.target.value); set(list.map((x) => (x === c ? next : x))) }} /> : <span className="gd-gap" />}
            {extra?.(c, change)}
            <Remove onClick={() => set(list.filter((x) => x !== c))} />
          </div>
        )
      })}
    </div>
  )
}

export function StepForm({ step, help: h, onOk, onCancel }: { step: Step; help: FormHelp; onOk: (s: Step) => Promise<void> | void; onCancel: () => void }): React.JSX.Element {
  const [s, setS] = useState(step), [error, setError] = useState(''), [busy, setBusy] = useState(false)
  const [texts] = useState<Texts>(() => new Map())
  const set = (patch: Partial<Step>) => { setError(''); setS((x) => { const next = { ...x, ...patch } as Step; for (const k of ['find', 'with', 'value', 'otherwise', ':positions']) if (texts.has(key(x, k))) texts.set(key(next, k), texts.get(key(x, k))!); return next }) }
  // One text per box of the step itself.
  const keys = useState(() => new Map<string, object>())[0]
  const key = (_s: Step, k: string): object => { let o = keys.get(k); if (!o) keys.set(k, (o = {})); return o }
  const box = (k: string, v: CellValue | undefined, type: QueryType, label: string) => <input aria-label={label} value={texts.get(key(s, k)) ?? shown(h, v, type)} onChange={(e) => { texts.set(key(s, k), e.target.value); set({}) }} />
  const read = (k: string, v: CellValue, type: QueryType): CellValue => { const t = texts.get(key(s, k)); return t === undefined ? v : valueFor(t, type, h.locale) }

  /** The step with what was typed made values. */
  const done = (): Step => {
    const cond = <C extends Condition>(c: C): C => {
      if (!needsValue(c)) { const { value: _v, ...rest } = c; return rest as C }
      const t = texts.get(c), text = ['contains', 'notContains', 'begins', 'notBegins', 'ends', 'notEnds'].includes(c.test)
      return { ...c, value: t === undefined ? c.value ?? null : valueFor(t, text ? 'text' : typeOf(h, c.column), h.locale) }
    }
    switch (s.op) {
      case 'filter': return { ...s, conditions: s.conditions.map(cond) }
      case 'conditional': return { ...s, rules: s.rules.map(cond), otherwise: read('otherwise', s.otherwise, 'any') }
      case 'replace': { const type = one(s.columns.map((c) => typeOf(h, c))); return { ...s, find: read('find', s.find, type), with: read('with', s.with, type) } }
      case 'replaceErrors': return { ...s, value: read('value', s.value, one(s.columns.map((c) => typeOf(h, c)))) }
      case 'split': { const { into, ...rest } = s; const same = JSON.stringify({ ...rest }) === JSON.stringify({ ...step, into: undefined }); return same && into ? s : rest }
      case 'join': { const { names: _n, ...rest } = s; return JSON.stringify(s) === JSON.stringify(step) ? s : rest }
      default: return s
    }
  }
  const ok = (): false => {
    void (async () => {
      const next = done(), bad = stepProblem(next, h.columns)
      if (bad) throw new Error(bad)
      if (next.op === 'custom') { const p = formulaProblem(next.formula, h.columns.map((c) => c.name)); if (p) throw new Error(p) }
      setBusy(true)
      await onOk(next)
    })().catch((e) => { setError(errorText(e)); setBusy(false) })
    return false
  }
  return (
    <Modal title={formTitle(step)} width={['filter', 'conditional', 'join', 'group', 'custom'].includes(s.op) ? 620 : 420} onOk={ok} okLabel={busy ? 'Working…' : 'OK'} onCancel={() => { onCancel(); return false }}>
      <Body s={s} set={set as Set1<Step>} h={h} texts={texts} box={box} />
      <Problem text={error} />
    </Modal>
  )
}
const one = (types: QueryType[]): QueryType => (types.length && types.every((t) => t === types[0]) ? types[0] : 'any')

type BodyProps = { s: Step; set: Set1<Step>; h: FormHelp; texts: Texts; box: (k: string, v: CellValue | undefined, type: QueryType, label: string) => React.JSX.Element }
function Body({ s, set, h, texts, box }: BodyProps): React.JSX.Element | null {
  const all = h.columns.map((c) => c.name)
  const cols = (l: string[], ordered?: boolean) => <Columns all={all} value={l} ordered={ordered} onChange={(columns) => set({ columns } as Partial<Step>)} />
  const how = (options: [string, string][]) => <Field label="How:"><Pick value={(s as { how: string }).how} options={options} onChange={(v) => set({ how: v } as Partial<Step>)} /></Field>
  switch (s.op) {
    case 'rows': return <>{s.how === 'keepRange' && <Field label="First row:"><Num value={s.from} onChange={(from) => set({ from })} /></Field>}<Field label="Number of rows:"><Num value={s.count} onChange={(count) => set({ count })} /></Field></>
    case 'select': case 'remove': case 'fill': return cols(s.columns)
    case 'errors': case 'distinct': return <><p className="muted small">{s.op === 'errors' ? 'Look for errors in these columns:' : 'Rows are the same when these columns are:'}</p><Columns all={all} value={s.columns ?? all} onChange={(l) => set({ columns: l.length === all.length || !l.length ? undefined : l })} /></>
    case 'reorder': return <Order list={[...s.columns, ...all.filter((n) => !s.columns.includes(n))]} set={(columns) => set({ columns })} />
    case 'rename': return <Names s={s} set={set as Set1<Of<'rename'>>} all={all} />
    case 'duplicate': return <><Field label="Column:"><Pick value={s.column} options={names(h)} onChange={(column) => set({ column })} /></Field><NewName s={s} set={set} /></>
    case 'types': return <Types s={s} set={set as Set1<Of<'types'>>} h={h} />
    case 'filter': return (
      <>
        <Conditions list={s.conditions} set={(conditions) => set({ conditions })} h={h} texts={texts} />
        <Add onClick={() => set({ conditions: [...s.conditions, { column: s.conditions.at(-1)?.column ?? all[0], test: 'equals' }] })}>Add Condition</Add>
        {s.conditions.length > 1 && <Pick label="Which rows" value={s.or ? 'or' : 'and'} options={[['and', 'Keep rows for which all conditions are met'], ['or', 'Keep rows for which any condition is met']]} onChange={(v) => set({ or: v === 'or' || undefined })} />}
      </>
    )
    case 'pick': return <Values s={s} set={set as Set1<Of<'pick'>>} h={h} />
    case 'sort': return (
      <>
        <div className="gd-rows">{s.keys.map((k, i) => (
          <div key={i} className="gd-row">
            <span className="muted">{i ? 'Then by' : 'Sort by'}</span>
            <Pick label="Column" value={k.column} options={names(h)} onChange={(column) => set({ keys: s.keys.map((x, j) => (j === i ? { ...x, column } : x)) })} />
            <Pick label="Order" value={k.desc ? 'desc' : 'asc'} options={[['asc', 'Ascending'], ['desc', 'Descending']]} onChange={(v) => set({ keys: s.keys.map((x, j) => (j === i ? { column: x.column, ...(v === 'desc' ? { desc: true } : {}) } : x)) })} />
            <Remove onClick={() => set({ keys: s.keys.filter((_, j) => j !== i) })} />
          </div>
        ))}</div>
        <Add onClick={() => set({ keys: [...s.keys, { column: all.find((n) => !s.keys.some((k) => k.column === n)) ?? all[0] }] })}>Add Level</Add>
      </>
    )
    case 'replace': return (
      <>
        <Field label="Value to find:">{box('find', s.find, one(s.columns.map((c) => typeOf(h, c))), 'Value to find')}</Field>
        <Field label="Replace with (empty: blank):">{box('with', s.with, one(s.columns.map((c) => typeOf(h, c))), 'Replace with')}</Field>
        <Check label="Match entire cell contents" checked={!!s.whole} onChange={(v) => set({ whole: v || undefined })} />
        <span className="field-label">In columns:</span>{cols(s.columns)}
      </>
    )
    case 'replaceErrors': return <><Field label="Value instead of an error (empty: blank):">{box('value', s.value, one(s.columns.map((c) => typeOf(h, c))), 'Value')}</Field><span className="field-label">In columns:</span>{cols(s.columns)}</>
    case 'text': return <>{how(TEXT_NAMES)}{(s.how === 'prefix' || s.how === 'suffix') && <Field label="Text:"><input value={s.text ?? ''} onChange={(e) => set({ text: e.target.value })} /></Field>}{cols(s.columns)}</>
    case 'number': return <>{how(NUMBER_NAMES)}{needsNumber(s.how) && <Field label={s.how.startsWith('round') ? 'Decimal places:' : 'Number:'}><Num value={s.by} onChange={(by) => set({ by })} /></Field>}{cols(s.columns)}</>
    case 'date': return <>{how(DATE_NAMES)}{cols(s.columns)}</>
    case 'extract': return (
      <>
        {how(EXTRACT_NAMES)}
        {s.how === 'range' && <Field label="Start (0 is the first character):"><Num value={s.start} onChange={(start) => set({ start })} /></Field>}
        {['first', 'last', 'range'].includes(s.how) && <Field label="Number of characters:"><Num value={s.count} onChange={(count) => set({ count })} /></Field>}
        {['before', 'after', 'between'].includes(s.how) && <Field label={s.how === 'between' ? 'Start delimiter:' : 'Delimiter:'}><input value={s.before ?? ''} onChange={(e) => set({ before: e.target.value })} /></Field>}
        {s.how === 'between' && <Field label="End delimiter:"><input value={s.after ?? ''} onChange={(e) => set({ after: e.target.value })} /></Field>}
        {cols(s.columns)}
      </>
    )
    case 'split': return <Split s={s} set={set as Set1<Of<'split'>>} h={h} />
    case 'merge': return <><p className="muted small">The columns are joined in the order you tick them in.</p>{cols(s.columns, true)}<Delimiter label="Separator:" value={s.separator} onChange={(separator) => set({ separator })} none /><NewName s={s} set={set} /></>
    case 'index': return <><NewName s={s} set={set} /><Field label="Starts at:"><Num value={s.from} onChange={(from) => set({ from })} /></Field><Field label="Increment:"><Num value={s.step} onChange={(step) => set({ step })} /></Field></>
    case 'custom': return <Custom s={s} set={set as Set1<Of<'custom'>>} h={h} />
    case 'conditional': return (
      <>
        <NewName s={s} set={set} />
        <Conditions list={s.rules} set={(rules) => set({ rules })} h={h} texts={texts} extra={(c, change) => <><span className="muted">then</span><Then value={c.then} column={c.thenColumn} h={h} onChange={(then, thenColumn) => change({ then, thenColumn })} /></>} />
        <Add onClick={() => set({ rules: [...s.rules, { column: s.rules.at(-1)?.column ?? all[0], test: 'equals', then: null }] })}>Add Rule</Add>
        <div className="gd-row"><span className="muted">Otherwise</span><Then value={s.otherwise} column={s.otherwiseColumn} h={h} onChange={(otherwise, otherwiseColumn) => set({ otherwise, otherwiseColumn })} /></div>
      </>
    )
    case 'group': return (
      <>
        <span className="field-label">Group by:</span><Columns all={all} value={s.by} ordered height={120} onChange={(by) => set({ by })} />
        <span className="field-label">New columns:</span>
        <div className="gd-rows">{s.values.map((v, i) => {
          const change = (p: Partial<typeof v>) => set({ values: s.values.map((x, j) => (j === i ? { ...x, ...p } : x)) })
          return (
            <div key={i} className="gd-row">
              <input aria-label="Name" value={v.name} onChange={(e) => change({ name: e.target.value })} />
              <Pick label="Calculation" value={v.how} options={TOTAL_NAMES} onChange={(x) => change({ how: x as typeof v.how, column: x === 'count' ? undefined : v.column ?? all[0] })} />
              {v.how === 'count' ? <span className="gd-gap" /> : <Pick label="Column" value={v.column ?? ''} options={names(h)} onChange={(column) => change({ column })} />}
              <Remove onClick={() => set({ values: s.values.filter((_, j) => j !== i) })} />
            </div>
          )
        })}</div>
        <Add onClick={() => { const column = h.columns.find((c) => ['number', 'integer', 'currency'].includes(c.type) && !s.by.includes(c.name))?.name ?? all[0]; set({ values: [...s.values, { name: freeName([...s.by, ...s.values.map((v) => v.name)], 'Total'), how: 'sum', column }] }) }}>Add Aggregation</Add>
      </>
    )
    case 'pivot': return <><Field label="The values of this column become columns:"><Pick value={s.column} options={names(h)} onChange={(column) => set({ column })} /></Field><Field label="Filled from the column:"><Pick value={s.values} options={names(h)} onChange={(values) => set({ values })} /></Field><Field label="Several values are combined with:"><Pick value={s.how} options={TOTAL_NAMES.filter(([v]) => v !== 'count').concat([['count', 'Count (All)']])} onChange={(v) => set({ how: v as typeof s.how })} /></Field></>
    case 'unpivot': return <><Pick label="Which columns" value={s.others ? 'others' : 'these'} options={[['these', 'Turn these columns into rows'], ['others', 'Turn all other columns into rows, keep these']]} onChange={(v) => set({ others: v === 'others' || undefined })} />{cols(s.columns)}<Field label="Column for the old headings:"><input value={s.attribute} onChange={(e) => set({ attribute: e.target.value })} /></Field><Field label="Column for the values:"><input value={s.value} onChange={(e) => set({ value: e.target.value })} /></Field></>
    case 'append': return <>{h.first && <Field label="First query:"><Pick value={h.first.id} options={h.queries.map((q) => [q.id, q.name])} onChange={h.first.set} /></Field>}<span className="field-label">Put the rows of these queries below:</span><Queries h={h} value={s.queries} onChange={(queries) => set({ queries })} /></>
    case 'join': return <Join s={s} set={set as Set1<Of<'join'>>} h={h} />
    default: return null
  }
}

const NewName = ({ s, set }: { s: Step; set: Set1<Step> }) => <Field label="New column name:"><input value={(s as { name: string }).name} onChange={(e) => set({ name: e.target.value } as Partial<Step>)} /></Field>

function Queries({ h, value, onChange }: { h: FormHelp; value: string[]; onChange: (v: string[]) => void }): React.JSX.Element {
  return <div className="list-box gd-checks" role="group" aria-label="Queries" style={{ height: 150 }}>
    {!h.queries.length && <p className="muted small">There is no other query to use.</p>}
    {h.queries.map((q) => <Check key={q.id} label={q.name} checked={value.includes(q.id)} onChange={(on) => onChange(on ? [...value, q.id] : value.filter((x) => x !== q.id))} />)}
  </div>
}

/** "then" of a rule: a value, or what another column has. */
function Then({ value, column, h, onChange }: { value: CellValue; column?: string; h: FormHelp; onChange: (v: CellValue, column?: string) => void }): React.JSX.Element {
  const [text, setText] = useState(() => shown(h, value, 'any'))
  return (
    <>
      <Pick label="Kind of result" value={column === undefined ? 'value' : 'column'} options={[['value', 'value'], ['column', 'column']]} onChange={(v) => onChange(v === 'value' ? valueFor(text, 'any', h.locale) : null, v === 'column' ? h.columns[0]?.name ?? '' : undefined)} />
      {column === undefined ? <input aria-label="Result" value={text} onChange={(e) => { setText(e.target.value); onChange(e.target.value === '' ? null : valueFor(e.target.value, 'any', h.locale)) }} /> : <Pick label="Result column" value={column} options={names(h)} onChange={(c) => onChange(null, c)} />}
    </>
  )
}

export function Delimiter({ label, value, onChange, none }: { label: string; value: string; onChange: (v: string) => void; none?: boolean }): React.JSX.Element {
  const known = DELIMITER_NAMES.some(([d]) => d === value) || (none && value === ''), [own, setOwn] = useState(!known)
  return (
    <div className="gd-row">
      <Field label={label}><Pick value={own ? 'custom' : value} options={[...(none ? [['', 'None'] as [string, string]] : []), ...DELIMITER_NAMES, ['custom', 'Custom']]} onChange={(v) => { setOwn(v === 'custom'); onChange(v === 'custom' ? '' : v) }} /></Field>
      {own && <Field label="Characters:"><input aria-label={`${label} characters`} value={value} onChange={(e) => onChange(e.target.value)} /></Field>}
    </div>
  )
}

function Split({ s, set, h }: { s: Of<'split'>; set: Set1<Of<'split'>>; h: FormHelp }): React.JSX.Element {
  const [at, setAt] = useState((s.positions ?? []).join(', '))
  return (
    <>
      <Field label="Column:"><Pick value={s.column} options={names(h)} onChange={(column) => set({ column })} /></Field>
      <Field label="Split:"><Pick value={s.by} options={[['delimiter', 'By a delimiter'], ['length', 'By a number of characters'], ['positions', 'At positions']]} onChange={(v) => set({ by: v as typeof s.by, ...(v === 'delimiter' ? { delimiter: s.delimiter ?? ',', at: s.at ?? 'each', length: undefined, positions: undefined } : v === 'length' ? { length: s.length ?? 3, delimiter: undefined, at: undefined, positions: undefined } : { positions: s.positions ?? [], delimiter: undefined, at: undefined, length: undefined }) })} /></Field>
      {s.by === 'delimiter' && <><Delimiter label="Delimiter:" value={s.delimiter ?? ','} onChange={(delimiter) => set({ delimiter })} /><Field label="At:"><Pick value={s.at ?? 'each'} options={[['each', 'Each delimiter'], ['first', 'The left-most delimiter'], ['last', 'The right-most delimiter']]} onChange={(v) => set({ at: v as 'each' })} /></Field></>}
      {s.by === 'length' && <Field label="Number of characters:"><Num value={s.length} onChange={(length) => set({ length })} /></Field>}
      {s.by === 'positions' && <Field label="Positions, such as 3, 8:"><input value={at} onChange={(e) => { setAt(e.target.value); set({ positions: e.target.value.split(/[,;\s]+/).filter(Boolean).map(Number) }) }} /></Field>}
      <Check label="Into rows instead of columns" checked={!!s.rows} onChange={(v) => set({ rows: v || undefined })} />
    </>
  )
}

function Custom({ s, set, h }: { s: Of<'custom'>; set: Set1<Of<'custom'>>; h: FormHelp }): React.JSX.Element {
  const bad = s.formula.trim() ? formulaProblem(s.formula, h.columns.map((c) => c.name)) : null
  const put = (n: string) => set({ formula: `${s.formula}[${n.replace(/([[\]#'@])/g, "'$1")}]` })
  return (
    <>
      <NewName s={s} set={set as Set1<Step>} />
      <div className="gd-custom">
        <Field label="Formula, with columns in square brackets:"><textarea className="dlg-textarea mono" rows={6} spellCheck={false} placeholder="=[Price]*[Quantity]" value={s.formula} onChange={(e) => set({ formula: e.target.value })} /></Field>
        <div><span className="field-label">Columns (click to add):</span><div className="list-box" style={{ height: 112 }}>{h.columns.map((c) => <button type="button" key={c.name} className="list-item gd-item" onClick={() => put(c.name)}>{c.name}</button>)}</div></div>
      </div>
      <p className={bad ? 'error-text small' : 'muted small'}>{bad ?? 'Every function of a sheet can be used, such as =ROUND([Price]*1.19,2) or =IF([City]="Rome","IT","").'}</p>
      <Field label="Type of the new column:"><Pick value={s.type ?? 'any'} options={TYPE_NAMES} onChange={(t) => set({ type: t === 'any' ? undefined : t as QueryType })} /></Field>
    </>
  )
}

function Names({ s, set, all }: { s: Of<'rename'>; set: Set1<Of<'rename'>>; all: string[] }): React.JSX.Element {
  return <div className="list-box gd-table"><table className="dlg-table"><thead><tr><th>Column</th><th>New name</th></tr></thead><tbody>
    {all.slice(0, 1000).map((n) => <tr key={n}><td className="gd-cut">{n}</td><td><input aria-label={`New name of ${n}`} value={s.names.find(([f]) => f === n)?.[1] ?? n} onChange={(e) => set({ names: [...s.names.filter(([f]) => f !== n), ...(e.target.value === n ? [] : [[n, e.target.value] as [string, string]])] })} /></td></tr>)}
  </tbody></table></div>
}
function Types({ s, set, h }: { s: Of<'types'>; set: Set1<Of<'types'>>; h: FormHelp }): React.JSX.Element {
  return (
    <>
      <div className="list-box gd-table"><table className="dlg-table"><thead><tr><th>Column</th><th>Type</th></tr></thead><tbody>
        {h.columns.slice(0, 1000).map(({ name: n }) => <tr key={n}><td className="gd-cut">{n}</td><td><Pick label={`Type of ${n}`} value={s.types.find(([c]) => c === n)?.[1] ?? ''} options={[['', 'Do not change'], ...TYPE_NAMES]} onChange={(t) => set({ types: [...s.types.filter(([c]) => c !== n), ...(t ? [[n, t as QueryType] as [string, QueryType]] : [])] })} /></td></tr>)}
      </tbody></table></div>
      <Field label="Numbers and dates are written as in:"><Pick value={s.locale ?? 'en-US'} options={LOCALES} onChange={(locale) => set({ locale: locale === 'en-US' ? undefined : locale })} /></Field>
    </>
  )
}
function Order({ list, set }: { list: string[]; set: (l: string[]) => void }): React.JSX.Element {
  const [at, setAt] = useState(0)
  const go = (d: number) => { const to = at + d; if (to < 0 || to >= list.length) return; const next = [...list]; [next[at], next[to]] = [next[to], next[at]]; setAt(to); set(next) }
  return (
    <div className="gd-row gd-top">
      <div className="list-box gd-grow" role="listbox" aria-label="Columns in order" tabIndex={0} style={{ height: 220 }} onKeyDown={(e) => { const d = e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0; if (d) { e.preventDefault(); if (e.altKey) go(d); else setAt(Math.max(0, Math.min(list.length - 1, at + d))) } }}>
        {list.map((n, i) => <div key={n} role="option" aria-selected={i === at} className={`list-item ${i === at ? 'active' : ''}`} onClick={() => setAt(i)}>{n}</div>)}
      </div>
      <div className="gd-stack"><button type="button" className="icon-btn" aria-label="Move up" title="Move up (Alt+Up)" disabled={!at} onClick={() => go(-1)}><ArrowUp size={15} /></button><button type="button" className="icon-btn" aria-label="Move down" title="Move down (Alt+Down)" disabled={at >= list.length - 1} onClick={() => go(1)}><ArrowDown size={15} /></button></div>
    </div>
  )
}

const same = (a: CellValue, b: CellValue): boolean => a === b
function Values({ s, set, h }: { s: Of<'pick'>; set: Set1<Of<'pick'>>; h: FormHelp }): React.JSX.Element {
  const [found, setFound] = useState<{ values: CellValue[]; more: boolean } | null>(null), [error, setError] = useState(''), [find, setFind] = useState('')
  useEffect(() => { let live = true; h.valuesOf(s.column).then((v) => { if (live) setFound(v) }, (e) => { if (live) setError(errorText(e)) }); return () => { live = false } }, [s.column]) // eslint-disable-line react-hooks/exhaustive-deps
  if (error) return <Problem text={error} />
  if (!found) return <p role="status">Reading the values…</p>
  const type = typeOf(h, s.column), list = [...found.values, ...s.values.filter((v) => !found.values.some((x) => same(x, v)))].sort((a, b) => (typeof a === 'number' && typeof b === 'number' ? a - b : shown(h, a, type).localeCompare(shown(h, b, type), h.locale, { numeric: true })))
  const words = (v: CellValue) => (v === null ? '(blank)' : v === '' ? '(empty text)' : shown(h, v, type)), seen = list.filter((v) => words(v).toLowerCase().includes(find.toLowerCase()))
  const on = (v: CellValue) => s.values.some((x) => same(x, v)) !== !!s.not
  // Few unticked: the step says which to leave out, so that new values of a refresh are kept.
  const change = (vs: CellValue[], tick: boolean) => { const kept = list.filter((v) => (vs.includes(v) ? tick : on(v))), left = list.filter((v) => !kept.includes(v)); set(found.more || left.length <= kept.length ? { values: left, not: true } : { values: kept, not: undefined }) }
  const every = seen.length > 0 && seen.every(on)
  return (
    <>
      <p className="muted small">Rows with these values in “{s.column}” are kept:</p>
      <input type="search" aria-label="Search values" placeholder="Search" value={find} onChange={(e) => setFind(e.target.value)} />
      <div className="list-box gd-checks" role="group" aria-label="Values" style={{ height: 240 }}>
        {seen.length > 1 && <Check label={find ? '(Select All Search Results)' : '(Select All)'} checked={every} onChange={(v) => change(seen, v)} />}
        {seen.map((v, i) => <Check key={i} label={words(v)} checked={on(v)} onChange={(t) => change([v], t)} />)}
      </div>
      {found.more && <p className="muted small">The column has more than 1,000 different values; the others are kept. Use conditions to filter by a rule.</p>}
    </>
  )
}

function Join({ s, set, h }: { s: Of<'join'>; set: Set1<Of<'join'>>; h: FormHelp }): React.JSX.Element {
  const [other, setOther] = useState<QueryColumn[]>([]), [error, setError] = useState('')
  useEffect(() => {
    if (!s.query) return
    let live = true
    setError('')
    h.columnsOf(s.query).then((c) => {
      if (!live) return
      setOther(c)
      // Columns with the same name most likely belong together.
      if (!s.left.length) { const both = h.columns.find((x) => c.some((y) => y.name.toLowerCase() === x.name.toLowerCase())); set({ left: [both?.name ?? h.columns[0]?.name ?? ''], right: [c.find((y) => y.name.toLowerCase() === both?.name.toLowerCase())?.name ?? c[0]?.name ?? ''] }) }
    }, (e) => { if (live) { setOther([]); setError(errorText(e)) } })
    return () => { live = false }
  }, [s.query]) // eslint-disable-line react-hooks/exhaustive-deps
  const theirs = other.map((c): [string, string] => [c.name, c.name]), take = s.take ?? other.map((c) => c.name).filter((n) => !s.right.includes(n))
  useEffect(() => { if (other.length && !s.take) set({ take }) }, [other]) // eslint-disable-line react-hooks/exhaustive-deps
  return (
    <>
      {h.first && <Field label="First query:"><Pick value={h.first.id} options={h.queries.map((q) => [q.id, q.name])} onChange={h.first.set} /></Field>}
      <Field label={h.first ? 'Second query:' : 'Merge with:'}><Pick value={s.query} options={h.queries.map((q) => [q.id, q.name])} onChange={(query) => set({ query, left: [], right: [], take: undefined })} /></Field>
      <Problem text={error} />
      <span className="field-label">Matching columns:</span>
      <div className="gd-rows">{s.left.map((l, i) => (
        <div key={i} className="gd-row">
          <Pick label="Column of the first query" value={l} options={names(h)} onChange={(v) => set({ left: s.left.map((x, j) => (j === i ? v : x)) })} /><span className="muted">=</span>
          <Pick label="Column of the second query" value={s.right[i] ?? ''} options={theirs} onChange={(v) => set({ right: s.right.map((x, j) => (j === i ? v : x)) })} />
          <Remove onClick={() => set({ left: s.left.filter((_, j) => j !== i), right: s.right.filter((_, j) => j !== i) })} />
        </div>
      ))}</div>
      <Add onClick={() => set({ left: [...s.left, h.columns[0]?.name ?? ''], right: [...s.right, other[0]?.name ?? ''] })}>Add Matching Columns</Add>
      <Field label="Rows to keep:"><Pick value={s.kind} options={JOIN_NAMES} onChange={(v) => set({ kind: v as typeof s.kind })} /></Field>
      {s.kind !== 'leftAnti' && <><span className="field-label">Columns to take from the second query:</span><Columns all={other.map((c) => c.name)} value={take} height={110} onChange={(l) => set({ take: l })} /></>}
    </>
  )
}
