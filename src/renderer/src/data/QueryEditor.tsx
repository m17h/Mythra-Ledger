/** The query editor: the result so far, and the steps that lead to it. */
import { useEffect, useMemo, useRef, useState } from 'react'
import { ArrowDown, ArrowUp, ChevronDown, RefreshCw, Settings, TriangleAlert, X } from 'lucide-react'
import * as core from '@core/commands'
import { freeName, QueryError, type QueryType, type Step } from '@core/query'
import { stepLabel } from '@core/query/m'
import { Modal } from '../dialogs/Modal'
import { errorText } from '../audit/parts'
import { openMenu } from '../menus/menus'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem } from '../state/ui'
import { Problem, useTask } from '../whatif/parts'
import { may } from './access'
import { closeView, currentSession, finishDraft, finishTo, problemText, saveDraft, stopSession, usable, withDraft, type Draft } from './getData'
import { askAccess, failure, queriesOf } from './queries'
import { Cancelled, outsideOf } from './queryRun'
import type { Preview } from './queryServe'
import { QueryGrid } from './QueryGrid'
import { SourceForm } from './SourceForm'
import { StepForm, type FormHelp } from './StepForm'
import { DATE_NAMES, EXTRACT_NAMES, hasForm, joined, moved, needsNumber, NUMBER_NAMES, TEXT_NAMES, TYPE_NAMES } from './stepText'

const SHOWN = 1000
const EMPTY: Preview = { columns: [], rows: [], total: 0, errors: 0 }
/** Which form is open: the source, a step there is (with the columns it starts from), or a new one. */
type Form = { what: 'source' } | { what: 'step'; at: number; step: Step; before: Preview['columns'] } | { what: 'new'; step: Step }
const sep: MenuItem = { separator: true }

export function QueryEditor({ draft, ask }: { draft: Draft; ask?: 'append' | 'join' }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), [d, setD] = useState(draft)
  /** The step whose result is shown; -1: the source. */
  const [at, setAt] = useState(draft.steps.length - 1)
  const [view, setView] = useState(EMPTY), [busy, setBusy] = useState(false), [slow, setSlow] = useState(false)
  const [problem, setProblem] = useState<{ text: string; step?: number } | null>(null)
  const [chosen, setChosen] = useState<string[]>([]), [form, setForm] = useState<Form | null>(null)
  const task = useTask(), [round, setRound] = useState(0), touched = useRef(false)
  const need = outsideOf(withDraft(wb, d), [d.id]).filter((s) => !may(wb, s))
  const locale = useMemo(() => { for (const s of d.steps) if (s.op === 'types' && s.locale) return s.locale; return undefined }, [d.steps])
  const names = view.columns.map((c) => c.name), picked = chosen.filter((n) => names.includes(n))

  // Only the newest request is shown; what was asked for before is let go.
  const wanted = useRef(0)
  useEffect(() => {
    const n = ++wanted.current
    if (need.length) { setView(EMPTY); setProblem({ text: 'This query may not read its data yet.' }); return }
    setBusy(true)
    const timer = setTimeout(() => { if (wanted.current === n) setSlow(true) }, 400)
    const queries = withDraft(wb, d)
    currentSession().run(queries, d.id, { upto: at + 1, limit: SHOWN }).then((r) => { if (wanted.current === n) { setView(r); setProblem(null) } }, (e) => {
      if (wanted.current !== n) return
      setProblem(e instanceof Cancelled ? { text: 'The preview was stopped.' } : { text: failure(queries, d.id, e), step: e instanceof QueryError && (e.query ?? d.id) === d.id ? e.step : undefined })
    }).finally(() => { clearTimeout(timer); if (wanted.current === n) { setBusy(false); setSlow(false) } })
    return () => clearTimeout(timer)
  }, [d.source, d.steps, at, round, need.length]) // eslint-disable-line react-hooks/exhaustive-deps

  const change = (patch: Partial<Draft>) => { touched.current = true; setD((x) => ({ ...x, ...patch })) }
  /** Put a step behind the one shown (or into it, when it is of the same kind). */
  const add = (s: Step) => {
    const last = at >= 0 ? d.steps[at] : undefined, one = joined(last, s)
    const steps = one ? d.steps.map((x, i) => (i === at ? one : x)) : [...d.steps.slice(0, at + 1), s, ...d.steps.slice(at + 1)]
    change({ steps: one && ((one.op === 'rename' && !one.names.length)) ? d.steps.filter((_, i) => i !== at) : steps })
    if (!one) setAt(at + 1)
    if (s.op === 'rename') setChosen((c) => c.map((n) => s.names.find(([f]) => f === n)?.[1] ?? n))
  }
  const ready = !busy && !problem && names.length > 0
  const begin = (step: Step) => setForm({ what: 'new', step })
  const drop = (i: number, all = false) => { change({ steps: d.steps.filter((_, k) => (all ? k < i : k !== i)) }); setAt(Math.min(all ? i - 1 : at >= i ? at - 1 : at, d.steps.length - 2)); }
  const move = (i: number, by: number) => { const steps = [...d.steps], to = i + by; if (to < 0 || to >= steps.length) return; [steps[i], steps[to]] = [steps[to], steps[i]]; change({ steps }); setAt(to) }
  const settings = (i: number) => {
    if (i < 0) return setForm({ what: 'source' })
    if (!hasForm(d.steps[i])) return
    task.go(async () => { const r = await currentSession().run(withDraft(wb, d), d.id, { upto: i, limit: 0 }); setAt(i); setForm({ what: 'step', at: i, step: d.steps[i], before: r.columns }) })
  }
  // A new query made of others starts with the form that names them.
  const asked = useRef(false)
  useEffect(() => {
    if (!ask || asked.current || !ready) return
    asked.current = true
    begin(ask === 'append' ? { op: 'append', queries: [] } : blankJoin())
  }, [ready]) // eslint-disable-line react-hooks/exhaustive-deps
  const others = usable(wb).filter((q) => q.id !== d.id && !uses(wb, q.id, d.id))
  const blankJoin = (): Step => ({ op: 'join', query: (others.find((q) => d.source.kind !== 'query' || q.id !== d.source.id) ?? others[0])?.id ?? '', left: [], right: [], kind: 'left' })

  const help = (columns: Preview['columns'], upto: number): FormHelp => ({
    columns, locale, queries: others,
    columnsOf: async (id) => { if (!await askAccess(wb, outsideOf(queriesOf(wb), [id]), 'This query')) throw new Error('What this query reads was not allowed.'); return (await currentSession().run(queriesOf(wb), id, { limit: 0 })).columns },
    valuesOf: (column) => currentSession().values(withDraft(wb, d), d.id, upto, column),
    ...(ask && d.isNew && !d.steps.length && d.source.kind === 'query' ? { first: { id: d.source.id, set: (id: string) => change({ source: { kind: 'query', id } }) } } : {})
  })
  const keep = async (s: Step) => {
    if (s.op === 'append' && !await askAccess(wb, outsideOf(queriesOf(wb), s.queries), 'What you append')) throw new Error('What these queries read was not allowed.')
    const upto = form?.what === 'step' ? form.at : at + 1
    const step = s.op === 'split' || s.op === 'join' ? await currentSession().complete(withDraft(wb, d), d.id, upto, s) : s
    if (form?.what === 'step') change({ steps: d.steps.map((x, i) => (i === form.at ? { ...step, ...(x.label && x.op === step.op ? { label: x.label } : {}) } : x)) })
    else add(step)
    setForm(null)
  }

  // ----- menus -----
  const M = (label: string, action: () => void, disabled = false): MenuItem => ({ label, action, disabled: disabled || !ready })
  const some = picked.length ? picked : [], none = !some.length, first = some[0] ?? names[0] ?? ''
  const types = (cols: string[]): MenuItem[] => TYPE_NAMES.map(([t, label]) => ({ label, checked: cols.length > 0 && cols.every((n) => view.columns.find((c) => c.name === n)?.type === t), disabled: !ready || !cols.length, action: () => add({ op: 'types', types: cols.map((n): [string, QueryType] => [n, t]), ...(locale ? { locale } : {}) }) }))
  const typed = (): MenuItem[] => [...types(some), sep, M('Using Locale, Several Columns…', () => begin({ op: 'types', types: some.map((n): [string, QueryType] => [n, view.columns.find((c) => c.name === n)!.type]), ...(locale ? { locale } : {}) }))]
  const moves = (): MenuItem[] => ([['Left', 'left'], ['Right', 'right'], ['To Beginning', 'start'], ['To End', 'end']] as const).map(([label, to]) => M(label, () => add({ op: 'reorder', columns: moved(names, some, to) }), none))
  const fill = (): MenuItem[] => [M('Down', () => add({ op: 'fill', columns: some }), none), M('Up', () => add({ op: 'fill', columns: some, up: true }), none)]
  const split = (): MenuItem[] => [M('By Delimiter…', () => begin({ op: 'split', column: first, by: 'delimiter', delimiter: ',', at: 'each' })), M('By Number of Characters…', () => begin({ op: 'split', column: first, by: 'length', length: 3 })), M('By Positions…', () => begin({ op: 'split', column: first, by: 'positions', positions: [] }))]
  const text = (): MenuItem[] => TEXT_NAMES.map(([how, label]) => (how === 'prefix' || how === 'suffix' ? M(`${label}…`, () => begin({ op: 'text', columns: some, how, text: '' }), none) : M(label, () => add({ op: 'text', columns: some, how }), none)))
  const number = (): MenuItem[] => NUMBER_NAMES.map(([how, label]) => (needsNumber(how) ? M(`${label}…`, () => begin({ op: 'number', columns: some, how, by: how.startsWith('round') ? 0 : NaN }), none) : M(label, () => add({ op: 'number', columns: some, how }), none)))
  const date = (): MenuItem[] => DATE_NAMES.map(([how, label]) => M(label, () => add({ op: 'date', columns: some, how }), none))
  const extract = (): MenuItem[] => EXTRACT_NAMES.map(([how, label]) => M(`${label}…`, () => begin({ op: 'extract', columns: some, how, count: 1, start: 0 }), none))
  const unpivot = (): MenuItem[] => [M('Unpivot Columns', () => add({ op: 'unpivot', columns: some, attribute: freeName(names, 'Attribute'), value: freeName(names, 'Value') }), none), M('Unpivot Other Columns', () => add({ op: 'unpivot', columns: some, others: true, attribute: freeName(names, 'Attribute'), value: freeName(names, 'Value') }), none)]
  const replace = () => begin({ op: 'replace', columns: some, find: null, with: null })
  const newName = (n: string) => freeName(names, n)
  const columnItems = (): MenuItem[] => [
    M('Choose Columns…', () => begin({ op: 'select', columns: some.length ? some : names })), M('Remove Columns', () => add({ op: 'remove', columns: some }), none || some.length === names.length), M('Remove Other Columns', () => add({ op: 'select', columns: names.filter((n) => some.includes(n)) }), none), sep,
    M('Rename…', () => begin({ op: 'rename', names: [] })), M('Duplicate Column', () => add({ op: 'duplicate', column: first, name: newName(`${first} - Copy`) }), none), { label: 'Move', submenu: moves(), disabled: !ready || none }, M('Reorder Columns…', () => begin({ op: 'reorder', columns: names }))
  ]
  const rowItems = (): MenuItem[] => [
    M('Keep Top Rows…', () => begin({ op: 'rows', how: 'keep', count: 100 })), M('Keep Bottom Rows…', () => begin({ op: 'rows', how: 'keepLast', count: 100 })), M('Keep Range of Rows…', () => begin({ op: 'rows', how: 'keepRange', from: 1, count: 100 })), M('Keep Duplicates', () => add({ op: 'distinct', keepDuplicates: true, ...(none ? {} : { columns: some }) })), M('Keep Errors', () => add({ op: 'errors', how: 'keep', ...(none ? {} : { columns: some }) })), sep,
    M('Remove Top Rows…', () => begin({ op: 'rows', how: 'skip', count: 1 })), M('Remove Bottom Rows…', () => begin({ op: 'rows', how: 'skipLast', count: 1 })), M('Remove Duplicates', () => add({ op: 'distinct', ...(none ? {} : { columns: some }) })), M('Remove Blank Rows', () => add({ op: 'removeBlank' })), M('Remove Errors', () => add({ op: 'errors', how: 'remove', ...(none ? {} : { columns: some }) })), sep,
    M('Filter…', () => begin({ op: 'filter', conditions: [{ column: first, test: 'equals' }] })), M('Sort…', () => begin({ op: 'sort', keys: [{ column: first }] })), M('Reverse Rows', () => add({ op: 'reverse' }))
  ]
  const transformItems = (): MenuItem[] => [
    M('Use First Row as Headers', () => add({ op: 'headers' })), M('Use Headers as First Row', () => add({ op: 'demote' })), { label: 'Data Type', submenu: typed(), disabled: !ready }, sep,
    M('Replace Values…', replace, none), M('Replace Errors…', () => begin({ op: 'replaceErrors', columns: some, value: null }), none), { label: 'Fill', submenu: fill(), disabled: !ready || none }, { label: 'Format', submenu: text(), disabled: !ready || none }, { label: 'Extract', submenu: extract(), disabled: !ready || none }, { label: 'Number', submenu: number(), disabled: !ready || none }, { label: 'Date & Time', submenu: date(), disabled: !ready || none }, sep,
    { label: 'Split Column', submenu: split(), disabled: !ready }, M('Merge Columns…', () => begin({ op: 'merge', columns: some, separator: '', name: 'Merged' }), some.length < 2), sep,
    M('Group By…', () => begin({ op: 'group', by: some, values: [{ name: 'Count', how: 'count' }] })), M('Pivot Column…', () => begin({ op: 'pivot', column: first, values: names.find((n) => n !== first && ['number', 'integer', 'currency'].includes(view.columns.find((c) => c.name === n)!.type)) ?? names.find((n) => n !== first) ?? first, how: 'sum' }), names.length < 2), ...unpivot(), M('Transpose', () => add({ op: 'transpose' }))
  ]
  const addItems = (): MenuItem[] => [
    M('Custom Column…', () => begin({ op: 'custom', name: newName('Custom'), formula: '' })), M('Conditional Column…', () => begin({ op: 'conditional', name: newName('Custom'), rules: [{ column: first, test: 'equals', then: null }], otherwise: null })), sep,
    M('Index Column, From 0', () => add({ op: 'index', name: newName('Index'), from: 0, step: 1 })), M('Index Column, From 1', () => add({ op: 'index', name: newName('Index'), from: 1, step: 1 })), M('Index Column, Custom…', () => begin({ op: 'index', name: newName('Index'), from: 1, step: 1 })), sep,
    M('Duplicate Column', () => add({ op: 'duplicate', column: first, name: newName(`${first} - Copy`) }), none)
  ]
  const combineItems = (): MenuItem[] => [M('Append Queries…', () => begin({ op: 'append', queries: [] }), !others.length), M('Merge Queries…', () => begin(blankJoin()), !others.length)]
  const under = (el: HTMLElement, items: MenuItem[]) => { const r = el.getBoundingClientRect(); openMenu(r.left, r.bottom + 2, items, el) }
  const filterItems = (n: string): MenuItem[] => {
    const type = view.columns.find((c) => c.name === n)?.type ?? 'any'
    const word = type === 'text' ? 'Text' : ['date', 'datetime', 'time'].includes(type) ? 'Date' : ['number', 'integer', 'currency', 'percent'].includes(type) ? 'Number' : 'Value'
    return [M('Sort Ascending', () => add({ op: 'sort', keys: [{ column: n }] })), M('Sort Descending', () => add({ op: 'sort', keys: [{ column: n, desc: true }] })), sep, M('Remove Empty', () => add({ op: 'filter', conditions: [{ column: n, test: 'notBlank' }] })), M(`${word} Filters…`, () => begin({ op: 'filter', conditions: [{ column: n, test: 'equals' }] })), M('Choose Values…', () => begin({ op: 'pick', column: n, values: [], not: true }))]
  }
  const rename = (n: string) => { if (ready) setNaming({ from: n, to: n }) }
  const [naming, setNaming] = useState<{ from: string; to: string } | null>(null)

  // ----- closing -----
  const cancel = () => {
    if (!touched.current && !(d.isNew && d.steps.length)) return closeView()
    void useUi.getState().showMessage('Query Editor', d.isNew ? 'Discard this query?' : 'Discard the changes to this query?', ['Discard', 'Keep Editing']).then((b) => { if (b === 'Discard') closeView() })
  }
  const bad = core.validateQueryName(wb, d.name, d.isNew ? undefined : d.id)
  const finish = (go: () => Promise<unknown>) => task.go(async () => { if (bad) throw new Error(bad); try { await go() } catch (e) { const t = problemText(e); if (t) throw new Error(t); setRound((r) => r + 1) } })
  const has = !d.isNew && !!queriesOf(wb).find((q) => q.id === d.id && core.queryTable(wb, q)), only = !d.isNew && !has
  const bar = (label: string, items: () => MenuItem[]) => <button type="button" className="btn gd-menu" aria-haspopup="menu" disabled={!ready} onClick={(e) => under(e.currentTarget, items())}>{label} <ChevronDown size={11} /></button>

  return (
    <Modal title={`Query Editor – ${d.name}`} width={1180} onCancel={() => { cancel(); return false }} cancelLabel="Cancel" footer={
      <>
        <span className="left muted small gd-state" role="status">{task.busy ? 'Working…' : busy ? 'Calculating…' : names.length ? `${names.length.toLocaleString('en-US')} ${names.length === 1 ? 'column' : 'columns'}, ${view.total.toLocaleString('en-US')} ${view.total === 1 ? 'row' : 'rows'}${view.total > view.rows.length ? ` (the first ${view.rows.length.toLocaleString('en-US')} are shown)` : ''}${view.errors ? `, ${view.errors.toLocaleString('en-US')} with errors` : ''}` : ''}{(slow || task.busy) && <button type="button" className="link-btn" onClick={() => stopSession()}>Stop</button>}</span>
        <button type="button" className="btn" disabled={task.busy || only} title={only ? 'This query is not loaded to a sheet. Use Close & Keep, or Load To in the Queries pane.' : undefined} onClick={() => finish(() => finishTo(d))} hidden={has}>Close &amp; Load To…</button>
        <button type="button" className="btn primary" disabled={task.busy} onClick={() => finish(() => (only ? saveDraft(wb, d).then(closeView) : finishDraft(d, {})))}>{only ? 'Close & Keep' : 'Close & Load'}</button>
      </>
    }>
      <div className="gd-editor">
        <div className="gd-bar" role="toolbar" aria-label="Steps to add">
          {bar('Columns', columnItems)}{bar('Rows', rowItems)}{bar('Transform', transformItems)}{bar('Add Column', addItems)}{bar('Combine', combineItems)}
          <span className="gd-gap" />
          <button type="button" className="btn gd-menu" disabled={busy} title="Read the source again" onClick={() => { currentSession().forget(); setRound((r) => r + 1) }}><RefreshCw size={13} /> Refresh Preview</button>
        </div>
        <div className="gd-main">
          {problem && <div className="gd-problem" role="alert"><TriangleAlert size={15} /> <span>{problem.text}</span>
            {need.length > 0 ? <button type="button" className="btn" onClick={() => void askAccess(wb, need, `The query “${d.name}”`).then(() => setRound((r) => r + 1))}>Allow Access…</button>
              : problem.step !== undefined && problem.step !== at ? <button type="button" className="btn" onClick={() => setAt(problem.step!)}>Go to the Step</button> : <button type="button" className="btn" onClick={() => setRound((r) => r + 1)}>Try Again</button>}</div>}
          {naming && <form className="gd-problem gd-naming" onSubmit={(e) => { e.preventDefault() }}><label>New name of “{naming.from}”: <input autoFocus value={naming.to} onFocus={(e) => e.currentTarget.select()} onChange={(e) => setNaming({ ...naming, to: e.target.value })} onKeyDown={(e) => { if (e.key !== 'Enter' && e.key !== 'Escape') return; e.preventDefault(); e.stopPropagation(); const to = naming.to.trim(); if (e.key === 'Enter' && to && to !== naming.from) { if (names.includes(to)) return task.setError(`There is already a column named “${to}”.`); add({ op: 'rename', names: [[naming.from, to]] }) } task.setError(''); setNaming(null) }} /></label><button type="button" className="icon-btn" aria-label="Cancel" onClick={() => setNaming(null)}><X size={14} /></button></form>}
          <div className={busy ? 'gd-view busy' : 'gd-view'}>
            <QueryGrid columns={view.columns} rows={view.rows} locale={locale} use={{
              chosen: picked, onChoose: setChosen, onRename: rename,
              typeMenu: (n, el) => { const cols = picked.includes(n) ? picked : [n]; setChosen(cols); under(el, types(cols)) },
              filterMenu: (n, el) => under(el, filterItems(n)),
              columnMenu: (n, x, y) => {
                const l = picked.includes(n) ? picked : [n]
                openMenu(x, y, [M('Remove', () => add({ op: 'remove', columns: l }), l.length === names.length), M('Remove Other Columns', () => add({ op: 'select', columns: names.filter((c) => l.includes(c)) })), M('Duplicate Column', () => add({ op: 'duplicate', column: n, name: newName(`${n} - Copy`) })), M('Rename…', () => rename(n)), sep,
                  { label: 'Change Type', submenu: types(l), disabled: !ready }, M('Replace Values…', () => begin({ op: 'replace', columns: l, find: null, with: null })), M('Replace Errors…', () => begin({ op: 'replaceErrors', columns: l, value: null })), M('Remove Duplicates', () => add({ op: 'distinct', columns: l })), M('Remove Errors', () => add({ op: 'errors', how: 'remove', columns: l })), sep,
                  M('Split Column by Delimiter…', () => begin({ op: 'split', column: n, by: 'delimiter', delimiter: ',', at: 'each' })), M('Merge Columns…', () => begin({ op: 'merge', columns: l, separator: '', name: 'Merged' }), l.length < 2), M('Fill Down', () => add({ op: 'fill', columns: l })), M('Fill Up', () => add({ op: 'fill', columns: l, up: true })), sep,
                  M('Group By…', () => begin({ op: 'group', by: l, values: [{ name: 'Count', how: 'count' }] })), M('Unpivot Columns', () => add({ op: 'unpivot', columns: l, attribute: newName('Attribute'), value: newName('Value') })), M('Unpivot Other Columns', () => add({ op: 'unpivot', columns: l, others: true, attribute: newName('Attribute'), value: newName('Value') }))])
              }
            }} />
          </div>
        </div>
        <div className="gd-side">
          <label className="field"><span className="field-label">Name</span><input value={d.name} aria-invalid={!!bad} onChange={(e) => change({ name: e.target.value })} /></label>
          {bad && <span className="error-text small">{bad}</span>}
          <span className="field-label">Applied steps</span>
          <div className="list-box gd-steps" role="listbox" aria-label="Applied steps" tabIndex={0} onKeyDown={(e) => {
            if (e.target !== e.currentTarget) return
            const by = e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0
            if (by) { e.preventDefault(); if (e.altKey) move(at, by); else setAt(Math.max(-1, Math.min(d.steps.length - 1, at + by))) }
            else if (e.key === 'Delete' && at >= 0) { e.preventDefault(); drop(at) }
            else if (e.key === 'F2') { e.preventDefault(); settings(at) }
          }}>
            {[null, ...d.steps].map((s, k) => {
              const i = k - 1, name = s ? stepLabel(s) : 'Source'
              return (
                <div key={k} role="option" aria-selected={i === at} className={`list-item gd-step ${i === at ? 'active' : ''} ${problem?.step === i ? 'bad' : ''}`} onClick={() => setAt(i)} onDoubleClick={() => settings(i)}
                  onContextMenu={(e) => { e.preventDefault(); setAt(i); openMenu(e.clientX, e.clientY, [{ label: 'Edit Settings…', action: () => settings(i), disabled: !!s && !hasForm(s) }, { label: 'Delete', action: () => drop(i), disabled: !s }, { label: 'Delete Until End', action: () => drop(i, true), disabled: !s }, sep, { label: 'Move Up', action: () => move(i, -1), disabled: i <= 0 }, { label: 'Move Down', action: () => move(i, 1), disabled: !s || i === d.steps.length - 1 }]) }}>
                  {s ? <button type="button" className="gd-x" aria-label={`Delete ${name}`} title="Delete the step" onClick={(e) => { e.stopPropagation(); drop(i) }}><X size={12} /></button> : <span className="gd-x" />}
                  <span className="gd-cut">{name}</span>
                  {(!s || hasForm(s)) && <button type="button" className="gd-x" aria-label={`Settings of ${name}`} title="Change the settings" onClick={(e) => { e.stopPropagation(); settings(i) }}><Settings size={13} /></button>}
                </div>
              )
            })}
          </div>
          <div className="gd-row"><button type="button" className="icon-btn" aria-label="Move step up" title="Move step up (Alt+Up)" disabled={at <= 0} onClick={() => move(at, -1)}><ArrowUp size={15} /></button><button type="button" className="icon-btn" aria-label="Move step down" title="Move step down (Alt+Down)" disabled={at < 0 || at >= d.steps.length - 1} onClick={() => move(at, 1)}><ArrowDown size={15} /></button><span className="muted small">New steps come after the selected one.</span></div>
        </div>
      </div>
      <Problem text={task.error} />
      {form?.what === 'source' && <SourceForm source={d.source} queries={others} onCancel={() => setForm(null)} onOk={(source) => { change({ source }); setForm(null); setRound((r) => r + 1) }} />}
      {form && form.what !== 'source' && <StepForm step={form.step} help={form.what === 'step' ? help(form.before, form.at) : help(view.columns, at + 1)} onCancel={() => setForm(null)} onOk={(s) => keep(s).catch((e) => { throw new Error(errorText(e)) })} />}
    </Modal>
  )
}

/** Does this query take data from `target`, directly or through others? */
function uses(wb: Parameters<typeof queriesOf>[0], id: string, target: string, seen = new Set<string>()): boolean {
  if (id === target) return true
  if (seen.has(id)) return false
  seen.add(id)
  const q = queriesOf(wb).find((x) => x.id === id)
  if (!q) return false
  const from = [...(q.source.kind === 'query' ? [q.source.id] : []), ...q.steps.flatMap((s) => (s.op === 'append' ? s.queries : s.op === 'join' ? [s.query] : []))]
  return from.some((x) => uses(wb, x, target, seen))
}
