/** Data > What-If Analysis: Data Table and Scenario Manager; Data > Consolidate. */
import { boxNumber } from '@core/commands/boxText'
import { momentText } from '@core/format'
import { shownReferences } from '@core/locale/formulaText'
import { region } from '@core/locale/region'
import { useEffect, useRef, useState } from 'react'
import * as core from '@core/commands'
import type { Scenario } from '@core/model/types'
import { formatRange } from '@core/model/address'
import { permits, protectionOf } from '@core/model/protection'
import type { Workbook } from '@core/model/workbook'
import { isOutside, pickReference, readReferences } from '../data/references'
import { Field, Modal } from '../dialogs/Modal'
import { useDoc } from '../state/doc'
import { call, Check, Choices, Problem, Radio, refText, showSheet, usePicker, useTask } from './parts'

const here = () => { const d = useDoc.getState(); return { home: d.activeSheetId, range: d.selection.ranges[d.selection.ranges.length - 1], active: d.selection.active } }
const sheetName = (id: string) => useDoc.getState().workbook.getSheet(id)?.name ?? ''

export function DataTableDialog(): React.JSX.Element {
  const [{ home, range }] = useState(here), pick = usePicker(home), task = useTask()
  const [row, setRow] = useState(''), [col, setCol] = useState('')
  const ok = () => task.go(async () => { await call('dataTableFromText', core.dataTableFromText, [home, range, row, col]); showSheet(home, range); task.close() })
  return (
    <Modal title="Data Table" width={360} modeless onOk={ok}>
      <p className="muted small">Fills <span className="mono">{formatRange(range)}</span>: the formula stands in the first row or column, next to the values to try.</p>
      <Field label="Row input cell:"><input autoFocus {...pick(row, setRow)} /></Field>
      <Field label="Column input cell:"><input {...pick(col, setCol)} /></Field>
      <p className="muted small">The values in the top row go into the row input cell, those in the left column into the column input cell. Leave one empty for a table with one variable.</p>
      <Problem text={task.error} />
    </Modal>
  )
}

// ----- scenarios ---------------------------------------------------------------------------

type View = { kind: 'list' } | { kind: 'edit'; old: Scenario | null } | { kind: 'merge' } | { kind: 'report' }

export function ScenarioDialog(): React.JSX.Element {
  const [home] = useState(() => here().home), [view, setView] = useState<View>({ kind: 'list' }), [at, setAt] = useState(0)
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  const task = useTask(), sheet = wb.getSheet(home)
  const guarded = !permits(protectionOf(sheet), 'allowEditScenarios')
  const all = (sheet?.props.scenarios ?? []).filter((s) => !(guarded && s.hidden))
  const i = Math.min(at, all.length - 1), s = all[i] as Scenario | undefined, frozen = guarded && !!s && s.locked !== false
  const back = (name?: string) => { setView({ kind: 'list' }); if (name) { const k = (useDoc.getState().workbook.getSheet(home)?.props.scenarios ?? []).findIndex((x) => x.name === name); if (k >= 0) setAt(k) } }
  if (view.kind === 'edit') return <ScenarioEdit key="edit" home={home} old={view.old} done={back} />
  if (view.kind === 'merge') return <ScenarioMerge key="merge" home={home} done={back} />
  if (view.kind === 'report') return <ScenarioReport key="report" home={home} done={back} />
  const show = () => { if (s) task.go(async () => { await call('showScenario', core.showScenario, [home, s.name]); if (useDoc.getState().activeSheetId !== home) showSheet(home) }) }
  return (
    <Modal key="list" title="Scenario Manager" width={460} modeless footer={<button className="btn primary" disabled={!s || task.busy} onClick={show}>Show</button>}>
      <div className="wi-side">
        <div>
          {all.length ? <Choices autoFocus label="Scenarios" items={all.map((x) => x.name)} at={i} onPick={setAt} onOpen={show} height={170} />
            : <div className="list-box wi-list muted" style={{ height: 170, padding: 10 }}>No scenarios on “{sheetName(home)}”. Choose Add to keep a set of input values under a name.</div>}
        </div>
        <div className="wi-buttons">
          <button className="btn" disabled={guarded} onClick={() => setView({ kind: 'edit', old: null })}>Add…</button>
          <button className="btn" disabled={!s || frozen || task.busy} onClick={() => s && task.go(() => call('deleteScenario', core.deleteScenario, [home, s.name]))}>Delete</button>
          <button className="btn" disabled={!s || frozen} onClick={() => s && setView({ kind: 'edit', old: s })}>Edit…</button>
          <button className="btn" disabled={guarded || wb.sheets.length < 2} onClick={() => setView({ kind: 'merge' })}>Merge…</button>
          <button className="btn" disabled={!all.length} onClick={() => setView({ kind: 'report' })}>Summary…</button>
        </div>
      </div>
      <dl className="wi-facts">
        <dt>Changing cells:</dt><dd className="mono">{s ? core.cellsText(s.cells) : '–'}</dd>
        <dt>Comment:</dt><dd>{s?.comment || '–'}</dd>
      </dl>
      {guarded && <p className="muted small">The sheet is protected: locked scenarios can be shown, but not changed.</p>}
      <Problem text={task.error} />
    </Modal>
  )
}

function ScenarioEdit({ home, old, done }: { home: string; old: Scenario | null; done: (name?: string) => void }): React.JSX.Element {
  const pick = usePicker(home), task = useTask()
  const [name, setName] = useState(old?.name ?? ''), [comment, setComment] = useState(old?.comment ?? (old ? '' : `Created on ${momentText(new Date(), false)}`))
  const [cells, setCells] = useState(old ? shownReferences(core.cellsText(old.cells, true)) : () => here().range ? useDoc.getState().selection.ranges.map((r) => refText(r, home, home)).join(region().list) : '')
  const [locked, setLocked] = useState(old?.locked !== false), [hidden, setHidden] = useState(!!old?.hidden)
  const [fields, setFields] = useState<core.ScenarioField[]>([]), [values, setValues] = useState<Record<string, string>>({}), [problem, setProblem] = useState('')
  useEffect(() => {
    let live = true
    const t = window.setTimeout(() => {
      call('scenarioFields', core.scenarioFields, [home, cells], true).then((f) => {
        if (!live) return
        setProblem('')
        setFields(f)
        // The scenario's own values first, then what the cells hold.
        setValues((v) => Object.fromEntries(f.map((x) => {
          const own = old?.cells.find((c) => refText({ start: c, end: c }, home, home) === x.cell)?.value
          return [x.cell, v[x.cell] ?? (own === undefined ? x.value : own === null ? '' : typeof own === 'object' ? own.code : typeof own === 'boolean' ? String(own).toUpperCase() : typeof own === 'number' ? boxNumber(own) : own)]
        })))
      }, (e: unknown) => { if (live) { setFields([]); setProblem(cells.trim() ? (e instanceof Error ? e.message : String(e)) : '') } })
    }, 150)
    return () => { live = false; window.clearTimeout(t) }
  }, [cells, home])
  const ok = () => task.go(async () => {
    if (!name.trim()) throw new Error('Type a name for the scenario.')
    if (problem) throw new Error(problem)
    await call('saveScenario', core.saveScenario, [home, old?.name ?? null, { name, cells, values: fields.map((f) => values[f.cell] ?? ''), comment, locked, hidden }])
    done(name.trim())
  })
  return (
    <Modal title={old ? 'Edit Scenario' : 'Add Scenario'} width={430} modeless onOk={ok} onCancel={() => { done(); return false }}>
      <Field label="Scenario name:"><input autoFocus value={name} maxLength={255} onChange={(e) => setName(e.target.value)} /></Field>
      <Field label="Changing cells:"><input {...pick(cells, setCells, true)} /></Field>
      <div className="wi-values">
        {fields.length > 0 && (
          <table className="dlg-table" aria-label="Values of the changing cells">
            <thead><tr><th>Cell</th><th>Value in this scenario</th></tr></thead>
            <tbody>{fields.map((f) => <tr key={f.cell}><td><span className={f.name ? '' : 'mono'}>{f.name ?? f.cell}</span></td><td className="row"><input aria-label={`Value of ${f.name ?? f.cell}`} value={values[f.cell] ?? ''} onChange={(e) => setValues({ ...values, [f.cell]: e.target.value })} /></td></tr>)}</tbody>
          </table>
        )}
      </div>
      <Field label="Comment:"><textarea className="dlg-textarea" rows={2} value={comment} onChange={(e) => setComment(e.target.value)} /></Field>
      <fieldset className="box">
        <legend>When the sheet is protected</legend>
        <Check label="Prevent changes" checked={locked} onChange={setLocked} />
        <Check label="Hide" checked={hidden} onChange={setHidden} />
      </fieldset>
      <Problem text={task.error || problem} />
    </Modal>
  )
}

function ScenarioMerge({ home, done }: { home: string; done: () => void }): React.JSX.Element {
  const task = useTask(), [at, setAt] = useState(0), sheets = useDoc.getState().workbook.sheets.filter((s) => s.id !== home)
  const count = sheets[at]?.props.scenarios?.length ?? 0
  const ok = () => task.go(async () => { await call('mergeScenarios', core.mergeScenarios, [home, sheets[at].id]); done() })
  return (
    <Modal title="Merge Scenarios" width={360} modeless onOk={ok} onCancel={() => { done(); return false }}>
      <span className="field-label">Copy the scenarios of sheet:</span>
      <Choices label="Sheets" items={sheets.map((s) => s.name)} at={at} onPick={setAt} />
      <p className="muted small">{count === 0 ? 'There are no scenarios on this sheet.' : `There ${count === 1 ? 'is 1 scenario' : `are ${count} scenarios`} on this sheet.`}</p>
      <Problem text={task.error} />
    </Modal>
  )
}

function ScenarioReport({ home, done }: { home: string; done: () => void }): React.JSX.Element {
  const pick = usePicker(home), task = useTask(), [kind, setKind] = useState<'summary' | 'pivot'>('summary'), [results, setResults] = useState('')
  const ok = () => task.go(async () => { const id = await call('scenarioReport', core.scenarioReport, [home, kind, results]); showSheet(id); task.close() })
  return (
    <Modal title="Scenario Summary" width={360} modeless onOk={ok} onCancel={() => { done(); return false }}>
      <Radio name="sc-kind" value={kind} onChange={setKind} options={[['summary', 'Scenario summary'], ['pivot', 'Scenario PivotTable report']]} />
      <Field label="Result cells:"><input autoFocus {...pick(results, setResults, true)} placeholder={kind === 'summary' ? 'Optional' : ''} /></Field>
      <p className="muted small">Cells with formulas that depend on the changing cells, such as a profit.</p>
      <Problem text={task.error} />
    </Modal>
  )
}

// ----- consolidate ---------------------------------------------------------------------------

/** What was entered last for a sheet is there again when the dialog opens. */
const lastConsolidate = new WeakMap<Workbook, Map<string, core.ConsolidateOptions>>()

export function ConsolidateDialog(): React.JSX.Element {
  const [{ home, active }] = useState(here), pick = usePicker(home), task = useTask()
  const past = lastConsolidate.get(useDoc.getState().workbook)?.get(home)
  const [fn, setFn] = useState(past?.fn ?? 'sum'), [ref, setRef] = useState(''), [refs, setRefs] = useState<string[]>(past?.refs ?? []), [at, setAt] = useState(0)
  const [top, setTop] = useState(past?.topLabels ?? false), [left, setLeft] = useState(past?.leftLabels ?? false), [link, setLink] = useState(past?.link ?? false)
  const bad = (text: string) => !core.parsePlaces(useDoc.getState().workbook, home, text) && !isOutside(text)
  const [browsing, setBrowsing] = useState(false)
  // Like Excel, the path goes into the box and the cells are typed after it.
  const browse = () => task.go(async () => {
    setBrowsing(true)
    try { const p = await pickReference(); if (p) { setRef(p); setTimeout(() => { const box = refBox.current; box?.focus(); box?.setSelectionRange(p.length, p.length) }, 0) } } finally { setBrowsing(false) }
  })
  const refBox = useRef<HTMLInputElement>(null)
  const add = () => {
    if (!ref.trim()) return
    if (bad(ref)) return task.setError(`“${ref.trim()}” is not a valid reference.`)
    task.setError('')
    if (!refs.includes(ref.trim())) { setRefs([...refs, ref.trim()]); setAt(refs.length) }
    setRef('')
  }
  const ok = () => task.go(async () => {
    const list = ref.trim() && !refs.includes(ref.trim()) ? [...refs, ref.trim()] : refs
    const o: core.ConsolidateOptions = { fn, refs: list, topLabels: top, leftLabels: left, link }
    const wb = useDoc.getState().workbook, books = await readReferences(wb, list)
    const out = await call('consolidate', core.consolidate, [home, active, books.length ? { ...o, books } : o])
    lastConsolidate.set(wb, (lastConsolidate.get(wb) ?? new Map<string, core.ConsolidateOptions>()).set(home, o))
    showSheet(home, out)
    task.close()
  })
  return (
    <Modal title="Consolidate" width={480} modeless onOk={ok}>
      <Field label="Function:"><select value={fn} onChange={(e) => setFn(e.target.value)}>{core.SUBTOTAL_FUNCTIONS.map((f) => <option key={f.id} value={f.id}>{f.label}</option>)}</select></Field>
      <div className="wi-side">
        <Field label="Reference:"><input ref={refBox} autoFocus {...pick(ref, setRef)} onKeyDown={(e) => { if (e.key === 'Enter' && ref.trim()) { e.preventDefault(); e.stopPropagation(); add() } }} /></Field>
        <div className="wi-buttons" style={{ paddingTop: 18 }}><button className="btn" disabled={browsing || !window.api?.data} onClick={browse} title="Take data from another workbook">Browse…</button><button className="btn" disabled={!ref.trim()} onClick={add}>Add</button></div>
        <div>
          <span className="field-label">All references:</span>
          <Choices label="All references" items={refs} at={Math.min(at, refs.length - 1)} onPick={setAt} height={96} />
        </div>
        <div className="wi-buttons" style={{ paddingTop: 18 }}><button className="btn" disabled={!refs.length} onClick={() => { setRefs(refs.filter((_, i) => i !== Math.min(at, refs.length - 1))); setAt(Math.max(0, at - 1)) }}>Delete</button></div>
      </div>
      <fieldset className="box">
        <legend>Use labels in</legend>
        <div className="row gap"><Check label="Top row" checked={top} onChange={setTop} /><Check label="Left column" checked={left} onChange={setLeft} /></div>
      </fieldset>
      <Check label="Create links to source data" checked={link} onChange={setLink} title="Formulas in an outline instead of values; the result must be on another sheet than the sources" />
      <p className="muted small">The result starts in {refText({ start: active, end: active }, home, home)} of “{sheetName(home)}”.</p>
      <Problem text={task.error} />
    </Modal>
  )
}
