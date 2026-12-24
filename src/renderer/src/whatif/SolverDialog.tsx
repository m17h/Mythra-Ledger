/** Data > Solver: the parameters, the running solver with a Stop button, and what to do with the answer. */
import { foreignSigns } from '@core/locale/formulaText'
import { countText } from '@core/format'
import { boxNumber, shownValue, storedValue, typedNumber } from '@core/commands/boxText'
import { useEffect, useRef, useState } from 'react'
import * as core from '@core/commands'
import { parseNumber } from '@core/engine'
import { formatRange } from '@core/model/address'
import { Field, Modal } from '../dialogs/Modal'
import { previewText } from '../analysis/logic'
import { errorText } from '../audit/parts'
import { useDoc } from '../state/doc'
import { call, Check, Choices, Problem, Radio, refText, showSheet, usePicker, useTask } from './parts'

type Phase = { kind: 'form' } | { kind: 'run'; status: core.SolverStatus; stopping?: boolean } | { kind: 'done'; status: core.SolverStatus }

const constraintText = (c: core.SolverConstraint) => `${c.lhs} ${c.kind > 3 ? `= ${{ 4: 'integer', 5: 'binary', 6: 'AllDifferent' }[c.kind as 4]}` : `${core.CONSTRAINT_SIGN[c.kind]} ${shownValue(c.rhs ?? '')}`}`
const METHODS: [core.SolverModel['options']['engine'], string, string][] = [
  ['grg', 'GRG Nonlinear', 'For smooth nonlinear problems. Finds the best answer near the starting values.'],
  ['lp', 'Simplex LP', 'For linear problems. Finds the best answer there is.'],
  ['evolutionary', 'Evolutionary', 'For problems that are not smooth (IF, LOOKUP, ROUND …). Finds a good answer, not surely the best.']
]

export function SolverDialog(): React.JSX.Element {
  const [home] = useState(() => useDoc.getState().activeSheetId)
  const [saved] = useState(() => core.solverModel(useDoc.getState().workbook, home))
  const [model, setModel] = useState<core.SolverModel>(() => {
    if (saved) return saved
    const s = useDoc.getState().selection.active
    return { ...core.emptyModel(), objective: refText({ start: s, end: s }, home, home) }
  })
  const [phase, setPhase] = useState<Phase>({ kind: 'form' }), [problem, setProblem] = useState('')
  const alive = useRef(true)
  useEffect(() => { alive.current = true; return () => { alive.current = false; void call('cancelSolver', core.cancelSolver, [], true).catch(() => {}) } }, [])

  const solve = async (m: core.SolverModel): Promise<void> => {
    await call('setSolverModel', core.setSolverModel, [home, m])
    let status = await call('startSolver', core.startSolver, [home, m], true)
    if (!alive.current) return
    setModel(m)
    setProblem('')
    setPhase({ kind: 'run', status })
    try {
      while (alive.current && !status.done) {
        status = await call('stepSolver', core.stepSolver, [40], true)
        // Let the window draw and take clicks between the slices.
        await new Promise((r) => setTimeout(r, 0))
        const now = status
        if (alive.current && !now.done) setPhase((p) => (p.kind === 'run' ? { ...p, status: now } : p))
      }
      if (alive.current) setPhase({ kind: 'done', status })
    } catch (e) {
      if (alive.current) { setProblem(errorText(e)); setPhase({ kind: 'form' }) }
    }
  }
  if (phase.kind === 'run') return <Running status={phase.status} stopping={phase.stopping} stop={() => { setPhase({ ...phase, stopping: true }); void call('stopSolver', core.stopSolver, [], true) }} />
  if (phase.kind === 'done') return <Results home={home} status={phase.status} again={() => { setPhase({ kind: 'form' }) }} />
  return <Parameters home={home} start={model} saved={!!saved} problem={problem} solve={solve} />
}

function Running({ status, stopping, stop }: { status: core.SolverStatus; stopping?: boolean; stop: () => void }): React.JSX.Element {
  return (
    <Modal key="run" title="Solver" width={360} cancelLabel="Stop" onCancel={() => { stop(); return false }}>
      <div className="sv-bar" role="progressbar" aria-label="Solving" />
      <div className="sv-progress" aria-live="off">
        <span>Step:</span><span>{stopping ? 'Stopping…' : `${status.phase}…`}</span>
        <span>Iterations:</span><span>{countText(status.iterations)}</span>
        {status.subproblems > 1 && <><span>Subproblems:</span><span>{countText(status.subproblems)}</span></>}
        <span>Best objective:</span><span>{status.best === undefined ? '–' : previewText(status.best)}</span>
        <span>Time:</span><span>{status.seconds.toFixed(1)} s</span>
      </div>
    </Modal>
  )
}

const REPORT_NAMES: Record<core.SolverReport, string> = { answer: 'Answer', sensitivity: 'Sensitivity', limits: 'Limits' }

function Results({ home, status, again }: { home: string; status: core.SolverStatus; again: () => void }): React.JSX.Element {
  const task = useTask()
  const [keep, setKeep] = useState<'keep' | 'restore'>(status.feasible || status.code !== 9 ? 'keep' : 'restore'), [reports, setReports] = useState<core.SolverReport[]>([])
  const [back, setBack] = useState(false), [name, setName] = useState(''), can = status.reports ?? [], cells = status.cells ?? []
  const finish = (f: core.FinishSolver) => task.go(async () => {
    const sheets = await call('finishSolver', core.finishSolver, [f])
    if (sheets.length) showSheet(sheets[0])
    else if (useDoc.getState().activeSheetId !== home) showSheet(home)
    if (back) again()
    else task.close()
  })
  return (
    <Modal key="done" title="Solver Results" width={500} onOk={() => finish({ keep: keep === 'keep', reports, ...(name.trim() ? { scenario: name.trim() } : {}) })}>
      <p style={{ margin: 0 }} role="status"><b>{status.message}</b></p>
      {status.objective && <div className="wi-scroll">
        <table className="dlg-table">
          <thead><tr><th>Cell</th><th>Name</th><th className="wi-num">Original</th><th className="wi-num">Solver</th></tr></thead>
          <tbody>
            {[status.objective, ...cells.slice(0, 200)].map((c, i) => <tr key={i} className={i === 0 ? 'active' : ''}><td className="mono">{c.cell}</td><td>{c.name}</td><td className="wi-num">{previewText(c.before)}</td><td className="wi-num">{previewText(c.after)}</td></tr>)}
          </tbody>
        </table>
      </div>}
      <div className="wi-cols">
        <div>
          <Radio name="sv-keep" value={keep} onChange={setKeep} options={[['keep', 'Keep Solver solution'], ['restore', 'Restore original values']]} />
          <div style={{ marginTop: 8 }}><Check label="Return to the Solver parameters" checked={back} onChange={setBack} /></div>
        </div>
        <fieldset className="box">
          <legend>Reports</legend>
          {can.length ? can.map((r) => <Check key={r} label={REPORT_NAMES[r]} checked={reports.includes(r)} onChange={(v) => setReports(v ? [...reports, r] : reports.filter((x) => x !== r))} />) : <span className="muted small">There are no reports without a feasible solution.</span>}
          {can.length > 0 && !can.includes('sensitivity') && <span className="muted small">Sensitivity and limits are not available with integer constraints or the Evolutionary method.</span>}
        </fieldset>
      </div>
      <Field label="Save as scenario (optional):"><input value={name} placeholder="Scenario name" onChange={(e) => setName(e.target.value)} /></Field>
      <Problem text={task.error} />
    </Modal>
  )
}

function Parameters({ home, start, saved, problem, solve }: { home: string; start: core.SolverModel; saved: boolean; problem: string; solve: (m: core.SolverModel) => Promise<void> }): React.JSX.Element {
  const pick = usePicker(home), task = useTask()
  const [m, setM] = useState(start), [target, setTarget] = useState(boxNumber(start.target)), [at, setAt] = useState(0)
  const [edit, setEdit] = useState<{ i: number | null; c: core.SolverConstraint } | null>(null), [options, setOptions] = useState(false), [file, setFile] = useState<string | null>(null)
  const change = (p: Partial<core.SolverModel>) => { setM({ ...m, ...p }); if (task.error) task.setError('') }
  const complete = (): core.SolverModel => {
    const t = parseNumber(target)
    if (m.sense === 'value' && t === null) throw new Error('Type the value the objective should get.')
    return { ...m, target: t ?? 0 }
  }
  const finishConstraint = (): core.SolverModel['constraints'] | null => {
    if (!edit) return m.constraints
    const c: core.SolverConstraint = edit.c.kind > 3 ? { lhs: edit.c.lhs.trim(), kind: edit.c.kind } : { lhs: edit.c.lhs.trim(), kind: edit.c.kind, rhs: storedValue(edit.c.rhs ?? '') }
    if (!c.lhs && !c.rhs) return m.constraints
    const foreign = c.rhs && foreignSigns(edit.c.rhs!.trim())
    if (foreign) { task.setError(foreign); return null }
    const wb = useDoc.getState().workbook
    if (!core.parsePlaces(wb, home, c.lhs)) { task.setError(c.lhs ? `“${c.lhs}” is not a valid cell reference.` : 'Type the cells of the constraint.'); return null }
    if (c.kind < 4 && !c.rhs) { task.setError('Type what the cells are compared with: a number, cells or a formula.'); return null }
    return edit.i === null ? [...m.constraints, c] : m.constraints.map((x, i) => (i === edit.i ? c : x))
  }
  const lhs = useRef<HTMLInputElement>(null)
  const change1 = () => { const c = m.constraints[at]; if (c) setEdit({ i: at, c: c.rhs === undefined ? c : { ...c, rhs: shownValue(c.rhs) } }) }
  /** Take the constraint; when adding, the boxes stay for the next one. */
  const store = (again: boolean) => {
    const list = finishConstraint()
    if (!list) return
    change({ constraints: list })
    setAt(edit?.i ?? list.length - 1)
    setEdit(again ? { i: null, c: { lhs: '', kind: edit!.c.kind < 4 ? edit!.c.kind : 1, rhs: '' } } : null)
    if (again) lhs.current?.focus()
  }
  const ok = () => task.go(async () => {
    const list = finishConstraint()
    if (!list) throw new Error('Finish the constraint, or cancel it.')
    const model = { ...complete(), constraints: list }
    setM(model)
    setEdit(null)
    await solve(model)
  })
  const modelCells = (what: 'load' | 'save') => task.go(async () => {
    const wb = useDoc.getState().workbook, p = core.onePlace(wb, home, file ?? '', 'Model cells')
    if (p.sheetId !== home) throw new Error('The model must be on the active sheet.')
    if (what === 'save') {
      const model = complete()
      if (await call('solverCellsUsed', core.solverCellsUsed, [home, p.range.start, core.savedModel(model).length], true)) throw new Error(`There is data below ${formatRange({ start: p.range.start, end: p.range.start })}. Choose empty cells for the model.`)
      await call('saveSolverModel', core.saveSolverModel, [home, p.range.start, model])
    } else {
      const loaded = await call('loadSolverModel', core.loadSolverModel, [home, p.range], true)
      setM(loaded)
      setTarget(boxNumber(loaded.target))
    }
    setFile(null)
  })
  const changed = JSON.stringify({ ...m, target }) !== JSON.stringify({ ...start, target: boxNumber(start.target) })
  const method = METHODS.find((x) => x[0] === m.options.engine)!
  return (
    <Modal key="form" title="Solver Parameters" width={600} modeless okLabel="Solve" cancelLabel="Close" onOk={ok}
      onCancel={() => { if (changed || (!saved && m.changing)) void call('setSolverModel', core.setSolverModel, [home, { ...m, target: parseNumber(target) ?? 0 }]).catch(() => {}) }}
      footer={<><button className="btn" onClick={() => { setM(core.emptyModel()); setTarget('0'); setEdit(null) }}>Reset All</button><button className="btn" aria-expanded={file !== null} onClick={() => setFile(file === null ? '' : null)}>Load/Save…</button><span className="flex" /></>}>
      <Field label="Set objective:"><input autoFocus {...pick(m.objective, (v) => change({ objective: v }))} /></Field>
      <div className="row gap wrap">
        <span className="field-label">To:</span>
        <Radio name="sv-sense" value={m.sense} onChange={(v) => change({ sense: v })} options={[['max', 'Max'], ['min', 'Min'], ['value', 'Value of:']]} />
        <input className="wi-short" aria-label="Target value" value={target} disabled={m.sense !== 'value'} onChange={(e) => setTarget(e.target.value)} />
      </div>
      <Field label="By changing variable cells:"><input {...pick(m.changing, (v) => change({ changing: v }), true)} /></Field>
      <div className="wi-side">
        <div>
          <span className="field-label">Subject to the constraints:</span>
          <Choices label="Constraints" items={m.constraints.map(constraintText)} at={Math.min(at, m.constraints.length - 1)} onPick={setAt} onOpen={() => change1()} height={104} />
        </div>
        <div className="wi-buttons" style={{ paddingTop: 18 }}>
          <button className="btn" onClick={() => setEdit({ i: null, c: { lhs: '', kind: 1, rhs: '' } })}>Add…</button>
          <button className="btn" disabled={!m.constraints[at]} onClick={() => change1()}>Change…</button>
          <button className="btn" disabled={!m.constraints[at]} onClick={() => { change({ constraints: m.constraints.filter((_, i) => i !== at) }); setAt(Math.max(0, at - 1)); setEdit(null) }}>Delete</button>
        </div>
      </div>
      {edit && (
        <div className="sv-constraint" onKeyDown={(e) => { if (e.key === 'Enter' && e.target instanceof HTMLInputElement) { e.preventDefault(); e.stopPropagation(); store(edit.i === null) } }}>
          <Field label="Cell reference:"><input key={`${edit.i}l`} ref={lhs} autoFocus {...pick(edit.c.lhs, (v) => setEdit((x) => x && { ...x, c: { ...x.c, lhs: v } }))} /></Field>
          <Field label="Relation:"><select value={edit.c.kind} onChange={(e) => setEdit({ ...edit, c: { ...edit.c, kind: +e.target.value as core.ConstraintKind } })}>{([1, 2, 3, 4, 5, 6] as const).map((k) => <option key={k} value={k}>{core.CONSTRAINT_SIGN[k]}</option>)}</select></Field>
          <Field label="Constraint:">{edit.c.kind > 3 ? <input disabled value={{ 4: 'integer', 5: 'binary', 6: 'AllDifferent' }[edit.c.kind as 4]} /> : <input {...pick(edit.c.rhs ?? '', (v) => setEdit((x) => x && { ...x, c: { ...x.c, rhs: v } }))} />}</Field>
          <button className="btn" onClick={() => store(edit.i === null)}>{edit.i === null ? 'Add' : 'Change'}</button>
          <button className="btn" onClick={() => { setEdit(null); task.setError('') }}>{edit.i === null && m.constraints.length ? 'Done' : 'Cancel'}</button>
        </div>
      )}
      <Check label="Make unconstrained variables non-negative" checked={m.nonNegative} onChange={(v) => change({ nonNegative: v })} />
      <div className="wi-side">
        <Field label="Solving method:"><select value={m.options.engine} onChange={(e) => change({ options: { ...m.options, engine: e.target.value as 'lp' } })}>{METHODS.map(([id, text]) => <option key={id} value={id}>{text}</option>)}</select></Field>
        <div className="wi-buttons" style={{ paddingTop: 17 }}><button className="btn" aria-expanded={options} onClick={() => setOptions(!options)}>Options</button></div>
      </div>
      <p className="muted small" style={{ margin: 0 }}>{method[2]}</p>
      {options && <Options o={m.options} set={(o) => change({ options: o })} />}
      {file !== null && (
        <fieldset className="box">
          <legend>Load or save the model</legend>
          <div className="row gap"><input aria-label="Model cells" autoFocus {...pick(file, setFile)} placeholder="First cell, e.g. $F$1" style={{ flex: 1 }} /><button className="btn" disabled={task.busy} onClick={() => modelCells('load')}>Load</button><button className="btn" disabled={task.busy} onClick={() => modelCells('save')}>Save</button></div>
          <span className="muted small">The model is written as formulas, one below the other, the way Excel does.</span>
        </fieldset>
      )}
      <Problem text={task.error || problem} />
    </Modal>
  )
}

type Opt = core.SolverModel['options']
/** A number box that keeps what is typed until it is a number; empty = no limit where that is allowed. */
function Num({ label, value, set, limit, percent }: { label: string; value: number; set: (v: number) => void; limit?: boolean; percent?: boolean }): React.JSX.Element {
  const text = (v: number) => (Number.isFinite(v) ? boxNumber(percent ? Number((v * 100).toPrecision(12)) : v) : '')
  const [typed, setTyped] = useState(text(value))
  const n = typed.trim() === '' ? (limit ? Infinity : NaN) : typedNumber(typed), bad = Number.isNaN(n) || n < 0
  return <Field label={label}><input value={typed} placeholder={limit ? 'Unlimited' : ''} aria-invalid={bad} onChange={(e) => { setTyped(e.target.value); const t = e.target.value.trim(), v = t === '' ? (limit ? Infinity : NaN) : typedNumber(t); if (!Number.isNaN(v) && v >= 0) set(percent ? v / 100 : v) }} onBlur={() => { if (bad) setTyped(text(value)) }} /></Field>
}
function Options({ o, set }: { o: Opt; set: (o: Opt) => void }): React.JSX.Element {
  const p = (x: Partial<Opt>) => set({ ...o, ...x }), nonlinear = o.engine !== 'lp'
  return (
    <fieldset className="box">
      <legend>Options</legend>
      <div className="wi-cols">
        <Num label="Constraint precision:" value={o.precision} set={(v) => p({ precision: v })} />
        <Num label="Integer optimality (%):" value={o.integerTolerance} percent set={(v) => p({ integerTolerance: v })} />
        <Num label="Max time (seconds):" value={o.maxTime} limit set={(v) => p({ maxTime: v })} />
        <Num label="Iterations:" value={o.maxIterations} limit set={(v) => p({ maxIterations: v })} />
        <Num label="Max subproblems:" value={o.maxSubproblems} limit set={(v) => p({ maxSubproblems: v })} />
        <Num label="Max feasible solutions:" value={o.maxSolutions} limit set={(v) => p({ maxSolutions: v })} />
        {nonlinear && <Num label="Convergence:" value={o.convergence} set={(v) => p({ convergence: v })} />}
        {nonlinear && <Num label="Population size:" value={o.population} set={(v) => p({ population: Math.round(v) })} />}
        {nonlinear && <Num label="Random seed (0 = new each time):" value={o.seed} set={(v) => p({ seed: Math.round(v) })} />}
        {o.engine === 'evolutionary' && <Num label="Mutation rate:" value={o.mutationRate} set={(v) => p({ mutationRate: v })} />}
        {o.engine === 'evolutionary' && <Num label="Max time without improvement (s):" value={o.maxNoImprovement} set={(v) => p({ maxNoImprovement: v })} />}
        {o.engine === 'grg' && <Field label="Derivatives:"><select value={o.derivatives} onChange={(e) => p({ derivatives: e.target.value as 'forward' })}><option value="forward">Forward</option><option value="central">Central</option></select></Field>}
      </div>
      <div className="row gap wrap">
        <Check label="Use automatic scaling" checked={o.scaling} onChange={(v) => p({ scaling: v })} />
        <Check label="Ignore integer constraints" checked={o.ignoreIntegers} onChange={(v) => p({ ignoreIntegers: v })} />
        {o.engine === 'grg' && <Check label="Use multistart" checked={o.multistart} onChange={(v) => p({ multistart: v })} title="Start from many points to find the best of several solutions" />}
        {nonlinear && <Check label="Require bounds on variables" checked={o.requireBounds} onChange={(v) => p({ requireBounds: v })} />}
      </div>
    </fieldset>
  )
}
