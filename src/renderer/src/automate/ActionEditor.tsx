/** The editor of a saved action: name, shortcut, where it is kept, its inputs and its steps. */
import { useMemo, useState } from 'react'
import { ArrowDown, ArrowUp, Copy, Trash2, TriangleAlert } from 'lucide-react'
import { ACTION_LIMITS, describeStep, parseAction, type ActionInput, type ActionStep, type SavedAction } from '@core/actions'
import { boxNumber, typedNumber } from '@core/commands/boxText'
import { region, US } from '@core/locale/region'
import { formatAddress } from '@core/model/address'
import { Field, Modal } from '../dialogs/Modal'
import { useDoc } from '../state/doc'
import { errorText } from '../state/helpers'
import { shortcutLabel, useUi, type DialogState } from '../state/ui'
import { Check, Problem, useTask } from '../whatif/parts'
import { shortcutProblem } from './automateActions'
import { fieldsOf, newStep, shownValue, toolNames, typedValue, words, type FieldInfo } from './fields'
import { allowAction, dropAction, findAction, isAllowed, keepAction, type Place } from './library'
import './automate.css'

type Draft = Omit<SavedAction, 'id'> & { id?: string }
const TYPES: [ActionInput['type'], string][] = [['range', 'Range'], ['text', 'Text'], ['number', 'Number'], ['choice', 'Choice'], ['date', 'Date']]
const problemOf = (fn: () => unknown): string => { try { fn(); return '' } catch (e) { return errorText(e) } }

export function ActionEditor({ d }: { d: Extract<DialogState, { type: 'actionEditor' }> }): React.JSX.Element {
  const [a, setA] = useState<Draft>(() => structuredClone(d.draft)), [place, setPlace] = useState<Place>(d.place), [at, setAt] = useState(0), [adding, setAdding] = useState('')
  const [bad, setBad] = useState<Record<string, string>>({}), t = useTask()
  const set = (patch: Partial<Draft>) => { t.setError(''); setA((x) => ({ ...x, ...patch })) }
  const inputs = a.inputs ?? [], step = a.steps[at] as ActionStep | undefined
  const setStep = (patch: Partial<ActionStep>) => set({ steps: a.steps.map((s, i) => (i === at ? { ...s, ...patch } : s)) })
  const setInput = (i: number, patch: Partial<ActionInput>) => set({ inputs: inputs.map((x, k) => (k === i ? { ...x, ...patch } : x)) })
  const move = (by: number) => { const steps = [...a.steps]; const [s] = steps.splice(at, 1); steps.splice(at + by, 0, s); set({ steps }); setAt(at + by) }
  const add = (s: ActionStep) => { set({ steps: [...a.steps.slice(0, at + 1), s, ...a.steps.slice(at + 1)] }); setAt(a.steps.length ? at + 1 : 0) }
  // What is empty is left out; the rest is checked as it would be before running.
  const cleaned = (): SavedAction => parseAction(JSON.parse(JSON.stringify({ ...a, name: a.name.trim(), description: a.description?.trim() || undefined, shortcut: a.shortcut || undefined, inputs: inputs.length ? inputs : undefined })))
  const problem = useMemo(() => (!a.steps.length ? '' : Object.values(bad)[0] ?? problemOf(cleaned)), [a, bad]) // eslint-disable-line react-hooks/exhaustive-deps
  const key = a.shortcut?.slice(-1) ?? '', taken = a.shortcut ? shortcutProblem(a.shortcut, a.id) : null
  const save = () => t.go(async () => {
    if (!a.name.trim()) throw new Error('Give the action a name.')
    if (!a.steps.length) throw new Error('Add at least one step.')
    if (Object.values(bad)[0]) throw new Error(Object.values(bad)[0])
    if (taken) throw new Error(taken)
    const action = cleaned(), was = d.saved && a.id ? findAction(a.id, d.place) : undefined
    // Changing something in an action of someone else does not make its other steps trusted.
    const own = !was || await isAllowed(was)
    const kept = await keepAction(action, place)
    if (was && d.place !== place) await dropAction(was)
    if (own) await allowAction(kept)
    useUi.getState().set({ status: `“${kept.name}” is kept in ${place === 'app' ? 'the app' : 'this workbook'}` })
    t.close()
  })
  const relative = a.anchor !== undefined
  return (
    <Modal title={d.saved ? 'Edit Action' : 'Save Action'} width={760} okLabel={t.busy ? 'Saving…' : 'Save'} onOk={save}>
      {!!d.cannot?.length && (
        <div className="au-note" role="alert"><TriangleAlert size={15} /><div><strong>Not part of this action:</strong> it cannot be recorded.<ul>{d.cannot.slice(0, 20).map((c) => <li key={c}>{c}</li>)}</ul></div></div>
      )}
      <div className="au-top">
        <Field label="Name:"><input value={a.name} maxLength={ACTION_LIMITS.name} autoFocus onChange={(e) => set({ name: e.target.value })} /></Field>
        <Field label="Keep in:">
          <select value={place} onChange={(e) => setPlace(e.target.value as Place)}><option value="app">Mythra Ledger (all workbooks)</option><option value="workbook">This workbook</option></select>
        </Field>
        <label className="field"><span className="field-label">Shortcut:</span>
          <span className="row gap au-key"><span className="muted">{shortcutLabel('Mod+Shift+').replace(/\+$/, ' +')}</span>
            <input value={key} maxLength={2} aria-label="Letter or digit" onChange={(e) => { const k = e.target.value.toUpperCase().replace(/[^A-Z0-9]/g, '').slice(-1); set({ shortcut: k ? `Mod+Shift+${k}` : undefined }) }} /></span>
        </label>
      </div>
      <Field label="Description:"><input value={a.description ?? ''} maxLength={ACTION_LIMITS.text} onChange={(e) => set({ description: e.target.value })} /></Field>
      <Check label={`References move with the active cell${relative ? ` (they are written for ${a.anchor})` : ''}`} checked={relative} onChange={(on) => { const { anchor: _a, ...rest } = a; setA(on ? { ...rest, anchor: formatAddress(useDoc.getState().selection.active) } : rest) }} title="As with relative references in Excel: the action works from the cell that is active when it runs." />
      <details className="au-inputs" open={inputs.length > 0}>
        <summary>Inputs ({inputs.length}): what the action asks for before it runs</summary>
        {inputs.map((i, k) => (
          <div key={k} className="au-input" role="group" aria-label={`Input ${k + 1}`}>
            <input aria-label="Name" value={i.name} maxLength={40} onChange={(e) => setInput(k, { name: e.target.value })} />
            <select aria-label="Type" value={i.type} onChange={(e) => { const type = e.target.value as ActionInput['type']; setInput(k, { type, default: type === 'range' ? '{selection}' : undefined, choices: type === 'choice' ? ['First', 'Second'] : undefined }) }}>{TYPES.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select>
            <input aria-label="Question" placeholder="Question" value={i.prompt ?? ''} onChange={(e) => setInput(k, { prompt: e.target.value || undefined })} />
            {i.type === 'choice' && <input aria-label="Choices" placeholder="Choices, with commas" defaultValue={i.choices?.join(', ')} onChange={(e) => setInput(k, { choices: e.target.value.split(',').map((x) => x.trim()).filter(Boolean) })} />}
            <Suggested key={`${k} ${i.type}`} input={i} onChange={(v) => setInput(k, { default: v })} />
            <button type="button" className="icon-btn" aria-label={`Delete input ${i.name}`} title="Delete" onClick={() => set({ inputs: inputs.filter((_, x) => x !== k) })}><Trash2 size={14} /></button>
          </div>
        ))}
        <div className="row gap"><button type="button" className="btn" disabled={inputs.length >= ACTION_LIMITS.inputs} onClick={() => { let n = inputs.length + 1; while (inputs.some((x) => x.name === `Input ${n}`)) n++; set({ inputs: [...inputs, { name: `Input ${n}`, type: 'text' }] }) }}>Add Input</button>
          <span className="muted small">Write {'{Name}'} in a step to use it there. {'{selection}'} and {'{cell}'} are what is selected when the action starts.</span></div>
      </details>
      <div className="au-steps">
        <div className="au-list">
          <div className="list-box" role="listbox" aria-label="Steps" tabIndex={0} onKeyDown={(e) => { const to = e.key === 'ArrowDown' ? at + 1 : e.key === 'ArrowUp' ? at - 1 : null; if (to !== null && a.steps[to]) { e.preventDefault(); setAt(to) } }}>
            {a.steps.map((s, i) => <div key={i} role="option" aria-selected={i === at} title={describeStep(s)} className={`list-item ${i === at ? 'active' : ''}`} onClick={() => setAt(i)}><span className="au-n">{i + 1}</span><span className="gd-cut">{describeStep(s)}</span></div>)}
            {!a.steps.length && <p className="muted au-none">No steps yet. Choose what the first one does.</p>}
          </div>
          <div className="row gap">
            <select aria-label="What a new step does" value={adding} onChange={(e) => { setAdding(''); if (e.target.value) add(newStep(e.target.value)) }} disabled={a.steps.length >= ACTION_LIMITS.steps}>
              <option value="">Add a step…</option>{toolNames().map(([v, l]) => <option key={v} value={v}>{l}</option>)}
            </select>
            <button type="button" className="icon-btn" aria-label="Move up" title="Move Up" disabled={!step || at === 0} onClick={() => move(-1)}><ArrowUp size={14} /></button>
            <button type="button" className="icon-btn" aria-label="Move down" title="Move Down" disabled={!step || at === a.steps.length - 1} onClick={() => move(1)}><ArrowDown size={14} /></button>
            <button type="button" className="icon-btn" aria-label="Duplicate step" title="Duplicate" disabled={!step} onClick={() => { const { as: _as, ...copy } = structuredClone(step!); add(copy) }}><Copy size={14} /></button>
            <button type="button" className="icon-btn" aria-label="Delete step" title="Delete" disabled={!step} onClick={() => { set({ steps: a.steps.filter((_, i) => i !== at) }); setAt(Math.max(0, at - (at === a.steps.length - 1 ? 1 : 0))); setBad({}) }}><Trash2 size={14} /></button>
          </div>
        </div>
        {step ? <StepForm key={at} step={step} relative={relative} onChange={setStep} onBad={(k, text) => setBad((b) => { const next = { ...b }; if (text) next[`${at}.${k}`] = text; else delete next[`${at}.${k}`]; return next })} /> : <div className="au-form muted">The settings of a step show here.</div>}
      </div>
      {region() !== US && <p className="muted small">Actions do the same in every region: values, dates and formulas in steps are written as in the US (1.5, 12/31/2026, =SUM(A1,B1)).</p>}
      <Problem text={t.error || taken || problem} />
    </Modal>
  )
}

function Suggested({ input: i, onChange }: { input: ActionInput; onChange: (v: string | number | undefined) => void }): React.JSX.Element {
  // Its own text: what is typed is not a number yet at every moment ("1,").
  const [text, setText] = useState(typeof i.default === 'number' ? boxNumber(i.default) : i.default ?? ''), here = text === '{selection}'
  const type = (t: string) => { setText(t); onChange(!t ? undefined : i.type === 'number' && Number.isFinite(typedNumber(t)) ? typedNumber(t) : t) }
  return <input aria-label="Suggested value" placeholder="Suggested value" value={here ? 'the selection' : text} readOnly={here} onFocus={() => { if (here) type('') }} onChange={(e) => type(e.target.value)} />
}

function StepForm({ step, relative, onChange, onBad }: { step: ActionStep; relative: boolean; onChange: (patch: Partial<ActionStep>) => void; onBad: (key: string, text: string) => void }): React.JSX.Element {
  const all = fieldsOf(step.tool), shown = all.filter((f) => f.key in step.args || f.required), more = all.filter((f) => !shown.includes(f))
  const put = (key: string, v: unknown) => { const args = { ...step.args }; if (v === undefined) delete args[key]; else args[key] = v; onChange({ args }) }
  return (
    <div className="au-form" role="group" aria-label="Settings of the step">
      <strong>{describeStep(step)}</strong>
      {shown.map((f) => <Setting key={f.key} f={f} value={step.args[f.key]} onChange={(v) => put(f.key, v)} onBad={(text) => onBad(f.key, text)} onDrop={f.required ? undefined : () => { onBad(f.key, ''); put(f.key, undefined) }} />)}
      <div className="row gap">
        {more.length > 0 && <select aria-label="Add a setting" value="" onChange={(e) => { const f = more.find((x) => x.key === e.target.value); if (f) put(f.key, f.kind === 'choice' ? f.options![0] : f.kind === 'flag' ? true : f.kind === 'number' ? 1 : f.kind === 'data' ? {} : '') }}><option value="">Add a setting…</option>{more.map((f) => <option key={f.key} value={f.key}>{words(f.key)}</option>)}</select>}
      </div>
      {relative && <Check label="Stays at the same place" checked={!!step.fixed} onChange={(on) => onChange({ fixed: on ? true : undefined })} />}
      {step.as !== undefined && <Field label="Later steps call it:"><input value={step.as} onChange={(e) => onChange({ as: e.target.value })} /></Field>}
    </div>
  )
}

function Setting({ f, value, onChange, onBad, onDrop }: { f: FieldInfo; value: unknown; onChange: (v: unknown) => void; onBad: (text: string) => void; onDrop?: () => void }): React.JSX.Element {
  const [text, setText] = useState(() => shownValue(f, value))
  const type = (raw: string) => { setText(raw); try { onChange(typedValue(f, raw)); onBad('') } catch (e) { onBad(errorText(e)) } }
  const odd = f.kind === 'choice' && !f.options!.includes(String(value))
  return (
    <div className="au-field">
      <Field label={words(f.key)}>
        {f.kind === 'choice' ? <select value={String(value ?? '')} onChange={(e) => onChange(e.target.value)}>{odd && <option value={String(value ?? '')}>{String(value ?? '')}</option>}{f.options!.map((o) => <option key={o} value={o}>{words(o)}</option>)}</select>
          : f.kind === 'flag' ? <select value={String(value ?? false)} onChange={(e) => onChange(e.target.value === 'true')}><option value="true">Yes</option><option value="false">No</option></select>
            : f.kind === 'data' || f.kind === 'cells' ? <textarea className="dlg-textarea mono" rows={Math.min(8, Math.max(2, text.split('\n').length))} value={text} spellCheck={false} onChange={(e) => type(e.target.value)} />
              : <input value={text} spellCheck={false} onChange={(e) => type(e.target.value)} />}
      </Field>
      {onDrop && <button type="button" className="icon-btn" aria-label={`Leave out ${words(f.key)}`} title="Leave out" onClick={onDrop}><Trash2 size={13} /></button>}
    </div>
  )
}
