/** Running an action: what it asks and does; how far it is. And the list of all actions, and which one a button runs. */
import { useEffect, useState } from 'react'
import { AppWindow, BookOpen, TriangleAlert } from 'lucide-react'
import { describeAction, isActionMacro, type ActionInput, type InputValues, type SavedAction } from '@core/actions'
import { boxNumber, typedNumber } from '@core/commands/boxText'
import { formatRange } from '@core/model/address'
import { useRangePicker } from '../audit/parts'
import { Field, Modal } from '../dialogs/Modal'
import { docQuery } from '../host/route'
import { useDoc } from '../state/doc'
import { errorText } from '../state/helpers'
import { shortcutLabel, useUi } from '../state/ui'
import { Problem, useTask } from '../whatif/parts'
import { assignAction, openFile, saveFile } from './automateActions'
import { actionOfMacro, allowAction, dropAction, freeName, isAllowed, keepAction, listActions, useLibrary, type Kept, type Place } from './library'
import { runKept, stopAction, useActionRun } from './run'
import './automate.css'

const today = (): string => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}` }
const selected = (): string => { const s = useDoc.getState().selection; return formatRange(s.ranges[s.ranges.length - 1] ?? { start: s.active, end: s.active }) }
const first = (i: ActionInput): string => (i.default === '{selection}' || (i.default === undefined && i.type === 'range') ? selected() : typeof i.default === 'number' ? boxNumber(i.default) : i.default !== undefined ? i.default : i.type === 'choice' ? i.choices![0] : i.type === 'date' ? today() : '')

/** Before a run: the inputs, what every step will do here, and for an action from elsewhere the question whether to trust it. */
export function RunDialog({ kept }: { kept: Kept }): React.JSX.Element {
  const { action } = kept, inputs = action.inputs ?? [], t = useTask(), pick = useRangePicker()
  const [text, setText] = useState<Record<string, string>>(() => Object.fromEntries(inputs.map((i) => [i.name, first(i)])))
  const [trusted, setTrusted] = useState<boolean | null>(null), [plan, setPlan] = useState<string[]>(() => describeAction(action))
  const values = (): InputValues => Object.fromEntries(inputs.map((i) => { const v = text[i.name]; return [i.name, i.type === 'number' && Number.isFinite(typedNumber(v)) ? typedNumber(v) : i.type === 'range' ? v.replace(/^=/, '').replace(/\$/g, '') : v] }))
  const here = useDoc((s) => s.selection)
  useEffect(() => { void isAllowed(kept).then(setTrusted) }, [kept])
  useEffect(() => {
    let live = true
    const wait = setTimeout(() => void Promise.resolve().then(() => docQuery<string[]>('actionPreview', { action, values: values() })).then((p) => { if (live) { setPlan(p); t.setError('') } }, (e) => { if (live) { setPlan(describeAction(action)); t.setError(errorText(e)) } }), 200)
    return () => { live = false; clearTimeout(wait) }
  }, [text, here]) // eslint-disable-line react-hooks/exhaustive-deps
  const go = () => t.go(async () => {
    const given = values()
    await docQuery<string[]>('actionPreview', { action, values: given })
    if (trusted === false) await allowAction(action)
    t.close()
    void runKept(kept, given)
  })
  return (
    <Modal title={action.name} width={480} modeless={inputs.some((i) => i.type === 'range')} onOk={go} okLabel="Run">
      {trusted === false && (
        <div className="au-note" role="alert"><TriangleAlert size={15} /><div><strong>This action came with the workbook</strong> and has not run on this computer before. Look at what it does, and run it only if you trust where the workbook comes from. You are asked again if it changes.</div></div>
      )}
      {action.description && <p className="au-about">{action.description}</p>}
      {inputs.map((i) => {
        const set = (v: string) => setText((x) => ({ ...x, [i.name]: v }))
        return (
          <Field key={i.name} label={i.prompt || i.name}>
            {i.type === 'choice' ? <select value={text[i.name]} onChange={(e) => set(e.target.value)}>{i.choices!.map((c) => <option key={c}>{c}</option>)}</select>
              : i.type === 'range' ? <input {...pick(text[i.name], set)} aria-label={i.prompt || i.name} />
                : <input type={i.type === 'date' ? 'date' : 'text'} inputMode={i.type === 'number' ? 'decimal' : undefined} value={text[i.name]} onChange={(e) => set(e.target.value)} />}
          </Field>
        )
      })}
      <details className="au-plan" open={trusted === false || plan.length <= 12}>
        <summary>What it does ({plan.length} {plan.length === 1 ? 'step' : 'steps'})</summary>
        <ol>{plan.map((p, i) => <li key={i}>{p}</li>)}</ol>
      </details>
      <p className="muted small">All steps together are one undo step. If one fails, nothing is changed.</p>
      <Problem text={t.error} />
    </Modal>
  )
}

export function ProgressDialog(): React.JSX.Element {
  const run = useActionRun((s) => s.run)
  return (
    <Modal title={run?.name ?? 'Action'} width={420} cancelLabel="Stop" onCancel={() => { stopAction(); return false }}>
      <progress className="au-progress" value={run?.at ?? 0} max={Math.max(1, run?.steps ?? 1)} aria-label="Progress" />
      <p role="status" className="au-now">{run?.stopping ? 'Taking back what was done…' : run ? `Step ${Math.min(run.at + 1, run.steps)} of ${run.steps}: ${run.now}` : ''}</p>
    </Modal>
  )
}

const PLACE: Record<Place, string> = { workbook: 'This workbook', app: 'Mythra Ledger' }
const useActions = (): Kept[] => { useLibrary((s) => s.actions); useDoc((s) => s.version); return listActions() }

/** Automate > Manage. */
export function ActionList(): React.JSX.Element {
  const all = useActions(), t = useTask(), [id, setId] = useState(all[0] ? `${all[0].place}:${all[0].action.id}` : '')
  const now = all.find((k) => `${k.place}:${k.action.id}` === id) ?? all[0]
  const other: Place = now?.place === 'app' ? 'workbook' : 'app'
  const edit = (k: Kept) => useUi.getState().openDialog({ type: 'actionEditor', draft: k.action, place: k.place, saved: true })
  const copy = () => t.go(async () => {
    const { id: _id, shortcut: _key, ...rest } = now.action, was = await isAllowed(now)
    // Into the app only what the user knows: it runs there without being asked again.
    if (!was) throw new Error('Run this action once before you keep it in the app.')
    const made = await keepAction({ ...rest, name: freeName(now.action.name, other) } as SavedAction, other)
    if (other === 'workbook') await allowAction(made)
    setId(`${other}:${made.id}`)
  })
  const drop = () => t.go(async () => {
    if (now.place === 'app') {
      const b = await useUi.getState().showMessage('Delete Action', `Delete “${now.action.name}”? It is kept in the app, so this cannot be undone.`, ['Delete', 'Cancel'])
      if (b === 'Delete') await dropAction(now)
      useUi.getState().openDialog({ type: 'actionList' })
    } else await dropAction(now)
  })
  return (
    <Modal title="Actions" width={640} footer={<><button className="btn" onClick={openFile}>Import…</button><button className="btn" onClick={() => useUi.getState().openDialog({ type: 'actionEditor', place: 'app', draft: { name: freeName('Action 1', 'app'), steps: [] } })}>New…</button></>}>
      <div className="au-manage">
        <div className="list-box" role="listbox" aria-label="Actions" tabIndex={0} data-autofocus onKeyDown={(e) => { const i = all.indexOf(now), to = e.key === 'ArrowDown' ? i + 1 : e.key === 'ArrowUp' ? i - 1 : -1; if (all[to]) { e.preventDefault(); setId(`${all[to].place}:${all[to].action.id}`) } }}>
          {all.map((k) => (
            <div key={`${k.place}:${k.action.id}`} role="option" aria-selected={k === now} className={`list-item ${k === now ? 'active' : ''}`} onClick={() => setId(`${k.place}:${k.action.id}`)} onDoubleClick={() => { useUi.getState().closeDialog(); void runKept(k) }}>
              {k.place === 'app' ? <AppWindow size={14} /> : <BookOpen size={14} />}<span className="gd-cut au-grow">{k.action.name}</span>{k.action.shortcut && <span className="small">{shortcutLabel(k.action.shortcut)}</span>}
            </div>
          ))}
          {!all.length && <p className="muted au-none">No actions yet. Record one with Automate &gt; Record Action, make one here, or ask Claude for one.</p>}
        </div>
        <div className="au-side">
          <button className="btn primary" disabled={!now} onClick={() => { useUi.getState().closeDialog(); void runKept(now) }}>Run</button>
          <button className="btn" disabled={!now} onClick={() => edit(now)}>Edit…</button>
          <button className="btn" disabled={!now || t.busy} onClick={copy}>{other === 'app' ? 'Copy to App' : 'Copy to Workbook'}</button>
          <button className="btn" disabled={!now} onClick={() => saveFile([now.action])}>Export…</button>
          <button className="btn" disabled={!now || t.busy} onClick={drop}>Delete</button>
        </div>
      </div>
      {now && <div className="au-what"><span className="muted small">Kept in: {PLACE[now.place]}</span>{now.action.description && <p>{now.action.description}</p>}<ol>{describeAction(now.action).slice(0, 100).map((p, i) => <li key={i}>{p}</li>)}</ol></div>}
      <Problem text={t.error} />
    </Modal>
  )
}

/** Right-click an object > Assign Action. */
export function AssignDialog({ sheetId, id }: { sheetId: string; id: string }): React.JSX.Element {
  const all = useActions(), s = useDoc((x) => x.workbook.getSheet(sheetId)?.props), o = [...(s?.shapes ?? []), ...(s?.images ?? [])].find((x) => x.id === id) as { name?: string; macro?: string } | undefined
  const now = o?.macro ? actionOfMacro(o.macro) : undefined, [pick, setPick] = useState(now ? `${now.place}:${now.action.id}` : ''), t = useTask()
  const chosen = all.find((k) => `${k.place}:${k.action.id}` === pick)
  const vba = o?.macro && !isActionMacro(o.macro) ? o.macro.replace(/^\[\d+\]!/, '') : ''
  if (!o) return <Modal title="Assign Action"><p>This object is no longer there.</p></Modal>
  return (
    <Modal title="Assign Action" width={420} onOk={() => t.go(() => { assignAction(sheetId, id, chosen?.action ?? null); t.close() })}>
      <p>A click on {o.name ? `“${o.name}”` : 'this object'} runs:</p>
      <div className="list-box au-pick" role="listbox" aria-label="Actions" tabIndex={0}>
        <div role="option" aria-selected={!chosen} className={`list-item ${chosen ? '' : 'active'}`} onClick={() => setPick('')}>Nothing</div>
        {all.map((k) => <div key={`${k.place}:${k.action.id}`} role="option" aria-selected={k === chosen} className={`list-item ${k === chosen ? 'active' : ''}`} onClick={() => setPick(`${k.place}:${k.action.id}`)}>{k.place === 'app' ? <AppWindow size={14} /> : <BookOpen size={14} />}<span className="gd-cut">{k.action.name}</span></div>)}
      </div>
      {chosen?.place === 'app' && <p className="muted small">This action is kept in the app on this computer. Copy it to the workbook (Automate &gt; Manage) if others should use the button too.</p>}
      {vba && <p className="muted small">It runs the macro “{vba}” in Excel now. That stops when you choose something else here.</p>}
      <Problem text={t.error} />
    </Modal>
  )
}
