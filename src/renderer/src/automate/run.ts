/**
 * Running saved actions from the window: with the question before the first run of an action that
 * came with a workbook, the inputs, a progress window that can stop it, and the steps that read
 * files or addresses, which need the user's consent. The document does the rest (host/actionOps.ts).
 */
import { create } from 'zustand'
import { describeStep, stepError, type InputValues, type SavedAction } from '@core/actions'
import { authorName } from '../comments/actions'
import { navigationUnchanged } from '../commands/actions'
import { cancelRefresh } from '../data/queries'
import { askForSources, sourceStep } from '../data/sourceSteps'
import { blockIfLoading, busyWith, setBusy } from '../files/loadingState'
import type { ActionProgress } from '../host/actionOps'
import type { OpResult } from '../host/docOps'
import { hostClient } from '../host/current'
import { docOp } from '../host/route'
import { errorText } from '../state/helpers'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { isAttached } from '../windows/attached'
import { pass } from '../windows/windows'
import { isAllowed, type Kept } from './library'

interface RunState { name: string; at: number; steps: number; now: string; stopping: boolean }
/** What runs now, for the progress window. */
export const useActionRun = create<{ run: RunState | null }>(() => ({ run: null }))
let idle: Promise<unknown> = Promise.resolve()
/** Resolves when no action runs. */
export const actionsIdle = async (): Promise<void> => { while (busyWith() !== null) await idle.catch(() => undefined) }

export class Stopped extends Error { constructor() { super('The action was stopped. Nothing was changed.') } }
export function stopAction(): void {
  const { run } = useActionRun.getState()
  if (!run) return
  useActionRun.setState({ run: { ...run, stopping: true } })
  cancelRefresh()
}

/** After this long the progress window comes up; most actions are done before. */
const SHOW_AFTER = 250

/** Run it now. The inputs are known, and the user allowed it. Throws with the failing step; nothing has changed then. */
/** `until`: the time by which it has to be done (a tool call that is waited for). */
export function performAction(action: SavedAction, values: InputValues, origin: 'user' | 'claude', until = Infinity): Promise<{ changed: boolean }> {
  if (useUi.getState().editing) return Promise.reject(new Error('Finish editing the cell first.'))
  if (busyWith() !== null) return Promise.reject(new Error(`${busyWith()} is still running.`))
  if (blockIfLoading()) return Promise.reject(new Error('The workbook is still opening.'))
  setBusy(`“${action.name}”`)
  const work = perform(action, values, origin, until).finally(() => { setBusy(null); useActionRun.setState({ run: null }); if (useUi.getState().dialog?.type === 'actionProgress') useUi.getState().closeDialog() })
  idle = work
  return work
}

async function perform(action: SavedAction, values: InputValues, origin: 'user' | 'claude', until: number): Promise<{ changed: boolean }> {
  const wb = useDoc.getState().workbook, since = Date.now(), outside = action.steps.filter((s) => s.tool === 'data_source')
  if (outside.length && !await askForSources(wb, outside.map((s) => s.args), `The action “${action.name}”`)) throw new Error('Reading the data was not allowed. Nothing was changed.')
  const show = (p: ActionProgress) => useActionRun.setState((s) => ({ run: { name: action.name, at: p.at, steps: p.steps, now: action.steps[p.at] ? describeStep(action.steps[p.at]) : '', stopping: s.run?.stopping ?? false } }))
  const check = () => {
    if (useDoc.getState().workbook !== wb) throw new Error('Another workbook was opened. Nothing was changed.')
    if (useActionRun.getState().run?.stopping) throw new Stopped()
    if (Date.now() > until) throw new Error('The action took too long. Nothing was changed.')
  }
  const window = () => { if (!useUi.getState().dialog) useUi.getState().openDialog({ type: 'actionProgress' }) }
  show({ at: 0, steps: action.steps.length })
  check()
  const timer = setTimeout(window, SHOW_AFTER), still = navigationUnchanged()
  try {
    let r: OpResult = await docOp('actionStart', { action, values, origin, author: authorName() }), p = r.value as ActionProgress
    while (!p.done) {
      check()
      show(p)
      if (Date.now() - since > SHOW_AFTER) window()
      if (p.window) for (const args of p.window) {
        try { await sourceStep(wb, args) } catch (e) { check(); throw stepError(p.at, action.steps[p.at], e) }
        check()
      }
      // Lets the window paint, and Stop be clicked.
      await new Promise((ok) => setTimeout(ok, 0))
      check()
      r = await docOp('actionNext')
      p = r.value as ActionProgress
    }
    const doc = useDoc.getState()
    if (doc.workbook === wb && still()) {
      if (r.activeSheetId && wb.getSheet(r.activeSheetId)) doc.setActiveSheet(r.activeSheetId)
      if (r.selection) useDoc.getState().setSelection(r.selection)
    }
    return { changed: !!p.changed }
  } catch (e) {
    if (useDoc.getState().workbook === wb) await docOp('actionCancel')
    throw e
  } finally { clearTimeout(timer) }
}

/** The user wants to run it: asks what has to be asked, runs, and shows what went wrong. */
export async function runKept(kept: Kept, values?: InputValues): Promise<void> {
  if (blockIfLoading() || useUi.getState().editing) return
  if (!values && (kept.action.inputs?.length || !await isAllowed(kept))) return useUi.getState().openDialog({ type: 'actionRun', kept })
  // The window with the document runs it, on the sheet and selection of this one: it can stop it, and reads what it needs from outside.
  if (isAttached()) {
    await hostClient()?.barrier()
    return pass('automate.run', { kept, values: values ?? {} }, { front: false, here: true })
  }
  try {
    const { changed } = await performAction(kept.action, values ?? {}, 'user')
    useUi.getState().set({ status: changed ? `“${kept.action.name}” is done` : `“${kept.action.name}” changed nothing` })
  } catch (e) {
    if (e instanceof Stopped) useUi.getState().set({ status: e.message })
    else void useUi.getState().showMessage(kept.action.name, `${errorText(e)}\n\nNothing was changed.`.replace(/(Nothing was changed\.)\s+\1/, '$1'))
  }
}
