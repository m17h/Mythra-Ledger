/**
 * Running saved actions where the document lives (docOps.ts). An action runs in portions, so that
 * the window can show how far it is, stop it, and do the steps that need it (files and addresses,
 * which only the user's own consent opens). Between portions the undo steps stay grouped: in the
 * end they are one, or none of them happened.
 */
import { ActionPlan, ActionRun, parseAction, stepError, type InputValues, type SavedAction } from '@core/actions'
import { claudeLabel } from '@core/api'
import type { Workbook } from '@core/model/workbook'
import type { DocOp, OpContext, OpResult } from './docOps'

export interface ActionStart { action: SavedAction; values: InputValues; origin: 'user' | 'claude'; author: string }
/**
 * Where a run is. With `window`: the window has to do step `at` with these arguments, then go on.
 * With `done` it is over, and whether it changed anything.
 */
export interface ActionProgress { at: number; steps: number; window?: Record<string, unknown>[]; done?: boolean; changed?: boolean }

/** A portion gives the window a chance to paint and to stop. */
const PORTION_MS = 60
const runs = new WeakMap<Workbook, ActionRun>()

/** Between two portions no other window of the document may change it: that would become part of the action. */
export const actionRunning = (wb: Workbook): boolean => runs.has(wb)

const viewOf = (c: OpContext) => ({ activeSheetId: c.sheetId, selection: c.selection })
const current = (wb: Workbook): ActionRun => { const run = runs.get(wb); if (!run) throw new Error('This action is no longer running.'); return run }
const stop = (wb: Workbook): void => { const run = runs.get(wb); runs.delete(wb); run?.cancel() }

/** The next steps. After the last one they all become one undo step at once: nothing comes in between. */
function portion(wb: Workbook): OpResult {
  const run = current(wb), until = performance.now() + PORTION_MS
  try {
    while (run.position < run.steps) {
      if (run.inWindow) { const at = run.position; return { value: { at, steps: run.steps, window: run.windowStep() } satisfies ActionProgress } }
      run.step()
      if (performance.now() > until) return { value: { at: run.position, steps: run.steps } satisfies ActionProgress }
    }
  } catch (e) { stop(wb); throw e }
  runs.delete(wb)
  const { changed, view } = run.finish()
  return { value: { at: run.steps, steps: run.steps, done: true, changed } satisfies ActionProgress, ...(view ? { activeSheetId: view.activeSheetId, selection: view.selection } : {}) }
}

export const ACTION_OPS: Record<string, DocOp> = {
  /** Checks the action and its inputs and does the first steps. Nothing has changed when it throws. */
  actionStart: { run: (c, arg) => {
    const a = arg as ActionStart
    // One that was left behind (its window reloaded) never stays half done.
    stop(c.wb)
    runs.set(c.wb, new ActionRun(c.wb, { action: parseAction(a.action), values: a.values, origin: a.origin === 'claude' ? 'claude' : 'user', author: String(a.author) }, viewOf(c)))
    return portion(c.wb)
  } },
  /** Goes on, after a step of the window or a portion. */
  actionNext: { run: ({ wb }) => portion(wb) },
  /** Takes everything back. Harmless when nothing runs. */
  actionCancel: { run: ({ wb }) => { stop(wb) } }
}

export const ACTION_QUERIES: Record<string, (c: OpContext, arg: unknown) => unknown> = {
  /** A label for an undo step made for Claude from the window: its undo tool finds it where the document lives. */
  claudeLabel: (c, name) => claudeLabel(c.wb, String(name)),
  /** What each step would do here, in words. */
  actionPreview: (c, arg) => {
    const a = arg as { action: SavedAction; values: InputValues }, action = parseAction(a.action), plan = new ActionPlan(action, a.values, viewOf(c))
    return action.steps.map((s, i) => { try { return plan.preview(s) } catch (e) { return stepError(i, s, e).message } })
  }
}
