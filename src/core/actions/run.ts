/** Runs an action: every step commits by itself, in the end they are one undo step, and a failing step takes all back. */
import { claudeLabel, executeTool, type ToolContext, type ToolResult } from '../api'
import { parseAddress, type RangeAddress } from '../model/address'
import type { Workbook } from '../model/workbook'
import { describeStep } from './describe'
import { checkInput, fillStep, selectionFillings, type Filled } from './fill'
import { ACTION_LIMITS, SELECTION, type ActionStep, type InputValues, type SavedAction } from './types'

/** Steps the window has to do, since they need the consent and the files it asks main for. */
export const WINDOW_TOOLS: ReadonlySet<string> = new Set(['data_source'])

export interface RunView { activeSheetId: string; selection: ToolContext['selection'] }
export interface RunOptions { action: SavedAction; values: InputValues; origin: 'user' | 'claude'; author: string }

const usesSelection = (v: unknown): boolean => (typeof v === 'string' ? v.toLowerCase().includes(SELECTION) : Array.isArray(v) ? v.some(usesSelection) : !!v && typeof v === 'object' && Object.values(v).some(usesSelection))

/** The values of the inputs, checked; missing ones take their default. */
export function inputFillings(action: SavedAction, values: InputValues, selection: RangeAddress): Map<string, Filled> {
  const out = new Map<string, Filled>()
  const here = selectionFillings(selection, selection.start)[0][1].value
  for (const i of action.inputs ?? []) {
    const given = Object.hasOwn(values, i.name) ? values[i.name] : i.default
    out.set(i.name.toLowerCase(), checkInput(i.name, i.type, i.type === 'range' && given === SELECTION ? here : given, i.choices))
  }
  return out
}

/** The steps as they would run here: for the preview, and for running them. */
export class ActionPlan {
  readonly fillings: Map<string, Filled>
  private readonly by: { dRow: number; dCol: number }
  private readonly areas: RangeAddress[]
  constructor(readonly action: SavedAction, values: InputValues, readonly view: RunView) {
    this.areas = view.selection.ranges.length ? view.selection.ranges : [{ start: view.selection.active, end: view.selection.active }]
    if (this.areas.length > ACTION_LIMITS.areas) throw new Error('Too many areas are selected.')
    this.fillings = inputFillings(action, values, this.areas[this.areas.length - 1])
    const from = action.anchor === undefined ? undefined : parseAddress(action.anchor)
    this.by = from ? { dRow: view.selection.active.row - from.row, dCol: view.selection.active.col - from.col } : { dRow: 0, dCol: 0 }
  }
  /** The calls a step makes: one, or one per selected area. */
  calls(step: ActionStep): Record<string, unknown>[] {
    const areas = usesSelection(step.args) ? this.areas : [this.areas[this.areas.length - 1]]
    return areas.map((area) => {
      const fillings = new Map([...selectionFillings(area, this.view.selection.active), ...this.fillings])
      return fillStep(step, { fillings, ...this.by })
    })
  }
  /** What a step will do here, in words. A step after one that makes something shows {its name}. */
  preview(step: ActionStep): string {
    try { return this.calls(step).slice(0, 20).map((args) => describeStep({ ...step, args })).join('; ') } catch (e) { return `${describeStep(step)} — ${e instanceof Error ? e.message : String(e)}` }
  }
}

export interface StepResult { message?: string }

export class ActionRun {
  private readonly plan: ActionPlan
  private view: RunView
  private moved = false
  private next = 0
  constructor(private readonly wb: Workbook, private readonly o: RunOptions, start: RunView) {
    this.plan = new ActionPlan(o.action, o.values, start)
    this.view = { ...start }
    wb.beginGroup()
  }

  private readonly sheets = new Map<string, string>()
  private track(as: string, sheet: string | undefined): void {
    const id = sheet === undefined ? undefined : this.wb.getSheetByName(sheet)?.id
    if (id === undefined) return
    this.sheets.set(as.toLowerCase(), id)
    this.plan.fillings.set(as.toLowerCase(), { type: 'sheet', value: sheet! })
  }
  /** Sheets that steps made keep their name in the action when a later step gives them another. */
  private renamed(): void {
    for (const [as, id] of this.sheets) { const s = this.wb.getSheet(id); if (s) this.plan.fillings.set(as, { type: 'sheet', value: s.name }) }
  }

  get steps(): number { return this.o.action.steps.length }
  /** The step that comes next, from 0; `steps` when all are done. */
  get position(): number { return this.next }
  /** Whether the window has to do the next step (windowStep). */
  get inWindow(): boolean { return WINDOW_TOOLS.has(this.o.action.steps[this.next]?.tool) }

  private get homeSheet(): string {
    const { wb } = this
    return (wb.getSheet(this.plan.view.activeSheetId) ?? wb.sheets.find((s) => !s.props.hidden) ?? wb.sheets[0]).id
  }

  /** The calls of the next step, for one the window does. */
  windowStep(): Record<string, unknown>[] {
    const i = this.next++, step = this.o.action.steps[i]
    try { return this.plan.calls(step) } catch (e) { throw stepError(i, step, e) }
  }

  /** Do the next step. Throws with its number and words; the caller then cancels. */
  step(): StepResult {
    const i = this.next, step = this.o.action.steps[i]
    if (!step) throw new Error('This action has no more steps.')
    this.next++
    this.renamed()
    try {
      let last: ToolResult = {}
      for (const args of this.plan.calls(step)) last = executeTool(this.context(), step.tool, args)
      if (step.as) {
        const made = step.tool === 'sheet_operation' ? last.sheet : (last.id ?? last.name)
        if (typeof made !== 'string') throw new Error(`This step made nothing that could be called {${step.as}}.`)
        this.plan.fillings.set(step.as.toLowerCase(), { type: step.tool === 'sheet_operation' ? 'sheet' : 'id', value: made })
        this.track(step.as, step.tool === 'sheet_operation' ? made : undefined)
        // A chart sheet or a PivotTable may have made a sheet of its own as well.
        if (step.tool !== 'sheet_operation' && typeof last.sheet === 'string') this.track(`${step.as} sheet`, last.sheet)
      }
      return { message: typeof last.message === 'string' ? last.message : undefined }
    } catch (e) {
      throw stepError(i, step, e)
    }
  }

  private context(): ToolContext {
    const run = this, { origin, author } = this.o
    const ctx: ToolContext = {
      wb: this.wb, dirty: true, by: { origin, author },
      // A step without a sheet is for the sheet where the action began, wherever earlier steps went.
      activeSheetId: this.homeSheet, selection: this.plan.view.selection,
      setActiveSheet(id) { ctx.activeSheetId = id; run.view = { ...run.view, activeSheetId: id }; run.moved = true },
      setSelection(selection) { ctx.selection = selection; run.view = { ...run.view, selection }; run.moved = true },
      replaceWorkbook() { throw new Error('An action cannot replace the workbook.') }
    }
    return ctx
  }

  finish(): { changed: boolean; view?: RunView } {
    const changed = this.wb.endGroup(this.o.origin === 'claude' ? claudeLabel(this.wb, `action ${this.o.action.name}`) : this.o.action.name, this.o.origin)
    return { changed, ...(this.moved && this.wb.getSheet(this.view.activeSheetId) ? { view: this.view } : {}) }
  }

  cancel(): void { this.wb.cancelGroup() }
}

export const stepError = (i: number, step: ActionStep, e: unknown): Error => new Error(`Step ${i + 1} (${describeStep(step)}): ${e instanceof Error ? e.message : String(e)}`)

/** The whole action at once, for callers without steps of their own to do in between. */
export function runAction(wb: Workbook, o: RunOptions, start: RunView): { changed: boolean; view?: RunView } {
  const run = new ActionRun(wb, o, start)
  try {
    for (let i = 0; i < run.steps; i++) run.step()
  } catch (e) {
    run.cancel()
    throw e
  }
  return run.finish()
}
