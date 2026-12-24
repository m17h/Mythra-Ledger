/** Checks actions that come from outside (a workbook, a file, Claude, the editor) before anything uses them. */
import { z } from 'zod'
import { toolRegistry, type ToolName } from '../api/schemas'
import { filterColumns } from '../api/auditSchemas'
import { ruleSchema, validationSchema } from '../api/definitions'
import { pageSettings, sparklineLook } from '../api/dataSchemas'
import { styleSchema } from '../api/schemas'
import { shapeData } from '../api/objectSchemas'
import { newId } from '../model/workbook'
import { parseAddress } from '../model/address'
import { describeStep } from './describe'
import { checkInput, fillStep, selectionFillings, type Filled } from './fill'
import { mapRefs, PLACEHOLDERS, TOOL_REFS } from './refs'
import { ACTION_LIMITS as L, CELL, SELECTION, type ActionInput, type ActionStep, type SavedAction } from './types'

/** Tools a step may call. Everything else reads, belongs to a conversation, or acts outside the workbook. */
export const actionTools = Object.keys(TOOL_REFS) as ToolName[]
const allowed = new Set<string>(actionTools)
/** What these tools can do that is no step: answers for Claude only. */
const NO_STEP: Record<string, ReadonlySet<string>> = {
  data_source: new Set(['list', 'create', 'update', 'delete', 'preview', 'break_links']),
  solver: new Set(['model']), check_errors: new Set(['list']), pivot_table: new Set(['fields', 'list']), protection: new Set(['status']), page_setup: new Set(['get'])
}
const READS = new Set(['list', 'help'])
/** Tools for a conversation: they look at the workbook, or are about the app. */
const LOOKS = new Set(['get_workbook_overview', 'get_selection', 'read_range', 'find', 'trace_formula', 'evaluate_formula', 'version_history'])
/** Whether a call only looks at something: nothing an action could repeat. */
export function readsOnly(tool: string, args: Record<string, unknown>): boolean {
  const action = String(args.action ?? '')
  return LOOKS.has(tool) || READS.has(action) || (tool === 'action' && action === 'get') || (tool !== 'data_source' ? !!NO_STEP[tool]?.has(action) : action === 'preview')
}

const NAME = /^[\p{L}_][\p{L}\p{N}_-]*( [\p{L}\p{N}_-]+)*$/u
const RESERVED = new Set([SELECTION.slice(1, -1), CELL.slice(1, -1), 'true', 'false'])
/** Why a name cannot be used for an input or a result; null when it can. */
export function inputNameProblem(name: string): string | null {
  if (!NAME.test(name) || name.length > 40) return `“${name.slice(0, 40)}”: use letters, digits and spaces, beginning with a letter.`
  if (RESERVED.has(name.toLowerCase())) return `“${name}” is reserved.`
  if (name.split(' ').some((w) => parseAddress(w))) return `“${name}” looks like a cell.`
  return null
}

const inputSchema = z.strictObject({
  name: z.string().min(1).max(40), type: z.enum(['range', 'text', 'number', 'choice', 'date']), prompt: z.string().max(L.text).optional(),
  choices: z.array(z.string().min(1).max(255)).min(1).max(L.choices).optional(), default: z.union([z.string().max(32767), z.number()]).optional()
})
const stepSchema = z.strictObject({ tool: z.string().max(64), args: z.record(z.string(), z.unknown()), fixed: z.literal(true).optional(), as: z.string().min(1).max(40).optional() })
const SHORTCUT = /^Mod(\+Alt)?\+Shift(\+Alt)?\+[A-Z0-9]$/
const actionSchema = z.strictObject({
  id: z.string().regex(/^[A-Za-z0-9_-]{1,64}$/).optional(), name: z.string().trim().min(1).max(L.name), description: z.string().max(L.text).optional(), shortcut: z.string().regex(SHORTCUT, 'A shortcut is Ctrl+Shift and a letter or digit.').optional(),
  inputs: z.array(inputSchema).max(L.inputs).optional(), anchor: z.string().max(12).optional(), steps: z.array(stepSchema).min(1).max(L.steps)
})

const say = (e: unknown): string => (e instanceof z.ZodError ? e.issues.slice(0, 3).map((i) => `${i.path.length ? `${i.path.join('.')}: ` : ''}${i.message}`).join('; ') : e instanceof Error ? e.message : String(e))

/** A value of the right type, to check steps with before anything is entered. */
const sample = (i: ActionInput): Filled => (i.type === 'number' ? { type: 'number', value: 1 } : i.type === 'range' ? { type: 'range', value: 'A1' } : i.type === 'date' ? { type: 'date', value: '2026-01-31' } : { type: i.type, value: i.choices?.[0] ?? 'x' })

/** Parts that the tools take loosely and check themselves. */
function checkInside(tool: string, a: Record<string, unknown>): void {
  const has = (k: string) => a[k] !== undefined && a[k] !== null
  if (tool === 'conditional_format' && has('rules')) for (const r of a.rules as unknown[]) ruleSchema.parse(r)
  if (tool === 'data_validation' && has('data') && a.action === 'add') validationSchema.parse(a.data)
  if (tool === 'table' && has('columns')) filterColumns.parse(a.columns)
  if (tool === 'cell_style' && has('style')) styleSchema.parse(a.style)
  if (tool === 'shape' && has('data')) shapeData.parse(a.data)
  const kept = (v: unknown) => Object.fromEntries(Object.entries(v as object).filter(([, x]) => x !== null))
  if (tool === 'page_setup' && has('data')) pageSettings.partial().parse(kept(a.data))
  if (tool === 'sparkline' && has('look')) sparklineLook.parse(kept(a.look))
}

function checkStep(step: ActionStep, fillings: ReadonlyMap<string, Filled>): void {
  if (!allowed.has(step.tool) || !Object.hasOwn(toolRegistry, step.tool)) throw new Error(`“${step.tool.slice(0, 64)}” cannot be a step.`)
  const args = fillStep(step, { fillings, dRow: 0, dCol: 0 }), action = String(args.action ?? '')
  if (READS.has(action) || NO_STEP[step.tool]?.has(action)) throw new Error(`${step.tool.replaceAll('_', ' ')} (${action}) only reads and cannot be a step.`)
  const schema = toolRegistry[step.tool as ToolName].schema as z.ZodObject
  const unknown = Object.keys(args).find((k) => !Object.hasOwn(schema.shape, k))
  if (unknown) throw new Error(`Unknown field: ${unknown.slice(0, 64)}`)
  mapRefs(step.tool, args, (v, kind) => {
    const open = typeof v === 'string' && kind !== 'typed' && kind !== 'either' ? new RegExp(PLACEHOLDERS.source, 'u').exec(v) : null
    if (open && kind !== 'formula') throw new Error(`Nothing is called ${open[0]} here.`)
    return v
  })
  schema.parse(args)
  checkInside(step.tool, args)
}

/** The action, cleaned, or an error that says which step is wrong. Nothing of `raw` is trusted. */
export function parseAction(raw: unknown): SavedAction {
  let size: number
  try { size = JSON.stringify(raw)?.length ?? 0 } catch { throw new Error('This is not an action.') }
  if (size > L.size) throw new Error('This action is too large.')
  if (Array.isArray((raw as SavedAction | null)?.steps) && (raw as SavedAction).steps.length > L.steps) throw new Error(`An action can have at most ${L.steps} steps.`)
  let a: z.infer<typeof actionSchema>
  try { a = actionSchema.parse(raw) } catch (e) { throw new Error(`This action is not valid. ${say(e)}`) }
  const fillings = new Map<string, Filled>(selectionFillings({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, { row: 0, col: 0 }))
  const take = (name: string, f: Filled) => {
    const problem = inputNameProblem(name) ?? (fillings.has(name.toLowerCase()) ? `“${name}” is used twice.` : null)
    if (problem) throw new Error(problem)
    fillings.set(name.toLowerCase(), f)
  }
  for (const i of a.inputs ?? []) {
    take(i.name, sample(i))
    if (i.type === 'choice' && !i.choices) throw new Error(`${i.name}: a choice needs entries to choose from.`)
    if (i.default !== undefined && !(i.type === 'range' && i.default === SELECTION)) checkInput(i.name, i.type, i.default, i.choices)
  }
  if (a.anchor !== undefined && !parseAddress(a.anchor)) throw new Error('The starting cell of this action is not valid.')
  a.steps.forEach((s, i) => {
    try {
      checkStep(s, fillings)
      if (s.as) {
        take(s.as, { type: s.tool === 'sheet_operation' ? 'sheet' : 'id', value: 'x' })
        if (s.tool !== 'sheet_operation') fillings.set(`${s.as} sheet`.toLowerCase(), { type: 'sheet', value: 'x' })
      }
    } catch (e) { throw new Error(`Step ${i + 1}${allowed.has(s.tool) ? ` (${describeStep(s)})` : ''}: ${say(e)}`) }
  })
  return { ...JSON.parse(JSON.stringify(a)) as typeof a, id: a.id ?? newId('action') }
}

/** Everything valid in a list from a file; what is not is counted, never half used. */
export function parseActions(raw: unknown): { actions: SavedAction[]; bad: string[] } {
  const actions: SavedAction[] = [], bad: string[] = [], ids = new Set<string>()
  if (!Array.isArray(raw)) return { actions, bad }
  let total = 0
  for (const one of raw.slice(0, L.actions)) {
    try {
      const a = parseAction(one)
      total += JSON.stringify(a).length
      if (total > L.total) throw new Error('There are too many actions.')
      if (ids.has(a.id)) a.id = newId('action')
      ids.add(a.id)
      actions.push(a)
    } catch (e) { bad.push(say(e)) }
  }
  if (raw.length > L.actions) bad.push(`Only the first ${L.actions} actions are used.`)
  return { actions, bad }
}

/** What an action does, as one text: two actions with the same key do the same. For remembering what the user allowed. */
export function actionKey(a: SavedAction): string {
  const sorted = (v: unknown): unknown => (Array.isArray(v) ? v.map(sorted) : v && typeof v === 'object' ? Object.fromEntries(Object.entries(v).sort(([x], [y]) => (x < y ? -1 : x > y ? 1 : 0)).map(([k, x]) => [k, sorted(x)])) : v)
  return JSON.stringify(sorted({ name: a.name, inputs: a.inputs ?? [], anchor: a.anchor ?? null, steps: a.steps }))
}
export async function actionHash(a: SavedAction): Promise<string> {
  const bytes = new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(actionKey(a))))
  return [...bytes].map((b) => b.toString(16).padStart(2, '0')).join('')
}

export const ACTION_FILE = 'mythra-ledger-action'
export const exportActions = (list: SavedAction[]): string => JSON.stringify({ format: ACTION_FILE, version: 1, actions: list }, null, 2)
/** Actions of a file made by exportActions. Throws when it is something else. */
export function importActions(text: string): { actions: SavedAction[]; bad: string[] } {
  if (text.length > L.total * 2) throw new Error('This file is too large.')
  let v: unknown
  try { v = JSON.parse(text) } catch { throw new Error('This file does not contain actions.') }
  const f = v as { format?: unknown; version?: unknown; actions?: unknown } | null
  if (!f || typeof f !== 'object' || f.format !== ACTION_FILE) throw new Error('This file does not contain actions.')
  if (f.version !== 1) throw new Error('This file was made by a newer version of Mythra Ledger.')
  const r = parseActions(f.actions)
  if (!r.actions.length) throw new Error(r.bad[0] ?? 'This file does not contain actions.')
  // Never the ids of the file: they could name actions that buttons here already run.
  return { actions: r.actions.map((a) => ({ ...a, id: newId('action') })), bad: r.bad }
}
