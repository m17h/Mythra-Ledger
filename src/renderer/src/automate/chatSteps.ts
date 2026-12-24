/** Save as Action in the Claude panel: what Claude did in an answer, as steps. */
import { describeStep, parseAction, readsOnly, type ActionStep } from '@core/actions'

export interface DoneCall { tool: string; args: Record<string, unknown>; result?: Record<string, unknown>; error?: string; done: boolean }
type Call = { tool: string; args: Record<string, unknown>; result?: Record<string, unknown> }

const flat = (c: DoneCall): Call[] => {
  if (!c.done || c.error) return []
  if (c.tool !== 'apply_operations') return [c]
  const results = Array.isArray(c.result?.results) ? (c.result.results as { result?: Record<string, unknown> }[]) : []
  return (Array.isArray(c.args.operations) ? (c.args.operations as Call[]) : []).map((o, i) => ({ tool: o.tool, args: o.args ?? {}, result: results[i]?.result ?? (results[i] as Record<string, unknown> | undefined) }))
}
/** Whether an answer has something to save. */
export const hasSteps = (calls: readonly DoneCall[]): boolean => calls.some((c) => flat(c).some((x) => !readsOnly(x.tool, x.args) && x.tool !== 'action' && x.tool !== 'undo' && x.tool !== 'redo'))

export function chatSteps(calls: readonly DoneCall[]): { steps: ActionStep[]; cannot: string[] } {
  const steps: ActionStep[] = [], cannot: string[] = [], made = new Map<string, string>(), counts = new Map<string, number>()
  const known = (v: unknown): unknown => {
    if (typeof v === 'string') return made.get(v) ?? v
    if (Array.isArray(v)) return v.map(known)
    return v && typeof v === 'object' ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, known(x)])) : v
  }
  for (const c of calls.flatMap(flat)) {
    if (readsOnly(c.tool, c.args)) continue
    if (c.tool === 'undo') { steps.pop(); continue }
    const step: ActionStep = { tool: c.tool, args: known(c.args) as Record<string, unknown> }
    try {
      // Names of earlier steps are not known to this check of one step alone.
      let text = JSON.stringify(step.args)
      for (const m of made.values()) text = text.replaceAll(m, 'x')
      parseAction({ name: 'x', steps: [{ tool: step.tool, args: JSON.parse(text) as Record<string, unknown> }] })
    } catch (e) {
      const why = (e instanceof Error ? e.message : String(e)).replace(/^Step 1[^:]*: /, '')
      cannot.push(/cannot be a step/.test(why) ? c.tool.replaceAll('_', ' ') : `${describeStep(step).toLowerCase()} (${why})`)
      continue
    }
    // Something later steps name by an id that only exists this time.
    const id = c.result?.id
    if (typeof id === 'string' && (c.args.action === 'add' || c.args.action === 'create')) {
      const kind = c.tool === 'chart' ? 'Chart' : c.tool === 'pivot_table' ? 'PivotTable' : c.tool === 'table' ? 'Table' : 'Object', n = (counts.get(kind) ?? 0) + 1
      counts.set(kind, n)
      step.as = `${kind} ${n}`
      made.set(id, `{${step.as}}`)
    }
    steps.push(step)
  }
  const text = JSON.stringify(steps.map((s) => s.args))
  for (const s of steps) if (s.as && !text.includes(`{${s.as}}`)) delete s.as
  return { steps, cannot: [...new Set(cannot)] }
}
