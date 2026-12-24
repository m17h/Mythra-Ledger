/** The arguments of a step as fields of a form, from the schema of its tool. */
import { actionTools, readsOnly, type ActionStep } from '@core/actions'
import { toolRegistry, type ToolName } from '@core/api/schemas'
import { boxNumber, typedNumber } from '@core/commands/boxText'
import type { z } from 'zod'

export interface FieldInfo { key: string; kind: 'choice' | 'flag' | 'number' | 'text' | 'cells' | 'data'; options?: string[]; required: boolean }
type Def = { type: string; innerType?: z.ZodType; entries?: Record<string, string> }
const defOf = (s: z.ZodType): Def => (s as unknown as { def: Def }).def

export function fieldsOf(tool: string): FieldInfo[] {
  if (!(actionTools as string[]).includes(tool)) return []
  return Object.entries((toolRegistry[tool as ToolName].schema as z.ZodObject).shape).map(([key, schema]) => {
    let d = defOf(schema as z.ZodType), required = true
    while (d.innerType) { if (d.type !== 'nullable') required = false; d = defOf(d.innerType) }
    if (d.type === 'enum') {
      const options = Object.keys(d.entries!).filter((o) => key !== 'action' || !readsOnly(tool, { action: o }))
      return { key, kind: 'choice', options, required }
    }
    return { key, kind: d.type === 'boolean' ? 'flag' : d.type === 'number' ? 'number' : d.type === 'string' ? 'text' : tool === 'write_range' && key === 'values' ? 'cells' : 'data', required }
  })
}
export const words = (key: string): string => { const t = key.replace(/_/g, ' ').replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase(); return t[0].toUpperCase() + t.slice(1) }
export const toolNames = (): [string, string][] => actionTools.map((t) => [t, words(t)] as [string, string]).sort((a, b) => a[1].localeCompare(b[1]))

const PLACEHOLDER = /\{[^{}]+\}/
const plain = (v: unknown): boolean => Array.isArray(v) && v.every((r) => Array.isArray(r) && r.every((x) => x === null || (typeof x !== 'object' && !/[\t\n\r]/.test(String(x)) && !(typeof x === 'string' && x !== '' && /^(?:true|false|null)$/i.test(x)))))
/** What the box of a field shows. */
export function shownValue(f: FieldInfo, v: unknown): string {
  if (v === undefined) return ''
  if (f.kind === 'number' && typeof v === 'number') return boxNumber(v)
  if (f.kind === 'cells' && plain(v)) return (v as unknown[][]).map((r) => r.map((x) => (x === null ? '' : String(x))).join('\t')).join('\n')
  return f.kind === 'data' || f.kind === 'cells' || typeof v === 'object' ? JSON.stringify(v, null, 1) : String(v)
}
/** The value typed into a box. Throws with what is wrong. */
export function typedValue(f: FieldInfo, text: string): unknown {
  if (f.kind === 'number') {
    if (PLACEHOLDER.test(text)) return text
    const n = typedNumber(text)
    if (!Number.isFinite(n)) throw new Error(`${words(f.key)}: “${text}” is not a number.`)
    return n
  }
  if (f.kind === 'cells' && !/^\s*\[\s*\[/.test(text)) return text.split('\n').map((r) => r.split('\t'))
  if (f.kind === 'data' || f.kind === 'cells') { try { return JSON.parse(text) } catch { throw new Error(`${words(f.key)} is not written correctly.`) } }
  return text
}
/** A new step, with what the tool needs at least. */
export function newStep(tool: string): ActionStep {
  const args: Record<string, unknown> = {}
  for (const f of fieldsOf(tool)) if (f.key === 'range') args.range = '{selection}'; else if (f.required) args[f.key] = f.kind === 'choice' ? f.options![0] : f.kind === 'flag' ? true : f.kind === 'number' ? 1 : f.kind === 'cells' ? [['']] : f.kind === 'data' ? [] : ''
  return { tool, args }
}
