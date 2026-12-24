import { create } from 'zustand'
import type { ToolRequest } from '@core/api/protocol'
import { useDoc } from '../state/doc'
interface Approval { id: string; description: string; expires: number }
export const useApprovals = create<{ items: Approval[] }>(() => ({ items: [] }))
const waiters = new Map<string, { resolve(value: boolean): void; timer: ReturnType<typeof setTimeout> }>()
export function resolveApproval(id: string, approved: boolean): void {
  const waiter = waiters.get(id); if (!waiter) return
  clearTimeout(waiter.timer); waiters.delete(id)
  useApprovals.setState(s => ({ items: s.items.filter(x => x.id !== id) })); waiter.resolve(approved)
}
export function cancelApprovals(): void { for (const id of waiters.keys()) resolveApproval(id, false) }
export function needsApproval(tool: string, args: Record<string, unknown>): boolean {
  if (['clear_range', 'replace', 'create_new_workbook'].includes(tool)) return true
  if (tool === 'merge_cells' && args.mode !== 'unmerge') return true
  if ((tool === 'sheet_operation' || tool === 'insert_delete') && args.action === 'delete') return true
  if (tool === 'table' && (args.action === 'delete_rows' || args.action === 'delete_columns')) return true
  if (tool === 'pivot_table' && (args.action === 'delete' || args.overwrite === true)) return true
  if (['advanced_filter', 'consolidate', 'analysis_tool'].includes(tool) && args.overwrite === true) return true
  if (tool === 'protection' && args.action !== 'status') return true
  if (tool === 'shape' && (args.action === 'delete' || (args.data as { slicer?: { overwrite?: unknown } } | undefined)?.slicer?.overwrite === true)) return true
  if (tool === 'sheet_operation' && args.action === 'delete_view') return true
  if (tool === 'comment' && (args.action === 'delete' || args.action === 'convert_note' || ((args.action ?? 'note') === 'note' && !String(args.text ?? '').trim()))) return true
  if (tool === 'apply_operations' && Array.isArray(args.operations)) return args.operations.some(op => needsApproval(op.tool, op.args))
  return false
}
/** Names of the objects a tool names by id. */
function namesOf(args: Record<string, unknown>): string {
  const ids = new Set([args.id, ...(Array.isArray(args.ids) ? args.ids : [])])
  return useDoc.getState().workbook.sheets.flatMap((s) => [...(s.props.shapes ?? []), ...s.props.images, ...s.props.charts].filter((o) => ids.has(o.id)).map((o) => o.name ?? 'object')).join(', ')
}
/** `words`: what is asked, when the tool and its place do not say enough. */
export function requestApproval(request: ToolRequest, words?: string): Promise<boolean> {
  return new Promise(resolve => {
    const timer = setTimeout(() => resolveApproval(request.requestId, false), Math.max(0, request.deadline - Date.now() - 500))
    waiters.set(request.requestId, { resolve, timer })
    const own = request.tool === 'shape' || request.tool === 'comment', target = (request.tool === 'shape' && namesOf(request.args)) || (request.args.range ?? request.args.sheet ?? '')
    useApprovals.setState(s => ({ items: [...s.items, { id: request.requestId, description: words ?? `${request.tool.replaceAll('_', ' ')}${own ? ` (${String(request.args.action ?? 'delete note').replaceAll('_', ' ')})` : ''}${target ? `: ${target}` : ''}`, expires: request.deadline }] }))
  })
}
