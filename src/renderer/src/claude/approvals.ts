import { create } from 'zustand'
import type { ToolRequest } from '@core/api/protocol'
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
  if (tool === 'apply_operations' && Array.isArray(args.operations)) return args.operations.some(op => needsApproval(op.tool, op.args))
  return false
}
export function requestApproval(request: ToolRequest): Promise<boolean> {
  return new Promise(resolve => {
    const timer = setTimeout(() => resolveApproval(request.requestId, false), Math.max(0, request.deadline - Date.now() - 500))
    waiters.set(request.requestId, { resolve, timer })
    const target = request.args.range ?? request.args.sheet ?? ''
    useApprovals.setState(s => ({ items: [...s.items, { id: request.requestId, description: `${request.tool.replaceAll('_', ' ')}${target ? `: ${target}` : ''}`, expires: request.deadline }] }))
  })
}
