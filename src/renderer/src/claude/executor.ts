import { executeTool, type ToolContext } from '@core/api'
import type { ToolRequest } from '@core/api/protocol'
import { useDoc } from '../state/doc'
import { cancelApprovals, needsApproval, requestApproval, resolveApproval } from './approvals'

let started = false
/** Lifetime is the renderer's, not the dock's: closing the dock must not strand MCP calls. */
export function ensureClaudeExecutor(): void {
  if (started || !window.api?.claude?.onToolRequest) return
  started = true
  const cancelled = new Set<string>()
  const completed = new Map<string, { result?: Record<string, unknown>; error?: string }>()
  let currentSession = ''
  let replacingFromTool = false
  const staleSessions = new Set<string>()
  window.api.claude.onEvent(event => {
    if (event.type === 'session') {
      currentSession = event.id
      // Explicit history resume starts a new agent against the current document.
      // Only the previous, cancelled incarnation of this chat was stale.
      staleSessions.delete(event.id)
    }
  })
  window.api.claude.onToolCancel(id => { cancelled.add(id); resolveApproval(id, false); if (cancelled.size > 500) cancelled.delete(cancelled.values().next().value!) })
  window.api.claude.onToolRequest(async (request: ToolRequest) => {
    const { requestId } = request
    if (completed.has(requestId)) { window.api.claude.respondToTool({ requestId, ...completed.get(requestId) }); return }
    if (cancelled.has(requestId) || staleSessions.has(request.sessionId) || Date.now() > request.deadline) { window.api.claude.respondToTool({ requestId, error: 'Cancelled, expired, or stale-document tool request.' }); return }
    try {
      const workbook = useDoc.getState().workbook
      if (needsApproval(request.tool, request.args) && !await requestApproval(request)) throw new Error('User declined or confirmation expired. No changes made.')
      if (cancelled.has(requestId) || staleSessions.has(request.sessionId) || Date.now() > request.deadline || workbook !== useDoc.getState().workbook) throw new Error('Tool cancelled or document changed before approval. No changes made.')
      const state = useDoc.getState()
      const ctx: ToolContext = {
        wb: state.workbook, activeSheetId: state.activeSheetId, selection: state.selection, dirty: state.dirty,
        setActiveSheet: state.setActiveSheet, setSelection: state.setSelection, replaceWorkbook: wb => { replacingFromTool = true; try { state.setWorkbook(wb) } finally { replacingFromTool = false } }
      }
      // Synchronous + transactional: stop cannot interrupt half a committed workbook change.
      const result = executeTool(ctx, request.tool, request.args)
      completed.set(requestId, { result })
      window.api.claude.respondToTool({ requestId, result })
    } catch (err) {
      const error = err instanceof Error ? err.message : String(err)
      completed.set(requestId, { error }); window.api.claude.respondToTool({ requestId, error })
    }
    if (completed.size > 200) completed.delete(completed.keys().next().value!)
  })
  // An old model response must never act on a freshly opened/replaced document.
  useDoc.subscribe((state, previous) => {
    if (state.workbook !== previous.workbook && !replacingFromTool) {
      if (currentSession) staleSessions.add(currentSession)
      cancelApprovals()
      currentSession = ''
      void window.api.claude.newChat().catch(() => {})
    }
  })
}
export function liveContext(): Record<string, unknown> {
  const state = useDoc.getState()
  return executeTool({ wb: state.workbook, activeSheetId: state.activeSheetId, selection: state.selection, setActiveSheet: state.setActiveSheet, setSelection: state.setSelection, replaceWorkbook: state.setWorkbook }, 'get_selection', {})
}
export function jumpToRange(sheet: string, range: string): void {
  const state = useDoc.getState()
  executeTool({ wb: state.workbook, activeSheetId: state.activeSheetId, selection: state.selection, setActiveSheet: state.setActiveSheet, setSelection: state.setSelection, replaceWorkbook: state.setWorkbook }, 'select_range', { sheet, range })
}
