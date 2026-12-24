import { executeTool, type ToolContext } from '@core/api'
import type { ToolRequest } from '@core/api/protocol'
import { useDoc } from '../state/doc'
import { isWindowTool } from '@core/api/windowSchemas'
import { actionsIdle } from '../automate/run'
import { report, tapped } from '../host/tap'
import { cancelApprovals, needsApproval, requestApproval, resolveApproval } from './approvals'
import { hostFor } from '../host/current'
import { navigationUnchanged } from '../commands/actions'
import { isQuitPending } from '../lifecycle/quitGate'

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
  /** Requests being run (a duplicate delivery waits for the same run instead of running twice). */
  const inflight = new Map<string, Promise<void>>()
  window.api.claude.onToolCancel(id => {
    cancelled.add(id); resolveApproval(id, false)
    // DocumentHost: a call already queued on the host is stopped there, right before it would run.
    hostFor(useDoc.getState().workbook)?.cancelTool(id)
    if (cancelled.size > 500) cancelled.delete(cancelled.values().next().value!)
  })
  window.api.claude.onToolRequest(async (request: ToolRequest) => {
    const { requestId } = request
    if (completed.has(requestId)) { window.api.claude.respondToTool({ requestId, ...completed.get(requestId) }); return }
    const running = inflight.get(requestId)
    if (running) { await running; window.api.claude.respondToTool({ requestId, ...completed.get(requestId) }); return }
    let done!: () => void
    inflight.set(requestId, new Promise<void>((r) => (done = r)))
    try { await runRequest(request) } finally { inflight.delete(requestId); done() }
  })
  const runRequest = async (request: ToolRequest): Promise<void> => {
    const { requestId } = request
    if (cancelled.has(requestId) || staleSessions.has(request.sessionId) || Date.now() > request.deadline) { window.api.claude.respondToTool({ requestId, error: 'Cancelled, expired, or stale-document tool request.' }); return }
    try {
      if (isQuitPending()) throw new Error('Mythra Ledger is waiting for quit confirmation. No changes made.')
      const workbook = useDoc.getState().workbook
      const own = isWindowTool(request.tool) ? await import('./windowTools') : null, question = own ? await own.windowApproval(request.tool, request.args) : null
      if ((question || needsApproval(request.tool, request.args)) && !await requestApproval(request, question ?? undefined)) throw new Error('User declined or confirmation expired. No changes made.')
      if (isQuitPending() || cancelled.has(requestId) || staleSessions.has(request.sessionId) || Date.now() > request.deadline || workbook !== useDoc.getState().workbook) throw new Error('Tool cancelled or document changed before approval. No changes made.')
      // Nothing comes in between the steps of an action.
      await actionsIdle()
      const state = useDoc.getState()
      if (state.workbook !== workbook || Date.now() > request.deadline) throw new Error('Tool cancelled or document changed. No changes made.')
      if (own) {
        const result = await own.runWindowTool(request)
        completed.set(requestId, { result })
        window.api.claude.respondToTool({ requestId, result })
        if (completed.size > 200) completed.delete(completed.keys().next().value!)
        return
      }
      const host = hostFor(state.workbook)
      if (host) {
        // DocumentHost: the tool runs against the authoritative workbook (one undo step there).
        replacingFromTool = true
        const still = navigationUnchanged()
        const told = report([['tool', request.tool, request.args]])
        let reply
        try {
          reply = await host.tool(request.tool, request.args, state.dirty, { sheetId: state.activeSheetId, selection: state.selection }, { requestId, deadline: request.deadline })
          told(true, reply.value)
        } catch (e) { told(false); throw e } finally {
          replacingFromTool = false
        }
        const now = useDoc.getState()
        // Only if the user hasn't moved meanwhile (a newer navigation wins over this reply).
        if (still()) {
          if (reply.activeSheetId && now.workbook.getSheet(reply.activeSheetId)) now.setActiveSheet(reply.activeSheetId)
          if (reply.selection) useDoc.getState().setSelection(reply.selection)
        }
        const result = reply.value as Record<string, unknown>
        completed.set(requestId, { result })
        window.api.claude.respondToTool({ requestId, result })
        if (completed.size > 200) completed.delete(completed.keys().next().value!)
        return
      }
      const ctx: ToolContext = {
        wb: state.workbook, activeSheetId: state.activeSheetId, selection: state.selection, dirty: state.dirty,
        setActiveSheet: state.setActiveSheet, setSelection: state.setSelection, replaceWorkbook: wb => { replacingFromTool = true; try { state.setWorkbook(wb) } finally { replacingFromTool = false } }
      }
      state.workbook.endTrial()
      // Synchronous + transactional: stop cannot interrupt half a committed workbook change.
      const result = tapped(['tool', request.tool, request.args], () => executeTool(ctx, request.tool, request.args))
      completed.set(requestId, { result })
      window.api.claude.respondToTool({ requestId, result })
    } catch (err) {
      const error = err instanceof Error ? err.message : String(err)
      completed.set(requestId, { error }); window.api.claude.respondToTool({ requestId, error })
    }
    if (completed.size > 200) completed.delete(completed.keys().next().value!)
  }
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
/** Live context for a chat message; exact on the DocumentHost (the replica holds only visible tiles). */
export async function liveContextAsync(): Promise<Record<string, unknown>> {
  const state = useDoc.getState()
  const host = hostFor(state.workbook)
  if (host) return host.query<Record<string, unknown>>('liveContext', undefined, { sheetId: state.activeSheetId, selection: state.selection })
  return liveContext()
}
export function jumpToRange(sheet: string, range: string): void {
  const state = useDoc.getState()
  executeTool({ wb: state.workbook, activeSheetId: state.activeSheetId, selection: state.selection, setActiveSheet: state.setActiveSheet, setSelection: state.setSelection, replaceWorkbook: state.setWorkbook }, 'select_range', { sheet, range })
}
