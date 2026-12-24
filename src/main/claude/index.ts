import { app, ipcMain, safeStorage, shell, type IpcMainInvokeEvent, type IpcMainEvent } from 'electron'
import { mkdirSync } from 'node:fs'
import { z } from 'zod'
import { getSessionMessages, listSessions } from '@anthropic-ai/claude-agent-sdk'
import type { ClaudeStatus, HistoryMessage, SessionSummary } from '../../core/api/protocol'
import { ClaudeSession } from './session'
import { getApiKey, getSettings, updateSettings } from './settings'
import { findCli, openLoginTerminal, probeLogin, sessionDirectory } from './runtime'
import { ipcOwner } from '../security'
import { documentLocks } from '../locks'

const sessions = new Map<number, ClaudeSession>()
const linked = new Set<number>()
let registered = false
function watchOwner(event: IpcMainInvokeEvent): void {
  const id = event.sender.id
  if (linked.has(id)) return
  linked.add(id)
  event.sender.once('destroyed', () => { sessions.get(id)?.close(); sessions.delete(id); linked.delete(id) })
  event.sender.on('did-start-navigation', (_e, _url, inPlace, mainFrame) => { if (mainFrame && !inPlace) { sessions.get(id)?.close(); sessions.delete(id) } })
}
function trusted(event: IpcMainInvokeEvent | IpcMainEvent): Electron.BrowserWindow {
  return ipcOwner(event)
}
async function history(): Promise<SessionSummary[]> {
  mkdirSync(sessionDirectory(), { recursive: true })
  return (await listSessions({ dir: sessionDirectory(), limit: 100, includeWorktrees: false })).map(s => ({ id: s.sessionId, title: s.summary.replace(/<cellar_live_context[\s\S]*?<\/cellar_live_context>\s*/, '').slice(0, 120) || 'Spreadsheet chat', updatedAt: s.lastModified }))
}
async function validateSession(id: string): Promise<void> { if (!(await history()).some(s => s.id === id)) throw new Error('Session not found in Mythra Ledger history.') }

/** Per-WebContents sessions: no global BrowserWindow, no cross-window tool replies. */
export function registerClaudeIpc(): void {
  if (registered) return; registered = true
  ipcMain.handle('claude:settings', event => { trusted(event); return getSettings() })
  ipcMain.handle('claude:open-link', async (event, raw: unknown) => {
    trusted(event); const url = new URL(z.string().max(8192).parse(raw))
    if (!['https:', 'http:'].includes(url.protocol) || url.username || url.password) throw new Error('Only ordinary HTTP(S) links can be opened.')
    await shell.openExternal(url.href)
  })
  ipcMain.handle('claude:update-settings', (event, raw: unknown) => {
    trusted(event); const result = updateSettings(raw)
    for (const session of sessions.values()) session.close()
    return result
  })
  ipcMain.handle('claude:status', async event => {
    trusted(event)
    const secureStorage = safeStorage.isEncryptionAvailable()
    try {
      const { path: cliPath, source: cliSource } = findCli(getSettings().cliPath)
      const base = { cliPath, cliSource, secureStorage }
      if (getApiKey()) return { ...base, ready: true, auth: 'api-key', message: 'Using the Anthropic API key you added in Mythra Ledger settings.' } satisfies ClaudeStatus
      if (process.env.CLAUDE_CODE_USE_BEDROCK === '1' || process.env.CLAUDE_CODE_USE_VERTEX === '1') return { ...base, ready: true, auth: 'api-key', message: 'Using the cloud provider configured for Claude Code.' } satisfies ClaudeStatus
      const login = await probeLogin(cliPath)
      if (login.loggedIn) return { ...base, ready: true, auth: 'claude-code', authMethod: login.method, message: login.method === 'claude.ai' ? 'Signed in to Claude Code with your Claude account.' : 'Signed in to Claude Code.' } satisfies ClaudeStatus
      if (login.loggedIn === false) return { ...base, ready: false, auth: 'missing', message: 'Claude Code is installed but not signed in. Sign in with your own Claude account (or add your own API key).' } satisfies ClaudeStatus
      return { ...base, ready: true, auth: 'unknown', message: 'Could not check the Claude Code sign-in. If replies fail, run “claude” in a terminal and sign in.' } satisfies ClaudeStatus
    } catch (err) { return { ready: false, auth: 'missing', message: err instanceof Error ? err.message : String(err), secureStorage } satisfies ClaudeStatus }
  })
  ipcMain.handle('claude:login', event => { trusted(event); openLoginTerminal(findCli(getSettings().cliPath).path) })
  ipcMain.handle('claude:history', event => { trusted(event); return history() })
  ipcMain.handle('claude:resume', async (event, raw: unknown) => {
    trusted(event); const id = z.string().uuid().parse(raw); await validateSession(id)
    // Read history before replacing the active session. A failed history read
    // must not silently switch the conversation beneath the renderer.
    const messages = await getSessionMessages(id, { dir: sessionDirectory(), limit: 300 })
    trusted(event)
    if ([...sessions.values()].some(s => s.owner.id !== event.sender.id && s.id === id && !s.closed)) throw new Error('This chat is open in another window. Start a new chat instead.')
    sessions.get(event.sender.id)?.close()
    watchOwner(event)
    const session = new ClaudeSession(event.sender, getSettings(), id); session.id = id; sessions.set(event.sender.id, session)
    session.emit({ type: 'session', id })
    return messages.flatMap(m => {
      if (m.parent_tool_use_id || (m.type !== 'user' && m.type !== 'assistant')) return []
      const content = (m.message as { content?: unknown })?.content
      const text = typeof content === 'string' ? content : Array.isArray(content) ? content.filter(b => b.type === 'text').map(b => b.text).join('\n') : ''
      const clean = text.replace(/<cellar_live_context[\s\S]*?<\/cellar_live_context>\s*/, '')
      return clean ? [{ id: m.uuid, role: m.type, text: clean } satisfies HistoryMessage] : []
    })
  })
  ipcMain.handle('claude:new', event => { trusted(event); sessions.get(event.sender.id)?.close(); sessions.delete(event.sender.id) })
  ipcMain.handle('claude:send', async (event, raw: unknown) => {
    const encrypted = documentLocks.isLocked(trusted(event).id)
    const turn = z.object({ text: z.string().trim().min(1).max(50000), context: z.record(z.string(), z.unknown()) }).parse(raw)
    if (JSON.stringify(turn.context).length > 20000) throw new Error('Live context too large.')
    const settings = getSettings()
    const id = event.sender.id
    let session = sessions.get(id)
    // The transcript would hold what is in an encrypted workbook: such a chat is never written to disk,
    // and one that is being kept ends here.
    if (session && encrypted && !session.unsaved) session.close()
    if (!session || session.closed) {
      watchOwner(event)
      session = encrypted ? new ClaudeSession(event.sender, settings, undefined, true) : new ClaudeSession(event.sender, settings, session?.unsaved ? undefined : session?.id || undefined)
      sessions.set(id, session)
    }
    session.send(turn)
  })
  ipcMain.handle('claude:interrupt', async event => { trusted(event); await sessions.get(event.sender.id)?.interrupt() })
  ipcMain.on('claude:tool-response', (event, raw: unknown) => {
    try { trusted(event) } catch { return }
    const parsed = z.object({ requestId: z.string().uuid(), result: z.record(z.string(), z.unknown()).optional(), error: z.string().optional() }).safeParse(raw)
    if (parsed.success) sessions.get(event.sender.id)?.receive(parsed.data)
  })
  // before-quit is also emitted for cancelled quits. Do not stop live chats then.
  app.on('will-quit', () => { for (const s of sessions.values()) s.close() })
}
