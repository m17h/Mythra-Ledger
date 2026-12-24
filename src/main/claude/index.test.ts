import { EventEmitter } from 'node:events'
import { beforeEach, describe, expect, it, vi } from 'vitest'

const mock = vi.hoisted(() => ({ handlers: new Map<string, any>(), listeners: new Map<string, any>(), app: undefined as any, created: [] as any[], settings: { model: 'sonnet', effort: 'high' } as any, history: vi.fn(), messages: vi.fn() }))
vi.mock('electron', () => ({
  app: { on: (...args: any[]) => mock.app.on(...args) }, safeStorage: { isEncryptionAvailable: () => false }, shell: { openExternal: vi.fn() },
  ipcMain: { handle: (name: string, fn: any) => mock.handlers.set(name, fn), on: (name: string, fn: any) => mock.listeners.set(name, fn) }
}))
vi.mock('../security', () => ({ ipcOwner: vi.fn(() => ({ id: 7 })) }))
vi.mock('./runtime', () => ({ sessionDirectory: () => 'node_modules/.cache/cellar-ipc-test', findCli: vi.fn(), probeLogin: vi.fn(), openLoginTerminal: vi.fn() }))
vi.mock('./settings', () => ({ getApiKey: () => undefined, getSettings: () => mock.settings, updateSettings: (patch: object) => mock.settings = { ...mock.settings, ...patch } }))
vi.mock('@anthropic-ai/claude-agent-sdk', () => ({ listSessions: mock.history, getSessionMessages: mock.messages }))
vi.mock('./session', () => ({ ClaudeSession: class {
  owner: any; id = ''; closed = false; settings: any; resume?: string; unsaved = false
  constructor(owner: any, settings: any, resume?: string, unsaved = false) { Object.assign(this, { owner, settings, resume, unsaved }); mock.created.push(this) }
  close() { this.closed = true }
  send = vi.fn(); receive = vi.fn(); interrupt = vi.fn(); emit = vi.fn()
} }))
import { registerClaudeIpc } from './index'
import { ipcOwner } from '../security'
import { documentLocks } from '../locks'

mock.app = new EventEmitter()
registerClaudeIpc()
let nextId = 1
const event = () => ({ sender: Object.assign(new EventEmitter(), { id: nextId++ }) })
const call = (name: string, e: any, ...args: any[]) => mock.handlers.get(`claude:${name}`)(e, ...args)
beforeEach(() => { mock.created.length = 0; mock.settings = { model: 'sonnet', effort: 'high' }; mock.history.mockReset().mockResolvedValue([]); mock.messages.mockReset().mockResolvedValue([]) })
describe('Claude IPC session lifecycle (no requests to Claude)', () => {
  it('does not stop a live chat on a cancelled quit, but stops it on actual quit', async () => {
    const e = event(); await call('send', e, { text: 'hello', context: {} })
    const session = mock.created[0]
    mock.app.emit('before-quit', { preventDefault() {} })
    expect(session.closed).toBe(false)
    mock.app.emit('will-quit', { preventDefault() {} })
    expect(session.closed).toBe(true)
  })
  it('resumes the same conversation with updated model/effort after settings restart', async () => {
    const e = event(); await call('send', e, { text: 'hello', context: {} })
    mock.created[0].id = 'saved-chat'
    await call('update-settings', e, { model: 'fable', effort: 'max' })
    expect(mock.created[0].closed).toBe(true)
    await call('send', e, { text: 'continue', context: {} })
    expect(mock.created[1].resume).toBe('saved-chat')
    expect(mock.created[1].settings).toMatchObject({ model: 'fable', effort: 'max' })
    e.sender.emit('destroyed'); expect(mock.created[1].closed).toBe(true)
  })
  it('keeps chats about an encrypted workbook out of the saved history', async () => {
    const e = event(); await call('send', e, { text: 'hello', context: {} })
    mock.created[0].id = 'saved-chat'
    documentLocks.setCurrent(7, documentLocks.create(7, 'test-pass'))
    await call('send', e, { text: 'what is in A1?', context: {} })
    expect(mock.created[0].closed).toBe(true)
    expect(mock.created[1]).toMatchObject({ unsaved: true, resume: undefined })
    await call('send', e, { text: 'and A2?', context: {} })
    expect(mock.created).toHaveLength(2)
    // Its content must not move into a saved chat later either.
    mock.created[1].id = 'unsaved-chat'
    documentLocks.setCurrent(7, null)
    mock.created[1].close()
    await call('send', e, { text: 'hello', context: {} })
    expect(mock.created[2]).toMatchObject({ unsaved: false, resume: undefined })
    documentLocks.forget(7)
  })
  it('rejects non-web protocols and embedded credentials for external links', async () => {
    const e = event()
    for (const url of ['file:///test', 'javascript:alert(1)', 'https://user:secret@example.com']) {
      await expect(call('open-link', e, url)).rejects.toThrow('HTTP(S)')
    }
    await expect(call('open-link', e, 'https://example.com/help')).resolves.toBeUndefined()
  })
  it('announces explicit resume to the tool executor and leaves the active chat intact if history fails', async () => {
    const id = '12345678-1234-4234-8234-123456789abc', e = event()
    await call('send', e, { text: 'hello', context: {} })
    mock.history.mockResolvedValue([{ sessionId: id, summary: 'Saved', lastModified: 0 }])
    mock.messages.mockRejectedValueOnce(new Error('History unavailable'))
    await expect(call('resume', e, id)).rejects.toThrow('History unavailable')
    expect(mock.created[0].closed).toBe(false)
    expect(await call('resume', e, id)).toEqual([])
    expect(mock.created[0].closed).toBe(true)
    expect(mock.created[1].emit).toHaveBeenCalledWith({ type: 'session', id })
    e.sender.emit('destroyed')
  })
})

it('Claude privileged handlers delegate sender validation to the shared app:// guard', () => {
  const e = event()
  vi.mocked(ipcOwner).mockImplementationOnce(() => { throw new Error('Untrusted IPC sender') })
  expect(() => call('settings', e)).toThrow('Untrusted IPC sender')
  vi.mocked(ipcOwner).mockImplementationOnce(() => { throw new Error('Untrusted IPC sender') })
  expect(() => mock.listeners.get('claude:tool-response')(e, {})).not.toThrow()
  expect(ipcOwner).toHaveBeenCalledWith(e)
})
