import { afterEach, describe, expect, it, vi } from 'vitest'

const mock = vi.hoisted(() => ({ state: {} as any, subscribe: undefined as any, execute: vi.fn() }))
vi.mock('@core/api', () => ({ executeTool: mock.execute }))
vi.mock('../state/doc', () => ({ useDoc: { getState: () => mock.state, subscribe: (fn: any) => { mock.subscribe = fn } } }))
vi.mock('./approvals', () => ({ cancelApprovals: vi.fn(), needsApproval: () => false, requestApproval: vi.fn(), resolveApproval: vi.fn() }))
afterEach(() => { vi.unstubAllGlobals(); vi.resetModules() })
describe('renderer tool executor document lifetime', () => {
  it('rejects a cancelled chat on document change, but permits explicitly resuming it on the new workbook', async () => {
    let event!: (value: any) => void, request!: (value: any) => Promise<void>
    const respond = vi.fn()
    vi.stubGlobal('window', { api: { claude: {
      onEvent: (fn: any) => { event = fn }, onToolRequest: (fn: any) => { request = fn }, onToolCancel: vi.fn(), respondToTool: respond, newChat: vi.fn().mockResolvedValue(undefined)
    } } })
    mock.execute.mockReset().mockReturnValue({ message: 'ok' })
    mock.state = { workbook: { id: 'first' } }
    const { ensureClaudeExecutor } = await import('./executor')
    ensureClaudeExecutor()
    event({ type: 'session', id: 'chat' })
    const previous = mock.state
    mock.state = { workbook: { id: 'second', endTrial: () => {} } }
    mock.subscribe(mock.state, previous)
    const tool = { requestId: 'old', sessionId: 'chat', tool: 'read_range', args: {}, deadline: Date.now() + 10000 }
    await request(tool)
    expect(mock.execute).not.toHaveBeenCalled()
    expect(respond).toHaveBeenLastCalledWith({ requestId: 'old', error: expect.stringContaining('stale') })
    event({ type: 'session', id: 'chat' }) // main explicitly announces a history resume
    await request({ ...tool, requestId: 'resumed' })
    expect(mock.execute).toHaveBeenCalledWith(expect.objectContaining({ wb: mock.state.workbook }), 'read_range', {})
    expect(respond).toHaveBeenLastCalledWith({ requestId: 'resumed', result: { message: 'ok' } })
  })
})
