import { afterEach, describe, expect, it, vi } from 'vitest'
import type { Options, SDKMessage, SDKUserMessage } from '@anthropic-ai/claude-agent-sdk'
import type { WebContents } from 'electron'
import type { ClaudeSettings } from '../../core/api/protocol'

const mock = vi.hoisted(() => {
  const calls: { prompt: AsyncIterable<SDKUserMessage>; options: Options }[] = []
  const definitions: { name: string; handler(args: Record<string, unknown>): Promise<unknown> }[] = []
  const streams: { feed(msg: SDKMessage): void; close(): void; interrupt: ReturnType<typeof vi.fn> }[] = []
  return { calls, definitions, streams }
})
vi.mock('@anthropic-ai/claude-agent-sdk', () => ({
  tool: (name: string, _description: unknown, _schema: unknown, handler: (args: Record<string, unknown>) => Promise<unknown>) => { const def = { name, handler }; mock.definitions.push(def); return def },
  createSdkMcpServer: (server: unknown) => server,
  query: (args: { prompt: AsyncIterable<SDKUserMessage>; options: Options }) => {
    mock.calls.push(args)
    let closed = false; let wake: (() => void) | undefined; const messages: SDKMessage[] = []
    const stream = {
      async *[Symbol.asyncIterator]() { while (!closed) { if (!messages.length) { await new Promise<void>(r => { wake = r }); continue } yield messages.shift()! } },
      feed(msg: SDKMessage) { messages.push(msg); wake?.() },
      close() { closed = true; wake?.() }, interrupt: vi.fn(async () => undefined)
    }
    mock.streams.push(stream); return stream
  }
}))
vi.mock('./runtime', () => ({ cliOptions: () => ({}), resolveCli: () => '/fake/claude', sessionDirectory: () => 'node_modules/.cache/cellar-session-test' }))
vi.mock('./settings', () => ({ getApiKey: () => undefined }))
import { ClaudeSession, InputQueue } from './session'
const settings: ClaudeSettings = { model: 'sonnet', effort: 'high', allowWeb: false, allowLocalTools: false, cliPath: '', hasApiKey: false }
function owner(id = 1) { return { id, isDestroyed: () => false, send: vi.fn() } as unknown as WebContents }
const sessions: ClaudeSession[] = []
function setup(custom: Partial<ClaudeSettings> = {}, id = 1) { const web = owner(id); const s = new ClaudeSession(web, { ...settings, ...custom }); sessions.push(s); return { s, web, options: mock.calls.at(-1)!.options } }
afterEach(() => { for (const s of sessions.splice(0)) s.close(); mock.calls.length = 0; mock.definitions.length = 0; mock.streams.length = 0; vi.useRealTimers() })
describe('Claude main session (mocked SDK, no paid requests)', () => {
  it('provides a persistent asynchronous input stream for multiple chat turns', async () => {
    const q = new InputQueue(); const iterator = q[Symbol.asyncIterator]()
    const next = iterator.next()
    q.push({ type: 'user', session_id: '', parent_tool_use_id: null, message: { role: 'user', content: 'one' } })
    expect((await next).value?.message.content).toBe('one')
    q.push({ type: 'user', session_id: '', parent_tool_use_id: null, message: { role: 'user', content: 'two' } })
    expect((await iterator.next()).value?.message.content).toBe('two'); q.close(); expect((await iterator.next()).done).toBe(true)
  })
  it('defaults to no built-in tools, no filesystem settings, manual allow policy and partial output', async () => {
    const { options } = setup()
    expect(options.tools).toEqual([]); expect(options.settingSources).toEqual([]); expect(options.allowedTools).toEqual([])
    expect(options.permissionMode).toBe('default'); expect(options.includePartialMessages).toBe(true); expect(options.strictMcpConfig).toBe(true)
    expect(options.disallowedTools).toEqual(expect.arrayContaining(['Bash', 'Write', 'Edit', 'Read', 'Agent', 'WebFetch']))
    const info = { signal: new AbortController().signal, toolUseID: 'test', requestId: 'request' }
    expect(await options.canUseTool!('Bash', { command: 'echo forbidden' }, info)).toMatchObject({ behavior: 'deny' })
    expect(await options.canUseTool!('mcp__cellar__write_range', {}, { ...info, mcpServer: { name: 'cellar', source: 'sdk' } })).toMatchObject({ behavior: 'allow' })
    expect(await options.canUseTool!('mcp__cellar__write_range', {}, { ...info, mcpServer: { name: 'cellar', source: 'project' } })).toMatchObject({ behavior: 'deny' })
    expect(await options.canUseTool!('mcp__evil__tool', {}, info)).toMatchObject({ behavior: 'deny' })
  })
  it('only enables web/local tools through explicit settings', async () => {
    const { options } = setup({ allowWeb: true, allowLocalTools: true, model: 'haiku', effort: 'max' })
    expect(options.tools).toEqual(expect.arrayContaining(['Bash', 'Read', 'Write', 'WebSearch', 'WebFetch']))
    expect(options.model).toBe('haiku')
    expect(options.effort).toBe('max')
    expect(await options.canUseTool!('WebSearch', {}, { signal: new AbortController().signal, toolUseID: 'x', requestId: 'request' })).toMatchObject({ behavior: 'allow' })
    expect(options.disallowedTools).toContain('Agent')
  })
  it('injects bounded live context each turn and rejects concurrent sends', async () => {
    const { s } = setup(); s.send({ text: 'Build a budget', context: { sheet: 'Sheet1', ranges: ['B2'] } })
    const iterator = mock.calls[0].prompt[Symbol.asyncIterator](); const input = (await iterator.next()).value!
    expect(input.message.content).toContain('cellar_live_context'); expect(input.message.content).toContain('Build a budget')
    expect(() => s.send({ text: 'second', context: {} })).toThrow('Wait')
  })
  it('routes MCP calls to the owning renderer, correlates results and streams tool events', async () => {
    const { s, web } = setup(); s.send({ text: 'test', context: {} })
    const result = mock.definitions.find(d => d.name === 'write_range')!.handler({ range: 'A1', values: [[1]] })
    const sends = vi.mocked(web.send).mock.calls
    const request = sends.find(c => c[0] === 'claude:tool-request')![1]
    s.receive({ requestId: 'wrong-id', result: {} }); expect(s.pending.size).toBe(1)
    s.receive({ requestId: request.requestId, result: { message: 'Wrote 1 cell' } })
    expect(await result).toMatchObject({ isError: false, content: [{ text: '{"message":"Wrote 1 cell"}' }] })
    expect(s.pending.size).toBe(0)
    expect(sends).toEqual(expect.arrayContaining([['claude:event', expect.objectContaining({ type: 'tool_start' })], ['claude:event', expect.objectContaining({ type: 'tool_finish' })]]))
  })
  it('cancels pending calls on stop without rolling back completed edits', async () => {
    const { s, web } = setup(); s.send({ text: 'test', context: {} })
    const result = mock.definitions.find(d => d.name === 'write_range')!.handler({ range: 'A1', values: [[1]] })
    const stop = s.interrupt()
    await Promise.resolve()
    mock.streams[0].feed({ type: 'result', subtype: 'success', session_id: 'a', total_cost_usd: 0, usage: { input_tokens: 0, output_tokens: 0 }, duration_ms: 0, is_error: false } as SDKMessage)
    await stop
    expect(await result).toMatchObject({ isError: true }); expect(s.pending.size).toBe(0)
    expect(vi.mocked(web.send).mock.calls.some(c => c[0] === 'claude:tool-cancel')).toBe(true)
    expect(mock.streams[0].interrupt).toHaveBeenCalledOnce()
  })
  it('times out unanswered renderer tools and removes request bookkeeping', async () => {
    vi.useFakeTimers(); const { s } = setup(); s.send({ text: 'test', context: {} })
    const result = mock.definitions.find(d => d.name === 'write_range')!.handler({ range: 'A1', values: [[1]] })
    await vi.advanceTimersByTimeAsync(60001)
    expect(await result).toMatchObject({ isError: true, content: [{ text: expect.stringContaining('timed out') }] }); expect(s.pending.size).toBe(0)
  })
  it('settles Stop even if SDK interrupt never resolves, and coalesces repeated Stop', async () => {
    vi.useFakeTimers(); const { s } = setup(); s.send({ text: 'test', context: {} })
    mock.streams[0].interrupt.mockImplementation(() => new Promise(() => {}))
    const stop = s.interrupt()
    expect(s.interrupt()).toBe(stop)
    expect(() => s.send({ text: 'too early', context: {} })).toThrow('Wait')
    await vi.advanceTimersByTimeAsync(5001)
    await stop
    expect(s.closed).toBe(true); expect(s.busy).toBe(false)
  })
  it('waits for the old turn result even after an interrupt acknowledgement', async () => {
    const { s } = setup(); s.send({ text: 'test', context: {} })
    const stop = s.interrupt(); await Promise.resolve(); await Promise.resolve()
    expect(s.busy).toBe(true)
    mock.streams[0].feed({ type: 'result', subtype: 'success', session_id: 'a', total_cost_usd: 0, usage: { input_tokens: 0, output_tokens: 0 }, duration_ms: 0, is_error: false } as SDKMessage)
    await stop
    expect(s.closed).toBe(false); expect(s.busy).toBe(false)
    expect(() => s.send({ text: 'next', context: {} })).not.toThrow()
  })
  it('does not send tool timeout messages to a destroyed renderer', async () => {
    vi.useFakeTimers(); const { s, web } = setup(); s.send({ text: 'test', context: {} })
    const result = mock.definitions.find(d => d.name === 'write_range')!.handler({ range: 'A1', values: [[1]] })
    web.isDestroyed = () => true
    vi.mocked(web.send).mockImplementation(() => { throw new Error('Object has been destroyed') })
    await vi.advanceTimersByTimeAsync(60001)
    expect(await result).toMatchObject({ isError: true }); expect(s.pending.size).toBe(0)
  })
  it('streams text, thinking and result usage without duplicating final assistant blocks', async () => {
    const { s, web } = setup(); s.send({ text: 'test', context: {} })
    const feed = mock.streams[0].feed
    feed({ type: 'stream_event', session_id: 'a', event: { type: 'content_block_delta', delta: { type: 'text_delta', text: 'Hello' } } } as SDKMessage)
    feed({ type: 'stream_event', session_id: 'a', event: { type: 'content_block_delta', delta: { type: 'thinking_delta', thinking: 'Plan' } } } as SDKMessage)
    feed({ type: 'assistant', session_id: 'a', uuid: 'm', parent_tool_use_id: null, message: { content: [{ type: 'text', text: 'Hello' }] } } as unknown as SDKMessage)
    feed({ type: 'result', subtype: 'success', session_id: 'a', total_cost_usd: .01, usage: { input_tokens: 3, output_tokens: 4 }, duration_ms: 100, is_error: false } as SDKMessage)
    await new Promise(r => setTimeout(r, 1))
    const events = vi.mocked(web.send).mock.calls.filter(c => c[0] === 'claude:event').map(c => c[1])
    expect(events).toContainEqual({ type: 'text', text: 'Hello' }); expect(events).toContainEqual({ type: 'thinking', text: 'Plan' })
    expect(events.some(e => e.type === 'assistant')).toBe(false)
    expect(events).toContainEqual({ type: 'result', cost: .01, inputTokens: 3, outputTokens: 4, durationMs: 100 }); expect(s.busy).toBe(false)
  })
})
