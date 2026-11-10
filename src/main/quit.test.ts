import { EventEmitter } from 'node:events'
import { beforeEach, describe, expect, it, vi } from 'vitest'

const mock = vi.hoisted(() => ({ app: undefined as any, windows: [] as any[], confirm: vi.fn(), bypass: vi.fn() }))
vi.mock('electron', () => ({ app: { on: (...args: any[]) => mock.app.on(...args), quit: () => mock.app.quit() }, BrowserWindow: { getAllWindows: () => mock.windows } }))
vi.mock('./io/session', () => ({ confirmDiscard: mock.confirm, bypassAllClose: mock.bypass }))
import { registerQuitHandler } from './quit'
const flush = async () => { for (let i = 0; i < 4; i++) await Promise.resolve() }
beforeEach(() => {
  mock.app = Object.assign(new EventEmitter(), { quit: vi.fn() })
  mock.windows = [{ isDestroyed: () => false }, { isDestroyed: () => false }]
  mock.confirm.mockReset(); mock.bypass.mockReset()
  registerQuitHandler()
})
describe('cross-platform quit coordination', () => {
  it('cancels quit if any window cancels, and allows a later retry', async () => {
    mock.confirm.mockResolvedValueOnce(true).mockResolvedValueOnce(false)
    const event = { preventDefault: vi.fn() }; mock.app.emit('before-quit', event)
    await flush()
    expect(event.preventDefault).toHaveBeenCalledOnce()
    expect(mock.app.quit).not.toHaveBeenCalled(); expect(mock.bypass).not.toHaveBeenCalled()
    mock.confirm.mockResolvedValue(true)
    mock.app.emit('before-quit', event); await flush()
    expect(mock.bypass).toHaveBeenCalledOnce(); expect(mock.app.quit).toHaveBeenCalledOnce()
    const approved = { preventDefault: vi.fn() }; mock.app.emit('before-quit', approved)
    expect(approved.preventDefault).not.toHaveBeenCalled()
  })
  it('does not duplicate prompts for repeated Cmd+Q / exit requests', async () => {
    let answer!: (ok: boolean) => void
    mock.confirm.mockReturnValue(new Promise(resolve => { answer = resolve }))
    mock.app.emit('before-quit', { preventDefault() {} }); mock.app.emit('before-quit', { preventDefault() {} })
    expect(mock.confirm).toHaveBeenCalledOnce()
    answer(false); await flush(); expect(mock.app.quit).not.toHaveBeenCalled()
  })
})
