import { beforeEach, expect, it, vi } from 'vitest'
const m = vi.hoisted(() => ({ before: null as any, windows: [] as any[], confirm: vi.fn(), validate: vi.fn(), bypass: vi.fn(), quit: vi.fn(), handle: vi.fn() }))
vi.mock('electron', () => ({ app: { on: (_: string, fn: any) => { m.before = fn }, quit: m.quit }, ipcMain: { handle: m.handle }, BrowserWindow: { getAllWindows: () => m.windows } }))
vi.mock('./io/session', () => ({ confirmDiscard: m.confirm, validateDiscardApproval: m.validate, bypassAllClose: m.bypass }))
vi.mock('./security', () => ({ ipcOwner: vi.fn() }))
import { registerQuitHandler } from './quit'
import { isQuitPending, setApprovedQuitAction, setQuitPending, takeApprovedQuitAction } from './quitState'
const settle = () => new Promise(r => setTimeout(r, 10))
beforeEach(() => { vi.clearAllMocks(); setQuitPending(false); m.windows = [1, 2].map(id => ({ id, isDestroyed: () => false, webContents: { send: vi.fn() } })); m.confirm.mockResolvedValue(true); m.validate.mockResolvedValue(true); registerQuitHandler() })
it('reconfirms an earlier changed window without repeating unchanged approvals', async () => {
  let first = true
  m.validate.mockImplementation(async w => { if (w.id === 1 && first) { first = false; return false }; return true })
  const event = { preventDefault: vi.fn() }; m.before(event)
  expect(isQuitPending()).toBe(true)
  await settle()
  expect(m.confirm.mock.calls.map(([w]) => w.id)).toEqual([1, 2, 1])
  expect(m.validate).toHaveBeenCalledTimes(4)
  expect(m.bypass).toHaveBeenCalledOnce(); expect(m.quit).toHaveBeenCalledOnce()
})
it('unlocks every window after cancellation and never bypasses close', async () => {
  m.confirm.mockResolvedValueOnce(true).mockResolvedValueOnce(false)
  m.before({ preventDefault: vi.fn() }); await settle()
  expect(isQuitPending()).toBe(false); expect(m.bypass).not.toHaveBeenCalled()
  for (const w of m.windows) expect(w.webContents.send).toHaveBeenLastCalledWith('app:quit-pending', false)
})
it('includes a window created during confirmation in the consent pass', async () => {
  m.confirm.mockImplementationOnce(async () => { m.windows.push({ id: 3, isDestroyed: () => false, webContents: { send: vi.fn() } }); return true })
  m.before({ preventDefault: vi.fn() }); await settle()
  expect(m.confirm.mock.calls.map(([w]) => w.id)).toEqual([1, 2, 3])
  expect(m.quit).toHaveBeenCalledOnce()
})
it('runs an approved quit action (update install) instead of a plain quit, only after consent', async () => {
  const install = vi.fn()
  setApprovedQuitAction(install)
  m.before({ preventDefault: vi.fn() }); await settle()
  expect(m.bypass).toHaveBeenCalledOnce(); expect(install).toHaveBeenCalledOnce(); expect(m.quit).not.toHaveBeenCalled()
})
it('drops the quit action when a document cancels the quit', async () => {
  const install = vi.fn()
  setApprovedQuitAction(install)
  m.confirm.mockResolvedValueOnce(false)
  m.before({ preventDefault: vi.fn() }); await settle()
  expect(install).not.toHaveBeenCalled(); expect(takeApprovedQuitAction()).toBeUndefined()
})
