import { afterEach, describe, expect, it, vi } from 'vitest'

const mock = vi.hoisted(() => ({ window: {} as object | undefined }))
vi.mock('electron', () => ({ BrowserWindow: { fromWebContents: () => mock.window } }))
import { ipcOwner } from './security'

function event(url = new URL('../renderer/index.html', import.meta.url).href) {
  const mainFrame = { url }
  return { sender: { mainFrame, isDestroyed: () => false }, senderFrame: mainFrame } as any
}
afterEach(() => { vi.unstubAllEnvs(); mock.window = {} })
describe('privileged IPC sender validation', () => {
  it('accepts only the application HTML file in a BrowserWindow main frame', () => {
    expect(ipcOwner(event())).toBe(mock.window)
    expect(() => ipcOwner(event(new URL('../renderer/other.html', import.meta.url).href))).toThrow('Untrusted')
    expect(() => ipcOwner(event('https://example.org/'))).toThrow('Untrusted')
    expect(() => ipcOwner({ ...event(), senderFrame: null })).toThrow('Untrusted')
    expect(() => ipcOwner({ ...event(), senderFrame: event().senderFrame })).toThrow('Untrusted')
    mock.window = undefined
    expect(() => ipcOwner(event())).toThrow('Untrusted')
  })
  it('validates the dev renderer origin and document path, not arbitrary same-origin pages', () => {
    vi.stubEnv('ELECTRON_RENDERER_URL', 'http://localhost:5173/')
    expect(ipcOwner(event('http://localhost:5173/'))).toBe(mock.window)
    expect(() => ipcOwner(event('http://localhost:5173/evil.html'))).toThrow('Untrusted')
    expect(() => ipcOwner(event('http://localhost:9999/'))).toThrow('Untrusted')
  })
})
