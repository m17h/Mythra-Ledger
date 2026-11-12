import { afterEach, describe, expect, it, vi } from 'vitest'

const mock = vi.hoisted(() => ({ window: {} as object | undefined, packaged: false }))
vi.mock('electron', () => ({ app: { get isPackaged() { return mock.packaged } }, BrowserWindow: { fromWebContents: () => mock.window } }))
import { ipcOwner } from './security'

function event(url = 'app://cellar/index.html') {
  const mainFrame = { url }
  return { sender: { mainFrame, isDestroyed: () => false }, senderFrame: mainFrame } as any
}
afterEach(() => { vi.unstubAllEnvs(); mock.window = {}; mock.packaged = false })
describe('privileged IPC sender validation', () => {
  it('accepts only the application app:// document in a BrowserWindow main frame', () => {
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

// Every custom scheme has URL.origin === 'null' in Node. These must never be
// mistaken for Cellar's origin; file: is no longer privileged either.
it.each([
  'file:///index.html', 'app://evil/index.html', 'other://cellar/index.html',
  'app://cellar.evil/index.html', 'app://cellar:123/index.html',
  'app://user@cellar/index.html', 'app://cellar/other.html',
  'app://cellar/assets/smoke.js', 'app://cellar/', 'not a URL'
])('rejects non-application sender %s', url => {
  expect(() => ipcOwner(event(url))).toThrow('Untrusted')
})
it('rejects credentials in a dev sender and accepts document query/hash', () => {
  expect(ipcOwner(event('app://cellar/index.html?worker-smoke#test'))).toBe(mock.window)
  vi.stubEnv('ELECTRON_RENDERER_URL', 'http://localhost:5173/')
  expect(() => ipcOwner(event('http://user@localhost:5173/'))).toThrow('Untrusted')
  expect(() => ipcOwner(event())).toThrow('Untrusted')
})

it('ignores the development URL override in packaged builds', () => {
  mock.packaged = true
  vi.stubEnv('ELECTRON_RENDERER_URL', 'https://example.com/')
  expect(ipcOwner(event())).toBe(mock.window)
  expect(() => ipcOwner(event('https://example.com/'))).toThrow('Untrusted')
})
