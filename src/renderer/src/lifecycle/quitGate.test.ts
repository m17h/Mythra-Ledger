import { afterEach, expect, it, vi } from 'vitest'
import { installQuitGate, isQuitPending, onQuitPending, withQuitWork } from './quitGate'
afterEach(() => vi.unstubAllGlobals())
it('is safe without a bridge and scopes editor/save permits without losing the pending signal', async () => {
  expect(installQuitGate()).toBeTypeOf('function')
  let signal!: (pending: boolean) => void
  const off = vi.fn(), callbacks: boolean[] = []
  const win = Object.assign(new EventTarget(), { api: { app: { onQuitPending: (cb: typeof signal) => { signal = cb; return off }, getQuitPending: async () => false } } })
  vi.stubGlobal('window', win)
  const stop = installQuitGate(), unsubscribe = onQuitPending(value => callbacks.push(value))
  signal(true); await Promise.resolve()
  expect(isQuitPending()).toBe(true)
  await withQuitWork(async () => { expect(isQuitPending()).toBe(false) })
  expect(isQuitPending()).toBe(true)
  await expect(withQuitWork(() => { throw Error('validation') })).rejects.toThrow('validation')
  expect(isQuitPending()).toBe(true)
  stop(); expect(isQuitPending()).toBe(false); expect(off).toHaveBeenCalledOnce()
  expect(callbacks).toEqual([true, false]); unsubscribe()
})
it('allows only explicitly admitted editor-validation messages, not arbitrary modal edits', () => {
  let signal!: (pending: boolean) => void, validation = false
  const handlers = new Map<string, (event: any) => void>()
  class Element { closest() { return {} } }
  vi.stubGlobal('Element', Element)
  vi.stubGlobal('window', {
    api: { app: { onQuitPending: (cb: typeof signal) => { signal = cb; return () => {} }, getQuitPending: async () => false } },
    addEventListener: (type: string, handler: any) => handlers.set(type, handler), removeEventListener: vi.fn()
  })
  const stop = installQuitGate(() => validation); signal(true)
  const event = { target: new Element(), preventDefault: vi.fn(), stopImmediatePropagation: vi.fn() }
  handlers.get('keydown')!(event); expect(event.preventDefault).toHaveBeenCalledOnce()
  event.preventDefault.mockClear(); validation = true
  handlers.get('keydown')!(event); expect(event.preventDefault).not.toHaveBeenCalled()
  stop()
})
