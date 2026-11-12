import { afterEach, expect, it, vi } from 'vitest'
import { restoreSurfaceFocus } from './surface'
afterEach(() => vi.unstubAllGlobals())
it('restores a departing surface to its connected opener', () => {
  const focus = vi.fn(), fallback = vi.fn(), active = {}, body = {}
  vi.stubGlobal('document', { activeElement: active, body })
  restoreSurfaceFocus({ contains: () => true } as any, { isConnected: true, closest: () => null, focus } as any, fallback)
  expect(focus).toHaveBeenCalledWith({ preventScroll: true }); expect(fallback).not.toHaveBeenCalled()
})
it('does not steal focus that has already moved, or focus a disconnected opener', () => {
  const fallback = vi.fn(), focus = vi.fn(), body = {}
  vi.stubGlobal('document', { activeElement: {}, body })
  restoreSurfaceFocus({ contains: () => false } as any, null, fallback)
  expect(fallback).not.toHaveBeenCalled()
  vi.stubGlobal('document', { activeElement: body, body })
  restoreSurfaceFocus(null, { isConnected: false, focus } as any, fallback)
  expect(fallback).toHaveBeenCalledOnce(); expect(focus).not.toHaveBeenCalled()
})
