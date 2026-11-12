import { afterEach, expect, it, vi } from 'vitest'
import { watchDpr } from './dpr'
afterEach(() => vi.unstubAllGlobals())
it('removes both replaced resolution queries and the current query on unmount', () => {
  const queries: { handler?: () => void; addEventListener: any; removeEventListener: any }[] = []
  vi.stubGlobal('window', { devicePixelRatio: 1.25, matchMedia: () => {
    const q = { handler: undefined as (() => void) | undefined, addEventListener: vi.fn((_: string, fn: () => void) => { q.handler = fn }), removeEventListener: vi.fn() }; queries.push(q); return q
  } })
  const changed = vi.fn(), off = watchDpr(changed)
  queries[0].handler!(); expect(queries[0].removeEventListener).toHaveBeenCalledOnce()
  off(); expect(queries[1].removeEventListener).toHaveBeenCalledOnce(); expect(changed).toHaveBeenCalledOnce()
})
