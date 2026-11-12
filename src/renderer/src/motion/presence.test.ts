import { afterEach, expect, it, vi } from 'vitest'
const runtime = vi.hoisted(() => ({ index: 0, hooks: [] as any[], effects: [] as (() => void)[] }))
vi.mock('react', () => ({
  cloneElement: vi.fn(),
  useState: (initial: any) => {
    const i = runtime.index++
    runtime.hooks[i] ??= { value: typeof initial === 'function' ? initial() : initial }
    return [runtime.hooks[i].value, (value: any) => { runtime.hooks[i].value = typeof value === 'function' ? value(runtime.hooks[i].value) : value }]
  },
  useRef: (initial: any) => { const i = runtime.index++; runtime.hooks[i] ??= { value: { current: initial } }; return runtime.hooks[i].value },
  useEffect: (effect: any, deps: any[]) => {
    const i = runtime.index++, before = runtime.hooks[i]
    if (!before || deps.some((v, n) => v !== before.deps[n])) {
      runtime.effects.push(() => { before?.cleanup?.(); runtime.hooks[i] = { deps, cleanup: effect() } })
    }
  }
}))
import { usePresentList } from './Exit'
type Item = { id: string }
function render(items: Item[]) {
  runtime.index = 0
  const result = usePresentList(items, item => item.id)
  for (const effect of runtime.effects.splice(0)) effect()
  return result
}
afterEach(() => { for (const hook of runtime.hooks) hook.cleanup?.(); runtime.hooks = []; runtime.effects = []; vi.useRealTimers(); vi.unstubAllGlobals() })
it('retires timer handles and an older removal cannot remove a resurrected key', () => {
  vi.useFakeTimers(); vi.stubGlobal('window', { matchMedia: () => ({ matches: false }) }); vi.stubGlobal('document', { documentElement: { hasAttribute: () => false } })
  const item = { id: 'same' }, live = [item], empty: Item[] = []
  render(live); render(empty); render(empty)
  vi.advanceTimersByTime(40); render(live); render(live)
  vi.advanceTimersByTime(20); render(empty); render(empty)
  vi.advanceTimersByTime(60)
  expect(render(empty)).toEqual([{ item, closing: true }])
  vi.advanceTimersByTime(60)
  expect(render(empty)).toEqual([])
  const handles = runtime.hooks.find(h => h.value?.current instanceof Set).value.current
  expect(handles.size).toBe(0)
})
