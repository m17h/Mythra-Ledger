import { expect, it, vi } from 'vitest'
vi.mock('../editing/session', () => ({ beginEdit: vi.fn() }))
vi.mock('../grid/controller', () => ({ focusGrid: vi.fn() }))
import { beginEdit } from '../editing/session'
import { formulaBarKey } from './formulaBarKeyboard'
it('activates keyboard editing and preserves modified shortcuts', () => {
  const event = { key: 'F2', ctrlKey: false, metaKey: false, altKey: false, preventDefault: vi.fn() }
  formulaBarKey(event, '12')
  expect(beginEdit).toHaveBeenLastCalledWith({ source: 'bar', mode: 'edit' })
  formulaBarKey({ ...event, key: '3' }, '12')
  expect(beginEdit).toHaveBeenLastCalledWith({ source: 'bar', mode: 'edit', text: '123' })
  vi.mocked(beginEdit).mockClear(); formulaBarKey({ ...event, key: 'c', metaKey: true }, '')
  expect(beginEdit).not.toHaveBeenCalled()
})
