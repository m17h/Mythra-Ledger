import { beforeEach, describe, expect, it, vi } from 'vitest'
const mock = vi.hoisted(() => ({ read: vi.fn(), area: { x: 0, y: 0, width: 1280, height: 760 } }))
vi.mock('electron', () => ({ app: { getPath: () => '/settings' }, screen: { getPrimaryDisplay: () => ({ workArea: mock.area }), getDisplayMatching: () => ({ workArea: mock.area }) } }))
vi.mock('node:fs', () => ({ readFileSync: mock.read, writeFileSync: vi.fn(), mkdirSync: vi.fn() }))
import { initialBounds } from './bounds'
beforeEach(() => { mock.read.mockReset() })
describe('window bounds', () => {
  it('fits first-launch bounds inside a laptop work area', () => {
    mock.read.mockImplementation(() => { throw new Error('No saved bounds') })
    expect(initialBounds()).toEqual({ width: 1280, height: 760 })
  })
  it('brings a window from a disconnected monitor back onto an available display', () => {
    mock.read.mockReturnValue(JSON.stringify({ x: -3000, y: 2000, width: 1500, height: 1000 }))
    expect(initialBounds()).toEqual({ x: 0, y: 0, width: 1280, height: 760 })
  })
})
