import { beforeEach, describe, expect, it, vi } from 'vitest'
const mock = vi.hoisted(() => ({ read: vi.fn(), area: { x: 0, y: 0, width: 1280, height: 760 } }))
vi.mock('electron', () => ({ app: { getPath: () => '/settings' }, screen: { getPrimaryDisplay: () => ({ workArea: mock.area }), getDisplayMatching: () => ({ workArea: mock.area }) } }))
vi.mock('node:fs', () => ({ readFileSync: mock.read, writeFileSync: vi.fn(), mkdirSync: vi.fn() }))
import { initialBounds, onScreen } from './bounds'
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
  it('puts a window where a file says it was, if that is on a screen that is here', () => {
    expect(onScreen({ x: 100, y: 50, width: 900, height: 600 })).toEqual({ x: 100, y: 50, width: 900, height: 600 })
    expect(onScreen({ x: -8, y: -8, width: 1300, height: 780 })).toEqual({ x: 0, y: 0, width: 1280, height: 760 })
    expect(onScreen({ x: 1000, y: 0, width: 200, height: 100 })).toEqual({ x: 800, y: 0, width: 480, height: 360 })
    for (const bad of [{ x: 3000, y: 0, width: 900, height: 600 }, { x: 0, y: -1600, width: 900, height: 600 }, { x: 0, y: 0, width: 0, height: 600 }, { x: NaN, y: 0, width: 900, height: 600 }, { x: '1', y: 0, width: 1, height: 1 }, null, undefined, 'x']) expect(onScreen(bad)).toBeNull()
  })
})
