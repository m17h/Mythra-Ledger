import { describe, expect, it } from 'vitest'
import { StyleTable } from './styles'

describe('interned styles are deeply immutable', () => {
  it('freezes nested parts, the default and the explicit-default sentinel', () => {
    const t = new StyleTable()
    const id = t.intern({ font: { bold: true }, border: { top: { style: 'thin', color: '#000' } } })
    const s = t.get(id)
    expect(Object.isFrozen(s)).toBe(true)
    expect(Object.isFrozen(s.font)).toBe(true)
    expect(Object.isFrozen(s.border!.top)).toBe(true)
    expect(() => ((s.font as { bold?: boolean }).bold = false)).toThrow(TypeError)
    expect(Object.isFrozen(t.get(0))).toBe(true)
    expect(Object.isFrozen(t.get(t.explicitDefault()))).toBe(true)
    expect(() => ((t.get(0) as { font?: unknown }).font = {})).toThrow(TypeError)
    // a caller's object passed to intern is not frozen behind its back... but its copy is
    const mine = { fill: { color: '#f00' } }
    const id2 = t.intern(mine)
    expect(Object.isFrozen(mine.fill)).toBe(false)
    expect(t.get(id2).fill?.color).toBe('#f00')
    expect(t.apply(id, { font: { italic: true } })).not.toBe(id)
    expect(t.get(id).font?.italic).toBeUndefined()
  })
})
