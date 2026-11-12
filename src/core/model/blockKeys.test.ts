import { describe, expect, it } from 'vitest'
import { BlockKeySet } from './blockKeys'
import { MAX_COLS } from './address'

const K = (r: number, c: number) => r * MAX_COLS + c

describe('BlockKeySet behaves like a native Set', () => {
  it('delete then add moves the key to the end; sizes and membership agree', () => {
    const flags = [Uint8Array.from([1, 1, 0, 1]), Uint8Array.from([1, 0, 1, 1])]
    const b = new BlockKeySet(10, 2, 4, flags, 1, 6, false)
    const n = new Set<number>(b)
    expect([...n]).toEqual([K(10, 2), K(10, 3), K(11, 2), K(12, 3), K(13, 2), K(13, 3)])
    for (const s of [b, n] as Set<number>[]) {
      s.delete(K(10, 3))
      s.add(K(99, 0))
      s.add(K(10, 3))
      s.add(K(11, 2)) // already present: no move
      s.delete(K(12, 3))
    }
    expect([...b]).toEqual([...n])
    expect(b.size).toBe(n.size)
    expect(b.has(K(10, 3))).toBe(true)
    expect(b.delete(K(10, 3))).toBe(true)
    expect(b.has(K(10, 3))).toBe(false)
    expect(b.size).toBe(n.size - 1)
    b.clear()
    expect(b.size).toBe(0)
    expect([...b]).toEqual([])
  })
})
