import { describe, expect, it, vi } from 'vitest'
import { MAX_COLS, parseRange } from '@core/model/address'
import { changedRangeIntersects } from './changeIntersection'

const key = (row: number, col: number) => row * MAX_COLS + col

describe('changed range intersection', () => {
  it('probes a tiny consumer range without enumerating millions of changed cells', () => {
    const keys = new Set([key(5, 3)])
    Object.defineProperty(keys, 'size', { value: 4_000_000 })
    keys[Symbol.iterator] = () => { throw new Error('must not enumerate the change set') }
    expect(changedRangeIntersects(keys, parseRange('D6')!)).toBe(true)
    expect(changedRangeIntersects(keys, parseRange('A1:B2')!)).toBe(false)
  })

  it('short circuits the changed-key iterator for a large source without allocating points', () => {
    const keys = new Set([key(1, 1), key(5, 3)])
    const iterator = keys.values()
    const next = vi.fn(iterator.next.bind(iterator))
    // A custom iterator proves the first intersecting key ends the search.
    keys[Symbol.iterator] = () => ({ next, [Symbol.iterator]() { return this } })
    expect(changedRangeIntersects(keys, parseRange('A1:Z1000')!)).toBe(true)
    expect(next).toHaveBeenCalledTimes(1)
  })

  it('excludes the report itself but still sees changed source cells outside it', () => {
    expect(changedRangeIntersects(new Set([key(1, 1)]), parseRange('A1:Z1000')!, parseRange('A1:C3')!)).toBe(false)
    expect(changedRangeIntersects(new Set([key(1, 1), key(4, 1)]), parseRange('A1:Z1000')!, parseRange('A1:C3')!)).toBe(true)
    expect(changedRangeIntersects(new Set(), parseRange('A1')!)).toBe(false)
  })
})
