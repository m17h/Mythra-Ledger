/** engine.onValuesChanged: the computed cells each recalculation batch changed. */
import { describe, expect, it } from 'vitest'
import { cellKey } from '../model/address'
import { book } from './testutil'

const keys = (m: Map<string, Set<number>> | undefined, sheetId: string) => [...(m?.get(sheetId) ?? [])].sort((a, b) => a - b)
const k = (row: number, col: number) => cellKey(row, col)

describe('onValuesChanged', () => {
  it('reports recomputed formulas whose value changed, and spill cells written or removed', () => {
    const t = book({ A1: 1, B1: '=A1*2', C1: '=B1+1', D1: '=A1*0', E1: '=SEQUENCE(A1+2)' })
    const batches: Map<string, Set<number>>[] = []
    const off = t.eng.onValuesChanged((m) => batches.push(m))
    t.set('A1', 2)
    expect(batches.length).toBe(1)
    // B1 and C1 change; the spill grows from E1:E3 to E1:E4 (E4 created, E1:E3 unchanged)
    expect(keys(batches[0], t.sheetId)).toEqual([k(0, 1), k(0, 2), k(3, 4)].sort((a, b) => a - b))
    t.set('A1', 0)
    // spill shrinks to E1:E2: E3 and E4 removed; B1, C1 change
    expect(keys(batches[1], t.sheetId)).toEqual([k(0, 1), k(0, 2), k(2, 4), k(3, 4)].sort((a, b) => a - b))
    t.set('Z9', 'unrelated')
    expect(batches.length).toBe(2)
    off()
    t.set('A1', 5)
    expect(batches.length).toBe(2)
  })
})
