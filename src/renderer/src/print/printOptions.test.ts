import { describe, expect, it } from 'vitest'
import { nextPrintOptions, rememberedPrintOptions } from './printOptions'

describe('File › Print options', () => {
  it('returns a new object on every change (so React re-renders) and remembers it for the next visit', () => {
    const start = rememberedPrintOptions()
    const a = nextPrintOptions(start, { copies: 3 })
    expect(a).not.toBe(start)
    expect(a.copies).toBe(3)
    const b = nextPrintOptions(a, { what: 'workbook' })
    expect(b).not.toBe(a)
    expect(b).toMatchObject({ copies: 3, what: 'workbook' })
    // The remembered copy is not the live state object (mutating one never changes the other).
    const again = rememberedPrintOptions()
    expect(again).toEqual(b)
    expect(again).not.toBe(b)
    again.copies = 9
    expect(rememberedPrintOptions().copies).toBe(3)
  })
})
