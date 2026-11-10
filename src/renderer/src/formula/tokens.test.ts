import { describe, expect, it } from 'vitest'
import { autocompletePrefix, canInsertRef, coloredRefs, cycleAbsolute, functionAtCaret, refText, tokenize } from './tokens'
import { parseRange } from '@core/model/address'

describe('formula tokens', () => {
  it('tokenizes refs, functions, strings', () => {
    const t = tokenize('=SUM(A1:B2, Sheet2!C3, \'My Sheet\'!$D$4) & "x,y" + LOG10(5)')
    const refs = t.filter((x) => x.type === 'ref')
    expect(refs.map((r) => r.text)).toEqual(['A1:B2', 'Sheet2!C3', "'My Sheet'!$D$4"])
    expect(refs[2].sheet).toBe('My Sheet')
    expect(refs[2].range).toEqual(parseRange('D4'))
    expect(t.filter((x) => x.type === 'func').map((x) => x.text)).toEqual(['SUM', 'LOG10'])
    expect(t.some((x) => x.type === 'string' && x.text === '"x,y"')).toBe(true)
  })
  it('handles whole rows / columns', () => {
    const refs = tokenize('=SUM(A:A, 2:3)').filter((x) => x.type === 'ref')
    expect(refs.map((r) => r.text)).toEqual(['A:A', '2:3'])
  })
  it('colours repeated refs identically', () => {
    const c = coloredRefs('=A1+B2+$A$1')
    expect(c[0].color).toBe(c[2].color)
    expect(c[0].color).not.toBe(c[1].color)
  })
  it('detects point-mode positions', () => {
    expect(canInsertRef('=', 1)).toBe(true)
    expect(canInsertRef('=SUM(', 5)).toBe(true)
    expect(canInsertRef('=A1+', 4)).toBe(true)
    expect(canInsertRef('=A1', 3)).toBe(false)
    expect(canInsertRef('="a', 3)).toBe(false)
    expect(canInsertRef('abc', 3)).toBe(false)
  })
  it('finds autocomplete prefix and function context', () => {
    expect(autocompletePrefix('=SU', 3)).toEqual({ prefix: 'SU', start: 1 })
    expect(autocompletePrefix('=A1+vl', 6)).toEqual({ prefix: 'vl', start: 4 })
    expect(autocompletePrefix('="SU', 4)).toBeNull()
    expect(functionAtCaret('=IF(A1>0, SUM(B1,', 18)).toEqual({ name: 'SUM', argIndex: 1 })
    expect(functionAtCaret('=IF(A1>0, SUM(B1,C1), ', 22)).toEqual({ name: 'IF', argIndex: 2 })
  })
  it('cycles absolute references with F4', () => {
    let r = cycleAbsolute('=A1+B2', 3)!
    expect(r.text).toBe('=$A$1+B2')
    r = cycleAbsolute(r.text, 3)!
    expect(r.text).toBe('=A$1+B2')
    r = cycleAbsolute(r.text, 3)!
    expect(r.text).toBe('=$A1+B2')
    r = cycleAbsolute(r.text, 3)!
    expect(r.text).toBe('=A1+B2')
  })
  it('formats point-mode refs', () => {
    expect(refText(parseRange('A1:B3')!)).toBe('A1:B3')
    expect(refText(parseRange('C5')!, 'My Sheet')).toBe("'My Sheet'!C5")
    expect(refText(parseRange('C5')!, 'Data')).toBe('Data!C5')
  })
})
