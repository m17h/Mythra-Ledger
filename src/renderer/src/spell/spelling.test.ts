import { describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { setRangeInputs } from '@core/commands'
import { MAX_BATCH, SpellSession, spellCells, tokens } from './spelling'

const opts = { ignoreUppercase: true, ignoreNumbers: true, ignoreInternet: true }
const dictionary = new Set(['the', 'quick', 'brown', 'fox', 'budget', 'total', "don't", 'report'])
const suggest = (w: string) => (w === 'teh' ? ['the', 'ten'] : w === 'qiuck' ? ['quick'] : [])
const calls: string[][] = []
const checker = {
  check: async (words: string[]) => { calls.push(words); return Object.fromEntries(words.filter((w) => !dictionary.has(w.toLowerCase())).map((w) => [w, suggest(w)])) }
}

describe('spelling tokens', () => {
  it('skips URLs, e-mail, words with digits and ALL CAPS per the options', () => {
    const t = tokens('See www.example.com or me@x.org, Q3 USA 5-day don\'t teh.', opts).map((x) => x.word)
    expect(t).toEqual(['See', 'or', "don't", 'teh'])
    expect(tokens('USA Q3', { ...opts, ignoreUppercase: false, ignoreNumbers: false }).map((x) => x.word)).toEqual(['USA', 'Q'])
    expect(tokens('héllo wörld', opts).map((x) => [x.word, x.start])).toEqual([['héllo', 0], ['wörld', 6]])
  })
})

describe('SpellSession', () => {
  function sheet() {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['teh quick fox', { formula: '"teh"' }], [42, 'Budget totl'], ['qiuck teh report', null]])
    return { wb, s }
  }
  it('checks text constants only, from the active cell, wrapping around', () => {
    const { s } = sheet()
    expect(spellCells(s, { row: 1, col: 0 }, null)).toEqual([{ row: 1, col: 1 }, { row: 2, col: 0 }, { row: 0, col: 0 }])
    expect(spellCells(s, { row: 0, col: 0 }, { start: { row: 1, col: 0 }, end: { row: 2, col: 1 } })).toEqual([{ row: 1, col: 1 }, { row: 2, col: 0 }])
  })
  it('supports Ignore Once, Ignore All, Change and Change All', async () => {
    const { wb, s } = sheet()
    const writes: string[] = []
    const apply = (a: { row: number; col: number }, text: string) => { writes.push(text); setRangeInputs(wb, s.id, a, [[{ value: text }]]) }
    const session = new SpellSession(s, spellCells(s, { row: 0, col: 0 }, null), checker, opts)
    let issue = (await session.next(apply))!
    expect(issue).toMatchObject({ word: 'teh', row: 0, col: 0, suggestions: ['the', 'ten'] })
    // Change All: fix here, and later occurrences are fixed automatically.
    apply(issue, session.change(issue, 'the', true))
    issue = (await session.next(apply))!
    expect(issue).toMatchObject({ word: 'totl', row: 1, col: 1 })
    session.skip(issue)
    issue = (await session.next(apply))!
    expect(issue).toMatchObject({ word: 'qiuck', row: 2, col: 0 })
    session.ignore(issue)
    expect((await session.next(apply))).toBeNull()
    expect(s.getValue(0, 0)).toBe('the quick fox')
    expect(s.getValue(2, 0)).toBe('qiuck the report')
    expect(writes).toEqual(['the quick fox', 'qiuck the report'])
    // Each distinct word is checked once.
    expect(calls.flat().filter((w) => w === 'teh').length).toBe(1)
  })
})

describe('SpellSession review fixes', () => {
  const misspell = (words: string[]) => Object.fromEntries(words.filter((w) => /^x/.test(w)).map((w) => [w, ['fix']]))
  it('batches words across cells (≤ MAX_BATCH per request) and never treats unchecked words as correct', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    const alpha = (i: number) => String(i).split('').map((d) => 'abcdefghij'[Number(d)]).join('')
    const rows = Array.from({ length: 300 }, (_, i) => [`word${alpha(i)} more${alpha(i)} xbad${alpha(i)}`])
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, rows)
    const sizes: number[] = []
    const session = new SpellSession(s, spellCells(s, { row: 0, col: 0 }, null), { check: async (w) => { sizes.push(w.length); return misspell(w) } }, opts)
    let found = 0
    for (let i = 0; i < 300; i++) { const issue = await session.next(() => {}); if (!issue) break; found++; session.skip(issue) }
    expect(found).toBe(300)
    expect(Math.max(...sizes)).toBeLessThanOrEqual(MAX_BATCH)
    // 900 distinct words in far fewer requests than cells.
    expect(sizes.length).toBeLessThan(20)
    expect(sizes.reduce((a, b) => a + b, 0)).toBe(900)
  })
  it('skips locked cells and counts them', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['xone'], ['xtwo']])
    const session = new SpellSession(s, spellCells(s, { row: 0, col: 0 }, null), { check: async (w) => misspell(w) }, opts, new Set(), { isLocked: (a) => a.row === 0 })
    expect((await session.next(() => {}))?.word).toBe('xtwo')
    expect(session.skippedLocked).toBe(1)
  })
  it('applies option changes to the running check', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['XCAPS xlow']])
    const session = new SpellSession(s, spellCells(s, { row: 0, col: 0 }, null), { check: async (w) => Object.fromEntries(w.filter((x) => /^x/i.test(x)).map((x) => [x, []])) }, { ...opts, ignoreUppercase: false })
    const first = (await session.next(() => {}))!
    expect(first.word).toBe('XCAPS')
    session.setOptions({ ...opts, ignoreUppercase: true })
    session.rewind(first)
    expect((await session.next(() => {}))?.word).toBe('xlow')
  })
  it('can be cancelled while waiting for the checker', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['xone']])
    let release!: () => void
    const session = new SpellSession(s, spellCells(s, { row: 0, col: 0 }, null), { check: (w) => new Promise((r) => { release = () => r(misspell(w)) }) }, opts)
    const pending = session.next(() => {})
    await new Promise((r) => setTimeout(r, 0))
    session.cancel()
    release()
    expect(await pending).toBeNull()
  })
})
