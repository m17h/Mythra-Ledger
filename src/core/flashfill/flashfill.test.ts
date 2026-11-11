import { describe, expect, it } from 'vitest'
import { applyFlashFill, describeProgram, inferFlashFill, inferFlashFillDetailed, type FlashFillExample } from './infer'
import { book } from '../engine/testutil'
import { flashFill, FlashFillError, FLASH_FILL_CONFLICT } from '../commands/flashFill'

/** Learn from the first `n` rows, then fill the rest. */
function learn(rows: [string[], string][], n = 1): (string | null)[] {
  const ex: FlashFillExample[] = rows.slice(0, n).map(([inputs, output]) => ({ inputs, output }))
  const rest = rows.slice(n).map(([inputs]) => inputs)
  const p = inferFlashFill(ex, rest)
  if (!p) return rest.map(() => null)
  return rest.map((r) => applyFlashFill(p, r))
}
const expected = (rows: [string[], string][], n = 1) => rows.slice(n).map(([, o]) => o)

describe('Flash Fill inference', () => {
  it('extracts first and last names', () => {
    const first: [string[], string][] = [[['John Smith'], 'John'], [['Mary Ann Lee'], 'Mary'], [['Bob Jones'], 'Bob']]
    expect(learn(first)).toEqual(expected(first))
    const last: [string[], string][] = [[['John Smith'], 'Smith'], [['Mary Ann Lee'], 'Lee'], [['Bob Jones'], 'Jones'], [['Ana Paula de Souza'], 'Souza']]
    expect(learn(last)).toEqual(expected(last))
  })

  it('reorders and joins with constants', () => {
    const rows: [string[], string][] = [[['Smith, John'], 'John Smith'], [['Jones, Bob'], 'Bob Jones'], [['Lee, Mary'], 'Mary Lee']]
    expect(learn(rows)).toEqual(expected(rows))
  })

  it('merges columns', () => {
    const rows: [string[], string][] = [[['John', 'Smith'], 'John Smith'], [['Mary', 'Lee'], 'Mary Lee'], [['Bob', "O'Neil"], "Bob O'Neil"]]
    expect(learn(rows)).toEqual(expected(rows))
    const email: [string[], string][] = [[['John', 'Smith'], 'john.smith@corp.com'], [['Mary', 'Lee'], 'mary.lee@corp.com'], [['Bob', 'Jones'], 'bob.jones@corp.com']]
    expect(learn(email)).toEqual(expected(email))
  })

  it('changes case', () => {
    const proper: [string[], string][] = [[['john smith'], 'John Smith'], [['MARY LEE'], 'Mary Lee'], [['bOB jones'], 'Bob Jones']]
    expect(learn(proper)).toEqual(expected(proper))
    const upper: [string[], string][] = [[['abc-12'], 'ABC-12'], [['xyz-9'], 'XYZ-9']]
    expect(learn(upper)).toEqual(expected(upper))
  })

  it('builds initials and usernames', () => {
    const initials: [string[], string][] = [[['John Smith'], 'J.S.'], [['Mary Lee'], 'M.L.'], [['Bob Jones'], 'B.J.']]
    expect(learn(initials)).toEqual(expected(initials))
    const user: [string[], string][] = [[['John Smith'], 'jsmith'], [['Mary Lee'], 'mlee'], [['Bob Jones'], 'bjones']]
    expect(learn(user)).toEqual(expected(user))
  })

  it('extracts by delimiters (email domains, file extensions, codes)', () => {
    const domain: [string[], string][] = [[['john@example.com'], 'example.com'], [['mary@test.org'], 'test.org'], [['bob@mail.co.uk'], 'mail.co.uk']]
    expect(learn(domain, 2)).toEqual(expected(domain, 2))
    const user: [string[], string][] = [[['john@example.com'], 'john'], [['mary.lee@test.org'], 'mary.lee'], [['bob@mail.co.uk'], 'bob']]
    expect(learn(user, 2)).toEqual(expected(user, 2))
    const code: [string[], string][] = [[['Order #1234 shipped'], '1234'], [['Order #98 pending'], '98'], [['Order #5550 shipped'], '5550']]
    expect(learn(code)).toEqual(expected(code))
  })

  it('reformats digits by position (phone numbers) and dates by token', () => {
    const phone: [string[], string][] = [[['5551234567'], '(555) 123-4567'], [['2125550000'], '(212) 555-0000'], [['8005551212'], '(800) 555-1212']]
    expect(learn(phone)).toEqual(expected(phone))
    const date: [string[], string][] = [[['2024-03-15'], '15/03/2024'], [['2023-12-01'], '01/12/2023'], [['1999-07-04'], '04/07/1999']]
    expect(learn(date)).toEqual(expected(date))
  })

  it('uses a second example to disambiguate', () => {
    // From "John Smith" -> "Smith" alone, "last word" and "second word" are both plausible.
    const rows: [string[], string][] = [[['John Smith'], 'Smith'], [['Mary Ann Lee'], 'Ann'], [['Ana Paula Souza'], 'Paula']]
    expect(learn(rows, 2)).toEqual(['Paula'])
  })

  it('refuses constant outputs and impossible examples', () => {
    expect(inferFlashFill([{ inputs: ['a'], output: 'x' }, { inputs: ['b'], output: 'x' }])).toBeNull()
    expect(inferFlashFill([{ inputs: ['John'], output: 'J' }, { inputs: ['Mary'], output: 'Q' }])).toBeNull()
    expect(inferFlashFill([])).toBeNull()
  })

  it('describes programs', () => {
    const p = inferFlashFill([{ inputs: ['Smith, John'], output: 'John Smith' }])!
    expect(describeProgram(p)).toBe('word[-1]@0 + " " + word[0]@0')
  })
})

describe('Flash Fill command', () => {
  it('fills the column from typed examples as one undo step', () => {
    const t = book({ A1: 'Full Name', B1: 'First', A2: 'John Smith', A3: 'Mary Lee', A4: 'Bob Jones', B2: 'John' })
    const r = flashFill(t.wb, t.sheetId, { row: 1, col: 1 })
    expect(r.filled).toHaveLength(2)
    expect(t.range('B2:B4')).toEqual([['John'], ['Mary'], ['Bob']])
    expect(t.wb.undoLabel).toBe('Flash Fill')
    t.wb.undo()
    expect(t.get('B3')).toBeNull()
  })

  it('writes text, uses formatted numbers as input and keeps the header out of the examples', () => {
    const t = book({ A1: 'ID', B1: 'Code', A2: 1001, A3: 1002, A4: 1003, B2: 'X-1001' })
    flashFill(t.wb, t.sheetId, { row: 1, col: 1 })
    expect(t.range('B3:B4')).toEqual([['X-1002'], ['X-1003']])
  })

  it('merges several input columns and fills to the right of the data', () => {
    const t = book({ A1: 'John', B1: 'Smith', A2: 'Mary', B2: 'Lee', A3: 'Bob', B3: 'Jones', C1: 'Smith, John' })
    flashFill(t.wb, t.sheetId, { row: 0, col: 2 })
    expect(t.range('C2:C3')).toEqual([['Lee, Mary'], ['Jones, Bob']])
  })

  it('reports Excel’s message when there is no pattern', () => {
    const t = book({ A1: 'a', A2: 'b' })
    expect(() => flashFill(t.wb, t.sheetId, { row: 0, col: 1 })).toThrow(FlashFillError)
    const u = book({ A1: 'a', A2: 'b', B1: 'zzz' })
    expect(() => flashFill(u.wb, u.sheetId, { row: 0, col: 1 })).toThrow(/didn't see a pattern/)
  })
})

describe('Flash Fill inference: more patterns and limits', () => {
  it('handles middle initials, last-first with case and numbers inside text', () => {
    const mid: [string[], string][] = [[['John Quincy Adams'], 'John Q. Adams'], [['Mary Ann Lee'], 'Mary A. Lee'], [['Bob Ray Jones'], 'Bob R. Jones']]
    expect(learn(mid)).toEqual(expected(mid))
    const lf: [string[], string][] = [[['john', 'smith'], 'SMITH, J.'], [['mary', 'lee'], 'LEE, M.'], [['bob', 'jones'], 'JONES, B.']]
    expect(learn(lf)).toEqual(expected(lf))
    const num: [string[], string][] = [[['Item 42 (blue)'], '42'], [['Item 7 (red)'], '7'], [['Item 1234 (green)'], '1234']]
    expect(learn(num)).toEqual(expected(num))
    const ext: [string[], string][] = [[['report.final.pdf'], 'pdf'], [['notes.txt'], 'txt'], [['a.b.c.docx'], 'docx']]
    expect(learn(ext)).toEqual(expected(ext))
  })

  it('stays fast on long text', () => {
    const long = 'The quick brown fox jumps over the lazy dog near the riverbank today'
    const t0 = Date.now()
    const p = inferFlashFill([{ inputs: [long], output: long.toUpperCase() }])
    expect(p && applyFlashFill(p, ['abc def'])).toBe('ABC DEF')
    expect(Date.now() - t0).toBeLessThan(3000)
  })
})

describe('Flash Fill command: contradictory and ambiguous examples', () => {
  it('never discards a non-header example that contradicts the others', () => {
    const t = book({ A1: 'Amount', B1: 'Rate', A2: 20000, B2: 0.05, C2: 36, A3: 'John Smith', A4: 'Mary Ann Lee', A5: 'Bob Jones', B3: 'John' })
    expect(() => flashFill(t.wb, t.sheetId, { row: 2, col: 1 })).toThrow(FLASH_FILL_CONFLICT)
    expect(t.get('B4')).toBeNull()
    const u = book({ A1: 'John Smith', A2: 'Mary Lee', A3: 'Bob Jones', A4: 'Ana Souza', B1: 'John', B2: 'Lee' })
    expect(() => flashFill(u.wb, u.sheetId, { row: 0, col: 1 })).toThrow(/couldn't find a pattern/)
    expect(u.get('B3')).toBeNull()
  })

  it('still sets a header row aside', () => {
    const t = book({ A1: 'Name', B1: 'First', A2: 'John Smith', B2: 'John', A3: 'Mary Lee', B3: 'Mary', A4: 'Bob Jones' })
    flashFill(t.wb, t.sheetId, { row: 1, col: 1 })
    expect(t.get('B4')).toBe('Bob')
  })

  it('refuses to fill when the top patterns disagree on the rows to fill', () => {
    // "second word" and "last word" both explain two-word examples; they differ on three words.
    const ex = [{ inputs: ['John Smith'], output: 'Smith' }, { inputs: ['Mary Lee'], output: 'Lee' }]
    const r = inferFlashFillDetailed(ex, [['Bob Jones'], ['Ana Paula Souza']])
    expect(r.ambiguous).toBe(true)
    expect(inferFlashFill(ex, [['Ana Paula Souza']])).toBeNull()
    // no disagreement on these rows -> fills
    expect(inferFlashFillDetailed(ex, [['Bob Jones']]).ambiguous).toBe(false)
    // a single example is a guess, as in Excel
    expect(inferFlashFillDetailed([ex[0]], [['Ana Paula Souza']]).ambiguous).toBe(false)
    const t = book({ A1: 'John Smith', B1: 'Smith', A2: 'Mary Lee', B2: 'Lee', A3: 'Ana Paula Souza' })
    expect(() => flashFill(t.wb, t.sheetId, { row: 0, col: 1 })).toThrow(FLASH_FILL_CONFLICT)
  })
})
