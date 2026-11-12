/**
 * Id-anchored formulas must render exactly the text adjustFormulaText would produce, through any
 * sequence of row/column inserts and deletes (on either sheet), with undo and redo.
 */
import { describe, expect, it } from 'vitest'
import { MAX_COLS, MAX_ROWS } from '../model/address'
import type { StructuralChange } from '../model/types'
import { Workbook } from '../model/workbook'
import * as cmd from '../commands'
import { adjustFormulaText } from './adjust'
import { anchorFormula, applyBand, renderFormula, revertPatches, type Band, type IdFormula, type Patch } from './idformula'
import { colLetters } from './tokenizer'
import { seeded } from './testutil'

describe('id-anchored formulas', () => {
  it('render the same text as adjustFormulaText under random structural edits, undo and redo', () => {
    const rnd = seeded(11)
    const int = (n: number) => Math.floor(rnd() * n)
    const wb = new Workbook()
    cmd.addSheet(wb, 'Data 2')
    const [s1, s2] = wb.sheets
    const dollar = () => (rnd() < 0.3 ? '$' : '')
    const cell = () => `${dollar()}${colLetters(int(12))}${dollar()}${1 + int(30)}`
    const refText = (): string => {
      switch (int(9)) {
        case 0:
        case 1:
          return cell()
        case 2:
        case 3: {
          const r1 = int(30)
          const c1 = int(12)
          return `${dollar()}${colLetters(c1)}${dollar()}${r1 + 1}:${dollar()}${colLetters(c1 + int(5))}${dollar()}${r1 + 1 + int(12)}`
        }
        case 4:
          return `${colLetters(int(8))}:${colLetters(8 + int(4))}`
        case 5:
          return `${1 + int(10)}:${11 + int(10)}`
        case 6:
          return `A${1 + int(5)}:B${MAX_ROWS}`
        case 7:
          return `${colLetters(MAX_COLS - 1 - int(3))}${MAX_ROWS - int(3)}`
        default:
          return `'Data 2'!${cell()}`
      }
    }
    const formulas: { host: string; f: IdFormula }[] = []
    let texts: string[] = []
    for (let i = 0; i < 120; i++) {
      const text = `SUM(${refText()},${refText()})*${refText()}+IF(${refText()}>1,"a:b",${refText()})`
      const host = rnd() < 0.75 ? s1.id : s2.id
      const f = anchorFormula(text, host, wb)!
      expect(renderFormula(f, wb)).toBe(text)
      formulas.push({ host, f })
      texts.push(text)
    }
    let last: StructuralChange | null = null
    wb.on((cs) => (last = cs.structural[0] ?? null))
    type Entry = { before: string[]; after: string[]; band: Band; patches: Patch[][] }
    let applied = 0
    let patched = 0
    let changedTexts = 0
    const undo: Entry[] = []
    const redo: Entry[] = []
    const check = (step: number, what: string) => {
      for (let i = 0; i < formulas.length; i++) {
        const got = renderFormula(formulas[i].f, wb)
        if (got !== texts[i]) throw new Error(`step ${step} (${what}), formula ${i}: ${got} !== ${texts[i]}`)
      }
    }
    for (let step = 0; step < 400; step++) {
      const roll = rnd()
      if (roll < 0.15 && undo.length) {
        const e = undo.pop()!
        wb.undo()
        for (const p of e.patches) revertPatches(p)
        texts = e.before
        redo.push(e)
        check(step, 'undo')
        continue
      }
      if (roll < 0.25 && redo.length) {
        const e = redo.pop()!
        wb.redo()
        e.patches = formulas.map(({ f }) => applyBand(f, wb, e.band))
        texts = e.after
        undo.push(e)
        check(step, 'redo')
        continue
      }
      const sheet = rnd() < 0.7 ? s1 : s2
      const rows = rnd() < 0.6
      const insert = rnd() < 0.55
      const max = rows ? MAX_ROWS : MAX_COLS
      const at = rnd() < 0.85 ? int(rows ? 35 : 14) : max - 1 - int(4)
      const count = Math.min(1 + int(3), max - at)
      last = null
      if (rows) (insert ? cmd.insertRows : cmd.deleteRows)(wb, sheet.id, at, count)
      else (insert ? cmd.insertCols : cmd.deleteCols)(wb, sheet.id, at, count)
      const change = last as StructuralChange | null
      if (!change) continue // refused (would push cells off the sheet)
      const band: Band = { sheetId: sheet.id, rows, insert, at, count }
      const before = texts
      texts = texts.map((t, i) => adjustFormulaText(t, formulas[i].host, change, wb))
      const patches = formulas.map(({ f }) => applyBand(f, wb, band))
      applied++
      patched += patches.reduce((n, p) => n + p.length, 0)
      changedTexts += texts.filter((t, i) => t !== before[i]).length
      undo.push({ before, after: texts, band, patches })
      redo.length = 0
      check(step, `${insert ? 'insert' : 'delete'} ${rows ? 'rows' : 'cols'} ${count} at ${rows ? at + 1 : colLetters(at)} on ${sheet.name}`)
    }
    expect(applied).toBeGreaterThan(200)
    expect(patched).toBeGreaterThan(20)
    expect(changedTexts).toBeGreaterThan(5000)
    expect(texts.some((t) => t.includes('#REF!'))).toBe(true)
  })
})
