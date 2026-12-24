/**
 * Every function with typical arguments, omitted ones, text, blanks, errors and arrays, compared with
 * the answers of Microsoft Excel in `fixtures/functions.json` (`scripts/excel/function-cases.mjs`).
 * `known` lists by reason the formulas where we differ, on purpose or not yet; a formula there that
 * starts to agree fails the test too, so that the list stays true.
 */
import { describe, expect, it } from 'vitest'
import { addSheet, renameSheet, setCellInput, setRangeInputs } from '../commands'
import { Workbook } from '../model/workbook'
import { createEngine } from '.'
import fixture from './fixtures/functions.json'

type V = number | string | boolean | null | { e: string } | V[][]
const data = fixture.data as unknown as Record<string, V[]>
const cases = fixture.cases as unknown as Record<string, [string, V][]>
const known = fixture.known as unknown as Record<string, string[]>

const plain = (v: unknown): V =>
  Array.isArray(v) ? v.map((r) => (r as unknown[]).map(plain) as V[]) : v && typeof v === 'object' ? { e: (v as { code: string }).code } : ((v ?? 0) as V)

function same(a: V, b: V): boolean {
  if (Array.isArray(a) !== Array.isArray(b)) {
    const [list, one] = Array.isArray(a) ? [a, b] : [b as V[][], a]
    return list.length === 1 && list[0].length === 1 && same(list[0][0], one)
  }
  if (Array.isArray(a) && Array.isArray(b)) {
    return a.length === b.length && a.every((r, i) => r.length === b[i].length && r.every((v, j) => same(v, b[i][j])))
  }
  // Excel stops its approximations at different digits.
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= Math.max(1e-9 * Math.max(Math.abs(a), Math.abs(b)), 1e-12)
  return JSON.stringify(a ?? 0) === JSON.stringify(b ?? 0)
}

const wb = new Workbook()
renameSheet(wb, wb.sheets[0].id, 'Ask')
addSheet(wb, 'D')
const engine = createEngine(wb)
const d = wb.getSheetByName('D')!
for (const letter in data) {
  data[letter].forEach((v, row) => {
    const col = letter.charCodeAt(0) - 65
    if (typeof v === 'string' && !v.startsWith('=')) wb.setCell(d.id, row, col, { value: v, styleId: 0 })
    else if (typeof v === 'string') setCellInput(wb, d.id, row, col, v)
    else if (v !== null) setRangeInputs(wb, d.id, { row, col }, [[v as number | boolean]])
  })
}
const differs = new Map(Object.entries(known).flatMap(([why, list]) => list.map((f) => [f, why] as const)))

describe("the answers are Excel's", () => {
  it.each(Object.keys(cases))('%s', (fn) => {
    const wrong: string[] = []
    for (const [args, excel] of cases[fn]) {
      const f = fn + args
      const refused = engine.validate(f)
      const ours = refused ? 'refused' : plain(engine.evaluate(f, wb.sheets[0].id, { row: 4, col: 2 }))
      if (same(ours, excel) === differs.has(f)) wrong.push(differs.has(f) ? `=${f} agrees now` : `=${f} is ${JSON.stringify(excel)}, not ${JSON.stringify(ours)}`)
    }
    expect(wrong).toEqual([])
  })
})
