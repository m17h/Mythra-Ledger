/** Test helpers for engine tests (not a test file itself). */
import { parseAddress, parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import type { CellValue } from '../model/types'
import * as cmd from '../commands'
import { createEngine, type FormulaEngine } from '.'

export type Input = string | number | boolean | null

/** Deterministic pseudo-random source for RAND tests. */
export function seeded(seed = 42): () => number {
  let s = seed >>> 0
  return () => {
    s = (s * 1664525 + 1013904223) >>> 0
    return s / 4294967296
  }
}

export interface TestBook {
  wb: Workbook
  eng: FormulaEngine
  sheetId: string
  /** Type into a cell like a user ("=..." for formulas). Address may be sheet-qualified ("Sheet2!B3"). */
  set(addr: string, input: Input): void
  /** Write a block of values starting at addr. */
  fill(addr: string, rows: Input[][]): void
  get(addr: string): CellValue
  /** Values of a range as a 2D array. */
  range(ref: string): CellValue[][]
  /** Evaluate an ad-hoc formula (relative to cell `at`, default Z1000 on the first sheet). */
  ev(formula: string, at?: string): CellValue | CellValue[][]
  sheet(name: string): string
}

export function book(cells: Record<string, Input> = {}, sheets: string[] = []): TestBook {
  const wb = new Workbook()
  for (const name of sheets) cmd.addSheet(wb, name)
  const eng = createEngine(wb, { now: () => 45000.5, random: seeded() })
  const resolve = (addr: string) => {
    const bang = addr.lastIndexOf('!')
    const sheetName = bang >= 0 ? addr.slice(0, bang).replace(/^'|'$/g, '') : wb.sheets[0].name
    const s = wb.getSheetByName(sheetName)
    if (!s) throw new Error('no sheet ' + sheetName)
    return { s, a: bang >= 0 ? addr.slice(bang + 1) : addr }
  }
  const tb: TestBook = {
    wb,
    eng,
    sheetId: wb.sheets[0].id,
    set(addr, input) {
      const { s, a } = resolve(addr)
      const p = parseAddress(a)!
      if (typeof input === 'string') cmd.setCellInput(wb, s.id, p.row, p.col, input)
      else cmd.setRangeInputs(wb, s.id, p, [[input]])
    },
    fill(addr, rows) {
      const { s, a } = resolve(addr)
      const p = parseAddress(a)!
      cmd.setRangeInputs(wb, s.id, p, rows)
    },
    get(addr) {
      const { s, a } = resolve(addr)
      const p = parseAddress(a)!
      return s.getValue(p.row, p.col)
    },
    range(ref) {
      const { s, a } = resolve(ref)
      const r = parseRange(a)!
      const out: CellValue[][] = []
      for (let row = r.start.row; row <= r.end.row; row++) {
        const line: CellValue[] = []
        for (let col = r.start.col; col <= r.end.col; col++) line.push(s.getValue(row, col))
        out.push(line)
      }
      return out
    },
    ev(formula, at = 'Z1000') {
      const { s, a } = resolve(at)
      return eng.evaluate(formula, s.id, parseAddress(a)!)
    },
    sheet(name) {
      return wb.getSheetByName(name)!.id
    }
  }
  for (const [addr, v] of Object.entries(cells)) tb.set(addr, v)
  return tb
}

export const err = (code: string) => ({ type: 'error', code })
