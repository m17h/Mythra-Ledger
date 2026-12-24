/**
 * Custom columns: a formula of this app where [Price] is the row's value of that column. The rows go
 * into a workbook of their own with the formula filled down, so every function works as on a sheet
 * (those that look at the sheet itself have nothing to see).
 */
import { colToLetters } from '../model/address'
import { Sheet } from '../model/sheet'
import type { CellValue } from '../model/types'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import { tryParse } from '../engine/parser'
import { tokenize } from '../engine/tokenizer'
import { QueryError, type QueryTable } from './types'

/** The formula cut at its columns: text, column, text, column, …, text. `names` null: any column will do. */
export function formulaParts(formula: string, names: string[] | null): { text: string[]; columns: string[] } {
  const f = formula.trim().replace(/^=/, '')
  if (!f) throw new QueryError('Type a formula.')
  const text: string[] = [], columns: string[] = []
  let from = 0
  for (const t of tokenize(f)) {
    if (t.type === 'structured') {
      const name = f.slice(t.start, t.end).replace(/^\[@?/, '').replace(/\]$/, '').replace(/^\[(.*)\]$/, '$1').replace(/'([[\]#'@])/g, '$1')
      const hit = !names ? name : names.find((n) => n === name) ?? names.find((n) => n.toLowerCase() === name.toLowerCase())
      if (hit === undefined) throw new QueryError(`The column “${name}” was not found.`)
      text.push(f.slice(from, t.start))
      columns.push(hit)
      from = t.end
    } else if (t.ref) throw new QueryError(`A custom column cannot use cells (${f.slice(t.start, t.end)}). Write the names of columns in square brackets: [Price]*2.`)
  }
  text.push(f.slice(from))
  return { text, columns }
}

/** Why the formula cannot be used, or null. */
export function formulaProblem(formula: string, names: string[]): string | null {
  try {
    const { text, columns } = formulaParts(formula, names)
    const r = tryParse(text.map((x, i) => x + (i < columns.length ? 'A1' : '')).join(''))
    return r.ast ? null : r.error?.message ?? 'There is a problem with this formula.'
  } catch (e) { return e instanceof Error ? e.message : String(e) }
}

/** `blank`: a row in which a used column is blank gives a blank. */
export function evaluateColumn(t: QueryTable, formula: string, blank = false): CellValue[] {
  const names = t.columns.map((c) => c.name), problem = formulaProblem(formula, names)
  if (problem) throw new QueryError(problem)
  if (!t.rows.length) return []
  const { text, columns } = formulaParts(formula, names)
  const used = [...new Set(columns)], from = used.map((n) => names.indexOf(n))
  const letters = columns.map((n) => colToLetters(used.indexOf(n) + 1))
  const wb = new Workbook({ empty: true })
  wb.loadWithoutRollback(() => {
    wb.insertSheet(new Sheet('q', 'Query'))
    for (let r = 0; r < t.rows.length; r++) {
      let f = text[0]
      for (let i = 0; i < letters.length; i++) f += `$${letters[i]}${r + 1}${text[i + 1]}`
      wb.setCell('q', r, 0, { value: null, formula: f })
      from.forEach((c, i) => { const v = t.rows[r][c]; if (v !== null) wb.setCell('q', r, i + 1, { value: v }) })
    }
  })
  createEngine(wb)
  const s = wb.sheets[0]
  return t.rows.map((row, r) => (blank && from.some((c) => row[c] === null) ? null : s.getValue(r, 0)))
}
