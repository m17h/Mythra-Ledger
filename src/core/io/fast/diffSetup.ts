/**
 * Vitest setup: every classic importXlsx call anywhere in the test suite is cross-checked against
 * the fast importer (same bytes), turning all existing xlsx round-trip tests into differential
 * fidelity tests. Disable with CELLAR_NO_FAST_DIFF=1. Modules load lazily (only files that import).
 *
 * Tolerated differences — places where the classic (ExcelJS) path is wrong and the fast path is
 * right (see knownClassicBugs):
 *  - formula caches of 0 / FALSE: ExcelJS's FormulaValue drops falsy results, classic reads null;
 *  - notes on cells that have no <c> in <sheetData>: ExcelJS attaches notes only to parsed cells;
 *  - hyperlinked date cells: classic stores a JS Date object as the value, fast the serial;
 *  - date-formatted formula cells caching text/errors/booleans: classic reads null.
 */
import type { Workbook } from '../../model/workbook'

/** ExcelJS's utils.isDateFmt (kept local: this file must not import the importer eagerly). */
const isDateFormat = (fmt: string | undefined) => !!fmt && /[ymdhMsb]+/.test(fmt.replace(/\[[^\]]*]/g, '').replace(/"[^"]*"/g, ''))

type Json = any

/** Rewrite the fast snapshot where the classic importer is known to be wrong. */
export function knownClassicBugs(fast: Json, classic: Json): Json {
  const out = structuredClone(fast)
  out.sheets?.forEach((s: Json, i: number) => {
    const c = classic.sheets?.[i]
    if (!c) return
    for (const [k, cell] of Object.entries(s.cells) as [string, Json][]) {
      const old = c.cells[k]
      if (old && old.value === null && cell.formula !== undefined && (cell.value === 0 || cell.value === false)) cell.value = null
      // Hyperlinked date-formatted number: ExcelJS's {text: Date, hyperlink} reaches the model as
      // a JS Date object (classic scalar() returns `text` as is); fast reads the serial.
      if (old && old.value instanceof Date && typeof cell.value === 'number') cell.value = old.value
      // Date-formatted formula cell with a non-numeric cache (text, error, boolean): ExcelJS turns
      // the cached result into a Date and the classic importer ends up with null or NaN.
      if (old && (old.value === null || Number.isNaN(old.value)) && cell.formula !== undefined && cell.value !== null && typeof cell.value !== 'number' && isDateFormat(JSON.parse(cell.style)?.numberFormat)) cell.value = old.value
    }
    const classicNotes = new Set(c.comments.map((n: Json) => n[0]))
    s.comments = s.comments.filter((n: Json) => {
      if (classicNotes.has(n[0])) return true
      const row = Math.floor(n[0] / 16384), col = n[0] % 16384
      return !!c.cells[`${row},${col}`]
    })
  })
  return out
}

if (!process.env.CELLAR_NO_FAST_DIFF) {
  ;(globalThis as { __cellarAfterClassicImport?: (bytes: Uint8Array, wb: Workbook) => Promise<void> }).__cellarAfterClassicImport = async (bytes, classic) => {
    const [{ importXlsxFast }, { firstDifference, workbookSnapshot }] = await Promise.all([import('../fastImport'), import('./snapshot')])
    const expected = workbookSnapshot(classic)
    let fast: Workbook
    // The second import must not double console output that tests count.
    const warn = console.warn
    console.warn = () => {}
    try {
      fast = await importXlsxFast(bytes)
    } catch (error) {
      throw new Error(`Fast importer failed where the classic importer succeeded: ${error instanceof Error ? error.stack : String(error)}`)
    } finally {
      console.warn = warn
    }
    const diff = firstDifference(knownClassicBugs(workbookSnapshot(fast), expected), expected, 'workbook')
    if (diff) throw new Error(`Fast importer differs from the classic importer at ${diff}`)
  }
}
