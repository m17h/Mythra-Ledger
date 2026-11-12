/**
 * Fast copy/fill translation of one source formula to many destinations.
 *
 * `engine.translateFormula` tokenizes the formula on every call (~1.5µs). A fill of 800k cells
 * translates the SAME source formula by different offsets, so this scans it once into literal
 * text + plain A1 references (engine/shape.ts) and renders each destination by shifting the
 * references, mirroring engine/adjust.ts `translateFormulaText` for that subset (own-sheet cell and
 * range references; anything else yields null and callers use the engine).
 *
 * Callers must verify the result against `engine.translateFormula` on sample destinations (the
 * engine may be replaced) — see `verifiedTranslator`.
 */
import { MAX_COLS, MAX_ROWS, quoteSheetName, type CellAddress } from '../model/address'
import { scanShape } from '../engine/shape'
import { formatRefInfo, type RefInfo } from '../engine/tokenizer'
import type { WorkbookEngine } from '../model/workbook'

export type Translator = (dRow: number, dCol: number) => string

export function compileTranslator(formula: string): Translator | null {
  const shape = scanShape(formula)
  if (!shape) return null
  const refs = shape.refs
  const lits: string[] = []
  const texts: string[] = []
  let at = 0
  for (let i = 0; i < refs.length; i++) {
    const r = refs[i]
    if (r.sheet !== undefined || r.sheet2 !== undefined || r.trim !== undefined || (r.kind !== 'cell' && r.kind !== 'range')) return null
    const s = shape.spans[2 * i]
    const e = shape.spans[2 * i + 1]
    lits.push(formula.slice(at, s))
    texts.push(formula.slice(s, e))
    at = e
  }
  const tail = formula.slice(at)
  return (dr, dc) => {
    if (dr === 0 && dc === 0) return formula
    let out = ''
    for (let i = 0; i < refs.length; i++) {
      out += lits[i]
      const ref = refs[i]
      const next = shift(ref, dr, dc)
      out += next === null ? '#REF!' : same(next, ref) ? texts[i] : formatRefInfo(next, quoteSheetName)
    }
    return out + tail
  }
}

function same(a: RefInfo, b: RefInfo): boolean {
  return a.r1 === b.r1 && a.r2 === b.r2 && a.c1 === b.c1 && a.c2 === b.c2
}

/** engine/adjust.ts shiftRef for kind 'cell' | 'range'. */
function shift(info: RefInfo, dr: number, dc: number): RefInfo | null {
  let { r1, r2, c1, c2, ar1, ar2, ac1, ac2 } = info
  if (!ar1) r1 += dr
  if (!ar2) r2 += dr
  if (!ac1) c1 += dc
  if (!ac2) c2 += dc
  if (info.kind === 'cell') {
    r2 = r1
    c2 = c1
  }
  if (r1 < 0 || r2 < 0 || c1 < 0 || c2 < 0 || r1 >= MAX_ROWS || r2 >= MAX_ROWS || c1 >= MAX_COLS || c2 >= MAX_COLS) return null
  if (r1 > r2) {
    ;[r1, r2] = [r2, r1]
    ;[ar1, ar2] = [ar2, ar1]
  }
  if (c1 > c2) {
    ;[c1, c2] = [c2, c1]
    ;[ac1, ac2] = [ac2, ac1]
  }
  return { ...info, r1, r2, c1, c2, ar1, ar2, ac1, ac2 }
}

/**
 * A translator for `formula` at `from`, checked against the engine on the given sample
 * destinations; null when the fast path does not apply (callers translate with the engine).
 */
export function verifiedTranslator(engine: WorkbookEngine, formula: string, from: CellAddress, samples: CellAddress[]): Translator | null {
  const t = compileTranslator(formula)
  if (!t) return null
  for (const to of samples) if (t(to.row - from.row, to.col - from.col) !== engine.translateFormula(formula, from, to)) return null
  return t
}
