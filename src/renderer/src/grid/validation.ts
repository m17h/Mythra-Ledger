/**
 * Data-validation checks and list values. Pure TS (no DOM).
 */
import { parseSheetRange, type CellAddress } from '@core/model/address'
import type { Sheet } from '@core/model/sheet'
import type { CellValue, DataValidation } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import { parseInput } from '@core/commands/input'
import { formatCellValue } from '@core/format'
import { region, US } from '@core/locale/region'
import { numberText } from '@core/engine/values'

export function validationAt(sheet: Sheet, row: number, col: number): DataValidation | undefined {
  return sheet.props.dataValidations.find((dv) =>
    dv.ranges.some((r) => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col)
  )
}

/** A formula of the validation as it reads for the cell at `at`: relative references follow the cell. */
function formulaAt(wb: Workbook, dv: DataValidation, text: string, at: CellAddress): string {
  const from = dv.ranges[0]?.start
  if (!wb.engine || !from || (from.row === at.row && from.col === at.col) || !/[A-Za-z]/.test(text)) return text
  try {
    return wb.engine.translateFormula(text, from, at)
  } catch {
    return text
  }
}

function evalOperand(wb: Workbook, sheet: Sheet, text: string, at: CellAddress): CellValue {
  const t = text.trim().replace(/^=/, '')
  if (t === '') return null
  const lit = parseInput(t, undefined, US)
  if (lit.formula === undefined && typeof lit.value === 'number') return lit.value
  if (/^".*"$/.test(t)) return t.slice(1, -1)
  const engine = wb.engine
  if (!engine) return lit.value
  try {
    const v = engine.evaluate(t, sheet.id, at)
    return Array.isArray(v) ? (v[0]?.[0] ?? null) : v
  } catch {
    return null
  }
}

/** Values offered by a list validation (literal "a,b,c" or a range/formula). */
export function listValues(wb: Workbook, sheet: Sheet, dv: DataValidation, at: CellAddress): string[] {
  const f = (dv.formulas[0] ?? '').trim()
  if (!f) return []
  const body = f.replace(/^=/, '')
  // literal list: "Yes,No" or Yes,No
  if (!f.startsWith('=') || /^".*"$/.test(body)) {
    const s = body.replace(/^"|"$/g, '')
    return s.split(/,|;/).map((x) => x.trim()).filter((x) => x !== '').map((x) => (/^-?\d*\.\d+$/.test(x) ? x.replace('.', region().decimal) : x))
  }
  const own = formulaAt(wb, dv, body, at)
  const ref = parseSheetRange(own.replace(/\$/g, ''))
  if (ref) {
    const src = ref.sheet ? wb.getSheetByName(ref.sheet) : sheet
    if (src) {
      const out: string[] = []
      const r = ref.range
      for (let row = r.start.row; row <= Math.min(r.end.row, r.start.row + 5000); row++)
        for (let col = r.start.col; col <= r.end.col; col++) {
          const c = src.getCell(row, col)
          if (!c || c.value === null || c.value === '') continue
          out.push(formatCellValue(c.value, wb.styles.get(c.styleId).numberFormat).text)
        }
      return out
    }
  }
  const engine = wb.engine
  if (engine) {
    try {
      const v = engine.evaluate(own, sheet.id, at)
      const flat = Array.isArray(v) ? v.flat() : [v]
      return flat.filter((x) => x !== null && x !== '').map((x) => (typeof x === 'object' && x ? x.code : typeof x === 'number' ? numberText(x, region()) : String(x)))
    } catch {
      /* ignore */
    }
  }
  return []
}

/**
 * Check typed input against the cell's validation. Returns the failing
 * validation (so the caller can show its message), or null when valid.
 */
export function checkValidation(wb: Workbook, sheet: Sheet, row: number, col: number, raw: string): DataValidation | null {
  const dv = validationAt(sheet, row, col)
  if (!dv || dv.type === 'any' || dv.showErrorAlert === false) return null
  if (raw === '') return dv.allowBlank === false ? dv : null
  const parsed = parseInput(raw)
  if (parsed.formula !== undefined) return null // formulas are evaluated later; Excel validates result, skip here
  const v = parsed.value
  const at = { row, col }
  if (dv.type === 'list') {
    const items = listValues(wb, sheet, dv, at)
    const text = String(typeof v === 'object' && v ? v.code : v)
    return items.some((i) => i.toLowerCase() === raw.trim().toLowerCase() || i.toLowerCase() === text.toLowerCase()) ? null : dv
  }
  const operand = (t: string) => formulaAt(wb, dv, t.trim().replace(/^=/, ''), at)
  if (dv.type === 'custom') {
    const res = evalOperand(wb, sheet, operand(dv.formulas[0] ?? 'TRUE'), at)
    return res === false || res === 0 ? dv : null
  }
  let n: number | null = null
  if (dv.type === 'textLength') n = raw.length
  else if (typeof v === 'number') n = v
  if (n === null) return dv
  if (dv.type === 'whole' && !Number.isInteger(n)) return dv
  if (dv.type === 'time' && (n < 0 || n >= 1) && typeof v === 'number') {
    /* allow times > 1 day? Excel treats time as fraction; accept */
  }
  const a = evalOperand(wb, sheet, operand(dv.formulas[0] ?? ''), at)
  const b = evalOperand(wb, sheet, operand(dv.formulas[1] ?? ''), at)
  const x = typeof a === 'number' ? a : null
  const y = typeof b === 'number' ? b : null
  const op = dv.operator ?? 'between'
  const ok = (() => {
    switch (op) {
      case 'between': return x !== null && y !== null ? n >= Math.min(x, y) && n <= Math.max(x, y) : true
      case 'notBetween': return x !== null && y !== null ? n < Math.min(x, y) || n > Math.max(x, y) : true
      case 'equal': return x === null || n === x
      case 'notEqual': return x === null || n !== x
      case 'greaterThan': return x === null || n > x
      case 'lessThan': return x === null || n < x
      case 'greaterThanOrEqual': return x === null || n >= x
      case 'lessThanOrEqual': return x === null || n <= x
    }
  })()
  return ok ? null : dv
}
