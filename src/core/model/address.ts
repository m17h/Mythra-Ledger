/**
 * Cell / range addressing utilities. All indices are 0-based internally.
 * A1 notation is used only at the boundaries (UI, formulas, Claude tools).
 */

export const MAX_ROWS = 1_048_576
export const MAX_COLS = 16_384

export interface CellAddress {
  row: number
  col: number
}

/** Inclusive, normalized (start <= end) rectangular range. */
export interface RangeAddress {
  start: CellAddress
  end: CellAddress
}

/** Unique numeric key for a cell within a sheet. Fits safely in a JS number. */
export function cellKey(row: number, col: number): number {
  return row * MAX_COLS + col
}

export function keyToAddress(key: number): CellAddress {
  return { row: Math.floor(key / MAX_COLS), col: key % MAX_COLS }
}

/** 0 -> "A", 25 -> "Z", 26 -> "AA" */
export function colToLetters(col: number): string {
  let s = ''
  let n = col + 1
  while (n > 0) {
    const rem = (n - 1) % 26
    s = String.fromCharCode(65 + rem) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

/** "A" -> 0, "AA" -> 26. Case-insensitive. Returns -1 if invalid. */
export function lettersToCol(letters: string): number {
  let n = 0
  for (const ch of letters.toUpperCase()) {
    const c = ch.charCodeAt(0)
    if (c < 65 || c > 90) return -1
    n = n * 26 + (c - 64)
  }
  return n - 1
}

export function formatAddress(addr: CellAddress, absRow = false, absCol = false): string {
  return `${absCol ? '$' : ''}${colToLetters(addr.col)}${absRow ? '$' : ''}${addr.row + 1}`
}

export function formatRange(range: RangeAddress): string {
  const a = formatAddress(range.start)
  const b = formatAddress(range.end)
  return a === b ? a : `${a}:${b}`
}

const CELL_RE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/

/** Parse "A1" / "$B$7". Returns null when invalid or out of bounds. */
export function parseAddress(text: string): CellAddress | null {
  const m = CELL_RE.exec(text.trim())
  if (!m) return null
  const col = lettersToCol(m[1])
  const row = parseInt(m[2], 10) - 1
  if (col < 0 || col >= MAX_COLS || row < 0 || row >= MAX_ROWS) return null
  return { row, col }
}

export function normalizeRange(a: CellAddress, b: CellAddress): RangeAddress {
  return {
    start: { row: Math.min(a.row, b.row), col: Math.min(a.col, b.col) },
    end: { row: Math.max(a.row, b.row), col: Math.max(a.col, b.col) }
  }
}

/**
 * Parse "A1", "A1:C5", whole columns "A:C", whole rows "2:5".
 * An optional sheet prefix is NOT handled here; see parseSheetRange.
 */
export function parseRange(text: string): RangeAddress | null {
  const t = text.trim()
  const parts = t.split(':')
  if (parts.length === 1) {
    const a = parseAddress(parts[0])
    return a ? { start: a, end: a } : null
  }
  if (parts.length !== 2) return null
  const [p, q] = parts.map((s) => s.replace(/\$/g, ''))
  if (/^[A-Za-z]{1,3}$/.test(p) && /^[A-Za-z]{1,3}$/.test(q)) {
    const c1 = lettersToCol(p)
    const c2 = lettersToCol(q)
    if (c1 < 0 || c2 < 0) return null
    return normalizeRange({ row: 0, col: c1 }, { row: MAX_ROWS - 1, col: c2 })
  }
  if (/^\d+$/.test(p) && /^\d+$/.test(q)) {
    const r1 = parseInt(p, 10) - 1
    const r2 = parseInt(q, 10) - 1
    if (r1 < 0 || r2 < 0) return null
    return normalizeRange({ row: r1, col: 0 }, { row: r2, col: MAX_COLS - 1 })
  }
  const a = parseAddress(p)
  const b = parseAddress(q)
  return a && b ? normalizeRange(a, b) : null
}

/** Parse "Sheet1!A1:B2" or "'My Sheet'!A1". Sheet is undefined when not given. */
export function parseSheetRange(text: string): { sheet?: string; range: RangeAddress } | null {
  const t = text.trim()
  const bang = t.lastIndexOf('!')
  if (bang < 0) {
    const range = parseRange(t)
    return range ? { range } : null
  }
  let sheet = t.slice(0, bang)
  if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'")
  const range = parseRange(t.slice(bang + 1))
  return range ? { sheet, range } : null
}

/** Quote a sheet name for use in a reference when needed. */
export function quoteSheetName(name: string): string {
  // Names that read as something else need quotes too: TRUE, R1C1, C
  const plain = /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) && !/^(true|false|r\d*(c\d*)?|c\d*)$/i.test(name) && !parseAddress(name)
  return plain ? name : `'${name.replace(/'/g, "''")}'`
}

export function rangeContains(range: RangeAddress, addr: CellAddress): boolean {
  return (
    addr.row >= range.start.row &&
    addr.row <= range.end.row &&
    addr.col >= range.start.col &&
    addr.col <= range.end.col
  )
}

export function rangesIntersect(a: RangeAddress, b: RangeAddress): boolean {
  return !(a.end.row < b.start.row || a.start.row > b.end.row || a.end.col < b.start.col || a.start.col > b.end.col)
}

export function rangeSize(range: RangeAddress): { rows: number; cols: number } {
  return { rows: range.end.row - range.start.row + 1, cols: range.end.col - range.start.col + 1 }
}

export function* iterateRange(range: RangeAddress): Generator<CellAddress> {
  for (let row = range.start.row; row <= range.end.row; row++) {
    for (let col = range.start.col; col <= range.end.col; col++) yield { row, col }
  }
}
