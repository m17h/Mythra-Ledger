import { Workbook, newId } from '../model/workbook'
import { Sheet } from '../model/sheet'
import { MAX_COLS, MAX_ROWS } from '../model/address'
import { parseInput } from '../commands/input'
import { formatCellValue } from '../format'

export interface CsvOptions { delimiter?: string; bom?: boolean; sheetName?: string }

/** Delimiters inside quoted fields must not influence detection. */
export function detectDelimiter(text: string): string {
  const counts = new Map([ [',', 0], ['\t', 0], [';', 0] ])
  let quoted = false, rows = 0
  for (let i = 0; i < text.length && rows < 20; i++) {
    const ch = text[i]
    if (ch === '"') { if (quoted && text[i + 1] === '"') i++; else quoted = !quoted }
    else if (!quoted) {
      if (counts.has(ch)) counts.set(ch, counts.get(ch)! + 1)
      if (ch === '\n') rows++
    }
  }
  return [...counts].sort((a, b) => b[1] - a[1])[0][0]
}

/** RFC 4180, with LF/CR line-ending tolerance. No phantom record after a final newline. */
export function parseCsv(text: string, delimiter = detectDelimiter(text)): string[][] {
  if (delimiter.length !== 1 || /["\r\n]/.test(delimiter)) throw new Error('Invalid CSV delimiter')
  text = text.replace(/^\uFEFF/, '')
  if (!text) return []
  const rows: string[][] = []
  let row: string[] = [], field = '', quoted = false, closed = false
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') { field += '"'; i++ } else { quoted = false; closed = true }
      } else field += ch
    } else if (ch === delimiter) { row.push(field); field = ''; closed = false }
    else if (ch === '\r' || ch === '\n') {
      row.push(field); rows.push(row); row = []; field = ''; closed = false
      if (ch === '\r' && text[i + 1] === '\n') i++
    } else if (ch === '"' && field === '' && !closed) quoted = true
    else {
      if (closed) throw new Error('Unexpected character after closing CSV quote')
      field += ch
    }
  }
  if (quoted) throw new Error('Unterminated quoted CSV field')
  if (field !== '' || row.length || closed || !/[\r\n]$/.test(text)) { row.push(field); rows.push(row) }
  return rows
}

export function importCsv(data: string | ArrayBuffer | Uint8Array, options: CsvOptions = {}): Workbook {
  const text = typeof data === 'string' ? data : new TextDecoder('utf-8').decode(data)
  const rows = parseCsv(text, options.delimiter)
  if (rows.length > MAX_ROWS || rows.some(r => r.length > MAX_COLS)) throw new Error('CSV exceeds worksheet limits')
  const wb = new Workbook({ empty: true })
  wb.withoutHistory(() => {
    const sheet = new Sheet(newId('sheet'), options.sheetName ?? 'Sheet1')
    wb.insertSheet(sheet)
    rows.forEach((row, r) => row.forEach((raw, c) => {
      const parsed = parseInput(raw)
      wb.setCell(sheet.id, r, c, { value: parsed.value, formula: parsed.formula,
        styleId: parsed.impliedFormat ? wb.styles.intern({ numberFormat: parsed.impliedFormat }) : undefined })
    }))
  })
  wb.clearHistory()
  wb.engine?.rebuild()
  return wb
}

/** Export the used rectangle from A1, retaining leading empty rows/columns. */
export function exportCsv(wb: Workbook, sheetOrId: Sheet | string = wb.sheets[0], options: CsvOptions = {}): string {
  const sheet = typeof sheetOrId === 'string' ? wb.getSheet(sheetOrId) : sheetOrId
  if (!sheet) throw new Error('Unknown sheet')
  const delimiter = options.delimiter ?? ','
  if (delimiter.length !== 1 || /["\r\n]/.test(delimiter)) throw new Error('Invalid CSV delimiter')
  const quote = (s: string) => s.includes(delimiter) || /["\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s
  const used = sheet.usedRange(), lines: string[] = []
  if (used) for (let r = 0; r <= used.end.row; r++) {
    const fields: string[] = []
    for (let c = 0; c <= used.end.col; c++) fields.push(quote(formatCellValue(sheet.getValue(r, c), wb.styles.get(sheet.styleIdAt(r, c)).numberFormat).text))
    lines.push(fields.join(delimiter))
  }
  return (options.bom ? '\uFEFF' : '') + (lines.length ? lines.join('\r\n') + '\r\n' : '')
}
