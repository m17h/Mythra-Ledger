import { Workbook, newId } from '../model/workbook'
import { Sheet } from '../model/sheet'
import { MAX_COLS, MAX_ROWS } from '../model/address'
import { parseInput } from '../commands/input'
import { formatCellValue } from '../format'
import { invariantInput } from '../locale/formulaText'
import { region, type Region } from '../locale/region'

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
  // Where the semicolon separates lists, commas are decimal signs as a rule.
  if (region().list === ';' && counts.get(';')! > 0 && counts.get(';')! >= counts.get('\t')!) return ';'
  return [...counts].sort((a, b) => b[1] - a[1])[0][0]
}

/** How the values of a file are written: by the region, but fields separated by commas have no decimal commas. */
export const csvRegion = (delimiter: string, r: Region = region()): Region =>
  delimiter === ',' && r.decimal === ',' ? { ...r, decimal: '.', thousands: ',', list: ',', arrayColumn: ',' } : r

/**
 * RFC 4180, with LF/CR line-ending tolerance. No phantom record after a final newline.
 * Malformed quoting is tolerated the way Excel opens such files: characters after a closing
 * quote are appended to the field, and an unterminated quote runs to the end of the text.
 */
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
    else field += ch
  }
  if (quoted || field !== '' || row.length || closed || !/[\r\n]$/.test(text)) { row.push(field); rows.push(row) }
  return rows
}

/**
 * Excel's "CSV (Comma delimited)" saves in the ANSI code page and "Unicode Text" saves UTF-16LE,
 * so only decode as UTF-8 when the bytes are valid UTF-8; otherwise fall back to Windows-1252.
 */
export function decodeCsvBytes(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2))
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes.subarray(2))
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  } catch {
    return new TextDecoder('windows-1252').decode(bytes)
  }
}

export function importCsv(data: string | ArrayBuffer | Uint8Array, options: CsvOptions = {}): Workbook {
  const text = typeof data === 'string' ? data : decodeCsvBytes(data instanceof Uint8Array ? data : new Uint8Array(data))
  const delimiter = options.delimiter ?? detectDelimiter(text), r = csvRegion(delimiter)
  const rows = parseCsv(text, delimiter)
  if (rows.length > MAX_ROWS || rows.some(r => r.length > MAX_COLS)) throw new Error('CSV exceeds worksheet limits')
  const wb = new Workbook({ empty: true })
  wb.loadWithoutRollback(() => {
    const sheet = new Sheet(newId('sheet'), options.sheetName ?? 'Sheet1')
    wb.insertSheet(sheet)
    rows.forEach((row, i) => row.forEach((raw, c) => {
      const parsed = parseInput(invariantInput(raw, r), undefined, r)
      wb.setCell(sheet.id, i, c, { value: parsed.value, formula: parsed.formula,
        styleId: parsed.impliedFormat ? wb.styles.intern({ numberFormat: parsed.impliedFormat }) : undefined })
    }))
  })
  wb.clearHistory()
  wb.engine?.rebuild()
  return wb
}

/** Export the used rectangle from A1, retaining leading empty rows/columns. */
export function exportCsv(wb: Workbook, sheetOrId: Sheet | string = wb.sheets[0], options: CsvOptions = {}): string {
  wb.endTrial()
  const sheet = typeof sheetOrId === 'string' ? wb.getSheet(sheetOrId) : sheetOrId
  if (!sheet) throw new Error('Unknown sheet')
  const delimiter = options.delimiter ?? region().list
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
