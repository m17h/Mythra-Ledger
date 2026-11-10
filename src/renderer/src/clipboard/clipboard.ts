/**
 * Copy / cut / paste between the grid, the system clipboard (TSV + HTML) and
 * the in-app clipboard (which preserves formulas, styles and merges).
 */
import { MAX_COLS, MAX_ROWS, type RangeAddress } from '@core/model/address'
import * as cmd from '@core/commands'
import type { CellStyle } from '@core/model/types'
import { useDoc, activeSheet } from '../state/doc'
import { useUi } from '../state/ui'
import { formatted } from '../grid/render'
import { clipToUsed, isWholeCols, isWholeRows } from '../grid/selection'
import { parseHTMLTable, parseTSV, styleToCss, toHTML, toTSV, type HtmlCell } from './format'
import { selectRange } from '../commands/nav'

const normalize = (s: string) => s.replace(/\r\n?/g, '\n').replace(/\n+$/, '')

function copySource(): RangeAddress | null {
  const doc = useDoc.getState()
  const sel = doc.selection
  if (sel.ranges.length !== 1) {
    void useUi.getState().showMessage('Cellar', "This action won't work on multiple selections.")
    return null
  }
  let r = sel.ranges[0]
  if (isWholeCols(r) || isWholeRows(r)) {
    const used = activeSheet().usedRange()
    const clipped = clipToUsed(r, used ? { start: { row: 0, col: 0 }, end: used.end } : null)
    if (!clipped) return { start: r.start, end: r.start }
    r = clipped
  }
  return r
}

/** Build TSV + HTML payloads for a range. */
export function buildClipboardPayload(range: RangeAddress): { text: string; html: string } {
  const wb = useDoc.getState().workbook
  const sheet = activeSheet()
  const grid: string[][] = []
  const html: HtmlCell[][] = []
  const covered = new Set<string>()
  for (let r = range.start.row; r <= range.end.row; r++) {
    if (sheet.hiddenRows.has(r)) continue
    const row: string[] = []
    const hrow: HtmlCell[] = []
    for (let c = range.start.col; c <= range.end.col; c++) {
      if (sheet.hiddenCols.has(c)) continue
      const cell = sheet.getCell(r, c)
      const st = wb.styles.get(sheet.styleIdAt(r, c))
      const text = cell ? formatted(cell, st.numberFormat).text : ''
      row.push(text)
      const m = sheet.mergeAt(r, c)
      const hc: HtmlCell = { text, css: styleToCss(st) || undefined }
      if (m && m.start.row === r && m.start.col === c) {
        hc.colspan = Math.min(m.end.col, range.end.col) - c + 1
        hc.rowspan = Math.min(m.end.row, range.end.row) - r + 1
        for (let i = r; i <= r + hc.rowspan - 1; i++) for (let j = c; j <= c + hc.colspan - 1; j++) if (i !== r || j !== c) covered.add(`${i},${j}`)
      }
      if (covered.has(`${r},${c}`)) hc.covered = true
      hrow.push(hc)
    }
    grid.push(row)
    html.push(hrow)
  }
  return { text: toTSV(grid), html: toHTML(html) }
}

/** Copy (or cut) the selection. If `event` is given, data is written into it (native copy event). */
export async function copySelection(cut: boolean, event?: ClipboardEvent): Promise<void> {
  const range = copySource()
  if (!range) return
  const cells = (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1)
  if (cells > 2_000_000) {
    void useUi.getState().showMessage('Cellar', 'The selection is too large to copy.')
    return
  }
  const doc = useDoc.getState()
  const data = cmd.snapshotRange(doc.workbook, doc.activeSheetId, range)
  const { text, html } = buildClipboardPayload(range)
  useUi.getState().set({ clip: { data, cut, sheetId: doc.activeSheetId, range, text } })
  if (event?.clipboardData) {
    event.clipboardData.setData('text/plain', text)
    event.clipboardData.setData('text/html', html)
    event.preventDefault()
    return
  }
  try {
    const CI = (globalThis as unknown as { ClipboardItem?: typeof ClipboardItem }).ClipboardItem
    if (CI && navigator.clipboard?.write) {
      await navigator.clipboard.write([new CI({ 'text/plain': new Blob([text], { type: 'text/plain' }), 'text/html': new Blob([html], { type: 'text/html' }) })])
    } else await navigator.clipboard.writeText(text)
  } catch {
    try {
      document.execCommand('copy')
    } catch {
      /* in-app clipboard still works */
    }
  }
}

export interface PasteOptions {
  mode?: cmd.PasteMode
  transpose?: boolean
  skipBlanks?: boolean
}

async function readSystemClipboard(): Promise<{ text: string; html: string }> {
  let text = ''
  let html = ''
  try {
    if (navigator.clipboard?.read) {
      const items = await navigator.clipboard.read()
      for (const item of items) {
        if (item.types.includes('text/html')) html = await (await item.getType('text/html')).text()
        if (item.types.includes('text/plain')) text = await (await item.getType('text/plain')).text()
      }
    } else text = await navigator.clipboard.readText()
  } catch {
    try {
      text = await navigator.clipboard.readText()
    } catch {
      /* no access */
    }
  }
  return { text, html }
}

/** Paste into the selection. Pass a native paste event when available. */
export async function pasteClipboard(opts: PasteOptions = {}, event?: ClipboardEvent): Promise<void> {
  let text = ''
  let html = ''
  if (event?.clipboardData) {
    text = event.clipboardData.getData('text/plain')
    html = event.clipboardData.getData('text/html')
    event.preventDefault()
  } else ({ text, html } = await readSystemClipboard())
  const ui = useUi.getState()
  const clip = ui.clip
  const internal = clip && (normalize(text) === normalize(clip.text) || (!text && !html))
  if (internal && clip) pasteInternal(opts)
  else pasteExternal(text, html, opts)
}

export function pasteInternal(opts: PasteOptions = {}): void {
  const ui = useUi.getState()
  const clip = ui.clip
  if (!clip) return
  const doc = useDoc.getState()
  const wb = doc.workbook
  const sheetId = doc.activeSheetId
  const dest = doc.selection.ranges[doc.selection.ranges.length - 1]
  if (!wb.getSheet(clip.sheetId)) {
    ui.set({ clip: null })
    return
  }
  if (clip.cut) {
    cmd.moveRange(wb, clip.sheetId, clip.range, sheetId, dest.start)
    const rows = clip.range.end.row - clip.range.start.row
    const cols = clip.range.end.col - clip.range.start.col
    ui.set({ clip: null })
    selectRange({ start: dest.start, end: { row: dest.start.row + rows, col: dest.start.col + cols } }, dest.start)
    return
  }
  const mode = opts.mode ?? 'all'
  let result: RangeAddress
  if (opts.skipBlanks) {
    const h = clip.data.cells.length
    const w = clip.data.cells[0]?.length ?? 0
    result = { start: dest.start, end: opts.transpose ? { row: dest.start.row + w - 1, col: dest.start.col + h - 1 } : { row: dest.start.row + h - 1, col: dest.start.col + w - 1 } }
    wb.transact('Paste Special', () => {
      clip.data.cells.forEach((row, i) =>
        row.forEach((c, j) => {
          if (!c || (c.value === null && c.formula === undefined)) return
          const ti = opts.transpose ? j : i
          const tj = opts.transpose ? i : j
          const one: cmd.ClipboardData = {
            sourceSheetId: clip.data.sourceSheetId,
            source: { start: { row: clip.data.source.start.row + i, col: clip.data.source.start.col + j }, end: { row: clip.data.source.start.row + i, col: clip.data.source.start.col + j } },
            cells: [[c]],
            merges: [],
            notes: clip.data.notes?.filter((n) => n.row === i && n.col === j).map((n) => ({ ...n, row: 0, col: 0 }))
          }
          const at = { row: dest.start.row + ti, col: dest.start.col + tj }
          if (at.row < MAX_ROWS && at.col < MAX_COLS) cmd.pasteRange(wb, sheetId, { start: at, end: at }, one, mode)
        })
      )
    })
  } else {
    result = cmd.pasteRange(wb, sheetId, dest, clip.data, mode, !!opts.transpose, { label: mode === 'all' ? 'Paste' : 'Paste Special' })
  }
  selectRange(result, result.start)
}

export function pasteExternal(text: string, html: string, opts: PasteOptions = {}): void {
  const doc = useDoc.getState()
  const wb = doc.workbook
  const sheetId = doc.activeSheetId
  const dest = doc.selection.ranges[doc.selection.ranges.length - 1].start
  const table = html ? parseHTMLTable(html) : null
  const valuesOnly = opts.mode === 'values' || opts.mode === 'formulas'
  let grid: string[][]
  let styles: ((CellStyle & { nf?: string }) | null)[][] = []
  let merges: RangeAddress[] = []
  if (table) {
    grid = table.cells.map((row) => row.map((c) => c?.text ?? ''))
    styles = table.cells.map((row) => row.map((c) => (c?.style || c?.numberFormat ? { ...(c.style ?? {}), nf: c.numberFormat } : null)))
    merges = table.merges
  } else {
    if (!text) return
    grid = parseTSV(text)
  }
  if (!grid.length) return
  if (opts.transpose) {
    const w = Math.max(...grid.map((r) => r.length))
    grid = Array.from({ length: w }, (_, j) => grid.map((r) => r[j] ?? ''))
    styles = []
    merges = []
  }
  const rows = grid.length
  const cols = Math.max(...grid.map((r) => r.length))
  if (dest.row + rows > MAX_ROWS || dest.col + cols > MAX_COLS) {
    void useUi.getState().showMessage('Cellar', "The data you're pasting doesn't fit in the sheet.")
    return
  }
  wb.transact('Paste', () => {
    const inputs: cmd.CellInput[][] = grid.map((row) => row.map((t) => (opts.skipBlanks && t === '' ? (undefined as unknown as cmd.CellInput) : t)))
    if (opts.skipBlanks) {
      inputs.forEach((row, i) => row.forEach((v, j) => {
        if (v !== undefined) cmd.setCellInput(wb, sheetId, dest.row + i, dest.col + j, String(v))
      }))
    } else cmd.setRangeInputs(wb, sheetId, dest, inputs)
    if (!valuesOnly && opts.mode !== 'formulas') {
      styles.forEach((row, i) =>
        row.forEach((s, j) => {
          if (!s) return
          const { nf, ...style } = s
          const patch: CellStyle = { ...style }
          if (nf && nf !== 'General' && !/^@$/.test(nf)) patch.numberFormat = nf
          if (!Object.keys(patch).length) return
          const at = { row: dest.row + i, col: dest.col + j }
          cmd.formatRange(wb, sheetId, { start: at, end: at }, patch)
        })
      )
      for (const m of merges)
        cmd.mergeCells(wb, sheetId, { start: { row: dest.row + m.start.row, col: dest.col + m.start.col }, end: { row: dest.row + m.end.row, col: dest.col + m.end.col } })
    }
  })
  selectRange({ start: dest, end: { row: dest.row + rows - 1, col: dest.col + cols - 1 } }, dest)
}

export function clearClipboardMarquee(): void {
  if (useUi.getState().clip) useUi.getState().set({ clip: null })
}
