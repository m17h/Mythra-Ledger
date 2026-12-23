/**
 * Copy / cut / paste between the grid, the system clipboard (TSV + HTML) and
 * the in-app clipboard (which preserves formulas, styles and merges).
 */
import { MAX_COLS, MAX_ROWS, type RangeAddress } from '@core/model/address'
import { cmd } from '../host/cmd'
import type * as cmdTypes from '@core/commands'
import type { CellStyle } from '@core/model/types'
import { useDoc, activeSheet } from '../state/doc'
import { useUi } from '../state/ui'
import { clipToUsed, isWholeCols, isWholeRows } from '../grid/selection'
import { parseHTMLTable, parseTSV } from './format'
import { selectRange } from '../commands/nav'
import { blockIfLoading } from '../files/loadingState'
import { hostFor } from '../host/current'
import { copyPayload, pasteClipOp, type PasteClipArg } from '../host/docOps'
import { after, isPromise, type Maybe } from '../host/route'
import { growTables } from '../tables/growTables'

const normalize = (s: string) => s.replace(/\r\n?/g, '\n').replace(/\n+$/, '')

function copySource(): RangeAddress | null {
  const doc = useDoc.getState()
  const sel = doc.selection
  if (sel.ranges.length !== 1) {
    void useUi.getState().showMessage('Mythra Ledger', "This action won't work on multiple selections.")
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
  return copyPayload(useDoc.getState().workbook, activeSheet(), range)
}


/** Copy (or cut) the selection. If `event` is given, data is written into it (native copy event). */
export async function copySelection(cut: boolean, event?: ClipboardEvent): Promise<void> {
  // Cut removes cells: while loading it copies only (and says why).
  if (cut && blockIfLoading()) cut = false
  const range = copySource()
  if (!range) return
  const cells = (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1)
  if (cells > 2_000_000) {
    void useUi.getState().showMessage('Mythra Ledger', 'The selection is too large to copy.')
    return
  }
  const doc = useDoc.getState()
  const host = hostFor(doc.workbook)
  if (host && event?.clipboardData) {
    // The payload is built on the host (asynchronously): write it with the async clipboard API.
    event.preventDefault()
    event = undefined
  }
  let data: cmdTypes.ClipboardData
  let text: string, html: string
  if (host) {
    // DocumentHost: the snapshot stays on the host; the UI keeps a reference (and the payload).
    const r = await host.query<{ text: string; html: string; ref: cmdTypes.ClipboardData }>('copy', { range }, { sheetId: doc.activeSheetId, selection: doc.selection })
    ;({ text, html } = r)
    data = r.ref
  } else {
    data = cmd.snapshotRange(doc.workbook, doc.activeSheetId, range)
    ;({ text, html } = buildClipboardPayload(range))
  }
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
  mode?: cmdTypes.PasteMode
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
  if (blockIfLoading()) { event?.preventDefault(); return }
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
  if (blockIfLoading()) return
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
  const arg: PasteClipArg = { data: clip.data, dest, mode: opts.mode, transpose: opts.transpose, skipBlanks: opts.skipBlanks }
  const host = hostFor(wb)
  const done: Maybe<unknown> = host
    ? host.op('pasteClip', arg).then((r) => r.value)
    : pasteClipOp({ wb, sheetId }, arg).value
  after(done, (r) => {
    const result = r as RangeAddress | undefined
    if (!result) return
    selectRange(result, result.start)
    if (opts.mode !== 'formats') growTables(sheetId, [result])
  })
  if (isPromise(done)) done.catch((e: unknown) => void useUi.getState().showMessage('Mythra Ledger', e instanceof Error ? e.message : String(e)))
}

export function pasteExternal(text: string, html: string, opts: PasteOptions = {}): void {
  if (blockIfLoading()) return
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
    void useUi.getState().showMessage('Mythra Ledger', "The data you're pasting doesn't fit in the sheet.")
    return
  }
  wb.transact('Paste', () => {
    const inputs: cmdTypes.CellInput[][] = grid.map((row) => row.map((t) => (opts.skipBlanks && t === '' ? (undefined as unknown as cmdTypes.CellInput) : t)))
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
  const pasted = { start: dest, end: { row: dest.row + rows - 1, col: dest.col + cols - 1 } }
  selectRange(pasted, dest)
  if (opts.mode !== 'formats') growTables(sheetId, [pasted])
}

export function clearClipboardMarquee(): void {
  if (useUi.getState().clip) useUi.getState().set({ clip: null })
}
