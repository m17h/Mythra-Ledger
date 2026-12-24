/**
 * Copy / cut / paste between the grid, the system clipboard (TSV + HTML) and
 * the in-app clipboard (which preserves formulas, styles and merges).
 */
import { MAX_COLS, MAX_ROWS, type RangeAddress } from '@core/model/address'
import { invariantInput } from '@core/locale/formulaText'
import { cmd } from '../host/cmd'
import * as cmdTypes from '@core/commands'
import { MULTI_COPY_ERROR } from '@core/commands/pasteSpecial'
import type { CellStyle, RichRun } from '@core/model/types'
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

const say = (message: string) => void useUi.getState().showMessage('Mythra Ledger', message)
const errorText = (e: unknown) => (e instanceof Error ? e.message : String(e))

function copySource(cut: boolean): RangeAddress[] | null {
  const { ranges } = useDoc.getState().selection
  if (cut && ranges.length !== 1) {
    say(MULTI_COPY_ERROR)
    return null
  }
  const used = activeSheet().usedRange()
  return ranges.map((r) => (!isWholeCols(r) && !isWholeRows(r) ? r
    : clipToUsed(r, used ? { start: { row: 0, col: 0 }, end: used.end } : null) ?? { start: r.start, end: r.start }))
}

/** Copy (or cut) the selection. If `event` is given, data is written into it (native copy event). */
export async function copySelection(cut: boolean, event?: ClipboardEvent): Promise<void> {
  // Cut removes cells: while loading it copies only (and says why).
  if (cut && blockIfLoading()) cut = false
  const ranges = copySource(cut)
  if (!ranges) return
  const cells = ranges.reduce((n, r) => n + (r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1), 0)
  if (cells > 2_000_000) return say('The selection is too large to copy.')
  const doc = useDoc.getState()
  const host = hostFor(doc.workbook)
  if (host && event?.clipboardData) {
    // The payload is built on the host (asynchronously): write it with the async clipboard API.
    event.preventDefault()
    event = undefined
  }
  let data: cmdTypes.ClipboardData
  let text: string, html: string
  try {
    if (host) {
      // DocumentHost: the snapshot stays on the host; the UI keeps a reference (and the payload).
      const r = await host.query<{ text: string; html: string; ref: cmdTypes.ClipboardData }>('copy', { ranges, all: cut }, { sheetId: doc.activeSheetId, selection: doc.selection })
      ;({ text, html } = r)
      data = r.ref
    } else {
      // A filter's hidden rows are not copied; a cut moves every cell.
      data = cut ? cmd.snapshotRange(doc.workbook, doc.activeSheetId, ranges[0]) : cmd.withObjects(doc.workbook, cmd.copyRanges(doc.workbook, doc.activeSheetId, ranges))
      ;({ text, html } = copyPayload(doc.workbook, activeSheet(), data.source, data))
    }
  } catch (e) {
    event?.preventDefault()
    return say(errorText(e))
  }
  useUi.getState().set({ clip: { data, cut, sheetId: doc.activeSheetId, range: ranges[0], ranges, text }, lastPaste: null })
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
  mode?: cmdTypes.PasteWhat
  operation?: cmdTypes.PasteOperation
  transpose?: boolean
  skipBlanks?: boolean
  link?: boolean
  /** Where to paste (the paste-options button repeats a paste at the same place); default: the selection. */
  dest?: RangeAddress
}

async function readSystemClipboard(): Promise<{ text: string; html: string; picture?: Blob }> {
  let text = ''
  let html = ''
  let picture: Blob | undefined
  try {
    if (navigator.clipboard?.read) {
      const items = await navigator.clipboard.read()
      for (const item of items) {
        if (item.types.includes('text/html')) html = await (await item.getType('text/html')).text()
        if (item.types.includes('text/plain')) text = await (await item.getType('text/plain')).text()
        const type = item.types.find((t) => t.startsWith('image/'))
        if (type) picture = await item.getType(type)
      }
    } else text = await navigator.clipboard.readText()
  } catch {
    try {
      text = await navigator.clipboard.readText()
    } catch {
      /* no access */
    }
  }
  return { text, html, picture }
}

/** Paste into the selection. Pass a native paste event when available. */
export async function pasteClipboard(opts: PasteOptions = {}, event?: ClipboardEvent): Promise<void> {
  if (blockIfLoading()) { event?.preventDefault(); return }
  let text = ''
  let html = ''
  let picture: Blob | undefined
  if (event?.clipboardData) {
    text = event.clipboardData.getData('text/plain')
    html = event.clipboardData.getData('text/html')
    picture = [...(event.clipboardData.files ?? [])].find((f) => f.type.startsWith('image/'))
    event.preventDefault()
  } else ({ text, html, picture } = await readSystemClipboard())
  if (picture && !text.trim() && !parseHTMLTable(html)) return (await import('../objects/objectActions')).pastePictureFile(picture)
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
  const dest = opts.dest ?? doc.selection.ranges[doc.selection.ranges.length - 1]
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
  const arg: PasteClipArg = { data: clip.data, dest, what: opts.mode, operation: opts.operation, link: opts.link, transpose: opts.transpose, skipBlanks: opts.skipBlanks }
  const host = hostFor(wb)
  const done: Maybe<unknown> = host
    ? host.op('pasteClip', arg).then((r) => r.value)
    : pasteClipOp({ wb, sheetId }, arg).value
  after(done, (r) => {
    const result = r as RangeAddress | undefined
    if (!result) return
    selectRange(result, result.start)
    if (opts.link || cmdTypes.pasteWritesContents(opts.mode ?? 'all')) growTables(sheetId, [result])
    useUi.getState().set({ lastPaste: { sheetId, dest, target: result } })
  })
  if (isPromise(done)) done.catch((e: unknown) => say(errorText(e)))
}

export function pasteExternal(text: string, html: string, opts: PasteOptions = {}): void {
  if (blockIfLoading()) return
  const doc = useDoc.getState()
  const wb = doc.workbook
  const sheetId = doc.activeSheetId
  const dest = (opts.dest ?? doc.selection.ranges[doc.selection.ranges.length - 1]).start
  const table = html ? parseHTMLTable(html) : null
  const what = opts.mode ?? 'all'
  const contents = cmdTypes.pasteWritesContents(what)
  const looks = ['all', 'formats', 'valuesAndFormats', 'noBorders', 'allAndColumnWidths', 'allMergingConditionalFormats'].includes(what)
  let grid: string[][]
  let styles: ((CellStyle & { nf?: string }) | null)[][] = []
  let merges: RangeAddress[] = []
  let runs: (RichRun[] | undefined)[][] = []
  if (table) {
    runs = table.cells.map((row) => row.map((c) => c?.runs))
    grid = table.cells.map((row) => row.map((c) => c?.text ?? ''))
    styles = table.cells.map((row) => row.map((c) => (c?.style || c?.numberFormat ? { ...(c.style ?? {}), nf: c.numberFormat } : null)))
    merges = table.merges
  } else {
    if (!text) return
    grid = parseTSV(text)
  }
  if (!grid.length) return
  grid = grid.map((row) => row.map((t) => invariantInput(t)))
  if (opts.transpose) {
    const w = Math.max(...grid.map((r) => r.length))
    grid = Array.from({ length: w }, (_, j) => grid.map((r) => r[j] ?? ''))
    styles = []
    runs = []
    merges = []
  }
  const rows = grid.length
  const cols = Math.max(...grid.map((r) => r.length))
  if (dest.row + rows > MAX_ROWS || dest.col + cols > MAX_COLS) {
    return say("The data you're pasting doesn't fit in the sheet.")
  }
  wb.transact('Paste', () => {
    const inputs: cmdTypes.CellInput[][] = grid.map((row) => row.map((t) => (opts.skipBlanks && t === '' ? (undefined as unknown as cmdTypes.CellInput) : t)))
    if (!contents) { /* formats only */ }
    else if (opts.skipBlanks) {
      inputs.forEach((row, i) => row.forEach((v, j) => {
        if (v !== undefined) cmd.setCellInput(wb, sheetId, dest.row + i, dest.col + j, String(v))
      }))
    } else cmd.setRangeInputs(wb, sheetId, dest, inputs)
    if (looks) {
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
      if (contents) runs.forEach((row, i) => row.forEach((r, j) => { if (r) cmd.setCellRich(wb, sheetId, dest.row + i, dest.col + j, grid[i][j], r) }))
      for (const m of merges)
        cmd.mergeCells(wb, sheetId, { start: { row: dest.row + m.start.row, col: dest.col + m.start.col }, end: { row: dest.row + m.end.row, col: dest.col + m.end.col } })
    }
  })
  const pasted = { start: dest, end: { row: dest.row + rows - 1, col: dest.col + cols - 1 } }
  selectRange(pasted, dest)
  if (contents) growTables(sheetId, [pasted])
  useUi.getState().set({ lastPaste: { sheetId, dest: { start: dest, end: dest }, target: pasted, external: { text, html } } })
}

export function clearClipboardMarquee(): void {
  if (useUi.getState().clip) useUi.getState().set({ clip: null })
}
