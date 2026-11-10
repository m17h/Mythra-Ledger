/**
 * All UI commands, registered into the command registry. Every surface
 * (keyboard, ribbon, context menus, native menu) dispatches these ids.
 */
import { MAX_COLS, MAX_ROWS, formatRange as a1Range, parseRange as cmdParseRange, type CellAddress, type RangeAddress } from '@core/model/address'
import * as cmd from '@core/commands'
import { fillDown, fillRight } from '@core/commands/fill'
import type { CellStyle, CellValue } from '@core/model/types'
import type { Sheet } from '@core/model/sheet'
import { dateToSerial, timeToSerial } from '@core/model/dates'
import { register } from './registry'
import { useDoc, activeSheet } from '../state/doc'
import { useUi } from '../state/ui'
import { beginEdit, commitEdit } from '../editing/session'
import { copySelection, pasteClipboard, pasteInternal } from '../clipboard/clipboard'
import { focusGrid, revealCell, gridCtl } from '../grid/controller'
import { selectAll, selectCell, selectRange } from './nav'
import { boundingRange, cellIsEmpty, clipToUsed, currentRegion, isWholeCols, isWholeRows } from '../grid/selection'
import { adjustDecimals, COMMA_STYLE } from '../format/numfmt'
import { applyAutoFilter, detectFilterRange } from '../filter/logic'
import { autofitColumns, autofitRows } from '../grid/autofit'
import { formatted } from '../grid/render'

// ---------------------------------------------------------------------------
// helpers
// ---------------------------------------------------------------------------

export function ctx() {
  const doc = useDoc.getState()
  const wb = doc.workbook
  const sheet = wb.getSheet(doc.activeSheetId) ?? wb.sheets[0]
  return { doc, wb, sheet, sheetId: sheet.id, sel: doc.selection, ui: useUi.getState() }
}

const lastRange = () => {
  const s = useDoc.getState().selection
  return s.ranges[s.ranges.length - 1]
}

function activeStyle(): CellStyle {
  const { wb, sheet, sel } = ctx()
  return wb.styles.get(sheet.styleIdAt(sel.active.row, sel.active.col))
}

/** Apply a style patch to all selected ranges as one undo step. */
export function formatSelection(patch: CellStyle, label = 'Format cells'): void {
  const { wb, sheetId, sel } = ctx()
  wb.transact(label, () => {
    for (const r of sel.ranges) cmd.formatRange(wb, sheetId, r, patch)
  })
}

function toggleFont(key: 'bold' | 'italic' | 'strike'): void {
  const on = !activeStyle().font?.[key]
  formatSelection({ font: { [key]: on ? true : undefined } }, key === 'bold' ? 'Bold' : key === 'italic' ? 'Italic' : 'Strikethrough')
}

function notEditing(): boolean {
  return !useUi.getState().editing
}

function msg(text: string, title = 'Cellar'): void {
  void useUi.getState().showMessage(title, text)
}

function setViewProp<K extends 'zoom' | 'showGridlines' | 'showHeaders' | 'freeze'>(key: K, value: Sheet['props'][K]): void {
  const { wb, sheetId } = ctx()
  wb.withoutHistory(() => wb.setSheetProp(sheetId, key, value), 'system')
}

export const ZOOM_STEPS = [0.1, 0.25, 0.5, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4]

export function setZoom(z: number): void {
  setViewProp('zoom', Math.max(0.1, Math.min(4, Math.round(z * 100) / 100)))
}

function bandSpan(axis: 'row' | 'col'): { from: number; to: number }[] {
  const { sel } = ctx()
  return sel.ranges.map((r) => (axis === 'row' ? { from: r.start.row, to: r.end.row } : { from: r.start.col, to: r.end.col }))
}

function mergedSpans(spans: { from: number; to: number }[]): { from: number; to: number }[] {
  const s = [...spans].sort((a, b) => a.from - b.from)
  const out: { from: number; to: number }[] = []
  for (const x of s) {
    const last = out[out.length - 1]
    if (last && x.from <= last.to + 1) last.to = Math.max(last.to, x.to)
    else out.push({ ...x })
  }
  return out
}

/** Header detection for sort/filter: first row text while data below differs, or bold. */
export function guessHeader(sheet: Sheet, range: RangeAddress, wb = ctx().wb): boolean {
  if (range.end.row <= range.start.row) return false
  let textCount = 0
  let cols = 0
  let differs = false
  for (let c = range.start.col; c <= Math.min(range.end.col, range.start.col + 50); c++) {
    cols++
    const v = sheet.getValue(range.start.row, c)
    const below = sheet.getValue(range.start.row + 1, c)
    if (typeof v === 'string' && v !== '') textCount++
    if (typeof v === 'string' && typeof below !== 'string' && below !== null) differs = true
    if (wb.styles.get(sheet.styleIdAt(range.start.row, c)).font?.bold && !wb.styles.get(sheet.styleIdAt(range.start.row + 1, c)).font?.bold) differs = true
  }
  return textCount === cols && differs
}

/** Range to sort/filter: the selection if multi-cell, else the current region. */
export function dataRegion(): RangeAddress | null {
  const { sheet, sel } = ctx()
  const r = lastRange()
  if (r.start.row !== r.end.row || r.start.col !== r.end.col) {
    if (isWholeCols(r) || isWholeRows(r)) return clipToUsed(r, sheet.usedRange())
    return r
  }
  return currentRegion(sheet, sel.active)
}

export function sortBy(desc: boolean): void {
  const { wb, sheet, sheetId, sel } = ctx()
  const af = sheet.props.autoFilter
  let region = dataRegion()
  let header: boolean
  if (af && region && af.range.start.row <= sel.active.row && af.range.end.row >= sel.active.row && sel.ranges.length === 1 && lastRange().start.row === lastRange().end.row) {
    region = af.range
    header = true
  } else header = region ? guessHeader(sheet, region) : false
  if (!region) return msg('Select a cell in the data you want to sort.')
  const col = Math.max(region.start.col, Math.min(region.end.col, sel.active.col))
  cmd.sortRange(wb, sheetId, region, [{ col, descending: desc }], header, { label: desc ? 'Sort Z to A' : 'Sort A to Z' })
}

/** Excel's AutoSum range guess for a single cell. */
export function guessSumRange(sheet: Sheet, at: CellAddress): RangeAddress | null {
  const isNum = (r: number, c: number) => typeof sheet.getValue(r, c) === 'number' || sheet.getCell(r, c)?.formula !== undefined
  const upBlock = (bottom: number): RangeAddress => {
    let top = bottom
    while (top - 1 >= 0 && isNum(top - 1, at.col)) top--
    return { start: { row: top, col: at.col }, end: { row: bottom, col: at.col } }
  }
  if (at.row > 0 && isNum(at.row - 1, at.col)) return { ...upBlock(at.row - 1), end: { row: at.row - 1, col: at.col } }
  if (at.col > 0 && isNum(at.row, at.col - 1)) {
    let left = at.col - 1
    while (left - 1 >= 0 && isNum(at.row, left - 1)) left--
    return { start: { row: at.row, col: left }, end: { row: at.row, col: at.col - 1 } }
  }
  // skip blanks upward to the nearest numeric block
  let r = at.row - 1
  while (r >= 0 && cellIsEmpty(sheet, r, at.col)) r--
  if (r >= 0 && isNum(r, at.col)) {
    const b = upBlock(r)
    return { start: b.start, end: { row: at.row - 1, col: at.col } }
  }
  return null
}

export function autoSum(fn = 'SUM'): void {
  const { wb, sheet, sheetId, sel } = ctx()
  const r = lastRange()
  const single = sel.ranges.length === 1 && r.start.row === r.end.row && r.start.col === r.end.col
  if (single) {
    const guess = guessSumRange(sheet, sel.active)
    const ref = guess ? a1Range(guess) : ''
    const text = `=${fn}(${ref})`
    beginEdit({ text, mode: 'enter', caret: text.length - 1 })
    const ui = useUi.getState()
    if (guess) {
      ui.patchEditing({ selStart: fn.length + 2, selEnd: fn.length + 2 + ref.length, point: { start: fn.length + 2, end: fn.length + 2 + ref.length, anchor: guess.start, focus: guess.end, sheetId } })
      ui.patchEditing({ selStart: fn.length + 2 + ref.length, selEnd: fn.length + 2 + ref.length })
    }
    return
  }
  // multi-cell: totals under each column (or in the last empty row of the selection)
  wb.transact('AutoSum', () => {
    for (const range of sel.ranges) {
      const lastEmpty = (() => {
        for (let c = range.start.col; c <= range.end.col; c++) if (!cellIsEmpty(sheet, range.end.row, c)) return false
        return true
      })()
      const targetRow = lastEmpty && range.end.row > range.start.row ? range.end.row : range.end.row + 1
      const dataEnd = lastEmpty && range.end.row > range.start.row ? range.end.row - 1 : range.end.row
      if (targetRow >= MAX_ROWS) continue
      for (let c = range.start.col; c <= range.end.col; c++) {
        const src = { start: { row: range.start.row, col: c }, end: { row: dataEnd, col: c } }
        cmd.setCellInput(wb, sheetId, targetRow, c, `=${fn}(${a1Range(src)})`)
      }
    }
  })
}

function insertDateTime(kind: 'date' | 'time'): void {
  const d = new Date()
  const text =
    kind === 'date'
      ? `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`
      : (() => {
          const h = d.getHours()
          const m = String(d.getMinutes()).padStart(2, '0')
          return `${h % 12 || 12}:${m} ${h < 12 ? 'AM' : 'PM'}`
        })()
  const ui = useUi.getState()
  if (ui.editing) {
    const e = ui.editing
    const t = e.text.slice(0, e.selStart) + text + e.text.slice(e.selEnd)
    ui.patchEditing({ text: t, selStart: e.selStart + text.length, selEnd: e.selStart + text.length, point: null })
    return
  }
  void dateToSerial
  void timeToSerial
  beginEdit({ text, mode: 'enter' })
}

const FONT_STEPS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72]

function stepFont(dir: 1 | -1): void {
  const { wb } = ctx()
  const cur = activeStyle().font?.size ?? wb.props.defaultFont.size
  const next = dir > 0 ? FONT_STEPS.find((s) => s > cur) ?? cur + 4 : [...FONT_STEPS].reverse().find((s) => s < cur) ?? Math.max(1, cur - 1)
  formatSelection({ font: { size: next } }, 'Font size')
}

function stepIndent(dir: 1 | -1): void {
  const cur = activeStyle().alignment?.indent ?? 0
  const next = Math.max(0, Math.min(15, cur + dir))
  const h = activeStyle().alignment?.horizontal
  formatSelection({ alignment: { indent: next || undefined, horizontal: next && (!h || h === 'general' || h === 'center') ? 'left' : h } }, dir > 0 ? 'Increase indent' : 'Decrease indent')
}

/** Spans for hide/unhide/insert/delete. Whole selection rows/cols. */
function rowSpans() {
  return mergedSpans(bandSpan('row'))
}
function colSpans() {
  return mergedSpans(bandSpan('col'))
}

function insertBands(axis: 'row' | 'col', where: 'before' | 'after'): void {
  const { wb, sheetId } = ctx()
  const spans = axis === 'row' ? rowSpans() : colSpans()
  wb.transact(axis === 'row' ? 'Insert rows' : 'Insert columns', () => {
    for (const s of [...spans].reverse()) {
      const count = s.to - s.from + 1
      const at = where === 'before' ? s.from : s.to + 1
      if (axis === 'row') cmd.insertRows(wb, sheetId, at, count)
      else cmd.insertCols(wb, sheetId, at, count)
    }
  })
}

function deleteBands(axis: 'row' | 'col'): void {
  const { wb, sheetId } = ctx()
  const spans = axis === 'row' ? rowSpans() : colSpans()
  wb.transact(axis === 'row' ? 'Delete rows' : 'Delete columns', () => {
    for (const s of [...spans].reverse()) {
      if (axis === 'row') cmd.deleteRows(wb, sheetId, s.from, s.to - s.from + 1)
      else cmd.deleteCols(wb, sheetId, s.from, s.to - s.from + 1)
    }
  })
}

function hideBands(axis: 'row' | 'col', hidden: boolean): void {
  const { wb, sheetId, sheet } = ctx()
  const spans = axis === 'row' ? rowSpans() : colSpans()
  wb.transact(hidden ? 'Hide' : 'Unhide', () => {
    for (const s of spans) {
      let { from, to } = s
      if (!hidden && from === to) {
        // unhide adjacent hidden band (Excel: select around hidden rows)
        const set = axis === 'row' ? sheet.hiddenRows : sheet.hiddenCols
        while (from > 0 && set.has(from - 1)) from--
        while (set.has(to + 1)) to++
      }
      if (!hidden && from === 0 && to === 0) {
        const set = axis === 'row' ? sheet.hiddenRows : sheet.hiddenCols
        while (set.has(to + 1)) to++
      }
      cmd.setHidden(wb, sheetId, axis, from, Math.min(to, (axis === 'row' ? MAX_ROWS : MAX_COLS) - 1), hidden)
    }
  })
}

/** Toggle AutoFilter on the current data region. */
export function toggleFilter(): void {
  const { wb, sheet, sheetId } = ctx()
  if (sheet.props.autoFilter) {
    applyAutoFilter(wb, sheetId, undefined, 'Remove filter')
    return
  }
  const region = dataRegion()
  if (!region) return msg('Select a cell in a range of data, then try again.')
  applyAutoFilter(wb, sheetId, { range: detectFilterRange(sheet, region), columns: {} }, 'Filter')
}

function removeDuplicates(): void {
  const { wb, sheet, sheetId } = ctx()
  const region = dataRegion()
  if (!region) return msg('Select a range of data first.')
  const header = guessHeader(sheet, region)
  const start = region.start.row + (header ? 1 : 0)
  const seen = new Set<string>()
  const keep: number[] = []
  for (let r = start; r <= region.end.row; r++) {
    const key = JSON.stringify(Array.from({ length: region.end.col - region.start.col + 1 }, (_, i) => {
      const v = sheet.getValue(r, region.start.col + i)
      return typeof v === 'string' ? v.toLowerCase() : v
    }))
    if (!seen.has(key)) {
      seen.add(key)
      keep.push(r)
    }
  }
  const removed = region.end.row - start + 1 - keep.length
  if (!removed) return msg('No duplicate values found.')
  const engine = wb.engine
  wb.transact('Remove duplicates', () => {
    const snaps = keep.map((r) => Array.from({ length: region.end.col - region.start.col + 1 }, (_, i) => sheet.getCell(r, region.start.col + i)).map((c) => (c ? { ...c } : undefined)))
    snaps.forEach((row, i) =>
      row.forEach((c, j) => {
        const dest = { row: start + i, col: region.start.col + j }
        if (!c) return wb.setCell(sheetId, dest.row, dest.col, undefined)
        const data = { value: c.formula !== undefined ? null : c.value, formula: c.formula, styleId: c.styleId } as { value: CellValue; formula?: string; styleId?: number }
        if (data.formula !== undefined && engine) data.formula = engine.translateFormula(data.formula, { row: keep[i], col: dest.col }, dest)
        if (data.formula === undefined) delete data.formula
        if (!data.styleId) delete data.styleId
        wb.setCell(sheetId, dest.row, dest.col, data)
      })
    )
    cmd.clearRange(wb, sheetId, { start: { row: start + keep.length, col: region.start.col }, end: region.end }, 'all')
  })
  msg(`${removed} duplicate value${removed === 1 ? '' : 's'} found and removed; ${keep.length} unique value${keep.length === 1 ? '' : 's'} remain.`)
}

function textToColumns(): void {
  const { wb, sheet, sheetId } = ctx()
  const r = lastRange()
  if (r.start.col !== r.end.col) return msg('Text to Columns can only convert one column at a time.')
  const used = clipToUsed(r, sheet.usedRange()) ?? r
  const texts: string[] = []
  for (let row = used.start.row; row <= used.end.row; row++) {
    const v = sheet.getValue(row, used.start.col)
    texts.push(typeof v === 'string' ? v : v === null ? '' : String(v))
  }
  const sample = texts.join('\n')
  const delim = sample.includes('\t') ? '\t' : sample.includes(',') ? ',' : sample.includes(';') ? ';' : sample.includes('|') ? '|' : ' '
  wb.transact('Text to Columns', () => {
    texts.forEach((t, i) => {
      if (!t) return
      const parts = t.split(delim).map((s) => s.trim())
      parts.forEach((p, j) => cmd.setCellInput(wb, sheetId, used.start.row + i, used.start.col + j, p))
    })
  })
}

function openHyperlink(): void {
  const { sheet, sel } = ctx()
  const link = sheet.hyperlinks.get(sel.active.row * MAX_COLS + sel.active.col)
  if (!link) return
  followHyperlink(link.target)
}

export function followHyperlink(target: string): void {
  if (target.startsWith('#')) {
    // "#'It''s'!A1" → sheet "It's"; "#A1" / "#Name" → current sheet / defined name.
    const parsed = cmd.parseInternalLink(target)
    const { wb, doc } = ctx()
    if (parsed) {
      const s = wb.getSheetByName(parsed.sheet)
      if (!s) {
        void useUi.getState().showMessage('Cellar', `Reference isn't valid: sheet "${parsed.sheet}" doesn't exist.`)
        return
      }
      doc.setActiveSheet(s.id)
      if (!goToReference(parsed.ref)) void useUi.getState().showMessage('Cellar', `Reference isn't valid: ${parsed.ref}`)
      return
    }
    if (!goToReference(target.slice(1))) void useUi.getState().showMessage('Cellar', `Reference isn't valid: ${target.slice(1)}`)
    return
  }
  if (/^(https?:|mailto:)/i.test(target)) window.open(target, '_blank', 'noopener')
}

/** Go To: address, range, sheet-qualified ref or defined name. Returns false when not found. */
export function goToReference(text: string): boolean {
  const { wb, doc } = ctx()
  let t = text.trim()
  if (!t) return false
  const name = wb.names.find((n) => n.name.toLowerCase() === t.toLowerCase() && (!n.scopeSheetId || n.scopeSheetId === doc.activeSheetId))
  if (name) t = name.formula.replace(/^=/, '')
  const bang = t.lastIndexOf('!')
  let sheetName: string | null = null
  if (bang >= 0) {
    sheetName = t.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'")
    t = t.slice(bang + 1)
  }
  const range = parseA1Range(t.replace(/\$/g, ''))
  if (!range) return false
  if (sheetName) {
    const s = wb.getSheetByName(sheetName)
    if (!s) return false
    doc.setActiveSheet(s.id)
  }
  if (range.start.row === range.end.row && range.start.col === range.end.col) selectCell(range.start)
  else selectRange(range, range.start)
  return true
}

function parseA1Range(t: string): RangeAddress | null {
  const m = /^([A-Za-z]{1,3}\d{1,7})(?::([A-Za-z]{1,3}\d{1,7}))?$|^([A-Za-z]{1,3}):([A-Za-z]{1,3})$|^(\d{1,7}):(\d{1,7})$/.exec(t)
  if (!m) return null
  return cmdParseRange(t)
}


function clearWhat(what: cmd.ClearWhat, label: string): void {
  const { wb, sheetId, sel } = ctx()
  wb.transact(label, () => {
    for (const r of sel.ranges) cmd.clearRange(wb, sheetId, r, what)
  })
}

function freezeAtActive(): void {
  const { sheet, sel } = ctx()
  if (sheet.props.freeze && (sheet.props.freeze.rows || sheet.props.freeze.cols)) {
    setViewProp('freeze', undefined)
    return
  }
  const vp = gridCtl.current?.viewport()
  void vp
  const r = sel.active.row
  const c = sel.active.col
  if (r === 0 && c === 0) setViewProp('freeze', { rows: 10, cols: 0 })
  else setViewProp('freeze', { rows: r, cols: c })
}

function claudeEvent(kind: 'newChat' | 'focus'): void {
  useUi.getState().set({ showClaude: true })
  window.dispatchEvent(new CustomEvent('cellar:claude', { detail: { kind } }))
}

function cycleSheet(dir: 1 | -1): void {
  const { wb, doc } = ctx()
  const visible = wb.sheets.filter((s) => !s.props.hidden)
  const i = visible.findIndex((s) => s.id === doc.activeSheetId)
  const next = visible[(i + dir + visible.length) % visible.length]
  if (next) doc.setActiveSheet(next.id)
}

function tryCmd(fn: () => void): void {
  try {
    fn()
  } catch (err) {
    msg(err instanceof Error ? err.message : String(err))
  }
}

// ---------------------------------------------------------------------------
// registration
// ---------------------------------------------------------------------------

let registered = false
export function registerActions(): void {
  if (registered) return
  registered = true
  const D = (id: string, label: string, run: (arg?: unknown) => void | Promise<void>, shortcut?: string, enabled?: () => boolean) => ({ id, label, run, shortcut, enabled })

  register([
    // ----- edit -----
    D('edit.undo', 'Undo', () => {
      if (useUi.getState().editing) return
      ctx().wb.undo()
    }, 'Mod+Z', () => ctx().wb.canUndo),
    D('edit.redo', 'Redo', () => {
      if (useUi.getState().editing) return
      ctx().wb.redo()
    }, 'Mod+Y', () => ctx().wb.canRedo),
    D('edit.copy', 'Copy', () => copySelection(false), 'Mod+C', notEditing),
    D('edit.cut', 'Cut', () => copySelection(true), 'Mod+X', notEditing),
    D('edit.paste', 'Paste', () => pasteClipboard(), 'Mod+V', notEditing),
    D('edit.pasteValues', 'Paste Values', () => (useUi.getState().clip ? pasteInternal({ mode: 'values' }) : pasteClipboard({ mode: 'values' })), undefined, notEditing),
    D('edit.pasteFormulas', 'Paste Formulas', () => pasteInternal({ mode: 'formulas' }), undefined, () => !!useUi.getState().clip),
    D('edit.pasteFormats', 'Paste Formatting', () => pasteInternal({ mode: 'formats' }), undefined, () => !!useUi.getState().clip),
    D('edit.pasteTranspose', 'Paste Transpose', () => (useUi.getState().clip ? pasteInternal({ transpose: true }) : pasteClipboard({ transpose: true })), undefined, notEditing),
    D('edit.pasteSpecial', 'Paste Special…', () => useUi.getState().openDialog({ type: 'pasteSpecial' }), 'Mod+Alt+V', notEditing),
    D('edit.delete', 'Clear Contents', () => clearWhat('contents', 'Clear contents'), 'Delete', notEditing),
    D('edit.clearAll', 'Clear All', () => clearWhat('all', 'Clear all')),
    D('edit.clearFormats', 'Clear Formats', () => clearWhat('formats', 'Clear formats')),
    D('edit.clearContents', 'Clear Contents', () => clearWhat('contents', 'Clear contents')),
    D('edit.clearComments', 'Clear Comments', () => clearWhat('comments', 'Clear comments')),
    D('edit.clearHyperlinks', 'Clear Hyperlinks', () => clearWhat('hyperlinks', 'Clear hyperlinks')),
    D('edit.selectAll', 'Select All', () => selectAll(), 'Mod+A'),
    D('edit.find', 'Find…', () => useUi.getState().openDialog({ type: 'find', replace: false }), 'Mod+F'),
    D('edit.replace', 'Replace…', () => useUi.getState().openDialog({ type: 'find', replace: true }), 'Mod+H'),
    D('edit.goTo', 'Go To…', () => useUi.getState().openDialog({ type: 'goTo' }), 'Mod+G'),
    D('edit.fillDown', 'Fill Down', () => {
      const { wb, sheetId, sel } = ctx()
      wb.transact('Fill Down', () => sel.ranges.forEach((r) => fillDown(wb, sheetId, clipToUsedFill(r))))
    }, 'Mod+D', notEditing),
    D('edit.fillRight', 'Fill Right', () => {
      const { wb, sheetId, sel } = ctx()
      wb.transact('Fill Right', () => sel.ranges.forEach((r) => fillRight(wb, sheetId, clipToUsedFill(r))))
    }, 'Mod+R', notEditing),
    D('edit.insertDate', 'Insert Current Date', () => insertDateTime('date'), 'Mod+;'),
    D('edit.insertTime', 'Insert Current Time', () => insertDateTime('time'), 'Mod+Shift+;'),
    D('edit.formatPainter', 'Format Painter', (arg) => {
      const ui = useUi.getState()
      if (ui.painter) return ui.set({ painter: null })
      const { sheet } = ctx()
      const r = lastRange()
      const rr = clipToUsed(r, { start: r.start, end: { row: Math.min(r.end.row, r.start.row + 999), col: Math.min(r.end.col, r.start.col + 199) } }) ?? r
      const styles: number[][] = []
      for (let i = rr.start.row; i <= rr.end.row; i++) {
        const row: number[] = []
        for (let j = rr.start.col; j <= rr.end.col; j++) row.push(sheet.styleIdAt(i, j))
        styles.push(row)
      }
      ui.set({ painter: { styles, sticky: arg === 'sticky' } })
    }),
    D('edit.editCell', 'Edit Cell', () => void beginEdit({ mode: 'edit' }), 'F2'),
    D('edit.cancel', 'Cancel', () => {
      const ui = useUi.getState()
      if (ui.painter) ui.set({ painter: null })
      if (ui.clip) ui.set({ clip: null })
    }, 'Escape'),

    // ----- view -----
    D('view.zoomIn', 'Zoom In', () => setZoom(ZOOM_STEPS.find((z) => z > ctx().sheet.props.zoom + 1e-6) ?? 4), 'Mod+Alt+='),
    D('view.zoomOut', 'Zoom Out', () => setZoom([...ZOOM_STEPS].reverse().find((z) => z < ctx().sheet.props.zoom - 1e-6) ?? 0.1), 'Mod+Alt+-'),
    D('view.zoomReset', 'Zoom to 100%', () => setZoom(1)),
    D('view.zoom', 'Zoom', (z) => setZoom(Number(z) || 1)),
    D('view.zoomSelection', 'Zoom to Selection', () => {
      const vp = gridCtl.current?.viewport()
      if (!vp) return
      const { sheet } = ctx()
      const r = lastRange()
      let w = 0, h = 0
      for (let c = r.start.col; c <= Math.min(r.end.col, r.start.col + 500); c++) w += sheet.colWidth(c)
      for (let i = r.start.row; i <= Math.min(r.end.row, r.start.row + 2000); i++) h += sheet.rowHeight(i)
      const z = Math.min((vp.width - vp.geom.headerW - 20) / Math.max(1, w), (vp.height - vp.geom.headerH - 20) / Math.max(1, h))
      setZoom(Math.max(0.1, Math.min(4, z)))
      revealCell(r.start)
    }),
    D('view.freezePanes', 'Freeze Panes', () => freezeAtActive()),
    D('view.unfreezePanes', 'Unfreeze Panes', () => setViewProp('freeze', undefined)),
    D('view.freezeTopRow', 'Freeze Top Row', () => setViewProp('freeze', { rows: 1, cols: 0 })),
    D('view.freezeFirstCol', 'Freeze First Column', () => setViewProp('freeze', { rows: 0, cols: 1 })),
    D('view.toggleGridlines', 'Gridlines', () => setViewProp('showGridlines', !ctx().sheet.props.showGridlines)),
    D('view.toggleHeaders', 'Headings', () => setViewProp('showHeaders', !ctx().sheet.props.showHeaders)),
    D('view.toggleFormulaBar', 'Formula Bar', () => useUi.getState().set({ showFormulaBar: !useUi.getState().showFormulaBar })),
    D('view.toggleClaude', 'Claude Panel', () => useUi.getState().set({ showClaude: !useUi.getState().showClaude })),
    D('view.showFormulas', 'Show Formulas', () => useUi.getState().set({ showFormulas: !useUi.getState().showFormulas }), 'Mod+`'),
    D('view.toggleRibbon', 'Collapse Ribbon', () => useUi.getState().set({ ribbonCollapsed: !useUi.getState().ribbonCollapsed }), 'Mod+F1'),

    // ----- insert / delete -----
    D('insert.rowsAbove', 'Insert Rows Above', () => insertBands('row', 'before')),
    D('insert.rowsBelow', 'Insert Rows Below', () => insertBands('row', 'after')),
    D('insert.colsLeft', 'Insert Columns Left', () => insertBands('col', 'before')),
    D('insert.colsRight', 'Insert Columns Right', () => insertBands('col', 'after')),
    D('insert.cells', 'Insert Cells…', () => {
      const r = lastRange()
      if (isWholeRows(r)) return insertBands('row', 'before')
      if (isWholeCols(r)) return insertBands('col', 'before')
      useUi.getState().openDialog({ type: 'insertCells', mode: 'insert' })
    }, 'Mod+Shift+='),
    D('delete.cells', 'Delete Cells…', () => {
      const r = lastRange()
      if (isWholeRows(r)) return deleteBands('row')
      if (isWholeCols(r)) return deleteBands('col')
      useUi.getState().openDialog({ type: 'insertCells', mode: 'delete' })
    }, 'Mod+-'),
    D('delete.rows', 'Delete Rows', () => deleteBands('row')),
    D('delete.cols', 'Delete Columns', () => deleteBands('col')),
    D('insert.sheet', 'Insert Sheet', () => {
      const { wb, doc } = ctx()
      const s = cmd.addSheet(wb, undefined, wb.sheetIndex(doc.activeSheetId) + 1)
      doc.setActiveSheet(s.id)
    }, 'Shift+F11'),
    D('delete.sheet', 'Delete Sheet', async (arg) => {
      const { wb, doc } = ctx()
      const id = typeof arg === 'string' ? arg : doc.activeSheetId
      const sheet = wb.getSheet(id)
      if (!sheet) return
      if (sheet.cells.size) {
        const b = await useUi.getState().showMessage('Delete Sheet', `Delete "${sheet.name}"? This sheet contains data. You can undo this.`, ['Delete', 'Cancel'])
        if (b !== 'Delete') return
      }
      tryCmd(() => cmd.deleteSheet(wb, id))
    }),
    D('sheet.duplicate', 'Duplicate Sheet', (arg) => {
      const { wb, doc } = ctx()
      const s = cmd.duplicateSheet(wb, typeof arg === 'string' ? arg : doc.activeSheetId)
      doc.setActiveSheet(s.id)
    }),
    D('sheet.rename', 'Rename Sheet', (arg) => void window.dispatchEvent(new CustomEvent('cellar:renameSheet', { detail: typeof arg === 'string' ? arg : ctx().doc.activeSheetId }))),
    D('sheet.hide', 'Hide Sheet', (arg) => {
      const { wb, doc } = ctx()
      const id = typeof arg === 'string' ? arg : doc.activeSheetId
      if (wb.sheets.filter((s) => !s.props.hidden).length <= 1) return msg('A workbook must contain at least one visible worksheet.')
      cmd.setSheetProps(wb, id, { hidden: true }, { label: 'Hide sheet' })
    }),
    D('sheet.unhide', 'Unhide Sheet…', () => useUi.getState().openDialog({ type: 'unhideSheet' }), undefined, () => ctx().wb.sheets.some((s) => s.props.hidden)),
    D('sheet.tabColor', 'Tab Color', (arg) => {
      const a = arg as { sheetId?: string; color?: string } | undefined
      const { wb, doc } = ctx()
      cmd.setSheetProps(wb, a?.sheetId ?? doc.activeSheetId, { tabColor: a?.color }, { label: 'Tab color' })
    }),
    D('sheet.next', 'Next Sheet', () => cycleSheet(1), 'Mod+PageDown'),
    D('sheet.prev', 'Previous Sheet', () => cycleSheet(-1), 'Mod+PageUp'),
    D('sheet.protect', 'Protect Sheet', () => {
      const { wb, sheet, sheetId } = ctx()
      const on = !sheet.props.protection?.enabled
      cmd.setSheetProps(wb, sheetId, { protection: on ? { enabled: true, allowFormatCells: false } : undefined }, { label: on ? 'Protect sheet' : 'Unprotect sheet' })
    }),
    D('insert.chart', 'Chart', () => msg('Charts are not available yet in this version of Cellar.')),
    D('insert.table', 'Table', () => {
      const region = dataRegion()
      if (!region) return msg('Select a range of data first.')
      const { wb, sheet, sheetId } = ctx()
      wb.transact('Format as table', () => {
        cmd.formatRange(wb, sheetId, { start: region.start, end: { row: region.start.row, col: region.end.col } }, { font: { bold: true, color: '#FFFFFF' }, fill: { color: '#1E7145' } })
        for (let r = region.start.row + 1; r <= region.end.row; r++)
          if ((r - region.start.row) % 2 === 0) cmd.formatRange(wb, sheetId, { start: { row: r, col: region.start.col }, end: { row: r, col: region.end.col } }, { fill: { color: '#E2EFDA' } })
        cmd.setBorders(wb, sheetId, region, 'all', { style: 'thin', color: '#A9D08E' })
        if (!sheet.props.autoFilter) applyAutoFilter(wb, sheetId, { range: region, columns: {} })
      })
    }),
    D('insert.comment', 'Comment', () => useUi.getState().openDialog({ type: 'comment' }), 'Shift+F2'),
    D('insert.hyperlink', 'Link', () => useUi.getState().openDialog({ type: 'hyperlink' }), 'Mod+K'),
    D('insert.function', 'Insert Function…', () => useUi.getState().openDialog({ type: 'insertFunction' }), 'Shift+F3'),
    D('edit.openLink', 'Open Hyperlink', () => openHyperlink()),
    D('edit.deleteComment', 'Delete Comment', () => {
      const { wb, sheetId, sel } = ctx()
      wb.setComment(sheetId, sel.active.row, sel.active.col, undefined)
    }),

    // ----- format -----
    D('format.cells', 'Format Cells…', (tab) => useUi.getState().openDialog({ type: 'formatCells', tab: tab as never }), 'Mod+1'),
    D('format.bold', 'Bold', () => toggleFont('bold'), 'Mod+B'),
    D('format.italic', 'Italic', () => toggleFont('italic'), 'Mod+I'),
    D('format.underline', 'Underline', (arg) => {
      const cur = activeStyle().font?.underline
      const kind = (arg as 'single' | 'double' | undefined) ?? 'single'
      formatSelection({ font: { underline: cur === kind ? undefined : kind } }, 'Underline')
    }, 'Mod+U'),
    D('format.strike', 'Strikethrough', () => toggleFont('strike'), 'Mod+5'),
    D('format.clear', 'Clear Formats', () => clearWhat('formats', 'Clear formats')),
    D('format.fontName', 'Font', (name) => formatSelection({ font: { name: String(name) } }, 'Font')),
    D('format.fontSize', 'Font Size', (size) => {
      const n = Number(size)
      if (n > 0 && n <= 409) formatSelection({ font: { size: n } }, 'Font size')
    }),
    D('format.fontGrow', 'Increase Font Size', () => stepFont(1), 'Mod+Shift+.'),
    D('format.fontShrink', 'Decrease Font Size', () => stepFont(-1), 'Mod+Shift+,'),
    D('format.fontColor', 'Font Color', (c) => formatSelection({ font: { color: (c as string) || undefined } }, 'Font color')),
    D('format.fillColor', 'Fill Color', (c) => formatSelection({ fill: c ? { color: c as string } : undefined }, 'Fill color')),
    D('format.borders', 'Borders', (arg) => {
      const a = (typeof arg === 'string' ? { preset: arg } : arg) as { preset: string; style?: string; color?: string }
      const { wb, sheetId, sel } = ctx()
      const edge = { style: (a.style ?? 'thin') as never, color: a.color }
      wb.transact('Borders', () => {
        for (const r of sel.ranges) {
          switch (a.preset) {
            case 'thickBottom': cmd.setBorders(wb, sheetId, r, 'bottom', { ...edge, style: 'thick' }); break
            case 'doubleBottom': cmd.setBorders(wb, sheetId, r, 'bottom', { ...edge, style: 'double' }); break
            case 'topBottom': cmd.setBorders(wb, sheetId, r, 'top', edge); cmd.setBorders(wb, sheetId, r, 'bottom', edge); break
            case 'topThickBottom': cmd.setBorders(wb, sheetId, r, 'top', edge); cmd.setBorders(wb, sheetId, r, 'bottom', { ...edge, style: 'thick' }); break
            case 'topDoubleBottom': cmd.setBorders(wb, sheetId, r, 'top', edge); cmd.setBorders(wb, sheetId, r, 'bottom', { ...edge, style: 'double' }); break
            default: cmd.setBorders(wb, sheetId, r, a.preset as cmd.BorderPreset, edge)
          }
        }
      })
    }),
    D('format.align', 'Align', (h) => {
      const cur = activeStyle().alignment?.horizontal
      formatSelection({ alignment: { horizontal: cur === h ? undefined : (h as never) } }, 'Align')
    }),
    D('format.valign', 'Vertical Align', (v) => formatSelection({ alignment: { vertical: v as never } }, 'Align')),
    D('format.wrap', 'Wrap Text', () => formatSelection({ alignment: { wrapText: activeStyle().alignment?.wrapText ? undefined : true } }, 'Wrap text')),
    D('format.indent', 'Increase Indent', () => stepIndent(1), 'Mod+Alt+Tab'),
    D('format.outdent', 'Decrease Indent', () => stepIndent(-1)),
    D('format.rotate', 'Orientation', (deg) => formatSelection({ alignment: { textRotation: Number(deg) || undefined } }, 'Orientation')),
    D('format.merge', 'Merge', (mode) => {
      const { wb, sheet, sheetId, sel } = ctx()
      const m = (mode as 'merge' | 'center' | 'across' | 'toggle' | undefined) ?? 'toggle'
      const r = lastRange()
      if (m === 'toggle') {
        if (sheet.props.merges.some((x) => x.start.row === r.start.row && x.start.col === r.start.col && x.end.row === r.end.row && x.end.col === r.end.col)) {
          wb.transact('Unmerge', () => sel.ranges.forEach((x) => cmd.unmergeCells(wb, sheetId, x)))
          return
        }
      }
      const filled = (() => {
        let n = 0
        for (const [, c] of sheet.cellsInRange(r)) if (c.value !== null || c.formula !== undefined) n++
        return n
      })()
      const doMerge = () => wb.transact('Merge', () => sel.ranges.forEach((x) => cmd.mergeCells(wb, sheetId, x, m === 'toggle' ? 'center' : m)))
      if (filled > 1) {
        void useUi.getState().showMessage('Merge Cells', 'Merging cells only keeps the upper-left value and discards other values.', ['OK', 'Cancel']).then((b) => b === 'OK' && doMerge())
      } else doMerge()
    }),
    D('format.unmerge', 'Unmerge Cells', () => {
      const { wb, sheetId, sel } = ctx()
      wb.transact('Unmerge', () => sel.ranges.forEach((x) => cmd.unmergeCells(wb, sheetId, x)))
    }),
    D('format.numberFormat', 'Number Format', (f) => formatSelection({ numberFormat: String(f) }, 'Number format'), undefined),
    D('format.incDecimal', 'Increase Decimal', () => {
      const { sheet, sel } = ctx()
      formatSelection({ numberFormat: adjustDecimals(activeStyle().numberFormat, 1, sheet.getValue(sel.active.row, sel.active.col)) }, 'Increase decimal')
    }),
    D('format.decDecimal', 'Decrease Decimal', () => {
      const { sheet, sel } = ctx()
      formatSelection({ numberFormat: adjustDecimals(activeStyle().numberFormat, -1, sheet.getValue(sel.active.row, sel.active.col)) }, 'Decrease decimal')
    }),
    D('format.percent', 'Percent Style', () => formatSelection({ numberFormat: '0%' }, 'Percent style'), 'Mod+Shift+5'),
    D('format.comma', 'Comma Style', () => formatSelection({ numberFormat: COMMA_STYLE }, 'Comma style')),
    D('format.currency', 'Currency', (f) => formatSelection({ numberFormat: typeof f === 'string' ? f : '"$"#,##0.00' }, 'Currency'), 'Mod+Shift+4'),
    D('format.general', 'General', () => formatSelection({ numberFormat: 'General' }, 'Number format'), 'Mod+Shift+`'),
    D('format.dateShort', 'Date', () => formatSelection({ numberFormat: 'd-mmm-yy' }, 'Number format'), 'Mod+Shift+3'),
    D('format.time', 'Time', () => formatSelection({ numberFormat: 'h:mm AM/PM' }, 'Number format'), 'Mod+Shift+2'),
    D('format.numberStyle', 'Number', () => formatSelection({ numberFormat: '#,##0.00' }, 'Number format'), 'Mod+Shift+1'),
    D('format.scientific', 'Scientific', () => formatSelection({ numberFormat: '0.00E+00' }, 'Number format'), 'Mod+Shift+6'),
    D('format.outlineBorder', 'Outline Border', () => {
      const { wb, sheetId, sel } = ctx()
      wb.transact('Borders', () => sel.ranges.forEach((r) => cmd.setBorders(wb, sheetId, r, 'outside')))
    }, 'Mod+Shift+7'),
    D('format.conditional', 'Conditional Formatting…', (preset) => useUi.getState().openDialog({ type: 'conditional', preset: preset as string | undefined })),
    D('format.clearConditional', 'Clear Rules from Selected Cells', (arg) => {
      const { wb, sheet, sheetId, sel } = ctx()
      const whole = arg === 'sheet'
      const cfs = whole ? [] : sheet.props.conditionalFormats.filter((cf) => !cf.ranges.some((r) => sel.ranges.some((s) => r.start.row <= s.end.row && r.end.row >= s.start.row && r.start.col <= s.end.col && r.end.col >= s.start.col)))
      cmd.setSheetProps(wb, sheetId, { conditionalFormats: cfs }, { label: 'Clear rules' })
    }),
    D('format.autofitCols', 'AutoFit Column Width', () => {
      const { wb, sheetId } = ctx()
      wb.transact('AutoFit columns', () => colSpans().forEach((s) => autofitColumns(s.from, s.to, sheetId)))
    }),
    D('format.autofitRows', 'AutoFit Row Height', () => {
      const { wb, sheetId } = ctx()
      wb.transact('AutoFit rows', () => rowSpans().forEach((s) => autofitRows(s.from, s.to, sheetId)))
    }),
    D('format.rowHeight', 'Row Height…', () => useUi.getState().openDialog({ type: 'size', axis: 'row' })),
    D('format.colWidth', 'Column Width…', () => useUi.getState().openDialog({ type: 'size', axis: 'col' })),
    D('format.hideRows', 'Hide Rows', () => hideBands('row', true), 'Mod+9'),
    D('format.unhideRows', 'Unhide Rows', () => hideBands('row', false), 'Mod+Shift+9'),
    D('format.hideCols', 'Hide Columns', () => hideBands('col', true), 'Mod+0'),
    D('format.unhideCols', 'Unhide Columns', () => hideBands('col', false), 'Mod+Shift+0'),
    D('format.styleSet', 'Cell Style', (style) => formatSelection(style as CellStyle, 'Cell style')),

    // ----- data -----
    D('data.sortAsc', 'Sort A to Z', () => sortBy(false)),
    D('data.sortDesc', 'Sort Z to A', () => sortBy(true)),
    D('data.sortCustom', 'Custom Sort…', () => useUi.getState().openDialog({ type: 'sort' })),
    D('data.filter', 'Filter', () => toggleFilter(), 'Mod+Shift+L'),
    D('data.clearFilter', 'Clear Filter', () => {
      const { wb, sheet, sheetId } = ctx()
      if (sheet.props.autoFilter) applyAutoFilter(wb, sheetId, { ...sheet.props.autoFilter, columns: {} }, 'Clear filter')
    }, undefined, () => !!ctx().sheet.props.autoFilter),
    D('data.reapplyFilter', 'Reapply', () => {
      const { wb, sheet, sheetId } = ctx()
      const af = sheet.props.autoFilter
      if (af) applyAutoFilter(wb, sheetId, { ...af, range: detectFilterRange(sheet, af.range) }, 'Reapply filter')
    }, 'Mod+Alt+L', () => !!ctx().sheet.props.autoFilter),
    D('data.validation', 'Data Validation…', () => useUi.getState().openDialog({ type: 'validation' })),
    D('data.removeDuplicates', 'Remove Duplicates', () => removeDuplicates()),
    D('data.textToColumns', 'Text to Columns', () => textToColumns()),

    // ----- formulas -----
    D('formulas.recalc', 'Calculate Now', () => {
      const { wb } = ctx()
      useUi.getState().set({ calculating: true })
      try {
        wb.engine?.recalculate(true)
      } finally {
        useUi.getState().set({ calculating: false })
        gridCtl.current?.redraw()
        useDoc.setState({ version: useDoc.getState().version + 1 })
      }
    }, 'F9'),
    D('formulas.names', 'Name Manager…', () => useUi.getState().openDialog({ type: 'names' }), 'Mod+F3'),
    D('formulas.showFormulas', 'Show Formulas', () => useUi.getState().set({ showFormulas: !useUi.getState().showFormulas })),
    D('formulas.autosum', 'AutoSum', (fn) => autoSum(typeof fn === 'string' ? fn : 'SUM'), 'Alt+='),
    D('formulas.calcMode', 'Calculation Options', (mode) => {
      const { wb } = ctx()
      wb.setWorkbookProps({ ...wb.props, calcMode: mode === 'manual' ? 'manual' : 'automatic' })
    }),

    // ----- claude / app -----
    D('claude.newChat', 'New Claude Chat', () => claudeEvent('newChat')),
    D('claude.focus', 'Ask Claude', () => claudeEvent('focus'), 'Mod+Shift+K'),
    D('app.settings', 'Settings', () => msg('Settings are coming soon.')),
    D('format.applyPainter', 'Apply Format Painter', () => applyPainter()),
    D('edit.commit', 'Enter', () => void commitEdit('down'))
  ])
}

/** Ctrl+D on whole columns would touch a million rows: limit to used rows. */
function clipToUsedFill(r: RangeAddress): RangeAddress {
  if (!isWholeCols(r) && !isWholeRows(r)) return r
  const used = activeSheet().usedRange()
  if (!used) return { start: r.start, end: r.start }
  return {
    start: r.start,
    end: { row: Math.min(r.end.row, used.end.row), col: Math.min(r.end.col, used.end.col) }
  }
}

/** Apply the format painter snapshot to the current selection. */
export function applyPainter(): void {
  const ui = useUi.getState()
  const p = ui.painter
  if (!p) return
  const { wb, sheetId } = ctx()
  const target = lastRange()
  const h = p.styles.length
  const w = p.styles[0]?.length ?? 1
  const rr = clipToUsedFill(target)
  wb.transact('Format Painter', () => {
    const rows = Math.max(h, rr.end.row - rr.start.row + 1)
    const cols = Math.max(w, rr.end.col - rr.start.col + 1)
    for (let i = 0; i < rows; i++)
      for (let j = 0; j < cols; j++) {
        const row = rr.start.row + i
        const col = rr.start.col + j
        if (row >= MAX_ROWS || col >= MAX_COLS) continue
        wb.setCellStyleId(sheetId, row, col, p.styles[i % h][j % w])
      }
  })
  if (!p.sticky) ui.set({ painter: null })
  focusGrid()
}

export { boundingRange, formatted }
