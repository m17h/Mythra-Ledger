/**
 * Keyboard handling for the grid (navigation / shortcuts) and the cell editor.
 * Uses Cmd on macOS and Ctrl elsewhere as the primary modifier.
 */
import { getCommand, isEnabled, run } from './registry'
import { useUi, isMac, modKey } from '../state/ui'
import { goEnd, goHome, moveActive, moveAfterCommit, pageMove, selectColumns } from './nav'
import { beginEdit, cancelEdit, canPoint, commitEdit, pointMove } from '../editing/session'
import { undoEdit } from '../editing/richEdit'
import { cycleAbsolute } from '../formula/tokens'
import { pasteInternal } from '../clipboard/clipboard'

interface Shortcut {
  /** KeyboardEvent.key (lower-case for letters) or KeyboardEvent.code prefixed with "code:" */
  key: string
  mod?: boolean
  shift?: boolean
  alt?: boolean
  /** The Control key itself, on macOS too (Cmd+Q quits there). */
  ctrl?: boolean
  command: string
  arg?: unknown
  /** Also active while editing a cell. */
  inEdit?: boolean
}

const SHORTCUTS: Shortcut[] = [
  { key: 'z', mod: true, command: 'edit.undo' },
  { key: 'y', mod: true, command: 'edit.redo' },
  { key: 'z', mod: true, shift: true, command: 'edit.redo' },
  { key: 'a', mod: true, command: 'edit.selectAll' },
  { key: 'f', mod: true, command: 'edit.find', inEdit: false },
  { key: 'h', mod: true, command: 'edit.replace' },
  { key: 'g', mod: true, command: 'edit.goTo' },
  { key: 'F5', command: 'edit.goTo' },
  { key: 'd', mod: true, command: 'edit.fillDown' },
  { key: 'r', mod: true, command: 'edit.fillRight' },
  { key: 'b', mod: true, command: 'format.bold', inEdit: true },
  { key: 'i', mod: true, command: 'format.italic', inEdit: true },
  { key: 'u', mod: true, command: 'format.underline', inEdit: true },
  { key: 'code:Digit5', mod: true, command: 'format.strike', inEdit: true },
  { key: 'code:Digit1', mod: true, command: 'format.cells', inEdit: true },
  { key: 'code:Digit9', mod: true, command: 'format.hideRows' },
  { key: 'code:Digit0', mod: true, command: 'format.hideCols' },
  { key: 'code:Digit9', mod: true, shift: true, command: 'format.unhideRows' },
  { key: 'code:Digit0', mod: true, shift: true, command: 'format.unhideCols' },
  { key: 'code:Digit1', mod: true, shift: true, command: 'format.numberStyle' },
  { key: 'code:Digit2', mod: true, shift: true, command: 'format.time' },
  { key: 'code:Digit3', mod: true, shift: true, command: 'format.dateShort' },
  { key: 'code:Digit4', mod: true, shift: true, command: 'format.currency' },
  { key: 'code:Digit5', mod: true, shift: true, command: 'format.percent' },
  { key: 'code:Digit6', mod: true, shift: true, command: 'format.scientific' },
  { key: 'code:Digit7', mod: true, shift: true, command: 'format.outlineBorder' },
  { key: 'code:Backquote', mod: true, shift: true, command: 'format.general' },
  { key: 'code:Backquote', mod: true, command: 'view.showFormulas' },
  { key: 'code:Semicolon', mod: true, command: 'edit.insertDate', inEdit: true },
  { key: 'code:Semicolon', mod: true, shift: true, command: 'edit.insertTime', inEdit: true },
  { key: 'code:Minus', mod: true, command: 'delete.cells' },
  { key: 'code:Equal', mod: true, shift: true, command: 'insert.cells' },
  { key: 'code:Equal', alt: true, command: 'formulas.autosum' },
  { key: 'code:Equal', mod: true, alt: true, command: 'view.zoomIn' },
  { key: 'code:Minus', mod: true, alt: true, command: 'view.zoomOut' },
  { key: 'k', mod: true, command: 'insert.hyperlink' },
  { key: 'l', mod: true, shift: true, command: 'data.filter' },
  { key: 'l', mod: true, alt: true, command: 'data.reapplyFilter' },
  { key: 't', mod: true, command: 'insert.table' },
  { key: 'l', mod: true, command: 'insert.table' },
  { key: 't', mod: true, shift: true, command: 'table.totalsRow' },
  { key: 'ArrowRight', shift: true, alt: true, command: 'data.group' },
  { key: 'ArrowLeft', shift: true, alt: true, command: 'data.ungroup' },
  { key: 'code:Digit8', mod: true, command: 'data.outlineSymbols' },
  { key: 'k', mod: true, shift: true, command: 'claude.focus', inEdit: true },
  { key: 'code:Period', mod: true, shift: true, command: 'format.fontGrow', inEdit: true },
  { key: 'code:Comma', mod: true, shift: true, command: 'format.fontShrink', inEdit: true },
  { key: 'v', mod: true, alt: true, command: 'edit.pasteSpecial' },
  { key: 'code:Semicolon', alt: true, command: 'edit.selectVisible' },
  { key: 'code:Digit8', mod: true, shift: true, command: 'edit.selectRegion' },
  { key: 'code:Slash', mod: true, command: 'edit.selectArray' },
  { key: 'code:Backslash', mod: true, command: 'edit.selectRowDifferences' },
  { key: 'code:Backslash', mod: true, shift: true, command: 'edit.selectColumnDifferences' },
  { key: 'o', mod: true, shift: true, command: 'edit.selectNotes' },
  { key: 'code:BracketLeft', mod: true, command: 'edit.selectPrecedents' },
  { key: 'code:BracketLeft', mod: true, shift: true, command: 'edit.selectPrecedents', arg: 'all' },
  { key: 'code:BracketRight', mod: true, command: 'edit.selectDependents' },
  { key: 'code:BracketRight', mod: true, shift: true, command: 'edit.selectDependents', arg: 'all' },
  { key: 'F3', command: 'formulas.pasteName', inEdit: true },
  { key: 'F3', mod: true, shift: true, command: 'formulas.createNames' },
  { key: 'F9', command: 'formulas.recalc' },
  { key: 'F9', mod: true, alt: true, command: 'formulas.recalcAll' },
  { key: 'e', mod: true, command: 'data.flashFill' },
  { key: 'q', ctrl: true, command: 'data.quickAnalysis' },
  { key: 'F5', mod: true, alt: true, command: 'data.refreshAll' },
  { key: 'F6', ctrl: true, shift: false, command: 'view.nextWindow' },
  { key: 'F6', ctrl: true, shift: true, command: 'view.prevWindow' },
  { key: 'F5', alt: true, command: 'pivot.refresh' },
  { key: 'F3', shift: true, command: 'insert.function' },
  { key: 'F3', mod: true, command: 'formulas.names' },
  { key: 'F11', shift: true, command: 'insert.sheet' },
  { key: 'F11', command: 'insert.chartSheet' },
  { key: 'F1', alt: true, command: 'insert.recommendedChart' },
  { key: 'F10', alt: true, command: 'object.selectionPane' },
  { key: 'F2', shift: true, command: 'notes.edit' },
  { key: 'm', mod: true, shift: true, command: 'comments.new' },
  { key: 'F2', mod: true, shift: true, command: 'comments.new' },
  { key: 'PageDown', mod: true, command: 'sheet.next' },
  { key: 'PageUp', mod: true, command: 'sheet.prev' },
  { key: 'F1', mod: true, command: 'view.toggleRibbon' }
]

/** Shortcuts of the menus of the main process (src/main/menu.ts) that saved actions could take. */
const MENU: Record<string, string> = { S: 'Save As' }
/** What the app does with Mod+Shift+(Alt+)key already, or null when a saved action can have it. */
export function shortcutOwner(shortcut: string): string | null {
  const key = shortcut.slice(-1), alt = shortcut.includes('Alt+')
  if (!alt && MENU[key]) return MENU[key]
  // On macOS the system takes screenshots with these.
  if (!alt && isMac() && '3456'.includes(key)) return 'the screenshots of macOS'
  const s = SHORTCUTS.find((x) => x.mod && x.shift && !!x.alt === alt && (x.key.toUpperCase() === key || x.key === `code:Digit${key}`))
  return s ? getCommand(s.command)?.label.replace(/…$/, '') ?? s.command : null
}
/** The shortcuts of saved actions (automate/automateActions.ts): asked when the app has no use for the keys. */
let actionKeys: ((shortcut: string) => boolean) | null = null
export const setActionKeys = (fn: typeof actionKeys): void => { actionKeys = fn }

function matches(s: Shortcut, e: KeyboardEvent): boolean {
  const mod = modKey(e)
  if (s.ctrl ? !e.ctrlKey || e.metaKey : !!s.mod !== mod) return false
  if (!!s.shift !== e.shiftKey) return false
  if (!!s.alt !== e.altKey) return false
  if (s.key.startsWith('code:')) return e.code === s.key.slice(5)
  return e.key.length === 1 ? e.key.toLowerCase() === s.key : e.key === s.key
}

/** Global shortcuts (when not editing, or flagged inEdit). Returns true when handled. */
export function handleShortcut(e: KeyboardEvent, editing: boolean): boolean {
  // Ctrl+Option+... on mac: only treat Cmd as mod
  for (const s of SHORTCUTS) {
    if (editing && !s.inEdit) continue
    if (!matches(s, e)) continue
    e.preventDefault()
    run(s.command, s.arg)
    return true
  }
  const key = /^(?:Key([A-Z])|Digit([0-9]))$/.exec(e.code)
  if (!editing && key && modKey(e) && e.shiftKey && actionKeys?.(`Mod+Shift+${e.altKey ? 'Alt+' : ''}${key[1] ?? key[2]}`)) { e.preventDefault(); return true }
  return false
}

/** Keys on the grid while not editing. */
export function gridKeyDown(e: KeyboardEvent): void {
  const mod = modKey(e)
  const ui = useUi.getState()
  if (ui.editing) return
  if (handleShortcut(e, false)) return
  const shift = e.shiftKey
  const k = e.key
  switch (k) {
    case 'ArrowUp':
    case 'ArrowDown':
    case 'ArrowLeft':
    case 'ArrowRight': {
      e.preventDefault()
      if (e.altKey && k === 'ArrowDown') {
        if (isEnabled('data.filterMenu')) return void run('data.filterMenu')
        if (isEnabled('pivot.dropDown')) return void run('pivot.dropDown')
        window.dispatchEvent(new CustomEvent('cellar:openValidationList'))
        return
      }
      const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[k]
      moveActive(d[0], d[1], { extend: shift, jump: mod })
      return
    }
    case 'Tab':
      e.preventDefault()
      moveAfterCommit(shift ? 'left' : 'right')
      return
    case 'Enter':
      e.preventDefault()
      if (mod || e.altKey) return
      if (ui.clip && !shift) {
        // Excel: Enter pastes the marquee'd copy and ends copy mode
        pasteInternal()
        ui.set({ clip: null })
        return
      }
      moveAfterCommit(shift ? 'up' : 'down')
      return
    case 'Home':
      e.preventDefault()
      goHome({ ctrl: mod, extend: shift })
      return
    case 'End':
      e.preventDefault()
      if (mod) goEnd(shift)
      return
    case 'PageDown':
    case 'PageUp':
      e.preventDefault()
      pageMove(k === 'PageDown' ? 1 : -1, { extend: shift, horizontal: e.altKey })
      return
    case 'F2':
      e.preventDefault()
      beginEdit({ mode: 'edit' })
      return
    case 'Delete':
      e.preventDefault()
      run('edit.delete')
      return
    case 'Backspace': {
      e.preventDefault()
      // Like typing a replacement, this is only a draft until committed. In
      // particular, Escape and a protected-cell refusal must not delete data.
      beginEdit({ text: '', mode: 'enter' })
      return
    }
    case 'Escape':
      run('edit.cancel')
      return
    case ' ':
      if (mod && !shift) {
        e.preventDefault()
        selectColumns(false)
        return
      }
      if (shift && !mod) {
        e.preventDefault()
        selectColumns(true)
        return
      }
      if (mod && shift) {
        e.preventDefault()
        run('edit.selectAll')
        return
      }
      if (isEnabled('edit.toggleCheckbox')) {
        e.preventDefault()
        run('edit.toggleCheckbox')
        return
      }
      break
    case 'ContextMenu':
      e.preventDefault()
      window.dispatchEvent(new CustomEvent('cellar:contextMenuAtSelection'))
      return
  }
  // Printable characters start editing (enter mode)
  const altGr = !isMac() && e.ctrlKey && e.altKey
  const plain = !e.ctrlKey && !e.metaKey && !(e.altKey && !isMac())
  if (k.length === 1 && (plain || altGr)) {
    e.preventDefault()
    beginEdit({ text: k, mode: 'enter' })
  }
}

export interface AutocompleteHandle {
  open: boolean
  move(delta: number): void
  accept(): boolean
  close(): void
}

/** Keys inside the cell editor / formula bar. Returns true when handled (caller should preventDefault). */
export function editorKeyDown(e: KeyboardEvent, source: 'cell' | 'bar', ac: AutocompleteHandle, caret: () => { start: number; end: number }): boolean {
  const ui = useUi.getState()
  const ed = ui.editing
  if (!ed) return false
  const mod = modKey(e)
  if (handleShortcut(e, true)) return true
  // Formatted text has an undo list of its own; plain text has the browser's.
  if (ed.runs && mod && !e.altKey && /^[zy]$/i.test(e.key)) {
    undoEdit(e.key.toLowerCase() === 'y' || e.shiftKey ? 1 : -1)
    return true
  }
  if (ac.open) {
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      ac.move(e.key === 'ArrowDown' ? 1 : -1)
      return true
    }
    if (e.key === 'Tab' || (e.key === 'Enter' && !e.altKey && !mod && !e.shiftKey)) {
      if (ac.accept()) return true
    }
    if (e.key === 'Escape') {
      ac.close()
      return true
    }
  }
  switch (e.key) {
    case 'Enter': {
      const newline = e.altKey || (isMac() && e.ctrlKey && e.altKey)
      if (newline) {
        const { start, end } = caret()
        const text = ed.text.slice(0, start) + '\n' + ed.text.slice(end)
        ui.patchEditing({ text, selStart: start + 1, selEnd: start + 1, point: null })
        return true
      }
      if (mod || (isMac() && e.ctrlKey)) {
        void commitEdit(null, { fill: true })
        return true
      }
      void commitEdit(e.shiftKey ? 'up' : 'down')
      return true
    }
    case 'Tab':
      void commitEdit(e.shiftKey ? 'left' : 'right')
      return true
    case 'Escape':
      cancelEdit()
      return true
    case 'F2':
      ui.patchEditing({ mode: ed.mode === 'enter' ? 'edit' : 'enter' })
      return true
    case 'F4': {
      const { start } = caret()
      const r = cycleAbsolute(ed.text, start)
      if (r) ui.patchEditing({ text: r.text, selStart: r.caret, selEnd: r.caret, point: null })
      return true
    }
    case 'ArrowUp':
    case 'ArrowDown':
    case 'ArrowLeft':
    case 'ArrowRight': {
      if (ed.mode !== 'enter') return false
      const { start, end } = caret()
      const synced = { ...ed, selStart: start, selEnd: end }
      const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key]
      if (canPoint(synced)) {
        if (start !== ed.selStart || end !== ed.selEnd) ui.patchEditing({ selStart: start, selEnd: end })
        pointMove(d[0], d[1], e.shiftKey)
        return true
      }
      if (source === 'bar') return false
      const dir = e.key === 'ArrowUp' ? 'up' : e.key === 'ArrowDown' ? 'down' : e.key === 'ArrowLeft' ? 'left' : 'right'
      void commitEdit(null).then((ok) => {
        if (ok) moveActive(d[0], d[1], { extend: e.shiftKey })
      })
      void dir
      return true
    }
  }
  return false
}
