/** The button beside pasted cells: the same paste, done another way. Pressing Ctrl alone opens it. */
import { useEffect, useRef } from 'react'
import type { Workbook } from '@core/model/workbook'
import type { PasteWhat } from '@core/commands'
import { pasteExternal, pasteInternal, type PasteOptions as Options } from '../clipboard/clipboard'
import { gridCtl } from '../grid/controller'
import { fillHandleRect } from '../grid/overlay'
import { openMenu } from '../menus/menus'
import { Exit } from '../motion/Exit'
import { useDoc } from '../state/doc'
import { useSettings } from '../state/settings'
import { useUi, type MenuItem, type UiState } from '../state/ui'
import { errorText } from './parts'

const PASTES = new Set(['Paste', 'Paste Special', 'Paste Link'])
/** Tables growing after a paste is an undo step of its own on top of it. */
const GROWTH = 'AutoExpand table'

/** Undo the paste, however many steps it took. False when something else happened since. */
export function undoPaste(wb: Workbook): boolean {
  if (wb.canRedo) return false
  const steps = PASTES.has(wb.undoLabel ?? '') ? 1 : wb.undoLabel === GROWTH ? 2 : 0
  for (let i = 0; i < steps; i++) wb.undo()
  return steps > 0
}
export const pasteIsLast = (wb: Workbook): boolean => !wb.canRedo && (PASTES.has(wb.undoLabel ?? '') || wb.undoLabel === GROWTH)

export function pasteAgain(last: NonNullable<UiState['lastPaste']>, opts: Options): void {
  const wb = useDoc.getState().workbook
  if (!undoPaste(wb)) return
  const o = { ...opts, dest: last.dest }
  if (last.external) pasteExternal(last.external.text, last.external.html, o)
  else pasteInternal(o)
}

export function pasteOptionItems(last: NonNullable<UiState['lastPaste']>): MenuItem[] {
  const m = (label: string, opts: Options): MenuItem => ({
    label, action: () => { try { pasteAgain(last, opts) } catch (e) { void useUi.getState().showMessage('Mythra Ledger', errorText(e)) } }
  })
  const w = (label: string, mode: PasteWhat) => m(label, { mode })
  if (last.external) return last.external.html ? [w('Keep Source Formatting', 'all'), w('Match Destination Formatting', 'values')] : [w('Keep Text Only', 'values'), m('Transpose', { transpose: true })]
  return [
    w('Paste', 'all'), w('Formulas', 'formulas'), w('Formulas & Number Formatting', 'formulasAndNumberFormats'),
    w('No Borders', 'noBorders'), w('Keep Source Column Widths', 'allAndColumnWidths'), m('Transpose', { transpose: true }),
    { separator: true },
    w('Values', 'values'), w('Values & Number Formatting', 'valuesAndNumberFormats'), w('Values & Source Formatting', 'valuesAndFormats'),
    { separator: true },
    w('Formatting', 'formats'), m('Paste Link', { link: true })
  ]
}

export function PasteOptions(): React.JSX.Element | null {
  const last = useUi((s) => s.lastPaste)
  const clip = useUi((s) => s.clip)
  const editing = useUi((s) => !!s.editing)
  const sheetId = useDoc((s) => s.activeSheetId)
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  const on = useSettings((s) => s.showPasteOptions)
  const ref = useRef<HTMLButtonElement>(null)
  const vp = gridCtl.current?.viewport()
  // Another cut or copy, or an edit, ends the offer: what would be pasted is no longer there.
  const usable = !!last && on && last.sheetId === sheetId && !editing && (!!last.external || (!!clip && !clip.cut)) && pasteIsLast(wb)

  useEffect(() => {
    if (!usable) return
    // Ctrl pressed and released on its own.
    let alone = false
    const down = (e: KeyboardEvent) => { alone = e.key === 'Control' && !e.shiftKey && !e.altKey && !e.metaKey && (alone || !e.repeat) }
    const up = (e: KeyboardEvent) => {
      if (e.key === 'Control' && alone && !useUi.getState().dialog && !useUi.getState().menu && document.activeElement?.classList.contains('grid-focus-sink')) ref.current?.click()
      alone = false
    }
    const other = () => { alone = false }
    window.addEventListener('keydown', down, true)
    window.addEventListener('keyup', up, true)
    window.addEventListener('pointerdown', other, true)
    window.addEventListener('blur', other)
    return () => {
      window.removeEventListener('keydown', down, true)
      window.removeEventListener('keyup', up, true)
      window.removeEventListener('pointerdown', other, true)
      window.removeEventListener('blur', other)
    }
  }, [usable])

  let button: React.ReactElement | null = null
  if (usable && last && vp) {
    const h = fillHandleRect(vp, { active: last.target.start, ranges: [last.target] })
    if (h && h.x < vp.width - 60 && h.y < vp.height - 24) button = (
      <button ref={ref} className="autofill-options paste-options" style={{ left: h.x + h.w + 3, top: h.y + h.h + 3 }} data-motion="fade" data-state="open" title="Paste Options (Ctrl)" aria-label="Paste Options"
        onClick={(e) => { const b = e.currentTarget.getBoundingClientRect(); openMenu(b.left, b.bottom + 2, pasteOptionItems(last), e.currentTarget) }}>
        (Ctrl)▾
      </button>
    )
  }
  return <Exit>{button}</Exit>
}
