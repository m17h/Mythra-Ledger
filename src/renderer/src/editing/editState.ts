/**
 * Formatting inside the text being edited: the runs of the edit in progress, the font new text gets,
 * and its own undo list. Everything that changes the edited text goes through `patchEditing`, which
 * comes here (`nextEdit`), so runs stay with their characters however the text changes.
 */
import type { DeepReadonly } from '@core/model/styles'
import { sameFormat } from '@core/model/styles'
import { fontAt, spliceRuns, textChange, type Runs } from '@core/model/richText'
import type { FontStyle } from '@core/model/types'
import type { EditState } from '../state/ui'

export interface EditSnapshot { text: string; runs?: Runs; selStart: number; selEnd: number }

export const PLAIN: Runs = []
const LIMIT = 200

/** Formulas cannot have formatting inside them. */
export const canFormatText = (e: Pick<EditState, 'text'>): boolean => !e.text.startsWith('=')

export function nextEdit(e: EditState, p: Partial<EditState>): EditState {
  const n: EditState = { ...e, ...p }
  const changed = n.text !== e.text
  if (changed) {
    const d = textChange(e.text, n.text, n.selStart)
    if (!('runs' in p) && e.runs) {
      const own = e.typing && (sameFormat(e.typing, e.cellFont ?? {}) ? null : (e.typing as FontStyle))
      n.runs = spliceRuns(e.runs, e.text.length, d.start, d.end, d.inserted, own)
    }
    if (!('typing' in p)) n.typing = undefined
    // Letters typed one after another are undone together, word by word.
    const letter = d.inserted === 1 && d.end === d.start
    n.typedAt = letter ? d.start + 1 : undefined
    n.future = undefined
    if (letter && e.typedAt === d.start && !(/\S/.test(n.text[d.start]) && /\s/.test(n.text[d.start - 1] ?? ''))) return n
  } else if (n.selStart !== e.selStart || n.selEnd !== e.selEnd) {
    if (!('typing' in p)) n.typing = undefined
    n.typedAt = undefined
  }
  if (!changed && n.typing !== e.typing) n.typedAt = undefined
  if (changed || n.runs !== e.runs) {
    n.past = [...(e.past ?? []).slice(-LIMIT), { text: e.text, runs: e.runs, selStart: e.selStart, selEnd: e.selEnd }]
    n.future = undefined
  }
  return n
}

/** The font the Home tab shows and changes while text is edited; null when it is not about text. */
export function editingFont(e: EditState | null): DeepReadonly<FontStyle> | null {
  if (!e || !canFormatText(e)) return null
  return e.typing ?? fontAt(e.runs, e.selStart, e.cellFont, e.selStart === e.selEnd)
}
