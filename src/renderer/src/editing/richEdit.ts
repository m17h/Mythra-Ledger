/** Commands of the edit in progress: formatting of the selected characters, undo and redo of typing. */
import { mergeFont } from '@core/model/styles'
import { formatRuns } from '@core/model/richText'
import type { FontStyle } from '@core/model/types'
import { useUi } from '../state/ui'
import { canFormatText, editingFont, PLAIN } from './editState'

/** Undo (-1) or redo (1) inside the edit. False when there is nothing left. */
export function undoEdit(dir: -1 | 1): boolean {
  const e = useUi.getState().editing
  const from = dir < 0 ? e?.past : e?.future, to = dir < 0 ? e?.future : e?.past
  const snap = from?.[from.length - 1]
  if (!e || !snap) return false
  const rest = from!.slice(0, -1), other = [...(to ?? []), { text: e.text, runs: e.runs, selStart: e.selStart, selEnd: e.selEnd }]
  useUi.setState({ editing: { ...e, ...snap, runs: snap.runs ?? (e.runs ? PLAIN : undefined), typing: undefined, typedAt: undefined, point: null, past: dir < 0 ? rest : other, future: dir < 0 ? other : rest } })
  return true
}

/** Change the font of the selected characters, or without a selection of what is typed next. */
export function applyEditFont(patch: FontStyle): void {
  const e = useUi.getState().editing
  if (!e || !canFormatText(e)) return
  const { selStart: a, selEnd: b } = e
  const patchEditing = useUi.getState().patchEditing
  if (a === b) patchEditing({ runs: e.runs ?? PLAIN, typing: mergeFont(editingFont(e) as FontStyle, patch) ?? {} })
  else patchEditing({ runs: formatRuns(e.runs, e.text.length, a, b, patch, e.cellFont) })
}
