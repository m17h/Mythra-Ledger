/** What of the comments and notes is open in the window; their content is in the workbook. */
import { create } from 'zustand'
import { cellKey, type CellAddress } from '@core/model/address'
import type { Comment } from '@core/model/types'
import { useDoc } from '../state/doc'

export interface CommentPlace extends CellAddress { sheetId: string }
export const samePlace = (a: CommentPlace | null | undefined, b: CommentPlace | null | undefined): boolean => !!a && !!b && a.sheetId === b.sheetId && a.row === b.row && a.col === b.col
export const placeKey = (p: CommentPlace): string => `${p.sheetId}|${p.row},${p.col}`

interface CommentsState {
  pane: boolean
  tab: 'comment' | 'note'
  filter: 'all' | 'open' | 'resolved'
  /** Notes > Show All Notes: a view of this window; notes kept in view by themselves are in the file. */
  allNotes: boolean
  /** The card beside a cell: under the mouse, or opened to stay. `write`: with the cursor in its reply. */
  card: (CommentPlace & { hover?: boolean; write?: boolean }) | null
  /** The note whose box is selected; `edit` with the cursor in its text. */
  note: (CommentPlace & { edit?: boolean }) | null
  /** Text begun and not posted, by cell. */
  drafts: Record<string, string>
}
export const useComments = create<CommentsState>(() => ({ pane: false, tab: 'comment', filter: 'all', allNotes: false, card: null, note: null, drafts: {} }))

export const setDraft = (p: CommentPlace, text: string): void => useComments.setState((s) => {
  const { [placeKey(p)]: _old, ...drafts } = s.drafts
  return { drafts: text ? { ...drafts, [placeKey(p)]: text } : drafts }
})

/** The active cell (of a merged area its first one) and what is on it. */
export function hereNow(): CommentPlace & { comment: Comment | undefined } {
  const d = useDoc.getState(), sheet = d.workbook.getSheet(d.activeSheetId)!, a = d.selection.active, at = sheet.mergeAt(a.row, a.col)?.start ?? a
  return { sheetId: d.activeSheetId, row: at.row, col: at.col, comment: sheet.comments.get(cellKey(at.row, at.col)) }
}

let installed = false
/** Selecting another cell closes what was opened on the last one. */
export function installCommentTracking(): void {
  if (installed) return
  installed = true
  useDoc.subscribe((s, prev) => {
    const { card, note } = useComments.getState()
    if (s.workbook !== prev.workbook) { useComments.setState({ card: null, note: null, drafts: {} }); return }
    if (s.activeSheetId === prev.activeSheetId && s.selection === prev.selection) return
    const active = { sheetId: s.activeSheetId, ...s.selection.active }
    if (card && !samePlace(card, active)) useComments.setState({ card: null })
    if (note && !samePlace(note, active)) useComments.setState({ note: null })
  })
}
