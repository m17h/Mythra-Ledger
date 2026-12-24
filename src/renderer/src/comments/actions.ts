/** Commands for comments and notes: the ribbon, menus, keys, cards and the pane all use these. */
import { commentsOf, isThread, newGuid, type NoteLook } from '@core/comments'
import { cellKey, formatAddress, MAX_COLS, MAX_ROWS, type CellAddress } from '@core/model/address'
import type { Workbook } from '@core/model/workbook'
import { cmd } from '../host/cmd'
import { register } from '../commands/registry'
import { goToCell } from '../audit/auditActions'
import { focusGrid, revealCell } from '../grid/controller'
import { attempt } from '../objects/objectEdit'
import { useDoc } from '../state/doc'
import { useSettings } from '../state/settings'
import { useUi } from '../state/ui'
import { hereNow, installCommentTracking, setDraft, useComments, type CommentPlace } from './state'

const book = (): Workbook => useDoc.getState().workbook
/** The name comments are signed with (File > Options). */
export const authorName = (): string => useSettings.getState().userName.trim() || 'Author'
const say = (text: string, buttons?: string[]) => useUi.getState().showMessage('Mythra Ledger', text, buttons)
const post = (text: string) => ({ id: newGuid(), author: authorName(), text, date: new Date().toISOString() })
const ready = () => !useUi.getState().editing && !book().getSheet(useDoc.getState().activeSheetId)?.props.chartSheet

/** Start a thread or reply to it. True when it was taken. */
export function postComment(p: CommentPlace, text: string): boolean {
  if (!text.trim()) return false
  let done = false
  attempt(() => {
    const there = isThread(book().getSheet(p.sheetId)?.comments.get(cellKey(p.row, p.col)))
    ;(there ? cmd.replyToComment : cmd.addComment)(book(), p.sheetId, p, post(text))
    done = true
  })
  if (done) setDraft(p, '')
  return done
}
export const editPost = (p: CommentPlace, id: string, text: string): void => attempt(() => cmd.editComment(book(), p.sheetId, p, id, text))
export const resolve = (p: CommentPlace, done: boolean): void => attempt(() => cmd.resolveComment(book(), p.sheetId, p, done))
export function removePost(p: CommentPlace, id?: string): void {
  attempt(() => cmd.deleteComment(book(), p.sheetId, p, id))
  if (id === undefined) { useComments.setState({ card: null }); setDraft(p, ''); focusGrid() }
}

/** Open the thread of a cell, or an empty one to write. */
export function openThread(p: CommentPlace, write = true): void {
  revealCell(p)
  useComments.setState(useComments.getState().pane && isThread(book().getSheet(p.sheetId)?.comments.get(cellKey(p.row, p.col))) ? { tab: 'comment', filter: 'all', card: { ...p, write }, note: null } : { card: { ...p, write }, note: null })
}
export function newComment(): void {
  const { comment, ...at } = hereNow()
  if (comment && !isThread(comment)) {
    void say(`${formatAddress(at)} has a note. A cell holds a note or a comment.`, ['Convert to Comment', 'Cancel']).then((b) => {
      if (b !== 'Convert to Comment') return
      convert([at])
      useComments.setState({ card: { ...at, write: true }, note: null })
    })
    return
  }
  openThread(at)
}

export function editNote(p: CommentPlace = hereNow()): void {
  const at = { sheetId: p.sheetId, row: p.row, col: p.col }
  if (isThread(book().getSheet(p.sheetId)?.comments.get(cellKey(p.row, p.col)))) { openThread(at); return }
  // The box has room beside the cell.
  revealCell({ row: Math.min(MAX_ROWS - 1, at.row + 3), col: Math.min(MAX_COLS - 1, at.col + 3) })
  revealCell(at)
  useComments.setState({ note: { ...at, edit: true }, card: null })
}
/** Text and look of a note after it was edited, as one step. */
export function saveNote(p: CommentPlace, text: string, look?: NoteLook): void {
  const wb = book(), old = wb.getSheet(p.sheetId)?.comments.get(cellKey(p.row, p.col))
  attempt(() => {
    if (!look || !text.trim()) cmd.setNote(wb, p.sheetId, p, text, authorName())
    else if (old?.text === text) cmd.setNoteLook(wb, p.sheetId, p, look)
    else wb.transact(old ? 'Edit note' : 'New note', () => { cmd.setNote(wb, p.sheetId, p, text, authorName()); cmd.setNoteLook(wb, p.sheetId, p, look) })
  })
}
export function toggleNote(p: CommentPlace = hereNow()): void {
  const c = book().getSheet(p.sheetId)?.comments.get(cellKey(p.row, p.col))
  if (c && !isThread(c)) attempt(() => cmd.showNotes(book(), p.sheetId, [{ row: p.row, col: p.col }], !c.visible))
}
function convert(cells?: CellAddress[]): void {
  const sheetId = useDoc.getState().activeSheetId
  attempt(() => cmd.convertNotes(book(), sheetId, cells, new Date().toISOString()))
}
async function convertAll(): Promise<void> {
  const n = notesHere()
  if (await say(`Convert ${n === 1 ? 'the note' : `the ${n} notes`} on this sheet to comments? Formatting inside the notes and their boxes will be lost.`, ['Convert', 'Cancel']) === 'Convert') convert()
}
const sheetNow = () => book().getSheet(useDoc.getState().activeSheetId)
const notesHere = (): number => { let n = 0; for (const c of sheetNow()?.comments.values() ?? []) if (!isThread(c)) n++; return n }

/** The next (1) or previous (-1) comment or note, over all sheets that show. */
export function step(kind: 'comment' | 'note', by: 1 | -1): void {
  const wb = book(), { activeSheetId, selection } = useDoc.getState(), sheets = wb.sheets.filter((s) => !s.props.hidden), i = sheets.findIndex((s) => s.id === activeSheetId), key = cellKey(selection.active.row, selection.active.col)
  for (let k = 0; k <= sheets.length; k++) {
    const s = sheets[(((i + by * k) % sheets.length) + sheets.length) % sheets.length]
    let list = commentsOf(s, kind)
    if (k === 0) list = list.filter((c) => (by > 0 ? c.key > key : c.key < key))
    const next = by > 0 ? list[0] : list.at(-1)
    if (!next) continue
    const at = { sheetId: s.id, row: next.row, col: next.col }
    goToCell(at)
    if (kind === 'comment') useComments.setState({ card: at, note: null })
    else useComments.setState({ note: at, card: null })
    return
  }
  void say(`There are no ${kind}s in this workbook.`)
}

export function registerCommentActions(): void {
  installCommentTracking()
  const D = (id: string, label: string, fn: (arg?: unknown) => void | Promise<void>, shortcut?: string, enabled?: () => boolean) => ({ id, label, run: fn, shortcut, enabled })
  const onThread = () => ready() && isThread(hereNow().comment), onNote = () => { const c = hereNow().comment; return ready() && !!c && !isThread(c) }
  register([
    D('comments.new', 'New Comment', () => newComment(), 'Mod+Shift+M', ready),
    D('comments.reply', 'Reply to Comment', () => openThread(hereNow()), undefined, () => onThread() && !hereNow().comment!.done),
    D('comments.resolve', 'Resolve Comment', () => { const h = hereNow(); resolve(h, !h.comment?.done) }, undefined, onThread),
    D('comments.delete', 'Delete Comment', () => removePost(hereNow()), undefined, onThread),
    D('comments.prev', 'Previous Comment', () => step('comment', -1)),
    D('comments.next', 'Next Comment', () => step('comment', 1)),
    D('comments.pane', 'Show Comments', () => { useComments.setState((s) => ({ pane: !s.pane })); if (!useComments.getState().pane) focusGrid() }),
    D('notes.edit', 'New Note', () => editNote(), 'Shift+F2', ready),
    D('notes.delete', 'Delete Note', () => { const h = hereNow(); attempt(() => cmd.setNote(book(), h.sheetId, h, '')); useComments.setState({ note: null }) }, undefined, onNote),
    D('notes.toggle', 'Show/Hide Note', () => toggleNote(), undefined, onNote),
    D('notes.showAll', 'Show All Notes', () => useComments.setState((s) => ({ allNotes: !s.allNotes }))),
    D('notes.prev', 'Previous Note', () => step('note', -1)),
    D('notes.next', 'Next Note', () => step('note', 1)),
    D('notes.convert', 'Convert to Comment', () => convert([hereNow()]), undefined, onNote),
    D('notes.convertAll', 'Convert to Comments', () => convertAll(), undefined, () => ready() && notesHere() > 0)
  ])
}
