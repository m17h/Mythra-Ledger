/**
 * Comments (threads people reply to and resolve) and notes on cells. Times and new ids come from the
 * caller, so that the same command does the same on both sides of the document host. Copies, moves,
 * sorting and clearing are in the commands for cells (index.ts, sort.ts, pasteSpecial.ts).
 */
import { guidOf, isThread, withNoteLook, withNoteText, type NoteLook } from '../comments'
import { countText } from '../format'
import { findMentions, mentionsXml, peopleOf, personId } from '../comments/mentions'
import { cellKey, formatAddress, keyToAddress, type CellAddress } from '../model/address'
import type { Comment, CommentPost, NoteBox } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { CmdOpts } from './index'

const origin = (opts?: CmdOpts) => opts?.origin ?? 'user'
const on = (wb: Workbook, sheetId: string, a: CellAddress): Comment | undefined => {
  const s = wb.getSheet(sheetId)
  if (!s) throw new Error(`Unknown sheet ${sheetId}`)
  return s.comments.get(cellKey(a.row, a.col))
}
const threadOn = (wb: Workbook, sheetId: string, a: CellAddress): Comment => {
  const c = on(wb, sheetId, a)
  if (!c || !isThread(c)) throw new Error(`There is no comment on ${formatAddress(a)}.`)
  return c
}
const noteOn = (wb: Workbook, sheetId: string, a: CellAddress): Comment => {
  const c = on(wb, sheetId, a)
  if (!c || isThread(c)) throw new Error(`There is no note on ${formatAddress(a)}.`)
  return c
}
const said = (text: string): string => {
  const t = text.replace(/\r\n?/g, '\n').replace(/\s+$/, '')
  if (!t.trim()) throw new Error('A comment needs some text.')
  return t
}
/** Longest text of a cell; Excel files hold no more per comment either. */
const MAX = 32_767
const fits = (text: string): string => { if (text.length > MAX) throw new Error(`A comment can hold ${countText(MAX)} characters.`); return text }

export interface NewPost { id: string; author?: string; text: string; date: string }
/** "@Name" of someone the workbook knows is a mention, as Excel writes it. */
function mentioned(wb: Workbook, text: string, seed: string, author?: string): { extra?: string } {
  if (!text.includes('@')) return {}
  const people = peopleOf(wb)
  if (author && !people.has(author)) people.set(author, personId(author))
  const extra = mentionsXml(findMentions(text, people), seed)
  return extra ? { extra } : {}
}
function post(wb: Workbook, p: NewPost): CommentPost & { id: string } {
  const author = p.author?.trim(), text = fits(said(p.text))
  return { ...(author ? { author } : {}), text, date: p.date, id: p.id, ...mentioned(wb, text, p.id, author) }
}

/** Start a thread on a cell without one. */
export function addComment(wb: Workbook, sheetId: string, at: CellAddress, p: NewPost, opts?: CmdOpts): void {
  const old = on(wb, sheetId, at)
  if (wb.getSheet(sheetId)!.props.chartSheet) throw new Error('A chart sheet has no cells to comment on.')
  if (old) throw new Error(isThread(old) ? `${formatAddress(at)} has a comment already: reply to it.` : `${formatAddress(at)} has a note. Convert it to a comment first.`)
  const made = post(wb, p)
  wb.transact(opts?.label ?? 'New comment', () => wb.setComment(sheetId, at.row, at.col, made), origin(opts))
}

export function replyToComment(wb: Workbook, sheetId: string, at: CellAddress, p: NewPost, opts?: CmdOpts): void {
  const c = threadOn(wb, sheetId, at)
  if (c.done) throw new Error('This comment is resolved. Reopen it to reply.')
  const made = post(wb, p), last = Date.parse(c.replies?.at(-1)?.date ?? c.date ?? '')
  // Excel sorts replies by time, in hundredths of a second: two of the same moment could change places.
  if (Date.parse(p.date) < last + 10) made.date = new Date(last + 10).toISOString()
  wb.transact(opts?.label ?? 'Reply', () => wb.setComment(sheetId, at.row, at.col, { ...c, replies: [...(c.replies ?? []), made] }), origin(opts))
}

/** Change what a comment or one of its replies (`id`) says. */
export function editComment(wb: Workbook, sheetId: string, at: CellAddress, id: string, text: string, opts?: CmdOpts): void {
  const c = threadOn(wb, sheetId, at), next = fits(said(text))
  // Who is mentioned is said by positions in the text: found anew.
  const edit = <T extends CommentPost>({ extra: _e, ...p }: T) => ({ ...p, text: next, ...mentioned(wb, next, id) })
  if (c.id !== id && !c.replies?.some((r) => r.id === id)) throw new Error('This comment is not there any more.')
  if ((c.id === id ? c : c.replies!.find((r) => r.id === id)!).text === next) return
  wb.transact(opts?.label ?? 'Edit comment', () => wb.setComment(sheetId, at.row, at.col, (c.id === id ? edit(c) : { ...c, replies: c.replies!.map((r) => (r.id === id ? edit(r) : r)) }) as Comment), origin(opts))
}

/** Delete a reply; with the id of the comment itself, or none, the whole thread. */
export function deleteComment(wb: Workbook, sheetId: string, at: CellAddress, id?: string, opts?: CmdOpts): void {
  const c = threadOn(wb, sheetId, at)
  if (id !== undefined && id !== c.id) {
    const replies = (c.replies ?? []).filter((r) => r.id !== id)
    if (replies.length === (c.replies ?? []).length) throw new Error('This reply is not there any more.')
    const { replies: _r, ...rest } = c
    wb.transact(opts?.label ?? 'Delete reply', () => wb.setComment(sheetId, at.row, at.col, replies.length ? { ...rest, replies } : rest), origin(opts))
    return
  }
  wb.transact(opts?.label ?? 'Delete comment', () => wb.setComment(sheetId, at.row, at.col, undefined), origin(opts))
}

/** Resolve a thread, or reopen it. */
export function resolveComment(wb: Workbook, sheetId: string, at: CellAddress, done: boolean, opts?: CmdOpts): void {
  const { done: was, ...c } = threadOn(wb, sheetId, at)
  if (!!was === done) return
  wb.transact(opts?.label ?? (done ? 'Resolve comment' : 'Reopen comment'), () => wb.setComment(sheetId, at.row, at.col, done ? { ...c, done: true } : c), origin(opts))
}

/** Write the note of a cell; an empty text removes it. */
export function setNote(wb: Workbook, sheetId: string, at: CellAddress, text: string, author?: string, opts?: CmdOpts): void {
  const old = on(wb, sheetId, at), t = fits(text.replace(/\r\n?/g, '\n'))
  if (old && isThread(old)) throw new Error(`${formatAddress(at)} has a comment: reply to it instead.`)
  if (wb.getSheet(sheetId)!.props.chartSheet) throw new Error('A chart sheet has no cells to comment on.')
  if (!old && !t.trim()) return
  const next = !t.trim() ? undefined : old ? withNoteText(old, t) : { ...(author?.trim() ? { author: author.trim() } : {}), text: t }
  if (old && next?.text === old.text) return
  wb.transact(opts?.label ?? (!next ? 'Delete note' : old ? 'Edit note' : 'New note'), () => wb.setComment(sheetId, at.row, at.col, next), origin(opts))
}

/** Colour of a note and font of its text. */
export function setNoteLook(wb: Workbook, sheetId: string, at: CellAddress, look: NoteLook, opts?: CmdOpts): void {
  const c = noteOn(wb, sheetId, at), { size } = look.font ?? {}
  if (size !== undefined && !(size >= 1 && size <= 409)) throw new Error('A font size is between 1 and 409.')
  const next = withNoteLook(c, look)
  if (JSON.stringify([c.fill, c.rich]) === JSON.stringify([next.fill, next.rich])) return
  wb.transact(opts?.label ?? 'Format note', () => wb.setComment(sheetId, at.row, at.col, next), origin(opts))
}

/** Move or resize a note's box (px at zoom 1, from the top right corner of its cell). */
export function setNoteBox(wb: Workbook, sheetId: string, at: CellAddress, box: NoteBox, opts?: CmdOpts): void {
  const c = noteOn(wb, sheetId, at)
  if (![box.dx, box.dy, box.w, box.h].every(Number.isFinite)) throw new Error('A note needs a place and a size.')
  const next = { dx: box.dx, dy: box.dy, w: Math.max(24, box.w), h: Math.max(16, box.h) }
  if (JSON.stringify(c.box) === JSON.stringify(next)) return
  wb.transact(opts?.label ?? 'Move note', () => wb.setComment(sheetId, at.row, at.col, { ...c, box: next }), origin(opts))
}

/** Keep notes in view, or show them only under the mouse. Without cells: all notes of the sheet. */
export function showNotes(wb: Workbook, sheetId: string, cells: readonly CellAddress[] | undefined, visible: boolean, opts?: CmdOpts): number {
  const at = cells ?? [...wb.getSheet(sheetId)!.comments.keys()].map(keyToAddress)
  const todo = at.flatMap((a) => { const c = on(wb, sheetId, a); return c && !isThread(c) && !!c.visible !== visible ? [[a, c] as const] : [] })
  if (!todo.length) return 0
  wb.transact(opts?.label ?? (visible ? 'Show note' : 'Hide note'), () => {
    for (const [a, { visible: _v, ...c }] of todo) wb.setComment(sheetId, a.row, a.col, visible ? { ...c, visible: true } : c)
  }, origin(opts))
  return todo.length
}

/** Turn notes into comments; their formatting and boxes go. Without cells: all notes of the sheet. */
export function convertNotes(wb: Workbook, sheetId: string, cells: readonly CellAddress[] | undefined, date: string, opts?: CmdOpts): number {
  const at = cells ?? [...wb.getSheet(sheetId)!.comments.keys()].sort((a, b) => a - b).map(keyToAddress)
  const todo = at.flatMap((a) => { const c = on(wb, sheetId, a); return c && !isThread(c) && c.text.trim() ? [[a, c] as const] : [] })
  if (!todo.length) return 0
  wb.transact(opts?.label ?? 'Convert to comments', () => {
    for (const [a, c] of todo) {
      const id = guidOf(`${sheetId}|${a.row},${a.col}|${date}`)
      // Notes often begin with their author's name.
      const text = c.author && c.text.startsWith(`${c.author}:`) && c.text.slice(c.author.length + 1).trim() ? c.text.slice(c.author.length + 1).replace(/^\s+/, '') : c.text
      wb.setComment(sheetId, a.row, a.col, { ...(c.author ? { author: c.author } : {}), text, date, id, ...(c.replies?.length ? { replies: c.replies.map((r, i) => ({ ...r, id: guidOf(`${id}|${i}`) })) } : {}) })
    }
  }, origin(opts))
  return todo.length
}
