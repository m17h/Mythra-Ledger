/**
 * What is on a cell besides its content: comments (a thread people reply to and resolve) and notes
 * (a yellow box). Both are `Comment`s in `Sheet.comments`; a comment has an `id`. Pure TS.
 */
import { keyToAddress } from '../model/address'
import { spliceRuns, textChange, textPrint } from '../model/richText'
import type { Sheet } from '../model/sheet'
import type { Comment, CommentPost, FontStyle, NoteBox } from '../model/types'
import type { Workbook } from '../model/workbook'
import type { Axes } from '../shapes/place'
import type { Box } from '../shapes/types'

export const isThread = (c: Pick<Comment, 'id'> | undefined): boolean => !!c?.id
/** A note that is nothing but its text and author. */
export const isPlainNote = (c: Comment): boolean => !c.id && !c.rich && !c.box && !c.visible && !c.fill

/** The font new notes have, which goes without saying. */
export const NOTE_FONT = { name: 'Tahoma', size: 9 }
export const isNoteFont = (f: FontStyle | undefined): boolean => !!f && f.name === NOTE_FONT.name && f.size === NOTE_FONT.size && !f.bold && !f.italic && !f.underline && !f.strike && !f.vertAlign && (!f.color || f.color === '#000000')

/** Size of a new note (Excel's 108 × 59.25 pt), and where it is without a box of its own. */
export const NOTE_SIZE = { w: 144, h: 79 }
export const NOTE_FILL = '#ffffe1'
const AT = { dx: 15, dy: -10 }
export const noteBox = (c: Pick<Comment, 'box'>): NoteBox => c.box ?? { ...AT, ...NOTE_SIZE }

/** Where a note's box is on the sheet (px at zoom 1). */
export function noteRect(c: Pick<Comment, 'box'>, row: number, col: number, axes: Axes): Box {
  const b = noteBox(c)
  return { x: Math.max(0, axes.cols.offset(col) + axes.cols.size(col) + b.dx), y: Math.max(0, axes.rows.offset(row) + b.dy), w: b.w, h: b.h }
}
/** The box that puts a note at `r`. */
export function boxAt(r: Box, row: number, col: number, axes: Axes): NoteBox {
  const n = (v: number) => Math.round(v * 100) / 100
  return { dx: n(r.x - axes.cols.offset(col) - axes.cols.size(col)), dy: n(r.y - axes.rows.offset(row)), w: n(r.w), h: n(r.h) }
}

/** A new GUID in braces, as files name comments and people. */
export function newGuid(): string {
  const b = crypto.getRandomValues(new Uint8Array(16))
  b[6] = (b[6] & 15) | 64
  b[8] = (b[8] & 63) | 128
  return braces([...b].map((x) => x.toString(16).padStart(2, '0')).join(''))
}
const braces = (hex: string) => `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20, 32)}}`.toUpperCase()
/** Always the same GUID for the same text. */
export function guidOf(seed: string): string {
  let hex = ''
  for (let part = 0; part < 4; part++) {
    let h = 0x811c9dc5 ^ (part * 0x9e3779b1)
    for (let i = 0; i < seed.length; i++) h = Math.imul(h ^ seed.charCodeAt(i), 0x01000193)
    h ^= h >>> 15; h = Math.imul(h, 0x85ebca6b); h ^= h >>> 13
    hex += (h >>> 0).toString(16).padStart(8, '0')
  }
  return braces(hex)
}

/** Ids of all comments and replies of a workbook. */
export function commentIds(wb: Workbook): Set<string> {
  const out = new Set<string>()
  for (const s of wb.sheets) for (const c of s.comments.values()) if (c.id) { out.add(c.id); for (const r of c.replies ?? []) if (r.id) out.add(r.id) }
  return out
}
/**
 * A copy of a comment for another cell. Ids are unique in a workbook, so a thread gets new ones: made
 * from the old ones and `seed`, that both sides of the document host come to the same.
 */
export function copyComment(c: Comment, seed: string, taken: Set<string>): Comment {
  const out = structuredClone(c)
  if (!out.id) return out
  const fresh = (id: string): string => {
    let next = guidOf(`${id}|${seed}`)
    for (let i = 1; taken.has(next); i++) next = guidOf(`${id}|${seed}|${i}`)
    taken.add(next)
    return next
  }
  out.id = fresh(out.id)
  for (const r of out.replies ?? []) r.id = fresh(r.id ?? 'reply')
  return out
}

/** `copyComment` for many cells, looking for the ids in use once and only when needed. */
export function commentCopier(wb: Workbook): (c: Comment, sheetId: string, row: number, col: number) => Comment {
  let taken: Set<string> | undefined
  return (c, sheetId, row, col) => (c.id ? copyComment(c, `${sheetId}|${row},${col}`, (taken ??= commentIds(wb))) : structuredClone(c))
}

/** A note with another text: formatting stays on what stays. */
export function withNoteText(c: Comment, text: string): Comment {
  const { rich, ...rest } = c
  if (!rich || text === c.text) return { ...c, text }
  const at = textChange(c.text, text, 0)
  const runs = text ? spliceRuns(rich.runs, c.text.length, at.start, at.end, at.inserted) : []
  return { ...rest, text, ...(runs.length ? { rich: { of: textPrint(text), runs } } : {}) }
}

/** Font (all of the text) and colour of a note. */
export interface NoteLook { font?: Partial<FontStyle>; /** Null: the usual colour. */ fill?: string | null }
export function withNoteLook(c: Comment, { font, fill }: NoteLook): Comment {
  const { rich, fill: old, ...rest } = c, set = (f: FontStyle | undefined) => Object.fromEntries(Object.entries({ ...NOTE_FONT, ...f, ...font }).filter(([, v]) => v !== undefined && v !== false)) as FontStyle
  const runs = font && c.text ? (rich?.runs.length ? rich.runs : [{ at: 0 }]).map((r) => ({ ...r, font: set((r as { font?: FontStyle }).font) })) : rich?.runs
  const color = fill === undefined ? old : fill === null || fill.toLowerCase() === NOTE_FILL ? undefined : fill
  return { ...rest, ...(color ? { fill: color } : {}), ...(runs?.length && !runs.every((r) => isNoteFont(r.font)) ? { rich: { of: textPrint(c.text), runs } } : {}) }
}

/** Everything said on a cell, first to last. */
export const postsOf = (c: Comment): CommentPost[] => [c, ...(c.replies ?? [])]
/** All of a comment or note as one text (tools, search, printing). */
export const commentText = (c: Comment): string => postsOf(c).map((p) => (c.id && p.author ? `${p.author}: ${p.text}` : p.text)).join('\n')

export interface CommentAt { key: number; row: number; col: number; comment: Comment }
/** Comments or notes (default both) of a sheet, by rows. */
export function commentsOf(sheet: Pick<Sheet, 'comments'>, kind?: 'comment' | 'note'): CommentAt[] {
  const out: CommentAt[] = []
  for (const [key, comment] of sheet.comments) if (!kind || isThread(comment) === (kind === 'comment')) out.push({ key, ...keyToAddress(key), comment })
  return out.sort((a, b) => a.key - b.key)
}
