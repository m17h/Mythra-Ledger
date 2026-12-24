/**
 * Comments and notes of a worksheet in the file. A note is a <comment> with a box in the legacy (VML)
 * drawing. A comment thread is in a threadedComments part, its authors in the workbook's list of
 * persons; for older programs it also has a note that spells it out, which Excel expects to be there.
 */
import type JSZip from 'jszip'
import { boxAt, guidOf, isNoteFont, isThread, noteRect, NOTE_SIZE, postsOf } from '../comments'
import { mentionsOf } from '../comments/mentions'
import { anchorRect, rectToAnchor } from '../charts/anchor'
import { formatAddress, keyToAddress, parseRange } from '../model/address'
import { textPrint } from '../model/richText'
import type { Sheet } from '../model/sheet'
import type { Comment, CommentPost, NoteBox } from '../model/types'
import type { Axes } from '../shapes/place'
import { relationships } from './fast/scanPackage'
import { findClose, findTag, runText } from './fast/xmlText'
import { relsPathOf, resolveTarget } from './fast/zipReader'
import { attributes, elements, escapeXml } from './ooxml'
import { attr, elementEnd, elementsOf, kid, local, parseEl, serialize, textOf } from './preserve/xml'
import { decodeXString, encodeXString } from './strings'
import { readRuns, type StyleBase } from './styleParts'

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
export const REL_THREADED = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment'
export const REL_PERSON = 'http://schemas.microsoft.com/office/2017/10/relationships/person'
export const TYPE_THREADED = 'application/vnd.ms-excel.threadedcomments+xml'
export const TYPE_PERSON = 'application/vnd.ms-excel.person+xml'

// ---- reading ------------------------------------------------------------------------------------

/** A comment or note as the file has it; `anchor` and `text` need the finished sheet (`settleNote`). */
export interface FileNote {
  row: number
  col: number
  comment: Comment
  /** Formatted text (content of <text>). */
  runs?: string
  /** Corners of the box: column, px, row, px, twice. */
  anchor?: number[]
}

/** How our own notes start; everything else in a legacy drawing was made by another program. */
export const OWN_NOTE = 'margin-left:105.3pt;margin-top:10.5pt'

/** The shapes in a legacy drawing that belong to notes, by cell key order of the file. */
export function noteShapes(xml: string): { row: number; col: number; xml: string }[] {
  const out: { row: number; col: number; xml: string }[] = []
  const root = /<xml\b[^>]*>/.exec(xml)
  for (let i = root ? root.index + root[0].length : -1; i >= 0; ) {
    const lt = xml.indexOf('<', i)
    if (lt < 0 || xml.charCodeAt(lt + 1) === 47) break
    if (xml.startsWith('<!--', lt)) { i = xml.indexOf('-->', lt) + 3; if (i < 3) break; continue }
    try { i = elementEnd(xml, lt) } catch { break }
    const s = xml.slice(lt, i)
    if (!/ObjectType\s*=\s*["']Note["']/.test(s)) continue
    const row = Number(/<x:Row>\s*(\d+)/.exec(s)?.[1]), col = Number(/<x:Column>\s*(\d+)/.exec(s)?.[1])
    if (Number.isInteger(row) && Number.isInteger(col)) out.push({ row, col, xml: s })
  }
  return out
}

/** Colour and visibility a shape gives its note. */
export function noteLook(shape: string): Pick<Comment, 'visible' | 'fill'> & { anchor?: number[] } {
  const open = shape.slice(0, shape.indexOf('>')), fill = /\bfillcolor\s*=\s*["']\s*(#[0-9a-f]{6})\b/i.exec(open)?.[1].toLowerCase()
  const a = (/<x:Anchor>([^<]*)/.exec(shape)?.[1] ?? '').split(',').map((v) => (v.trim() ? Number(v.trim()) : NaN))
  return {
    ...(/<x:Visible\s*\/>|<x:Visible>\s*(?!False)/i.test(shape) || (/visibility\s*:\s*visible/i.test(open) && !/<x:Visible/.test(shape)) ? { visible: true as const } : {}),
    ...(fill && fill !== '#ffffe1' ? { fill } : {}),
    ...(a.length === 8 && a.every(Number.isFinite) ? { anchor: a } : {})
  }
}

/** Box, visibility and colour of a note, to compare. */
export const noteLookKey = ({ box, visible, fill }: Pick<Comment, 'box' | 'visible' | 'fill'>): string => JSON.stringify({ box, visible, fill })

const inFile = async (zip: JSZip, sheetPath: string, kind: string, rels: Map<string, { type: string; target: string }>) => {
  const rel = [...rels.values()].find((r) => r.type.endsWith(`/${kind}`))
  return rel && zip.file(resolveTarget(sheetPath, rel.target))?.async('string')
}

/** Comments and notes of a worksheet. */
export async function readComments(zip: JSZip, sheetPath: string): Promise<FileNote[]> {
  const relsXml = await zip.file(relsPathOf(sheetPath))?.async('string')
  if (!relsXml) return []
  const rels = relationships(relsXml), threads = await readThreads(zip, sheetPath, rels)
  const xml = await inFile(zip, sheetPath, 'comments', rels)
  const out: FileNote[] = [], byCell = new Map<string, FileNote>()
  if (xml) {
    const authors = elements(elements(xml, 'authors')[0]?.body ?? '', 'author').map((a) => decodeXString(runText(`<t>${a.body}</t>`)))
    for (let i = findTag(xml, 'comment'), gt = 0; i >= 0; i = findTag(xml, 'comment', gt + 1)) {
      gt = xml.indexOf('>', i)
      if (gt < 0) break
      const attrs = attributes(xml.slice(i, gt)), close = xml.charCodeAt(gt - 1) === 47 ? gt : findClose(xml, 'comment', gt)
      const body = close > gt ? xml.slice(gt + 1, close) : ''
      const a = parseRange(attrs.ref ?? '')?.start
      if (!a) continue
      const author = authors[Number(attrs.authorId)] || undefined
      const note: FileNote = { row: a.row, col: a.col, comment: { text: decodeXString(runText(body)), author }, ...(/<(?:[\w.-]+:)?rPr\b/.test(body) ? { runs: elements(body, 'text')[0]?.body } : {}) }
      out.push(note)
      byCell.set(`${a.row},${a.col}`, note)
    }
  }
  for (const t of threads) {
    const note = byCell.get(`${t.row},${t.col}`)
    if (note) { note.comment = t.comment; delete note.runs; byCell.delete(`${t.row},${t.col}`) } else if (!out.some((n) => n.row === t.row && n.col === t.col)) out.push(t)
  }
  if (!byCell.size) return out
  // The drawing that <legacyDrawing> names: header pictures and controls are in others.
  const sheet = await zip.file(sheetPath)?.async('string') ?? '', id = /<(?:[\w.-]+:)?legacyDrawing\b[^>]*?[\w.-]+:id\s*=\s*["']([^"']+)/.exec(sheet)?.[1]
  const vml = rels.get(id ?? '')
  const drawing = vml && await zip.file(resolveTarget(sheetPath, vml.target))?.async('string')
  for (const s of drawing ? noteShapes(drawing) : []) {
    const note = byCell.get(`${s.row},${s.col}`)
    if (!note) continue
    const { anchor, ...look } = noteLook(s.xml)
    Object.assign(note.comment, look)
    if (anchor && !(s.xml.includes(OWN_NOTE) && anchor.join(', ') === usualAnchor(s.row, s.col))) note.anchor = anchor
  }
  return out
}

async function readThreads(zip: JSZip, sheetPath: string, rels: Map<string, { type: string; target: string }>): Promise<FileNote[]> {
  const xml = await inFile(zip, sheetPath, 'threadedComment', rels)
  if (!xml) return []
  const people = new Map<string, string>()
  for (const p of await readPersons(zip)) people.set(p.id, p.name)
  const out: FileNote[] = [], byId = new Map<string, Comment>(), rest: [CommentPost, string][] = []
  for (const c of elementsOf(parseEl(xml))) {
    const at = parseRange(attr(c, 'ref') ?? '')?.start, id = attr(c, 'id'), parent = attr(c, 'parentId'), person = attr(c, 'personId'), date = attr(c, 'dT')
    if (!at || !id) continue
    const extra = elementsOf(c).filter((k) => local(k.name) !== 'text').map(serialize).join('')
    const name = people.get(person ?? '')
    const post: CommentPost = { text: decodeXString(textOf(kid(c, 'text')).replace(/\r\n?/g, '\n')), id, ...(name ? { author: name } : {}), ...(date ? { date: /(?:Z|[+-]\d\d:?\d\d)$/.test(date) ? date : `${date}Z` } : {}), ...(person ? { person } : {}), ...(extra ? { extra } : {}) }
    if (parent) { rest.push([post, parent]); continue }
    const comment: Comment = { ...post, ...(/^(1|true)$/.test(attr(c, 'done') ?? '') ? { done: true as const } : {}) }
    byId.set(id, comment)
    out.push({ row: at.row, col: at.col, comment })
  }
  for (const [post, parent] of rest) { const c = byId.get(parent); if (c) (c.replies ??= []).push(post) }
  return out
}

export interface Person { id: string; name: string; xml: string }
/** Someone without an account, as `Persons` would write them. */
export const isPlainPerson = (p: Person): boolean => /providerId="None"/.test(p.xml) && attr(parseEl(p.xml), 'userId') === p.name
/** People of the workbook, from the workbook's part. */
export async function readPersons(zip: JSZip): Promise<Person[]> {
  const rels = relationships(await zip.file('xl/_rels/workbook.xml.rels')?.async('string') ?? '')
  return personsIn(await inFile(zip, 'xl/workbook.xml', 'person', rels) ?? '')
}
export function personsIn(xml: string): Person[] {
  if (!xml) return []
  return elementsOf(parseEl(xml)).filter((p) => local(p.name) === 'person').map((p) => ({ id: attr(p, 'id') ?? '', name: attr(p, 'displayName') ?? '', xml: serialize(p) }))
}

export const NOTE_RPR = '<rPr><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr>'

/** Do all runs of a <comment> say they have the usual font (and the model nothing more about them)? */
export const hasNoteFont = (xml: string): boolean => { const n = (re: RegExp) => xml.match(re)?.length ?? 0, runs = n(/<rPr\b/g); return runs === n(/<rFont val="Tahoma"/g) && runs === n(/<sz val="9"/g) }

/** What can only be told on the finished sheet: the box, from its corners, and the fonts of the text. */
export function settleNote(n: FileNote, base: StyleBase, axes: () => Axes): Comment {
  const c = n.comment
  if (n.runs) {
    let runs: ReturnType<typeof readRuns>
    try { runs = readRuns(n.runs, c.text, base) } catch { /* plain, then */ }
    if (runs?.runs.length && !runs.runs.every((r) => isNoteFont(r.font))) c.rich = { of: textPrint(c.text), runs: runs.runs }
  }
  if (n.anchor) {
    const box = boxFrom(n.anchor, n.row, n.col, axes())
    if (box) c.box = box
  }
  return c
}

/** A note's box from its corners in the file; undefined for the size and place Excel gives new notes. */
export function boxFrom(a: number[], row: number, col: number, axes: Axes): NoteBox | undefined {
  const r = anchorRect({ from: { col: a[0], dx: a[1], row: a[2], dy: a[3] }, to: { col: a[4], dx: a[5], row: a[6], dy: a[7] } }, axes.cols, axes.rows, 1)
  if (!(r.w > 4 && r.h > 4)) return undefined
  const b = boxAt(r, row, col, axes)
  const usual = Math.abs(b.w - NOTE_SIZE.w) <= 2 && Math.abs(b.h - NOTE_SIZE.h) <= 2 && b.dx >= 5 && b.dx <= 25 && b.dy >= -15 && b.dy <= 5
  return usual ? undefined : b
}

/** Notes for the app's own part of the file: what a note in the file cannot say. */
export const sidecarNotes = (sheet: Sheet): [number, Comment][] => [...sheet.comments].flatMap(([key, c]) => (isThread(c) ? [] : [[key, { text: c.text, ...(c.author !== undefined ? { author: c.author } : {}), ...(c.replies ? { replies: c.replies } : {}) }] as [number, Comment]]))

// ---- writing ------------------------------------------------------------------------------------

/** Where ExcelJS puts every note. */
const usualAnchor = (row: number, col: number): string => `${col + 1}, 6, ${Math.max(0, row - 1)}, 14, ${col + 3}, 2, ${row + 3}, 16`
/** Corners of a note's box for <x:Anchor>. */
export function noteAnchor(c: Comment, row: number, col: number, axes: () => Axes): string {
  const at = axes(), { from, to } = rectToAnchor(noteRect(c, row, col, at), at.cols, at.rows, 1), px = (v?: number) => Math.round(v ?? 0)
  return [from.col, px(from.dx), from.row, px(from.dy), to.col, px(to.dx), to.row, px(to.dy)].join(', ')
}

const NOTE_TEXT = '[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\n'
/** What older programs show for a thread. */
export const threadNote = (c: Comment): string => NOTE_TEXT + postsOf(c).map((p, i) => `${i ? 'Reply' : 'Comment'}:\n    ${p.text}`).join('\n')

/** The people comments are by: those of the file, and one for every other name. */
export class Persons {
  private list: Person[]
  constructor(kept: readonly Person[] = []) { this.list = [...kept] }
  id(p: CommentPost): string {
    const name = p.author || 'Author'
    const same = this.list.find((x) => x.id === p.person) ?? (p.person ? undefined : this.list.find((x) => x.name === name && /providerId="None"/.test(x.xml)))
    if (same) return same.id
    const id = p.person ?? guidOf(`person|${name}`)
    this.list.push({ id, name, xml: `<person displayName="${escapeXml(name)}" id="${escapeXml(id)}" userId="${escapeXml(name)}" providerId="None"/>` })
    return id
  }
  /** Someone mentioned has to be among them too. */
  mentioned(id: string, name: string): void {
    if (!this.list.some((x) => x.id === id)) this.id({ author: name, person: id, text: '' })
  }
  get size(): number { return this.list.length }
  xml(): string { return `${HEAD}<personList xmlns="${NS}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${this.list.map((p) => p.xml).join('')}</personList>` }
}

/** The threadedComments part of a sheet; undefined when it has no comments but notes. */
export function threadsXml(sheet: Sheet, persons: Persons): string | undefined {
  let out = ''
  for (const [key, c] of [...sheet.comments].sort((a, b) => a[0] - b[0])) {
    if (!isThread(c)) continue
    const ref = formatAddress(keyToAddress(key))
    postsOf(c).forEach((p, i) => {
      const id = p.id ?? guidOf(`${c.id}|${i}`)
      for (const m of mentionsOf(p)) persons.mentioned(m.person, p.text.slice(m.at + 1, m.at + m.length))
      out += `<threadedComment ref="${ref}"${p.date ? ` dT="${escapeXml(dateToFile(p.date))}"` : ''} personId="${escapeXml(persons.id(p))}" id="${escapeXml(id)}"${i ? ` parentId="${escapeXml(c.id!)}"` : c.done ? ' done="1"' : ''}><text>${escapeXml(encodeXString(p.text))}</text>${p.extra ?? ''}</threadedComment>`
    })
  }
  return out ? `${HEAD}<ThreadedComments xmlns="${NS}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${out}</ThreadedComments>` : undefined
}
const dateToFile = (d: string): string => d.replace(/Z$/, '').replace(/(\.\d\d)\d+$/, '$1')
