/**
 * Who is mentioned in a comment. Excel marks an "@Name" in the text by position and names the person;
 * that XML is kept as it is in a post (`extra`), so a mention made here is written the same way.
 */
import type { CommentPost } from '../model/types'
import type { Workbook } from '../model/workbook'
import { escapeXml } from '../io/ooxml'
import { guidOf, postsOf } from './index'

export interface Mention { /** Position of the "@" and length of "@Name". */ at: number; length: number; person: string }

const attrOf = (tag: string, name: string): string => new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1] ?? ''
export function mentionsOf(p: Pick<CommentPost, 'extra' | 'text'>): Mention[] {
  if (!p.extra?.includes('mention')) return []
  return [...p.extra.matchAll(/<(?:\w+:)?mention\s[^>]*>/g)].map(([tag]) => ({ at: Number(attrOf(tag, 'startIndex')), length: Number(attrOf(tag, 'length')), person: attrOf(tag, 'mentionpersonId') }))
    .filter((m) => m.person && m.length > 0 && m.at >= 0 && m.at + m.length <= p.text.length).sort((a, b) => a.at - b.at)
}
/** The id a person without an account has in files. */
export const personId = (name: string): string => guidOf(`person|${name}`)

/** Everyone who wrote or was mentioned in the comments of a workbook, by name, with their ids in its file. */
export function peopleOf(wb: Pick<Workbook, 'sheets'>): Map<string, string> {
  const out = new Map<string, string>(), add = (name: string | undefined, id: string | undefined) => { const n = name?.trim(); if (n && (id || !out.has(n))) out.set(n, id ?? personId(n)) }
  for (const s of wb.sheets) for (const c of s.comments.values()) {
    if (!c.id) { add(c.author, undefined); continue }
    for (const p of postsOf(c)) { add(p.author, p.person); for (const m of mentionsOf(p)) add(p.text.slice(m.at + 1, m.at + m.length), m.person) }
  }
  return out
}

/** The names of known people behind an "@" in a text; of two that fit the longer one. */
export function findMentions(text: string, people: ReadonlyMap<string, string>): Mention[] {
  if (!text.includes('@')) return []
  const names = [...people.keys()].sort((a, b) => b.length - a.length), out: Mention[] = []
  for (let at = text.indexOf('@'); at >= 0; at = text.indexOf('@', at + 1)) {
    if (at && /[\p{L}\p{N}]/u.test(text[at - 1])) continue // an address, not a mention
    const name = names.find((n) => text.startsWith(n, at + 1) && !/[\p{L}\p{N}]/u.test(text[at + 1 + n.length] ?? ''))
    if (name) { out.push({ at, length: name.length + 1, person: people.get(name)! }); at += name.length }
  }
  return out
}
/** The `<mentions>` of a post for its file. `seed` makes their ids. */
export const mentionsXml = (list: readonly Mention[], seed: string): string | undefined => (list.length
  ? `<mentions>${list.map((m, i) => `<mention mentionpersonId="${escapeXml(m.person)}" mentionId="${guidOf(`${seed}|mention|${i}`)}" startIndex="${m.at}" length="${m.length}"/>`).join('')}</mentions>` : undefined)

/** People a name begun after an "@" may stand for. */
export function suggestPeople(people: Iterable<string>, typed: string): string[] {
  const t = typed.toLocaleLowerCase()
  return [...people].filter((n) => { const l = n.toLocaleLowerCase(); return l.startsWith(t) || l.split(/\s+/).some((w) => w.startsWith(t)) })
    .sort((a, b) => Number(!a.toLocaleLowerCase().startsWith(t)) - Number(!b.toLocaleLowerCase().startsWith(t)) || a.localeCompare(b)).slice(0, 6)
}
