/** Small, allocation-light XML helpers for the fast importer (indexOf based, no DOM). */
import { decodeXString } from '../strings'

const NAMED: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }

/** XML character data -> text: entities + XML 1.0 end-of-line normalisation (as a SAX parser does). */
export function decodeText(s: string): string {
  if (s.indexOf('\r') >= 0) s = s.replace(/\r\n?/g, '\n')
  if (s.indexOf('&') < 0) return s
  return s.replace(/&(#x[\da-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, code: string) => {
    if (code[0] !== '#') return NAMED[code]
    const n = code[1] === 'x' || code[1] === 'X' ? parseInt(code.slice(2), 16) : parseInt(code.slice(1), 10)
    return n > 0x10ffff ? '' : String.fromCodePoint(n)
  })
}

/** OOXML `_xHHHH_` escapes (control characters in shared strings). */
export const decodeEscapes = decodeXString

/**
 * Attributes of a start tag `<name a="1" b='2'>` (text between `<` and `>`), local names only
 * (`r:id` stays `r:id`; element prefixes are not in here). Values are entity-decoded.
 */
export function tagAttributes(tag: string): Record<string, string> {
  const out: Record<string, string> = {}
  let i = 0
  const n = tag.length
  // skip element name
  while (i < n && tag.charCodeAt(i) > 32 && tag[i] !== '/' && tag[i] !== '>') i++
  for (;;) {
    const eq = tag.indexOf('=', i)
    if (eq < 0) break
    let a = i
    while (a < eq && tag.charCodeAt(a) <= 32) a++
    let b = eq
    while (b > a && tag.charCodeAt(b - 1) <= 32) b--
    let q = eq + 1
    while (q < n && tag.charCodeAt(q) <= 32) q++
    const quote = tag[q]
    if (quote !== '"' && quote !== "'") break
    const close = tag.indexOf(quote, q + 1)
    if (close < 0) break
    const raw = tag.slice(q + 1, close)
    out[tag.slice(a, b)] = raw.indexOf('&') >= 0 ? decodeText(raw) : raw
    i = close + 1
  }
  return out
}

/** Find the next element named `local` (any namespace prefix) at or after `from`; index of `<` or -1. */
export function findTag(xml: string, local: string, from = 0): number {
  const n = local.length
  for (let i = xml.indexOf(local, from); i >= 0; i = xml.indexOf(local, i + 1)) {
    const after = xml.charCodeAt(i + n)
    if (!(after === 62 || after === 47 || after <= 32)) continue // > / whitespace
    const before = xml.charCodeAt(i - 1)
    if (before === 60) return i - 1 // <name
    if (before === 58) { // prefix:name
      let j = i - 2
      while (j >= 0 && /[\w.-]/.test(xml[j])) j--
      if (j >= 0 && xml[j] === '<' && j < i - 2) return j
    }
  }
  return -1
}

/** Find the next closing tag `</local>` or `</p:local>` at or after `from`; index of `<` or -1. */
export function findClose(xml: string, local: string, from = 0): number {
  for (let i = xml.indexOf(local + '>', from); i >= 0; i = xml.indexOf(local + '>', i + 1)) {
    const before = xml.charCodeAt(i - 1)
    if (before === 47 && xml.charCodeAt(i - 2) === 60) return i - 2
    if (before === 58) {
      let j = i - 2
      while (j >= 0 && /[\w.-]/.test(xml[j])) j--
      if (j >= 1 && xml[j] === '/' && xml[j - 1] === '<') return j - 1
    }
  }
  return -1
}

/** Concatenated text of every `<t>` in `xml` that is not inside `<rPh>` (phonetic runs). */
export function runText(xml: string): string {
  let out = ''
  let i = 0
  for (;;) {
    const t = findTag(xml, 't', i)
    if (t < 0) break
    const ph = findTag(xml, 'rPh', i)
    if (ph >= 0 && ph < t) {
      const end = findClose(xml, 'rPh', ph)
      i = end < 0 ? xml.length : end + 5
      continue
    }
    const gt = xml.indexOf('>', t)
    if (gt < 0) break
    if (xml.charCodeAt(gt - 1) === 47) { i = gt + 1; continue } // <t/>
    const close = findClose(xml, 't', gt + 1)
    if (close < 0) break
    out += decodeText(xml.slice(gt + 1, close))
    i = close + 3
  }
  return out
}

/** Shared strings table (xl/sharedStrings.xml): plain text per <si>; rich runs joined, rPh skipped. */
export function parseSharedStrings(xml: string): string[] {
  const out: string[] = []
  let i = 0
  for (;;) {
    const si = findTag(xml, 'si', i)
    if (si < 0) break
    const gt = xml.indexOf('>', si)
    if (gt < 0) break
    if (xml.charCodeAt(gt - 1) === 47) { out.push(''); i = gt + 1; continue }
    const close = findClose(xml, 'si', gt + 1)
    if (close < 0) break
    const body = xml.slice(gt + 1, close)
    out.push(decodeEscapes(runText(body)))
    i = close + 4
  }
  return out
}

/** Whether string content (<si> / <is>) has formatting runs or phonetic text. */
export const hasRuns = (xml: string): boolean => findTag(xml, 'r') >= 0 || findTag(xml, 'rPh') >= 0
