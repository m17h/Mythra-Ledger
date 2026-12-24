/** Reading XML piece by piece, for documents too big to hold as a tree. Lenient: a damaged end is an end. */
import { attributes, unescapeXml } from '../ooxml'
import { Damaged } from './bytes'

export interface XmlNode { name: string; a: Record<string, string>; kids: (XmlNode | string)[] }
export const NOTHING: XmlNode = { name: '', a: {}, kids: [] }
const DEEP = 200

export class Pull {
  /** What `next` found: an element's start, its end, or (never reported) text. */
  name = ''
  empty = false
  private at = 0
  private source = ''
  /** The file stopped in the middle. */
  cut = false
  constructor(private readonly xml: string, from = 0) { this.at = from }

  /** The next tag: 'open' (see `empty`), 'close', or null at the end. Text between is passed over. */
  next(): 'open' | 'close' | null {
    const { xml } = this
    for (;;) {
      const lt = xml.indexOf('<', this.at)
      if (lt < 0) return null
      const c = xml.charCodeAt(lt + 1)
      if (c === 33 || c === 63) {
        const end = xml.startsWith('<!--', lt) ? '-->' : xml.startsWith('<![CDATA[', lt) ? ']]>' : c === 63 ? '?>' : '>', e = xml.indexOf(end, lt + 2)
        if (e < 0) { this.cut = true; this.at = xml.length; return null }
        this.at = e + end.length
        continue
      }
      // ">" may stand in an attribute.
      let gt = lt + 1
      for (let quote = 0; ; gt++) {
        const x = xml.charCodeAt(gt)
        if (x !== x) { this.cut = true; this.at = xml.length; return null }
        if (quote) { if (x === quote) quote = 0 } else if (x === 34 || x === 39) quote = x; else if (x === 62) break
      }
      this.at = gt + 1
      if (c === 47) { this.name = xml.slice(lt + 2, gt).trim(); return 'close' }
      this.empty = xml.charCodeAt(gt - 1) === 47
      let e = lt + 1
      while (e < gt) { const x = xml.charCodeAt(e); if (x <= 32 || x === 47) break; e++ }
      this.name = xml.slice(lt + 1, e)
      this.source = xml.slice(e, this.empty ? gt - 1 : gt)
      return 'open'
    }
  }
  attrs(): Record<string, string> { return this.source ? attributes(this.source) : {} }
  /** The element just opened, whole. */
  tree(): XmlNode {
    const root: XmlNode = { name: this.name, a: this.attrs(), kids: [] }
    if (this.empty) return root
    const stack = [root]
    while (stack.length) {
      const top = stack[stack.length - 1], from = this.at, lt = this.xml.indexOf('<', from)
      if (lt > from) top.kids.push(unescapeXml(this.xml.slice(from, lt)))
      const kind = this.next()
      if (!kind) { this.cut = true; break }
      if (kind === 'close') { stack.pop(); continue }
      const node: XmlNode = { name: this.name, a: this.attrs(), kids: [] }
      top.kids.push(node)
      if (!this.empty) { if (stack.length >= DEEP) throw new Damaged(); stack.push(node) }
    }
    return root
  }
  /** Passes over the element just opened. */
  skip(): void {
    if (this.empty) return
    for (let depth = 1; depth > 0;) { const k = this.next(); if (!k) return; if (k === 'close') depth--; else if (!this.empty) depth++ }
  }
}

export const kids = (n: XmlNode | undefined, name?: string): XmlNode[] => (n?.kids.filter((k) => typeof k !== 'string' && (!name || k.name === name)) ?? []) as XmlNode[]
export const kid = (n: XmlNode | undefined, name: string): XmlNode | undefined => n?.kids.find((k): k is XmlNode => typeof k !== 'string' && k.name === name)
/** Every element of a name below. Trees are never deep (see `tree`). */
export function* below(n: XmlNode | undefined, name: string): Generator<XmlNode> {
  for (const k of n?.kids ?? []) if (typeof k !== 'string') { if (k.name === name) yield k; yield* below(k, name) }
}
