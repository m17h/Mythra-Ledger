/**
 * Order-preserving XML for the preservation layer: parse a fragment, change a few attributes or
 * children, write it back with everything else byte-identical in meaning (unknown elements,
 * comments, mixed content and attribute order are kept). xmlTree.ts drops that order, so it can
 * only be used for reading.
 *
 * `merge3` is the one rule the whole layer is built on: `raw` is what the file had, `was` is what
 * our writer would have produced for the model at import, `now` what it produces today. Whatever
 * did not change between `was` and `now` keeps its raw form; whatever changed takes the new one.
 */
import { escapeXml, unescapeXml } from '../ooxml'
import { findClose } from '../fast/xmlText'

export interface El {
  name: string
  /** Attribute values as written (still escaped), in document order. */
  attrs: Record<string, string>
  kids: (El | string)[]
}

/** Name without its namespace prefix. */
export const local = (name: string): string => name.slice(name.indexOf(':') + 1)
export const isEl = (k: El | string | undefined): k is El => typeof k === 'object'
export const elementsOf = (el: El | undefined): El[] => (el ? el.kids.filter(isEl) : [])
export const kid = (el: El | undefined, name: string): El | undefined => elementsOf(el).find((k) => local(k.name) === name)
export const kidsNamed = (el: El | undefined, name: string): El[] => elementsOf(el).filter((k) => local(k.name) === name)
export const attr = (el: El | undefined, name: string): string | undefined => {
  const v = el?.attrs[name]
  return v === undefined ? undefined : unescapeXml(v)
}
export function setAttr(el: El, name: string, value: string | number | undefined): void {
  if (value === undefined) delete el.attrs[name]
  else el.attrs[name] = escapeXml(value)
}
export const textOf = (el: El | undefined): string => (el ? unescapeXml(el.kids.filter((k): k is string => typeof k === 'string').join('')) : '')
export const setText = (el: El, text: string): void => { el.kids = text ? [escapeXml(text)] : [] }
/** Depth-first visit of `el` and everything below it. */
export function walk(el: El, fn: (el: El, parent: El | undefined) => void, parent?: El): void {
  fn(el, parent)
  for (const k of el.kids) if (isEl(k)) walk(k, fn, el)
}
export const clone = (el: El): El => ({ name: el.name, attrs: { ...el.attrs }, kids: el.kids.map((k) => (isEl(k) ? clone(k) : k)) })

const ATTR = /([^\s=/>"']+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g
const SPACE_ONLY = /^\s*$/

/** Parse one element (leading prolog/comments skipped). Throws on unbalanced input. */
export function parseEl(xml: string): El {
  let i = 0
  const n = xml.length
  const top: El = { name: '', attrs: {}, kids: [] }
  const stack: El[] = [top]
  while (i < n) {
    const lt = xml.indexOf('<', i)
    const cur = stack[stack.length - 1]
    if (lt < 0) { if (stack.length === 1) break; throw new Error('Unclosed element') }
    if (lt > i && cur !== top) cur.kids.push(xml.slice(i, lt))
    const next = xml.charCodeAt(lt + 1)
    if (next === 33 || next === 63) { // <!-- -->, <![CDATA[ ]]>, <? ?>, <!DOCTYPE
      const end = xml.startsWith('<!--', lt) ? '-->' : xml.startsWith('<![CDATA[', lt) ? ']]>' : next === 63 ? '?>' : '>'
      const e = xml.indexOf(end, lt)
      if (e < 0) throw new Error('Unclosed markup')
      if (cur !== top && end === ']]>') cur.kids.push(escapeXml(xml.slice(lt + 9, e)))
      i = e + end.length
      continue
    }
    if (next === 47) {
      const gt = xml.indexOf('>', lt)
      const name = xml.slice(lt + 2, gt).trim()
      if (gt < 0 || stack.length < 2 || cur.name !== name) throw new Error(`Mismatched </${name}>`)
      // Indentation between elements means nothing; text mixed with elements does.
      if (cur.kids.some(isEl) && cur.kids.every((k) => isEl(k) || SPACE_ONLY.test(k))) cur.kids = cur.kids.filter(isEl)
      stack.pop()
      i = gt + 1
      if (stack.length === 1) break
      continue
    }
    // Start tag: find its ">" outside quotes.
    let gt = lt + 1
    let quote = 0
    for (; gt < n; gt++) {
      const c = xml.charCodeAt(gt)
      if (quote) { if (c === quote) quote = 0 } else if (c === 34 || c === 39) quote = c
      else if (c === 62) break
    }
    if (gt >= n) throw new Error('Unclosed tag')
    const self = xml.charCodeAt(gt - 1) === 47
    const tag = xml.slice(lt + 1, self ? gt - 1 : gt)
    const name = /^[^\s/>]+/.exec(tag)?.[0]
    if (!name) throw new Error('Bad tag')
    const el: El = { name, attrs: {}, kids: [] }
    if (tag.length > name.length) for (const m of tag.slice(name.length).matchAll(ATTR)) el.attrs[m[1]] = m[2] ?? m[3].replace(/"/g, '&quot;')
    cur.kids.push(el)
    i = gt + 1
    if (!self) stack.push(el)
    else if (stack.length === 1) break
  }
  const root = top.kids.find(isEl)
  if (!root || stack.length !== 1) throw new Error('Expected one element')
  return root
}

export function serialize(el: El): string {
  let a = ''
  for (const k in el.attrs) a += ` ${k}="${el.attrs[k]}"`
  if (!el.kids.length) return `<${el.name}${a}/>`
  let body = ''
  for (const k of el.kids) body += isEl(k) ? serialize(k) : k
  return `<${el.name}${a}>${body}</${el.name}>`
}

export interface Slices {
  /** Root start tag. */
  open: El
  /** Top-level children in order: local name + source text. */
  kids: { tag: string; xml: string }[]
}

/**
 * The root's start tag and its direct children as source slices, without building a tree: a sheet
 * with 100,000 hyperlinks costs one string search, not 100,000 objects.
 */
export function sliceKids(xml: string): Slices {
  const start = /<(?![?!])[^\s/>]+/.exec(xml)
  if (!start) throw new Error('No root element')
  const gt = tagEnd(xml, start.index)
  const selfClosed = xml.charCodeAt(gt - 1) === 47
  const open = parseEl(selfClosed ? xml.slice(start.index, gt + 1) : xml.slice(start.index, gt) + '/>')
  const kids: Slices['kids'] = []
  if (selfClosed) return { open, kids }
  let i = gt + 1
  for (;;) {
    const lt = xml.indexOf('<', i)
    if (lt < 0 || xml.charCodeAt(lt + 1) === 47) break
    const c = xml.charCodeAt(lt + 1)
    if (c === 33 || c === 63) {
      const end = xml.startsWith('<!--', lt) ? '-->' : '>'
      const e = xml.indexOf(end, lt)
      if (e < 0) break
      i = e + end.length
      continue
    }
    const end = elementEnd(xml, lt)
    const name = /^<([^\s/>]+)/.exec(xml.slice(lt, lt + 200))![1]
    kids.push({ tag: local(name), xml: xml.slice(lt, end) })
    i = end
  }
  return { open, kids }
}

function tagEnd(xml: string, lt: number): number {
  let quote = 0
  for (let i = lt + 1; i < xml.length; i++) {
    const c = xml.charCodeAt(i)
    if (quote) { if (c === quote) quote = 0 } else if (c === 34 || c === 39) quote = c
    else if (c === 62) return i
  }
  throw new Error('Unclosed tag')
}

/** Offset just after the element starting at `lt` (tolerates sloppy HTML-like content inside, as VML has). */
export function elementEnd(xml: string, lt: number): number {
  const gt = tagEnd(xml, lt)
  if (xml.charCodeAt(gt - 1) === 47) return gt + 1
  const name = /^<([^\s/>]+)/.exec(xml.slice(lt, lt + 200))![1]
  const openTag = `<${name}`
  let depth = 1
  let at = gt + 1
  for (;;) {
    const close = xml.indexOf(`</${name}`, at)
    if (close < 0) throw new Error(`Unclosed <${name}>`)
    for (let o = xml.indexOf(openTag, at); o >= 0 && o < close; o = xml.indexOf(openTag, o + 1)) {
      const after = xml.charCodeAt(o + openTag.length)
      if (!(after === 62 || after === 47 || after <= 32)) continue
      if (xml.charCodeAt(tagEnd(xml, o) - 1) !== 47) depth++
    }
    depth--
    at = xml.indexOf('>', close) + 1
    if (!depth) return at
  }
}

/** Namespace prefixes that an element (and the document it came from) binds to `uri`. */
export function prefixesOf(root: El, uri: string): Set<string> {
  const out = new Set<string>()
  walk(root, (el) => { for (const [k, v] of Object.entries(el.attrs)) if (k.startsWith('xmlns:') && v === uri) out.add(k.slice(6)) })
  return out
}

export interface Merge3Options {
  /** Schema order of the children, per parent (local name). Children not listed keep their place. */
  order?: Record<string, readonly string[]>
  /** Identity of repeated children (default: the local name, i.e. one of each). */
  key?: (el: El) => string
  /** Elements (local names) whose contents are one choice: once changed, ours replace the file's whole. */
  atomic?: ReadonlySet<string>
}

const defaultKey = (el: El) => local(el.name)

/** Three-way merge, see the module comment. Never mutates its inputs. */
export function merge3(raw: El, was: El, now: El, opts: Merge3Options = {}): El {
  const key = opts.key ?? defaultKey
  const out: El = { name: raw.name, attrs: { ...raw.attrs }, kids: [] }
  for (const k of new Set([...Object.keys(was.attrs), ...Object.keys(now.attrs)])) {
    if (k.startsWith('xmlns') || same(was.attrs[k], now.attrs[k])) continue
    if (now.attrs[k] === undefined) delete out.attrs[k]
    else out.attrs[k] = now.attrs[k]
  }
  const wasKids = elementsOf(was), nowKids = elementsOf(now), rawKids = elementsOf(raw)
  if (!wasKids.length && !nowKids.length) {
    const a = textOf(was), b = textOf(now)
    out.kids = a === b ? raw.kids.map((k) => (isEl(k) ? clone(k) : k)) : now.kids.slice()
    return out
  }
  const index = (els: El[]) => new Map(els.map((e) => [key(e), e]))
  const wasBy = index(wasKids), nowBy = index(nowKids), rawBy = index(rawKids)
  const kids: El[] = []
  for (const r of rawKids) {
    const k = key(r), w = wasBy.get(k), t = nowBy.get(k)
    if (!w && !t) kids.push(clone(r)) // not modelled at all
    else if (w && t) kids.push(equal(w, t) ? clone(r) : opts.atomic?.has(local(r.name)) ? (r.name === t.name ? { ...clone(t), attrs: { ...r.attrs, ...t.attrs } } : clone(t)) : merge3(r, w, t, opts))
    else if (t) kids.push(clone(t)) // appeared since
    // else: removed since
  }
  nowKids.forEach((t, i) => {
    const k = key(t)
    if (rawBy.has(k)) return
    const w = wasBy.get(k)
    if (w && equal(w, t)) return // our writer adds it by default; the file left it out on purpose
    // After the nearest earlier sibling of the generated order that is present.
    let at = 0
    for (let j = i - 1; j >= 0 && !at; j--) at = kids.findIndex((x) => key(x) === key(nowKids[j])) + 1
    kids.splice(at || (i ? kids.length : 0), 0, clone(t))
  })
  const order = opts.order?.[local(raw.name)]
  if (order) sortKids(kids, order)
  out.kids = kids
  return out
}

/** Stable sort into schema order; elements the schema list does not name go last. */
export function sortKids(kids: El[], order: readonly string[]): void {
  const rank = (e: El) => { const i = order.indexOf(local(e.name)); return i < 0 ? order.length : i }
  const ranked = kids.map((e, i) => ({ e, i, r: rank(e) })).sort((a, b) => a.r - b.r || a.i - b.i)
  ranked.forEach((x, i) => { kids[i] = x.e })
}

const same = (a: string | undefined, b: string | undefined) => a === b
export function equal(a: El, b: El): boolean {
  return a === b || serialize(a) === serialize(b)
}

/** First `<tag …>…</tag>` of a part as source text (any prefix), or undefined. */
export function firstElement(xml: string, tag: string): string | undefined {
  const m = new RegExp(`<(?:[\\w.-]+:)?${tag}(?=[\\s/>])`).exec(xml)
  if (!m) return undefined
  const gt = tagEnd(xml, m.index)
  if (xml.charCodeAt(gt - 1) === 47) return xml.slice(m.index, gt + 1)
  const close = findClose(xml, tag, gt)
  return close < 0 ? undefined : xml.slice(m.index, xml.indexOf('>', close) + 1)
}

/** Elements that are one colour value (theme, rgb or indexed). */
export const COLORS = new Set(['color', 'fgColor', 'bgColor'])

/** merge3 for fonts, fills and borders: a changed colour replaces the old one as a whole. */
export function mergeFormat(raw: El, was: El, now: El): El {
  // A colour is one value: give a changed one its own key so that it is swapped, not blended.
  const changed = new Set<string>()
  const scan = (w: El, n: El, path: string) => {
    for (const c of elementsOf(n)) {
      const other = kid(w, local(c.name)), p = `${path}/${local(c.name)}`
      if (COLORS.has(local(c.name))) { if (!other || serialize(other) !== serialize(c)) changed.add(p) }
      else if (other) scan(other, c, p)
    }
  }
  scan(was, now, '')
  const out = merge3(raw, was, now)
  const fix = (o: El, n: El, path: string) => {
    for (const c of elementsOf(n)) {
      const p = `${path}/${local(c.name)}`, at = o.kids.findIndex((k) => typeof k === 'object' && local(k.name) === local(c.name))
      if (at < 0) continue
      if (changed.has(p)) o.kids[at] = c
      else fix(o.kids[at] as El, c, p)
    }
  }
  fix(out, now, '')
  return out
}
