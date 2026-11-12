/**
 * Minimal XML tree parser (elements, attributes, text) that REJECTS malformed input: unbalanced or
 * mismatched tags, bad attribute syntax, stray "<" / "&". Used by tests to validate the structure
 * of generated OOXML parts, and by import to walk chart XML. No DOM. Pure TS.
 */
import { unescapeXml } from './ooxml'

export interface XNode {
  name: string
  attrs: Record<string, string>
  children: XNode[]
  text: string
}

export class XmlError extends Error {}

const NAME = /^[A-Za-z_][\w.:-]*/

export function parseXml(xml: string): XNode {
  let i = 0
  const n = xml.length
  const root: XNode = { name: '#document', attrs: {}, children: [], text: '' }
  const stack: XNode[] = [root]
  const fail = (m: string) => {
    throw new XmlError(`${m} at offset ${i}`)
  }
  while (i < n) {
    const lt = xml.indexOf('<', i)
    const textEnd = lt < 0 ? n : lt
    if (textEnd > i) {
      const raw = xml.slice(i, textEnd)
      if (/&(?!(#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);)/i.test(raw)) fail('Unescaped &')
      if (stack.length === 1 && raw.trim()) fail('Text outside the root element')
      stack[stack.length - 1].text += unescapeXml(raw)
    }
    if (lt < 0) break
    i = lt
    if (xml.startsWith('<?', i)) {
      const e = xml.indexOf('?>', i)
      if (e < 0) fail('Unclosed processing instruction')
      i = e + 2
      continue
    }
    if (xml.startsWith('<!--', i)) {
      const e = xml.indexOf('-->', i)
      if (e < 0) fail('Unclosed comment')
      i = e + 3
      continue
    }
    if (xml.startsWith('<![CDATA[', i)) {
      const e = xml.indexOf(']]>', i)
      if (e < 0) fail('Unclosed CDATA')
      stack[stack.length - 1].text += xml.slice(i + 9, e)
      i = e + 3
      continue
    }
    if (xml.startsWith('</', i)) {
      const m = NAME.exec(xml.slice(i + 2, i + 200))
      if (!m) fail('Bad closing tag')
      const name = m![0]
      const e = xml.indexOf('>', i)
      if (e < 0 || xml.slice(i + 2 + name.length, e).trim()) fail('Bad closing tag')
      const top = stack.pop()
      if (!top || top === root || top.name !== name) fail(`Mismatched </${name}> (open: ${top?.name})`)
      i = e + 1
      continue
    }
    const m = NAME.exec(xml.slice(i + 1, i + 200))
    if (!m) fail('Bad tag')
    const node: XNode = { name: m![0], attrs: {}, children: [], text: '' }
    let j = i + 1 + node.name.length
    for (;;) {
      while (j < n && /\s/.test(xml[j])) j++
      if (xml.startsWith('/>', j)) {
        j += 2
        stack[stack.length - 1].children.push(node)
        break
      }
      if (xml[j] === '>') {
        j++
        stack[stack.length - 1].children.push(node)
        stack.push(node)
        break
      }
      const an = NAME.exec(xml.slice(j, j + 200))
      if (!an) fail(`Bad attribute in <${node.name}>`)
      j += an![0].length
      while (/\s/.test(xml[j])) j++
      if (xml[j] !== '=') fail(`Attribute without value in <${node.name}>`)
      j++
      while (/\s/.test(xml[j])) j++
      const q = xml[j]
      if (q !== '"' && q !== "'") fail('Unquoted attribute')
      const e = xml.indexOf(q, j + 1)
      if (e < 0) fail('Unclosed attribute')
      const raw = xml.slice(j + 1, e)
      if (raw.includes('<')) fail('< in attribute')
      if (an![0] in node.attrs) fail(`Duplicate attribute ${an![0]}`)
      node.attrs[an![0]] = unescapeXml(raw)
      j = e + 1
    }
    i = j
  }
  if (stack.length !== 1) fail(`Unclosed <${stack[stack.length - 1].name}>`)
  if (root.children.length !== 1) fail('Expected exactly one root element')
  return root.children[0]
}

/** Local name without prefix. */
export const local = (name: string): string => name.slice(name.indexOf(':') + 1)

export function child(node: XNode | undefined, name: string): XNode | undefined {
  return node?.children.find((c) => local(c.name) === name)
}

export function children(node: XNode | undefined, name: string): XNode[] {
  return node ? node.children.filter((c) => local(c.name) === name) : []
}

/** Depth-first search for elements with a local name. */
export function findAll(node: XNode, name: string, out: XNode[] = []): XNode[] {
  for (const c of node.children) {
    if (local(c.name) === name) out.push(c)
    findAll(c, name, out)
  }
  return out
}

/** Path lookup by local names, e.g. path(root, 'chart', 'plotArea'). */
export function path(node: XNode | undefined, ...names: string[]): XNode | undefined {
  let cur = node
  for (const nm of names) cur = child(cur, nm)
  return cur
}
