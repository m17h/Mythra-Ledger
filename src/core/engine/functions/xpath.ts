/**
 * Minimal XML parser + XPath 1.0 subset for FILTERXML. Pure TypeScript (no DOM).
 *
 * Supported: absolute/relative location paths, `//`, `.`/`..`, `@attr`, `*`, `text()`, `node()`,
 * the child/descendant/descendant-or-self/self/parent/ancestor/ancestor-or-self/attribute/
 * following-sibling/preceding-sibling axes, predicates, `|`, comparison/arithmetic/boolean
 * operators and the common core functions (position, last, count, sum, contains, starts-with,
 * string, number, concat, substring, string-length, normalize-space, name, local-name, not,
 * true, false, floor, ceiling, round, translate, substring-before/after).
 */

export interface XElement {
  type: 'element'
  name: string
  attrs: XAttr[]
  children: XNode[]
  parent: XElement | XDocument | null
}
export interface XAttr {
  type: 'attr'
  name: string
  value: string
  parent: XElement
}
export interface XText {
  type: 'text'
  value: string
  parent: XElement | XDocument
}
export interface XDocument {
  type: 'doc'
  children: XNode[]
  parent: null
}
export type XNode = XElement | XText
type AnyNode = XNode | XAttr | XDocument

export class XmlError extends Error {}

const ENTITIES: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }

function decode(s: string): string {
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e: string) => {
    if (e[0] === '#') {
      const code = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)
      return Number.isFinite(code) ? String.fromCodePoint(code) : m
    }
    const v = ENTITIES[e.toLowerCase()]
    if (v === undefined) throw new XmlError('Unknown entity ' + m)
    return v
  })
}

/** Parse an XML document. Throws XmlError for malformed input. */
export function parseXml(src: string): XDocument {
  const doc: XDocument = { type: 'doc', children: [], parent: null }
  const stack: (XElement | XDocument)[] = [doc]
  let i = 0
  const n = src.length
  const top = () => stack[stack.length - 1]
  const nameRe = /^[A-Za-z_:À-￿][\w.:\-·À-￿]*/
  let rootSeen = false
  while (i < n) {
    if (src[i] === '<') {
      if (src.startsWith('<!--', i)) {
        const e = src.indexOf('-->', i + 4)
        if (e < 0) throw new XmlError('Unterminated comment')
        i = e + 3
        continue
      }
      if (src.startsWith('<![CDATA[', i)) {
        const e = src.indexOf(']]>', i + 9)
        if (e < 0) throw new XmlError('Unterminated CDATA')
        const p = top()
        if (p.type === 'doc') throw new XmlError('Text outside root')
        p.children.push({ type: 'text', value: src.slice(i + 9, e), parent: p })
        i = e + 3
        continue
      }
      if (src.startsWith('<?', i)) {
        const e = src.indexOf('?>', i + 2)
        if (e < 0) throw new XmlError('Unterminated processing instruction')
        i = e + 2
        continue
      }
      if (src.startsWith('<!', i)) {
        // DOCTYPE (internal subsets with nested brackets are skipped)
        let depth = 0
        let j = i + 2
        for (; j < n; j++) {
          if (src[j] === '[') depth++
          else if (src[j] === ']') depth--
          else if (src[j] === '>' && depth <= 0) break
        }
        i = j + 1
        continue
      }
      if (src[i + 1] === '/') {
        const m = nameRe.exec(src.slice(i + 2))
        if (!m) throw new XmlError('Bad end tag')
        const el = top()
        if (el.type !== 'element' || el.name !== m[0]) throw new XmlError('Mismatched end tag ' + m[0])
        stack.pop()
        let j = i + 2 + m[0].length
        while (j < n && /\s/.test(src[j])) j++
        if (src[j] !== '>') throw new XmlError('Bad end tag')
        i = j + 1
        continue
      }
      const m = nameRe.exec(src.slice(i + 1))
      if (!m) throw new XmlError('Bad start tag')
      const parent = top()
      if (parent.type === 'doc') {
        if (rootSeen) throw new XmlError('Multiple root elements')
        rootSeen = true
      }
      const el: XElement = { type: 'element', name: m[0], attrs: [], children: [], parent }
      let j = i + 1 + m[0].length
      for (;;) {
        while (j < n && /\s/.test(src[j])) j++
        if (j >= n) throw new XmlError('Unterminated start tag')
        if (src[j] === '>') {
          j++
          parent.children.push(el)
          stack.push(el)
          break
        }
        if (src[j] === '/' && src[j + 1] === '>') {
          j += 2
          parent.children.push(el)
          break
        }
        const am = nameRe.exec(src.slice(j))
        if (!am) throw new XmlError('Bad attribute')
        j += am[0].length
        while (j < n && /\s/.test(src[j])) j++
        if (src[j] !== '=') throw new XmlError('Attribute without value')
        j++
        while (j < n && /\s/.test(src[j])) j++
        const q = src[j]
        if (q !== '"' && q !== "'") throw new XmlError('Unquoted attribute')
        const end = src.indexOf(q, j + 1)
        if (end < 0) throw new XmlError('Unterminated attribute')
        el.attrs.push({ type: 'attr', name: am[0], value: decode(src.slice(j + 1, end)), parent: el })
        j = end + 1
      }
      i = j
      continue
    }
    const next = src.indexOf('<', i)
    const raw = src.slice(i, next < 0 ? n : next)
    const p = top()
    if (p.type === 'doc') {
      if (raw.trim()) throw new XmlError('Text outside root')
    } else p.children.push({ type: 'text', value: decode(raw), parent: p })
    i = next < 0 ? n : next
  }
  if (stack.length !== 1 || !rootSeen) throw new XmlError('Unclosed element')
  return doc
}

export function stringValue(n: AnyNode): string {
  if (n.type === 'attr' || n.type === 'text') return n.value
  let s = ''
  const visit = (x: XNode) => {
    if (x.type === 'text') s += x.value
    else x.children.forEach(visit)
  }
  n.children.forEach(visit)
  return s
}

// ---------------------------------------------------------------------------
// XPath
// ---------------------------------------------------------------------------

type XValue = AnyNode[] | string | number | boolean

interface Tok {
  t: 'name' | 'str' | 'num' | 'op' | 'fn' | 'axis' | 'nodetype'
  v: string
}

const OPS = ['//', '::', '!=', '<=', '>=', '..', '/', '(', ')', '[', ']', '@', ',', '|', '+', '-', '=', '<', '>', '*', '.', '$']

function lex(src: string): Tok[] {
  const out: Tok[] = []
  let i = 0
  // XPath 1.0 §3.7: after anything but @ :: ( [ , or an operator, `*` multiplies and and/or/div/mod are operators.
  // A name-test `*` is stored as op '*', multiplication as op '*mul'.
  const prevAllowsOperator = () => {
    const p = out[out.length - 1]
    if (!p || p.t === 'axis' || p.t === 'fn') return false
    if (p.t === 'op') return [')', ']', '.', '..', '*'].includes(p.v)
    return true
  }
  while (i < src.length) {
    const ch = src[i]
    if (/\s/.test(ch)) {
      i++
      continue
    }
    if (ch === '"' || ch === "'") {
      const e = src.indexOf(ch, i + 1)
      if (e < 0) throw new XmlError('Unterminated literal')
      out.push({ t: 'str', v: src.slice(i + 1, e) })
      i = e + 1
      continue
    }
    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(src[i + 1] ?? ''))) {
      const m = /^\d*\.?\d*/.exec(src.slice(i))!
      out.push({ t: 'num', v: m[0] })
      i += m[0].length
      continue
    }
    const nm = /^[A-Za-z_À-￿][\w.\-·À-￿]*(?::(?!:)[A-Za-z_*À-￿][\w.\-·À-￿]*)?/.exec(src.slice(i))
    if (nm) {
      const word = nm[0]
      i += word.length
      if (prevAllowsOperator() && ['and', 'or', 'div', 'mod'].includes(word)) {
        out.push({ t: 'op', v: word })
        continue
      }
      let j = i
      while (j < src.length && /\s/.test(src[j])) j++
      if (src.startsWith('::', j)) {
        out.push({ t: 'axis', v: word })
        i = j + 2
        continue
      }
      if (src[j] === '(') {
        out.push({ t: ['text', 'node', 'comment', 'processing-instruction'].includes(word) ? 'nodetype' : 'fn', v: word })
        continue
      }
      out.push({ t: 'name', v: word })
      continue
    }
    const op = OPS.find((o) => src.startsWith(o, i))
    if (!op) throw new XmlError(`Unexpected '${ch}' in XPath`)
    if (op === '*' && prevAllowsOperator()) out.push({ t: 'op', v: '*mul' })
    else out.push({ t: 'op', v: op })
    i += op.length
  }
  return out
}

type Expr = (c: EvalCtx) => XValue
interface EvalCtx {
  node: AnyNode
  pos: number
  size: number
  root: XDocument
}

function toStr(v: XValue): string {
  if (Array.isArray(v)) return v.length ? stringValue(v[0]) : ''
  if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(v)
  if (typeof v === 'boolean') return v ? 'true' : 'false'
  return v
}
function toNum(v: XValue): number {
  if (typeof v === 'number') return v
  if (typeof v === 'boolean') return v ? 1 : 0
  const s = toStr(v).trim()
  return s === '' ? NaN : Number(s)
}
function toBool(v: XValue): boolean {
  if (Array.isArray(v)) return v.length > 0
  if (typeof v === 'number') return v !== 0 && !isNaN(v)
  if (typeof v === 'string') return v.length > 0
  return v
}

function compare(op: string, a: XValue, b: XValue): boolean {
  const test = (x: string | number | boolean, y: string | number | boolean): boolean => {
    if (op === '=' || op === '!=') {
      let eq: boolean
      if (typeof x === 'boolean' || typeof y === 'boolean') eq = toBool(x) === toBool(y)
      else if (typeof x === 'number' || typeof y === 'number') eq = toNum(x) === toNum(y)
      else eq = x === y
      return op === '=' ? eq : !eq
    }
    const nx = toNum(x)
    const ny = toNum(y)
    switch (op) {
      case '<': return nx < ny
      case '<=': return nx <= ny
      case '>': return nx > ny
      default: return nx >= ny
    }
  }
  const items = (v: XValue): (string | number | boolean)[] => (Array.isArray(v) ? v.map(stringValue) : [v])
  if (Array.isArray(a) && typeof b === 'boolean') return test(toBool(a), b)
  if (Array.isArray(b) && typeof a === 'boolean') return test(a, toBool(b))
  for (const x of items(a)) for (const y of items(b)) if (test(x, y)) return true
  return false
}

/** Document order sort + de-duplication. */
function docOrder(nodes: AnyNode[], root: XDocument): AnyNode[] {
  if (nodes.length < 2) return nodes
  const order = new Map<AnyNode, number>()
  let k = 0
  const visit = (n: XDocument | XNode) => {
    order.set(n, k++)
    if (n.type === 'element') for (const a of n.attrs) order.set(a, k++)
    if (n.type !== 'text') n.children.forEach(visit)
  }
  visit(root)
  return [...new Set(nodes)].sort((a, b) => (order.get(a) ?? 0) - (order.get(b) ?? 0))
}

function childrenOf(n: AnyNode): XNode[] {
  return n.type === 'element' || n.type === 'doc' ? n.children : []
}
function descendants(n: AnyNode, out: AnyNode[]): void {
  for (const c of childrenOf(n)) {
    out.push(c)
    descendants(c, out)
  }
}

function axisNodes(axis: string, n: AnyNode): AnyNode[] {
  switch (axis) {
    case 'child': return childrenOf(n)
    case 'attribute': return n.type === 'element' ? n.attrs : []
    case 'self': return [n]
    case 'parent': return n.parent ? [n.parent] : []
    case 'descendant': {
      const out: AnyNode[] = []
      descendants(n, out)
      return out
    }
    case 'descendant-or-self': {
      const out: AnyNode[] = [n]
      descendants(n, out)
      return out
    }
    case 'ancestor':
    case 'ancestor-or-self': {
      const out: AnyNode[] = axis === 'ancestor-or-self' ? [n] : []
      let p = n.parent
      while (p) {
        out.push(p)
        p = p.parent
      }
      return out
    }
    case 'following-sibling':
    case 'preceding-sibling': {
      if (n.type === 'attr' || !n.parent) return []
      const sib = n.parent.children
      const i = sib.indexOf(n as XNode)
      return axis === 'following-sibling' ? sib.slice(i + 1) : sib.slice(0, i).reverse()
    }
  }
  throw new XmlError('Unsupported axis ' + axis)
}

class XPathParser {
  private i = 0
  constructor(private toks: Tok[]) {}
  private peek(o = 0): Tok | undefined {
    return this.toks[this.i + o]
  }
  private isOp(v: string, o = 0): boolean {
    const t = this.peek(o)
    return !!t && t.t === 'op' && t.v === v
  }
  private expect(v: string): void {
    if (!this.isOp(v)) throw new XmlError(`Expected '${v}' in XPath`)
    this.i++
  }
  parse(): Expr {
    const e = this.or()
    if (this.i < this.toks.length) throw new XmlError('Unexpected token in XPath')
    return e
  }
  private bin(next: () => Expr, ops: string[], f: (op: string, a: XValue, b: XValue) => XValue): Expr {
    let left = next()
    for (;;) {
      const t = this.peek()
      if (!t || t.t !== 'op' || !ops.includes(t.v)) return left
      this.i++
      const right = next()
      const l = left
      left = (c) => f(t.v, l(c), right(c))
    }
  }
  private or(): Expr {
    return this.bin(() => this.and(), ['or'], (_, a, b) => toBool(a) || toBool(b))
  }
  private and(): Expr {
    return this.bin(() => this.eq(), ['and'], (_, a, b) => toBool(a) && toBool(b))
  }
  private eq(): Expr {
    return this.bin(() => this.rel(), ['=', '!='], compare)
  }
  private rel(): Expr {
    return this.bin(() => this.add(), ['<', '<=', '>', '>='], compare)
  }
  private add(): Expr {
    return this.bin(() => this.mul(), ['+', '-'], (op, a, b) => (op === '+' ? toNum(a) + toNum(b) : toNum(a) - toNum(b)))
  }
  private mul(): Expr {
    return this.bin(() => this.unary(), ['*mul', 'div', 'mod'], (op, a, b) => (op === '*mul' ? toNum(a) * toNum(b) : op === 'div' ? toNum(a) / toNum(b) : toNum(a) % toNum(b)))
  }
  private unary(): Expr {
    if (this.isOp('-')) {
      this.i++
      const e = this.unary()
      return (c) => -toNum(e(c))
    }
    return this.union()
  }
  private union(): Expr {
    let left = this.path()
    while (this.isOp('|')) {
      this.i++
      const right = this.path()
      const l = left
      left = (c) => {
        const a = l(c)
        const b = right(c)
        if (!Array.isArray(a) || !Array.isArray(b)) throw new XmlError('Union of non-node-sets')
        return docOrder([...a, ...b], c.root)
      }
    }
    return left
  }
  private path(): Expr {
    const t = this.peek()
    if (t && t.t === 'op' && (t.v === '/' || t.v === '//')) {
      this.i++
      const startsStep = this.startsStep()
      if (t.v === '/' && !startsStep) return (c) => [c.root]
      const rel = this.relPath(t.v === '//')
      return (c) => rel([c.root], c.root)
    }
    if (this.startsStep()) {
      const rel = this.relPath(false)
      return (c) => rel([c.node], c.root)
    }
    // filter expression
    let prim = this.primary()
    while (this.isOp('[')) {
      const pred = this.predicate()
      const base = prim
      prim = (c) => {
        const v = base(c)
        if (!Array.isArray(v)) throw new XmlError('Predicate on non-node-set')
        return applyPred(v, pred, c.root)
      }
    }
    const nt = this.peek()
    if (nt && nt.t === 'op' && (nt.v === '/' || nt.v === '//')) {
      this.i++
      const rel = this.relPath(nt.v === '//')
      const base = prim
      return (c) => {
        const v = base(c)
        if (!Array.isArray(v)) throw new XmlError('Path from non-node-set')
        return rel(v, c.root)
      }
    }
    return prim
  }
  private startsStep(): boolean {
    const t = this.peek()
    if (!t) return false
    if (t.t === 'name' || t.t === 'axis' || t.t === 'nodetype') return true
    return t.t === 'op' && (t.v === '@' || t.v === '.' || t.v === '..' || t.v === '*')
  }
  private relPath(leadingDescendant: boolean): (ctx: AnyNode[], root: XDocument) => AnyNode[] {
    const steps: ((ctx: AnyNode[], root: XDocument) => AnyNode[])[] = []
    if (leadingDescendant) steps.push((ns) => ns.flatMap((n) => axisNodes('descendant-or-self', n)))
    steps.push(this.step())
    for (;;) {
      const t = this.peek()
      if (!t || t.t !== 'op' || (t.v !== '/' && t.v !== '//')) break
      this.i++
      if (t.v === '//') steps.push((ns) => ns.flatMap((n) => axisNodes('descendant-or-self', n)))
      steps.push(this.step())
    }
    return (ctx, root) => {
      let cur = ctx
      for (const s of steps) cur = docOrder(s(cur, root), root)
      return cur
    }
  }
  private step(): (ctx: AnyNode[], root: XDocument) => AnyNode[] {
    if (this.isOp('.')) {
      this.i++
      return (ns) => ns
    }
    if (this.isOp('..')) {
      this.i++
      return (ns) => ns.flatMap((n) => axisNodes('parent', n))
    }
    let axis = 'child'
    const t = this.peek()!
    if (t.t === 'axis') {
      axis = t.v
      this.i++
    } else if (this.isOp('@')) {
      axis = 'attribute'
      this.i++
    }
    const test = this.nodeTest(axis)
    const preds: Expr[] = []
    while (this.isOp('[')) preds.push(this.predicate())
    return (ns, root) => {
      const out: AnyNode[] = []
      for (const n of ns) {
        let cand = axisNodes(axis, n).filter(test)
        for (const p of preds) cand = applyPred(cand, p, root)
        for (const x of cand) out.push(x)
      }
      return out
    }
  }
  private nodeTest(axis: string): (n: AnyNode) => boolean {
    const t = this.peek()
    if (!t) throw new XmlError('Missing node test')
    this.i++
    if (t.t === 'op' && t.v === '*') return (n) => (axis === 'attribute' ? n.type === 'attr' : n.type === 'element')
    if (t.t === 'nodetype') {
      this.expect('(')
      this.expect(')')
      if (t.v === 'text') return (n) => n.type === 'text'
      if (t.v === 'node') return () => true
      return () => false
    }
    if (t.t === 'name') {
      const name = t.v
      const anyNs = name.endsWith(':*') ? name.slice(0, -1) : null
      return (n) => {
        if (axis === 'attribute' ? n.type !== 'attr' : n.type !== 'element') return false
        const nm = (n as XElement | XAttr).name
        return anyNs ? nm.startsWith(anyNs) : nm === name
      }
    }
    throw new XmlError('Bad node test')
  }
  private predicate(): Expr {
    this.expect('[')
    const e = this.or()
    this.expect(']')
    return e
  }
  private primary(): Expr {
    const t = this.peek()
    if (!t) throw new XmlError('Unexpected end of XPath')
    this.i++
    if (t.t === 'str') return () => t.v
    if (t.t === 'num') {
      const v = Number(t.v)
      return () => v
    }
    if (t.t === 'op' && t.v === '(') {
      const e = this.or()
      this.expect(')')
      return e
    }
    if (t.t === 'fn') {
      this.expect('(')
      const args: Expr[] = []
      if (!this.isOp(')')) {
        args.push(this.or())
        while (this.isOp(',')) {
          this.i++
          args.push(this.or())
        }
      }
      this.expect(')')
      return callFn(t.v, args)
    }
    throw new XmlError('Unexpected token in XPath')
  }
}

function applyPred(nodes: AnyNode[], pred: Expr, root: XDocument): AnyNode[] {
  const size = nodes.length
  return nodes.filter((node, i) => {
    const v = pred({ node, pos: i + 1, size, root })
    return typeof v === 'number' ? v === i + 1 : toBool(v)
  })
}

function callFn(name: string, args: Expr[]): Expr {
  const s = (c: EvalCtx, i: number) => (args[i] ? toStr(args[i](c)) : stringValue(c.node))
  switch (name) {
    case 'last': return (c) => c.size
    case 'position': return (c) => c.pos
    case 'count': return (c) => {
      const v = args[0](c)
      if (!Array.isArray(v)) throw new XmlError('count() needs a node-set')
      return v.length
    }
    case 'sum': return (c) => {
      const v = args[0](c)
      if (!Array.isArray(v)) throw new XmlError('sum() needs a node-set')
      return v.reduce((a, n) => a + toNum(stringValue(n)), 0)
    }
    case 'string': return (c) => s(c, 0)
    case 'number': return (c) => toNum(args[0] ? args[0](c) : stringValue(c.node))
    case 'boolean': return (c) => toBool(args[0](c))
    case 'not': return (c) => !toBool(args[0](c))
    case 'true': return () => true
    case 'false': return () => false
    case 'concat': return (c) => args.map((a) => toStr(a(c))).join('')
    case 'contains': return (c) => s(c, 0).includes(s(c, 1))
    case 'starts-with': return (c) => s(c, 0).startsWith(s(c, 1))
    case 'ends-with': return (c) => s(c, 0).endsWith(s(c, 1))
    case 'substring-before': return (c) => {
      const a = s(c, 0)
      const i = a.indexOf(s(c, 1))
      return i < 0 ? '' : a.slice(0, i)
    }
    case 'substring-after': return (c) => {
      const a = s(c, 0)
      const b = s(c, 1)
      const i = a.indexOf(b)
      return i < 0 ? '' : a.slice(i + b.length)
    }
    case 'substring': return (c) => {
      const str = s(c, 0)
      const start = Math.round(toNum(args[1](c)))
      const len = args[2] ? Math.round(toNum(args[2](c))) : Infinity
      return [...str].filter((_, i) => i + 1 >= start && i + 1 < start + len).join('')
    }
    case 'string-length': return (c) => [...s(c, 0)].length
    case 'normalize-space': return (c) => s(c, 0).trim().replace(/\s+/g, ' ')
    case 'translate': return (c) => {
      const from = [...s(c, 1)]
      const to = [...s(c, 2)]
      return [...s(c, 0)].map((ch) => {
        const i = from.indexOf(ch)
        return i < 0 ? ch : (to[i] ?? '')
      }).join('')
    }
    case 'name':
    case 'local-name': return (c) => {
      const v = args[0] ? args[0](c) : [c.node]
      const n = Array.isArray(v) ? v[0] : undefined
      const nm = n && (n.type === 'element' || n.type === 'attr') ? n.name : ''
      return name === 'local-name' ? nm.slice(nm.indexOf(':') + 1) : nm
    }
    case 'floor': return (c) => Math.floor(toNum(args[0](c)))
    case 'ceiling': return (c) => Math.ceil(toNum(args[0](c)))
    case 'round': return (c) => Math.round(toNum(args[0](c)))
  }
  throw new XmlError('Unsupported XPath function ' + name)
}

/** Evaluate an XPath expression against a document: a node list (as strings) or a scalar. */
export function evaluateXPath(doc: XDocument, xpath: string): string[] | number | boolean | string {
  const expr = new XPathParser(lex(xpath)).parse()
  const v = expr({ node: doc, pos: 1, size: 1, root: doc })
  // the text of an element itself, not that of the elements in it
  if (Array.isArray(v)) return v.map((n) => (n.type === 'attr' || n.type === 'text' ? n.value : n.children.map((c) => (c.type === 'text' ? c.value : '')).join('')))
  return v
}
