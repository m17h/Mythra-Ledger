/** Between the text of a shape and the editable HTML that shows it (core/shapes/render.ts with `editing`). */
import { joinRuns } from '@core/shapes/text'
import type { TextRange } from '@core/shapes/text'
import type { ShapeText, TextLook, TextPara, TextRun } from '@core/shapes/types'

const isBr = (n: Node): boolean => n.nodeName === 'BR'
/** Text nodes and line breaks of a paragraph; the break a browser puts at the end of one is no text. */
function leaves(p: Node): Node[] {
  const out: Node[] = []
  const walk = (n: Node) => { if (n.nodeType === 3 || isBr(n)) out.push(n); else n.childNodes.forEach(walk) }
  if (p.nodeType === 3 || isBr(p)) out.push(p)
  else walk(p)
  while (out.length && isBr(out[out.length - 1])) { out.pop(); break }
  return out
}
const sizeOf = (n: Node) => (isBr(n) ? 1 : n.textContent!.length)
const paragraphs = (root: Element): Node[] => [...root.childNodes]

/** The text as the user left it. `base`: the text the HTML was made from. */
export function readText(root: Element, base: ShapeText): ShapeText {
  let look: TextLook = { ...base.paras[0]?.runs[0], ...base.paras[0]?.end }
  delete (look as Partial<TextRun>).text
  const paras = paragraphs(root).map((node): TextPara => {
    const at = Number((node as Element).getAttribute?.('data-p') ?? NaN), like = base.paras[at] ?? base.paras[base.paras.length - 1] ?? { runs: [] }
    const { runs: _runs, ...para } = like, runs: TextRun[] = []
    if (!like.runs.length && like.end) look = like.end
    for (const leaf of leaves(node)) {
      const el = (leaf.nodeType === 3 ? leaf.parentElement : (leaf as Element))?.closest('[data-r]'), [i, k] = (el && root.contains(el) ? el.getAttribute('data-r')! : '').split('.').map(Number), from = base.paras[i]?.runs[k]
      if (from) { const { text: _text, ...l } = from; look = l }
      runs.push({ ...look, text: isBr(leaf) ? '\n' : leaf.textContent!.replace(/\u00a0/g, ' ').replace(/\n/g, '') })
    }
    const joined = joinRuns(runs)
    return { ...para, runs: joined, ...(joined.length ? {} : { end: like.end ?? look }) }
  })
  return { ...base, paras: paras.length ? paras : [{ runs: [] }] }
}

/** The selection in characters, null when it is elsewhere. */
export function readRange(root: Element): TextRange | null {
  const s = root.ownerDocument.getSelection()
  if (!s?.rangeCount || !s.anchorNode || !root.contains(s.anchorNode) || !root.contains(s.focusNode)) return null
  const at = (node: Node, offset: number): number => {
    let n = 0
    const list = paragraphs(root)
    for (let i = 0; i < list.length; i++) {
      const p = list[i]
      if (node === root) { if (offset <= i) return n } else if (p === node || p.contains(node)) {
        const spot = root.ownerDocument.createRange()
        spot.setStart(p, 0)
        try { spot.setEnd(node, offset) } catch { return n }
        for (const leaf of leaves(p)) {
          if (leaf === node) return n + (leaf.nodeType === 3 ? offset : 0)
          const pos = spot.comparePoint(leaf, 0)
          if (pos > 0) break
          n += sizeOf(leaf)
        }
        return n
      }
      n += leaves(p).reduce((k, l) => k + sizeOf(l), 0) + 1
    }
    return Math.max(0, n - 1)
  }
  const a = at(s.anchorNode, s.anchorOffset), b = at(s.focusNode!, s.focusOffset)
  return a <= b ? [a, b] : [b, a]
}

export function writeRange(root: Element, range: TextRange): void {
  const doc = root.ownerDocument
  const point = (want: number): [Node, number] => {
    let n = 0
    const list = paragraphs(root)
    for (const p of list) {
      const all = leaves(p), size = all.reduce((k, l) => k + sizeOf(l), 0)
      if (want <= n + size) {
        for (const l of all) {
          if (want <= n + sizeOf(l)) { if (l.nodeType === 3) return [l, want - n]; const up = l.parentNode!, i = [...up.childNodes].indexOf(l as ChildNode); return [up, i + (want > n ? 1 : 0)] }
          n += sizeOf(l)
        }
        return [p, 0]
      }
      n += size + 1
    }
    return [root, root.childNodes.length]
  }
  const r = doc.createRange(), s = doc.getSelection()!
  r.setStart(...point(range[0])); r.setEnd(...point(range[1]))
  s.removeAllRanges()
  s.addRange(r)
}
