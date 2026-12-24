/** Text of shapes as a list of characters: selections, looks for a part of it, joining runs. Pure TS. */
import type { ShapeText, TextLook, TextPara, TextRun } from './types'

export type TextRange = [number, number]
/** Characters before the end; a paragraph mark counts as one. */
export const textLength = (paras: readonly TextPara[]): number => paras.reduce((n, p) => n + p.runs.reduce((k, r) => k + r.text.length, 0), Math.max(0, paras.length - 1))
export const plainText = (t: ShapeText | undefined): string => (t?.paras ?? []).map((p) => p.runs.map((r) => r.text).join('')).join('\n')

const lookOf = ({ text: _text, ...look }: TextRun): TextLook => look
const same = (a: TextLook, b: TextLook) => JSON.stringify(Object.entries(a).sort()) === JSON.stringify(Object.entries(b).sort())
/** Neighbours that look the same as one run; empty runs go. Line breaks stay runs of their own. */
export function joinRuns(runs: readonly TextRun[]): TextRun[] {
  const out: TextRun[] = []
  for (const r of runs) {
    if (!r.text) continue
    const last = out[out.length - 1]
    if (last && last.text !== '\n' && r.text !== '\n' && same(lookOf(last), lookOf(r))) out[out.length - 1] = { ...last, text: last.text + r.text }
    else out.push(r)
  }
  return out
}
export type LookPatch = { [K in keyof TextLook]?: TextLook[K] | undefined }
function patched<T extends TextLook>(l: T, patch: LookPatch): T {
  const out = { ...l, ...patch } as Record<string, unknown>
  for (const k of Object.keys(out)) if (out[k] === undefined) delete out[k]
  return out as T
}
/** Give the characters of `range` another look; without a range the whole text, also what is typed later. */
export function setLook(t: ShapeText, patch: LookPatch, range?: TextRange): ShapeText {
  if (!range) return { ...t, look: patched(t.look ?? {}, patch), paras: t.paras.map((p) => ({ ...p, runs: joinRuns(p.runs.map((r) => patched(r, patch))), ...(p.end ? { end: patched(p.end, patch) } : {}) })) }
  let at = 0
  const paras = t.paras.map((p) => {
    const runs: TextRun[] = [], from = at
    for (const r of p.runs) {
      const a = Math.max(0, range[0] - at), b = Math.min(r.text.length, range[1] - at)
      if (b > a) runs.push({ ...r, text: r.text.slice(0, a) }, patched({ ...r, text: r.text.slice(a, b) }, patch), { ...r, text: r.text.slice(b) })
      else runs.push(r)
      at += r.text.length
    }
    const mark = range[0] <= from && range[1] >= at && (range[1] > range[0] || !p.runs.length)
    at++
    return { ...p, runs: joinRuns(runs), ...(mark ? { end: patched(p.end ?? {}, patch) } : {}) }
  })
  return { ...t, paras }
}
/** Change the paragraphs a range touches (all without one). */
export function setParas(t: ShapeText, patch: Partial<Omit<TextPara, 'runs'>>, range?: TextRange): ShapeText {
  let at = 0
  return { ...t, paras: t.paras.map((p) => {
    const from = at, to = at + p.runs.reduce((k, r) => k + r.text.length, 0)
    at = to + 1
    if (range && (range[1] < from || range[0] > to)) return p
    const out = { ...p, ...patch } as Record<string, unknown>
    for (const k of Object.keys(out)) if (out[k] === undefined) delete out[k]
    return out as unknown as TextPara
  }) }
}
/** The look at the start of a range, with what the text says as a whole. */
export function lookAt(t: ShapeText | undefined, range?: TextRange): TextLook {
  if (!t) return {}
  let at = 0
  const want = range?.[0] ?? 0, collapsed = !range || range[0] === range[1]
  for (const p of t.paras) {
    const end = at + p.runs.reduce((k, r) => k + r.text.length, 0)
    if (want <= end) {
      let k = at, last: TextRun | undefined
      for (const r of p.runs) { if (last && want === k && collapsed && range) break; last = r; k += r.text.length; if (want < k) break }
      return { ...t.look, ...(last ? lookOf(last) : p.end ?? {}) }
    }
    at = end + 1
  }
  return { ...t.look }
}
/** The same words in one paragraph per line, in the look the text had. */
export function withText(t: ShapeText | undefined, text: string): ShapeText {
  const first = t?.paras[0], look: TextLook = first?.runs[0] ? lookOf(first.runs[0]) : first?.end ?? {}, { runs: _runs, ...para } = first ?? { runs: [] }
  return { ...t, paras: text.split('\n').map((line) => ({ ...para, runs: line ? [{ ...look, text: line }] : [] })) }
}
