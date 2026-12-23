/**
 * Rich text: parts of a cell's text with a font of their own. The runs live in the cell's interned
 * style (`CellStyle.rich`) together with a fingerprint of the text, so cells without runs cost
 * nothing, and copying, filling, sorting, undo, AutoRecover and the document host carry them as
 * they carry any style. A cell whose text is not (or no longer) the one the runs were made for is
 * plain: always read them through `runsOf`.
 */
import type { CellStyle, CellValue, FontStyle, RichRun, RichText } from './types'
import { mergeFont, sameFormat, type DeepReadonly, type FrozenStyle } from './styles'

export type Runs = readonly DeepReadonly<RichRun>[]

export function textPrint(text: string): string {
  let h = 2166136261
  for (let i = 0; i < text.length; i++) h = Math.imul(h ^ text.charCodeAt(i), 16777619)
  return `${text.length}:${(h >>> 0).toString(36)}`
}

const checked = new WeakMap<object, string>()

/** The runs of a text cell, or undefined when it has none (formulas and numbers never have). */
export function runsOf(style: DeepReadonly<CellStyle>, value: CellValue | undefined, formula?: string): Runs | undefined {
  const r = style.rich
  if (!r || typeof value !== 'string' || formula !== undefined) return undefined
  if (checked.get(r) === value) return r.runs
  if (r.of !== textPrint(value)) return undefined
  checked.set(r, value)
  return r.runs
}

const cleanFont = (f: DeepReadonly<FontStyle>): FontStyle =>
  Object.fromEntries(Object.entries(f).filter(([, v]) => v !== undefined && v !== false)) as FontStyle

/** Runs in order, inside the text, without empty ones and without neighbours that look the same. */
export function tidyRuns(runs: Runs, length: number): RichRun[] {
  const out: RichRun[] = []
  for (const r of runs) {
    const at = Math.max(0, r.at)
    if (at >= length) break
    const last = out[out.length - 1]
    const run: RichRun = { at, ...(r.font ? { font: cleanFont(r.font) } : {}), ...(r.extra ? { extra: r.extra } : {}) }
    if (last && last.at === at) out.pop()
    const before = out[out.length - 1]
    if (before && before.extra === run.extra && !before.font === !run.font && sameFormat(before.font, run.font)) continue
    out.push(run)
  }
  if (out.length && out[0].at > 0) {
    if (out[0].font || out[0].extra) out.unshift({ at: 0 })
    else out[0].at = 0
  }
  return out
}

/** `style` with these runs for `text`. One run over everything is plain formatting of the cell. */
export function withRuns(style: DeepReadonly<CellStyle>, text: string, runs: Runs | undefined, phonetic?: string): CellStyle {
  const { rich: _old, ...plain } = style as CellStyle
  // A run that looks like the cell needs no font of its own.
  const own = plain.font && cleanFont(plain.font)
  const tidy = runs ? tidyRuns(runs.map((r) => (r.font && !r.extra && sameFormat(cleanFont(r.font), own) ? { at: r.at } : r)), text.length) : []
  if (!phonetic && tidy.length <= 1 && !tidy[0]?.extra) return tidy[0]?.font ? { ...plain, font: tidy[0].font } : plain
  if (!tidy.length && !phonetic) return plain
  const rich: RichText = { of: textPrint(text), runs: tidy, ...(phonetic ? { phonetic } : {}) }
  return { ...plain, rich }
}

/** The style a cell is left with when its content becomes `value`: runs made for another text go. */
export function styleForValue(style: FrozenStyle, value: CellValue, formula?: string): FrozenStyle {
  if (!style.rich || runsOf(style, value, formula)) return style
  const { rich: _r, ...plain } = style
  return plain
}

/** The font at a position: of the character there, or with `typing` the one new text would get. */
export function fontAt(runs: Runs | undefined, at: number, cellFont: DeepReadonly<FontStyle> | undefined, typing = false): DeepReadonly<FontStyle> {
  const i = typing && at > 0 ? at - 1 : at
  let font: DeepReadonly<FontStyle> | undefined
  for (const r of runs ?? []) { if (r.at > i) break; font = r.font }
  return font ?? cellFont ?? {}
}

/** The text split at the runs. */
export function segments(text: string, runs: Runs): { text: string; at: number; font?: DeepReadonly<FontStyle>; extra?: string }[] {
  if (!runs.length) return text ? [{ text, at: 0 }] : []
  return runs.map((r, i) => ({ text: text.slice(r.at, runs[i + 1]?.at ?? text.length), at: r.at, font: r.font, extra: r.extra }))
}

/** Runs of the part [start, end) of a text. */
export function sliceRuns(runs: Runs, start: number, end: number): RichRun[] {
  let first: DeepReadonly<RichRun> | undefined
  const out: DeepReadonly<RichRun>[] = []
  for (const r of runs) { if (r.at <= start) first = r; else if (r.at < end) out.push({ ...r, at: r.at - start }) }
  return tidyRuns([{ ...(first ?? {}), at: 0 }, ...out], end - start)
}

/**
 * Runs after replacing [start, end) by `inserted` characters. New text looks like the text before it
 * (when something was replaced, like the first replaced character), or gets `font`.
 */
export function spliceRuns(runs: Runs, length: number, start: number, end: number, inserted: number, font?: FontStyle | null): RichRun[] {
  const at = end > start ? start : start - 1
  let like: DeepReadonly<RichRun> | undefined
  for (const r of runs) if (r.at <= Math.max(0, at)) like = r
  const { at: _a, ...look } = like ?? { at: 0 }
  const mid: Omit<RichRun, 'at'> = font === undefined ? (look as Omit<RichRun, 'at'>) : font ? { font } : {}
  const head = start > 0 ? sliceRuns(runs, 0, start) : []
  const tail = end < length ? sliceRuns(runs, end, length) : []
  return tidyRuns([...head, ...(inserted ? [{ ...mid, at: start }] : []), ...tail.map((r) => ({ ...r, at: r.at + start + inserted }))], length - (end - start) + inserted)
}

/** Runs after changing the font of [start, end). */
export function formatRuns(runs: Runs | undefined, length: number, start: number, end: number, patch: FontStyle, cellFont: DeepReadonly<FontStyle> | undefined): RichRun[] {
  const all = runs?.length ? runs : [{ at: 0 }]
  const part = (a: number, b: number) => (a < b ? sliceRuns(all, a, b).map((r) => ({ ...r, at: r.at + a })) : [])
  const own = cleanFont(cellFont ?? {})
  const mid = part(start, end).map(({ font, ...r }) => {
    const next = cleanFont(mergeFont(font ?? cellFont, patch) ?? {})
    return sameFormat(next, own) ? r : { ...r, font: next }
  })
  return tidyRuns([...part(0, start), ...mid, ...part(end, length)], length)
}

/** Start and end of the difference between two texts; `caret` (after the edit) settles repeated letters. */
export function textChange(before: string, after: string, caret = after.length): { start: number; end: number; inserted: number } {
  let tail = 0
  const maxTail = Math.min(before.length, after.length, after.length - Math.min(caret, after.length))
  while (tail < maxTail && before[before.length - 1 - tail] === after[after.length - 1 - tail]) tail++
  let start = 0
  const max = Math.min(before.length, after.length) - tail
  while (start < max && before[start] === after[start]) start++
  return { start, end: before.length - tail, inserted: after.length - tail - start }
}
