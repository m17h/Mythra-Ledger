/**
 * Layout of rich text for the canvas: the runs of a cell's text as positioned pieces, on one line
 * or wrapped. No DOM, so the DocumentHost worker can use it for AutoFit too.
 */
import { fontNameOf } from '@core/model/theme'
import type { DeepReadonly } from '@core/model/styles'
import type { FontStyle } from '@core/model/types'
import type { Workbook } from '@core/model/workbook'
import type { Runs } from '@core/model/richText'

export type FontOf = (f: DeepReadonly<FontStyle>, wb: Workbook, zoom: number, scale: number) => { font: string; px: number }
type Measure = (font: string, text: string) => number

export interface RichPiece {
  text: string
  font: string
  /** Size as drawn, and of the line around it (larger for super- and subscript). */
  px: number
  full: number
  look: DeepReadonly<FontStyle>
  x: number
  w: number
}
export interface RichLine { pieces: RichPiece[]; w: number; px: number }
export interface RichBlock { lines: RichLine[]; w: number; h: number; px: number }

/** `maxW`: wrap at this width; null: one line per line of the text, or a single one with `single`. */
export function layoutRuns(text: string, runs: Runs, cellFont: DeepReadonly<FontStyle> | undefined, wb: Workbook, zoom: number, scale: number, fontOf: FontOf, measure: Measure, maxW: number | null, single = false): RichBlock {
  const src = single ? text.replace(/\r?\n/g, (m) => ' '.repeat(m.length)) : text
  const parts = runs.map((r, i) => {
    const look = { ...(r.font ?? cellFont ?? {}) }
    const { font, px } = fontOf(look, wb, zoom, scale)
    return { at: r.at, end: runs[i + 1]?.at ?? text.length, look, font, px, full: look.vertAlign ? px / 0.75 : px }
  })
  const pieces = (a: number, b: number): RichPiece[] => {
    const out: RichPiece[] = []
    let x = 0
    for (const p of parts) {
      const s = Math.max(a, p.at), e = Math.min(b, p.end)
      if (s >= e) continue
      const t = src.slice(s, e), w = measure(p.font, t)
      out.push({ text: t, font: p.font, px: p.px, full: p.full, look: p.look, x, w })
      x += w
    }
    return out
  }
  const width = (a: number, b: number) => pieces(a, b).reduce((n, p) => n + p.w, 0)
  const trim = (a: number, b: number) => { while (b > a && /\s/.test(src[b - 1])) b--; return b }
  const sizeAt = (a: number) => (parts.find((p) => a < p.end) ?? parts[parts.length - 1]).full
  const lines: RichLine[] = []
  const push = (a: number, b: number) => {
    const list = pieces(a, trim(a, b))
    const w = list.reduce((n, p) => n + p.w, 0)
    lines.push({ pieces: list, w, px: list.length ? Math.max(...list.map((p) => p.full)) : sizeAt(a) })
  }
  let start = 0
  while (start <= src.length) {
    const nl = src.indexOf('\n', start), end = nl < 0 ? src.length : nl
    if (maxW === null) push(start, end)
    else {
      let a = start, b = start
      for (const m of src.slice(start, end).matchAll(/\S+|\s+/g)) {
        const wa = start + m.index, we = wa + m[0].length
        if (b > a && width(a, trim(a, we)) > maxW) { push(a, b); a = /\s/.test(m[0]) ? we : wa }
        b = we
        while (b - a > 1 && width(a, trim(a, b)) > maxW) {
          let k = b - 1
          while (k > a + 1 && width(a, k) > maxW) k--
          push(a, k); a = k
        }
      }
      push(a, Math.max(a, b))
    }
    if (nl < 0) break
    start = nl + 1
  }
  return { lines, w: Math.max(0, ...lines.map((l) => l.w)), h: lines.reduce((n, l) => n + l.px * 1.2, 0), px: Math.max(...lines.map((l) => l.px)) }
}

/** A theme font by its name, for `FontOf` implementations. */
export const nameOfFont = (f: DeepReadonly<FontStyle> | undefined, wb: Workbook): string | undefined => fontNameOf(f, wb.theme)
