/**
 * Text bent into a form (WordArt "Transform"). Most presets stretch the text between an upper and a
 * lower curve: the text is drawn once, and shown again in narrow strips, each moved, sheared and
 * stretched to where the curves are there. Three let it run along an ellipse. Pure: no measuring.
 */
import type { TextWarp } from './types'

type Curve = (x: number) => number
/** y of a cubic whose control points lie a third and two thirds of the way along. */
const cubic = (a: number, b: number, c: number, d: number): Curve => (x) => { const u = 1 - x; return u * u * u * a + 3 * u * u * x * b + 3 * u * x * x * c + x * x * x * d }
const lines = (a: number, m: number, b: number): Curve => (x) => (x < 0.5 ? a + (m - a) * 2 * x : m + (b - m) * (2 * x - 1))
const twice = (f: Curve): Curve => (x) => f(x < 0.5 ? 2 * x : 2 * x - 1)
/** Bowed: `ends` at both sides, `mid` in the middle. */
const bow = (ends: number, mid: number): Curve => { const k = ends + ((mid - ends) * 4) / 3; return cubic(ends, k, k, ends) }
const flat = (y: number): Curve => () => y
const line = (a: number, b: number): Curve => (x) => a + (b - a) * x

/** Upper and lower curve of a preset: 0..1 across, 0 = top of the box, 1 = bottom. `a` is its adjustment (share). */
const ENVELOPES: Record<string, { name: string; adj: number; curves: (a: number) => [Curve, Curve] }> = {
  textPlain: { name: 'Square', adj: 0.5, curves: () => [flat(0), flat(1)] },
  textTriangle: { name: 'Triangle: Up', adj: 0.5, curves: (a) => [lines(a, 0, a), flat(1)] },
  textTriangleInverted: { name: 'Triangle: Down', adj: 0.5, curves: (a) => [flat(0), lines(a, 1, a)] },
  textChevron: { name: 'Chevron: Up', adj: 0.25, curves: (a) => [lines(a, 0, a), lines(1, 1 - a, 1)] },
  textChevronInverted: { name: 'Chevron: Down', adj: 0.75, curves: (a) => [lines(0, 1 - a, 0), lines(a, 1, a)] },
  textWave1: { name: 'Wave: Down', adj: 0.125, curves: (a) => wave(a, -1) },
  textWave2: { name: 'Wave: Up', adj: 0.125, curves: (a) => wave(a, 1) },
  textDoubleWave1: { name: 'Double Wave: Down-Up', adj: 0.0625, curves: (a) => wave(a, -1).map(twice) as [Curve, Curve] },
  textWave4: { name: 'Double Wave: Up-Down', adj: 0.0625, curves: (a) => wave(a, 1).map(twice) as [Curve, Curve] },
  textInflate: { name: 'Inflate', adj: 0.1875, curves: (a) => [bow(a, 0), bow(1 - a, 1)] },
  textDeflate: { name: 'Deflate', adj: 0.1875, curves: (a) => [bow(0, a), bow(1, 1 - a)] },
  textInflateTop: { name: 'Inflate: Top', adj: 0.1875, curves: (a) => [bow(a, 0), flat(1)] },
  textInflateBottom: { name: 'Inflate: Bottom', adj: 0.8125, curves: (a) => [flat(0), bow(a, 1)] },
  textDeflateTop: { name: 'Deflate: Top', adj: 0.5, curves: (a) => [bow(0, a), flat(1)] },
  textDeflateBottom: { name: 'Deflate: Bottom', adj: 0.5, curves: (a) => [flat(0), bow(1, a)] },
  textFadeRight: { name: 'Fade: Right', adj: 0.33333, curves: (a) => [line(0, a), line(1, 1 - a)] },
  textFadeLeft: { name: 'Fade: Left', adj: 0.33333, curves: (a) => [line(a, 0), line(1 - a, 1)] },
  textSlantUp: { name: 'Slant: Up', adj: 0.55556, curves: (a) => [line(a, 0), line(1, 1 - a)] },
  textSlantDown: { name: 'Slant: Down', adj: 0.44444, curves: (a) => [line(0, 1 - a), line(a, 1)] },
  textCanUp: { name: 'Can: Up', adj: 0.85714, curves: (a) => [bow(1 - a, 0), bow(1, a)] },
  textCanDown: { name: 'Can: Down', adj: 0.14286, curves: (a) => [bow(0, a), bow(1 - a, 1)] }
}
function wave(a: number, first: 1 | -1): [Curve, Curve] {
  const d = ((a * 10) / 3) * first
  return [cubic(a, a + d, a - d, a), cubic(1 - a, 1 - a + d, 1 - a - d, 1 - a)]
}
const ROUND: Record<string, string> = { textArchUp: 'Arch', textArchDown: 'Arch: Down', textCircle: 'Circle' }

export const WARPS: readonly (readonly [string, string])[] = [...Object.entries(ENVELOPES).map(([id, e]) => [id, e.name] as const), ...Object.entries(ROUND)]
/** Whether text in this form can be drawn; other forms are kept and their text is drawn straight. */
export const canWarp = (w: TextWarp | undefined): w is TextWarp => !!w && (w.preset in ENVELOPES || w.preset in ROUND)

const r2 = (n: number) => String(Math.round(n * 100) / 100), r4 = (n: number) => String(Math.round(n * 1e4) / 1e4)
const hash = (s: string) => { let h = 5381; for (let i = 0; i < s.length; i++) h = ((h * 33) ^ s.charCodeAt(i)) >>> 0; return h.toString(36) }
const STRIPS = 48

/**
 * SVG of `rows` (each the <tspan>s of one line) in a box of `w` x `h`. `size` is the font size in px
 * for text along an ellipse; between two curves the text fills the room it has.
 */
export function warpSvg(warp: TextWarp, rows: readonly string[], w: number, h: number, size: number): string {
  if (!rows.length || w < 1 || h < 1) return ''
  const e = ENVELOPES[warp.preset], id = `wt-${hash(JSON.stringify([warp, rows, r2(w), r2(h)]))}`
  if (!e) {
    // Along the ellipse of the box: over it, under it, or all around from the left.
    const x = w / 2, y = h / 2, half = (over: 0 | 1) => `M0 ${r2(y)}A${r2(x)} ${r2(y)} 0 0 ${over} ${r2(w)} ${r2(y)}`
    const d = warp.preset === 'textArchDown' ? half(0) : warp.preset === 'textArchUp' ? half(1) : `${half(1)}A${r2(x)} ${r2(y)} 0 0 1 0 ${r2(y)}`
    return `<defs><path id="${id}" d="${d}"/></defs>` + rows.map((r, i) => `<text xml:space="preserve" font-size="${r2(size)}" text-anchor="middle" dy="${r2(i * size * 1.2 * (warp.preset === 'textArchDown' ? -1 : 1))}"><textPath href="#${id}" startOffset="50%">${r}</textPath></text>`).join('')
  }
  const row = h / rows.length, text = rows.map((r, i) => `<text xml:space="preserve" x="0" y="${r2(i * row + row * 0.79)}" font-size="${r2(row * 0.96)}" textLength="${r2(w)}" lengthAdjust="spacingAndGlyphs">${r}</text>`).join('')
  const [top, bottom] = e.curves(warp.adj ?? e.adj), step = w / STRIPS
  let clips = '', out = ''
  for (let i = 0; i < STRIPS; i++) {
    const x0 = i / STRIPS, x1 = (i + 1) / STRIPS, xm = (x0 + x1) / 2, a = top(xm), k = Math.max(0.01, bottom(xm) - a)
    // Sheared along the middle between the two curves; the strips overlap a little, so that no seam shows.
    const slope = (((top(x1) + bottom(x1) - top(x0) - bottom(x0)) / 2) * h) / step
    clips += `<clipPath id="${id}-${i}"><rect x="${r2(i * step - 0.35)}" y="${r2(-h)}" width="${r2(step + 0.7)}" height="${r2(3 * h)}"/></clipPath>`
    out += `<g transform="matrix(1 ${r4(slope)} 0 ${r4(k)} 0 ${r4(a * h - slope * xm * w)})"><use href="#${id}" clip-path="url(#${id}-${i})"/></g>`
  }
  return `<defs><g id="${id}">${text}</g>${clips}</defs>${out}`
}
