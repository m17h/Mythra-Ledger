/** Glow, soft edges, inner shadows and reflections of shapes and pictures, as SVG filters and CSS. Pure. */
import { chartColor } from '../charts/colors'
import type { ThemeColors } from '../model/theme'
import type { ShapeEffects, ShapeGlow, ShapeReflection, ShapeShadow } from './types'

const PT = 96 / 72
const r2 = (n: number) => String(Math.round(n * 100) / 100)
const hash = (s: string) => { let h = 5381; for (let i = 0; i < s.length; i++) h = ((h * 33) ^ s.charCodeAt(i)) >>> 0; return h.toString(36) }
export const rgba = (hex: string, a: number): string => { const n = parseInt(hex.slice(1), 16); return `rgba(${n >> 16},${(n >> 8) & 255},${n & 255},${r2(a)})` }
const shift = (s: ShapeShadow) => { const a = ((s.angle ?? 0) * Math.PI) / 180, d = (s.distance ?? 0) * PT; return { x: Math.cos(a) * d, y: Math.sin(a) * d, blur: ((s.blur ?? 0) * PT) / 2 } }

/** CSS filter for an outer shadow. */
export function shadowCss(s: ShapeShadow | undefined, theme: ThemeColors): string {
  if (!s || s.inner) return ''
  const { x, y, blur } = shift(s)
  return `drop-shadow(${r2(x)}px ${r2(y)}px ${r2(blur)}px ${rgba(chartColor(s.color, theme), 1 - (s.transparency ?? 0))})`
}

/** The filter for what CSS has no word for, or null. Equal ones have equal ids, so several may stand in one page. */
export function effectFilter(e: ShapeEffects, w: number, h: number, theme: ThemeColors): { id: string; def: string } | null {
  const inner = e.shadow?.inner ? e.shadow : undefined, glow = e.glow && e.glow.size > 0 ? e.glow : undefined, soft = e.softEdge && e.softEdge > 0 ? e.softEdge * PT : 0
  if (!inner && !glow && !soft) return null
  const flood = (c: string, t: number | undefined, to: string) => `<feFlood flood-color="${chartColor(c, theme)}" flood-opacity="${r2(1 - (t ?? 0))}" result="${to}"/>`
  let f = '', now = 'SourceGraphic', alpha = 'SourceAlpha'
  if (inner) {
    const { x, y, blur } = shift(inner)
    f += `${flood(inner.color, inner.transparency, 'c')}<feOffset in="SourceAlpha" dx="${r2(x)}" dy="${r2(y)}"/><feGaussianBlur stdDeviation="${r2(blur)}" result="b"/><feComposite in="c" in2="b" operator="out"/><feComposite in2="SourceAlpha" operator="in" result="i"/><feMerge result="s"><feMergeNode in="SourceGraphic"/><feMergeNode in="i"/></feMerge>`
    now = 's'
  }
  if (soft) {
    // The edge fades inwards: gone at the outline, whole again a radius further in.
    f += `<feMorphology in="SourceAlpha" operator="erode" radius="${r2(soft / 2)}"/><feGaussianBlur stdDeviation="${r2(soft / 4)}" result="e"/><feComposite in="${now}" in2="e" operator="in" result="o"/>`
    now = 'o'; alpha = 'e'
  }
  if (glow) {
    const r = glow.size * PT
    f += `${flood(glow.color, glow.transparency, 'g')}<feMorphology in="${alpha}" operator="dilate" radius="${r2(r / 2)}"/><feGaussianBlur stdDeviation="${r2(r / 4)}" result="d"/><feComposite in="g" in2="d" operator="in" result="l"/><feMerge><feMergeNode in="l"/><feMergeNode in="${now}"/></feMerge>`
  }
  const room = Math.ceil((glow ? glow.size * PT * 1.5 : 0) + 30), box = `x="${-room}" y="${-room}" width="${r2(w + 2 * room)}" height="${r2(h + 2 * room)}"`, id = `fx-${hash(box + f)}`
  return { id, def: `<filter id="${id}" filterUnits="userSpaceOnUse" ${box} color-interpolation-filters="sRGB">${f}</filter>` }
}

/** The mirror image below, for the box around everything of the object. */
export function reflectionCss(r: ShapeReflection | undefined): string {
  if (!r) return ''
  const until = r2((1 - Math.max(0, Math.min(1, r.size ?? 1))) * 100)
  return `-webkit-box-reflect:below ${r2((r.distance ?? 0) * PT)}px linear-gradient(transparent ${until}%,rgba(0,0,0,${r2(1 - (r.transparency ?? 0))}));`
}

/** Shadow and glow of letters. */
export function textShadowCss(shadow: ShapeShadow | undefined, glow: ShapeGlow | undefined, theme: ThemeColors, scale: number): string {
  const list: string[] = []
  if (glow && glow.size > 0) { const c = rgba(chartColor(glow.color, theme), 1 - (glow.transparency ?? 0)), r = glow.size * PT * scale; list.push(`0 0 ${r2(r / 2)}px ${c}`, `0 0 ${r2(r)}px ${c}`) }
  if (shadow && !shadow.inner) { const s = shift(shadow); list.push(`${r2(s.x * scale)}px ${r2(s.y * scale)}px ${r2(s.blur * scale)}px ${rgba(chartColor(shadow.color, theme), 1 - (shadow.transparency ?? 0))}`) }
  return list.length ? `text-shadow:${list.join(',')};` : ''
}

// ----- choices of the ribbon and the Format pane

export const GLOWS = [5, 8, 11, 18] as const
export const SOFT_EDGES = [1, 2.5, 5, 10, 25, 50] as const
export const REFLECTIONS: [string, ShapeReflection][] = [
  ['Tight: Touching', { transparency: 0.5, size: 0.35, blur: 0.5 }], ['Half: Touching', { transparency: 0.5, size: 0.55, blur: 0.5 }], ['Full: Touching', { transparency: 0.5, size: 0.9, blur: 0.5 }],
  ['Tight: 4 Point Offset', { transparency: 0.5, size: 0.385, blur: 0.5, distance: 4 }], ['Half: 4 Point Offset', { transparency: 0.5, size: 0.555, blur: 0.5, distance: 4 }], ['Full: 4 Point Offset', { transparency: 0.5, size: 0.9, blur: 0.5, distance: 4 }]
]
