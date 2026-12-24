/**
 * A shape as HTML text: SVG for its outline, a div for its text. One writer for the sheet on screen,
 * print and pictures. The result fills a box of `w` x `h` px at zoom 1 whose corner is the origin;
 * turning the box is up to the caller, mirroring happens here (text is never mirrored).
 */
import { chartColor } from '../charts/colors'
import { dashArray } from '../charts/shapes'
import type { SlicerStyle } from '../slicers/types'
import type { ThemeColors } from '../model/theme'
import type { ImageDef } from '../model/types'
import { effectFilter, reflectionCss, shadowCss, textShadowCss } from './effects'
import { outline, pathData, type FillShade, type Outline, type PathSegment } from './geometry'
import { patternPath } from './patterns'
import { canWarp, warpSvg } from './warp'
import type { ArrowHead, Box, ShapeDef, ShapeEffects, ShapeFill, ShapeLine, ShapeText, TextLook, TextPara, Turned } from './types'

export const PT = 96 / 72
export const DEFAULT_INSETS: [number, number, number, number] = [9.6, 4.8, 9.6, 4.8]
/** Points; what text without a size of its own has. */
export const TEXT_SIZE = 11

export interface ShapeContext {
  theme: ThemeColors
  /** Body font of the workbook's theme. */
  font: string
  /** Text of a cell a shape is linked to. */
  linked?: (ref: string) => string | undefined
  /** Mark runs with their place ("paragraph.run") for the editor. */
  editing?: boolean
  /** On screen: dark ink of shapes without a fill can be another one (`--shape-ink`), for a dark sheet behind them. */
  onSheet?: boolean
  /** Slicer and timeline styles of the file. */
  styles?: readonly SlicerStyle[]
}

/** The theme's text colour where the sheet is behind it, as for cells. */
const ink = (css: string, ctx: ShapeContext): string => (ctx.onSheet && (css === ctx.theme.dk1.toUpperCase() || css === '#000000') ? `var(--shape-ink,${css})` : css)
/** `ctx` for what stands on the shape's own fill, if it has one. */
export const contextOn = (s: Pick<ShapeDef, 'fill'>, ctx: ShapeContext): ShapeContext => (ctx.onSheet && s.fill && !s.fill.none ? { ...ctx, onSheet: false } : ctx)

export const esc = (s: string): string => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!)
const r2 = (n: number) => String(Math.round(n * 100) / 100)
export const cssFont = (f: string): string => `'${f.replace(/['"\\;{}<>&]/g, '')}'`
const hash = (s: string) => { let h = 5381; for (let i = 0; i < s.length; i++) h = ((h * 33) ^ s.charCodeAt(i)) >>> 0; return h.toString(36) }
const IMAGE = /^data:image\/[a-z+.-]+;base64,[a-z0-9+/=]*$/i

// ---------------------------------------------------------------------------
// fill and line
// ---------------------------------------------------------------------------

/** Paint for a fill, and the definition it needs. Equal fills have equal ids, so several may stand in one page. */
export function paintOf(f: ShapeFill | undefined, w: number, h: number, theme: ThemeColors): { paint: string; opacity?: number; def: string } {
  const none = { paint: 'none', def: '' }
  if (!f || f.none) return none
  const g = f.gradient, opacity = f.transparency ? 1 - f.transparency : undefined
  if (g?.stops.length) {
    const stops = [...g.stops].sort((a, b) => a.at - b.at).map((s) => `<stop offset="${r2(s.at * 100)}%" stop-color="${chartColor(s.color, theme)}"${s.transparency ? ` stop-opacity="${r2(1 - s.transparency)}"` : ''}/>`).join('')
    let shape: string
    if (g.path) {
      const [x, y] = g.center ?? [0.5, 0.5], cx = x * w, cy = y * h, r = Math.hypot(Math.max(cx, w - cx), Math.max(cy, h - cy))
      // Rectangular gradients are drawn as ellipses.
      shape = g.path === 'circle' ? `cx="${r2(cx)}" cy="${r2(cy)}" r="${r2(r)}"` : `r="1" cx="0" cy="0" gradientTransform="translate(${r2(cx)} ${r2(cy)}) scale(${r2(Math.max(cx, w - cx) * 1.1)} ${r2(Math.max(cy, h - cy) * 1.1)})"`
    } else {
      const a = ((g.angle ?? 0) * Math.PI) / 180, l = (Math.abs(w * Math.cos(a)) + Math.abs(h * Math.sin(a))) / 2, dx = Math.cos(a) * l, dy = Math.sin(a) * l
      shape = `x1="${r2(w / 2 - dx)}" y1="${r2(h / 2 - dy)}" x2="${r2(w / 2 + dx)}" y2="${r2(h / 2 + dy)}"`
    }
    const tag = g.path ? 'radialGradient' : 'linearGradient', id = `sg-${hash(shape + stops)}`
    return { paint: `url(#${id})`, opacity, def: `<${tag} id="${id}" gradientUnits="userSpaceOnUse" ${shape}>${stops}</${tag}>` }
  }
  if (f.pattern) {
    const front = chartColor(f.color ?? '#000000', theme), back = chartColor(f.pattern.back, theme), id = `sp-${hash(f.pattern.name + front + back)}`
    return { paint: `url(#${id})`, opacity, def: `<pattern id="${id}" width="8" height="8" patternUnits="userSpaceOnUse"><rect width="8" height="8" fill="${back}"/><path d="${patternPath(f.pattern.name)}" fill="${front}" shape-rendering="crispEdges"/></pattern>` }
  }
  if (f.picture) {
    if (!IMAGE.test(f.picture.src)) return none
    const id = `si-${hash(f.picture.src.slice(-400) + f.picture.src.length)}-${Math.round(w)}-${Math.round(h)}`
    return { paint: `url(#${id})`, opacity, def: `<pattern id="${id}" width="${r2(w)}" height="${r2(h)}" patternUnits="userSpaceOnUse"><image href="${f.picture.src}" width="${r2(w)}" height="${r2(h)}" preserveAspectRatio="none"/></pattern>` }
  }
  return f.color ? { paint: chartColor(f.color, theme), opacity, def: '' } : none
}

const SHADE: Partial<Record<FillShade, string>> = { lighten: '#fff" fill-opacity=".4', lightenLess: '#fff" fill-opacity=".2', darken: '#000" fill-opacity=".4', darkenLess: '#000" fill-opacity=".2' }
export const lineWidth = (l: ShapeLine): number => Math.max(0.5, (l.width ?? 0.75) * PT)

const LONG = { sm: 2, med: 3, lg: 5 }
/** Draws an arrowhead with its tip at (x, y), and says how much shorter the line must be. */
function arrow(a: ArrowHead, x: number, y: number, angle: number, width: number, paint: string): { svg: string; cut: number } {
  const unit = Math.max(width, 2 * PT), l = LONG[a.length ?? 'med'] * unit, w = LONG[a.width ?? 'med'] * unit
  const at = `transform="translate(${r2(x)} ${r2(y)}) rotate(${r2((angle * 180) / Math.PI)})"`
  if (a.type === 'oval') return { svg: `<ellipse rx="${r2(l / 2)}" ry="${r2(w / 2)}" fill="${paint}" stroke="none" ${at}/>`, cut: 0 }
  if (a.type === 'diamond') return { svg: `<path d="M${r2(l / 2)} 0L0 ${r2(w / 2)}L${r2(-l / 2)} 0L0 ${r2(-w / 2)}Z" fill="${paint}" stroke="none" ${at}/>`, cut: 0 }
  if (a.type === 'arrow') return { svg: `<path d="M${r2(-l)} ${r2(w / 2)}L${r2(-width / 2)} 0L${r2(-l)} ${r2(-w / 2)}" fill="none" stroke="${paint}" stroke-width="${r2(width)}" stroke-linecap="round" ${at}/>`, cut: width }
  if (a.type === 'stealth') return { svg: `<path d="M0 0L${r2(-l)} ${r2(w / 2)}L${r2(-l * 0.6)} 0L${r2(-l)} ${r2(-w / 2)}Z" fill="${paint}" stroke="none" ${at}/>`, cut: l * 0.6 }
  return { svg: `<path d="M0 0L${r2(-l)} ${r2(w / 2)}L${r2(-l)} ${r2(-w / 2)}Z" fill="${paint}" stroke="none" ${at}/>`, cut: l * 0.95 }
}
type End = { x: number; y: number }
/** The path with arrowheads at its ends and the line stopping behind them. */
function withArrows(segs: readonly PathSegment[], line: ShapeLine, width: number, paint: string): { segs: PathSegment[]; heads: string } {
  const out = segs.map((s) => ({ ...s })), n = out.length - 1
  let heads = ''
  if (n < 1 || out[n].op === 'Z' || out[0].op !== 'M') return { segs: out, heads }
  const start = { ...(out[0] as End) }, tail = out[n] as End & { x2?: number; y2?: number; x1?: number; y1?: number; cx?: number; cy?: number; sweep?: boolean }, before = out[n - 1] as End
  if (line.end) {
    let fx = tail.x2 ?? tail.x1 ?? before.x, fy = tail.y2 ?? tail.y1 ?? before.y
    if (tail.cx !== undefined) { const k = tail.sweep ? 1 : -1; fx = tail.x + (tail.y - tail.cy!) * k; fy = tail.y - (tail.x - tail.cx) * k }
    const a = Math.atan2(tail.y - fy, tail.x - fx), h = arrow(line.end, tail.x, tail.y, a, width, paint)
    heads += h.svg
    tail.x -= Math.cos(a) * h.cut; tail.y -= Math.sin(a) * h.cut
  }
  if (line.start) {
    const next = segs[1] as End & { x1?: number; y1?: number; cx?: number; cy?: number; sweep?: boolean }
    let tx = next.x1 ?? next.x, ty = next.y1 ?? next.y
    if (next.cx !== undefined) { const k = next.sweep ? 1 : -1; tx = start.x - (start.y - next.cy!) * k; ty = start.y + (start.x - next.cx) * k }
    const a = Math.atan2(start.y - ty, start.x - tx), h = arrow(line.start, start.x, start.y, a, width, paint), first = out[0] as End
    heads += h.svg
    first.x -= Math.cos(a) * h.cut; first.y -= Math.sin(a) * h.cut
  }
  return { segs: out, heads }
}

/** The outline of a shape, without the <svg>. */
export function outlineSvg(o: Outline, s: Pick<ShapeDef, 'fill' | 'line'> & Turned, w: number, h: number, theme: ThemeColors, ctx?: ShapeContext): string {
  const fill = paintOf(s.fill, w, h, theme), line = s.line && !s.line.none && s.line.color ? s.line : undefined
  const width = line ? lineWidth(line) : 0, colour = line ? chartColor(line.color!, theme) : 'none', stroke = ctx ? ink(colour, contextOn(s, ctx)) : colour
  const dash = line && dashArray(line.dash, width), cap = line?.cap === 'rnd' ? 'round' : line?.cap === 'sq' ? 'square' : undefined
  const pen = line ? ` fill="none" stroke="${stroke}" stroke-width="${r2(width)}" stroke-linejoin="${line.cap === 'rnd' ? 'round' : 'miter'}" stroke-miterlimit="8"${dash ? ` stroke-dasharray="${dash}"` : ''}${cap ? ` stroke-linecap="${cap}"` : ''}${line.transparency ? ` stroke-opacity="${r2(1 - line.transparency)}"` : ''}` : ''
  // All areas first: some shapes list the lines over them before.
  let body = ''
  for (const p of o.paths) {
    if (p.fill !== 'none' && fill.paint !== 'none') {
      const d = pathData(p.segs)
      body += `<path d="${d}" fill="${fill.paint}" fill-rule="evenodd"${fill.opacity !== undefined ? ` fill-opacity="${r2(fill.opacity)}"` : ''}/>`
      if (SHADE[p.fill]) body += `<path d="${d}" fill="${SHADE[p.fill]}"/>`
    }
  }
  for (const p of o.paths) {
    if (p.stroke && line) {
      const at = line.start || line.end ? withArrows(p.segs, line, width, stroke) : { segs: p.segs, heads: '' }
      body += `<path d="${pathData(at.segs)}"${pen}/>${at.heads && line.transparency ? `<g opacity="${r2(1 - line.transparency)}">${at.heads}</g>` : at.heads}`
    }
  }
  const flip = s.flipH || s.flipV ? ` transform="translate(${s.flipH ? r2(w) : 0} ${s.flipV ? r2(h) : 0}) scale(${s.flipH ? -1 : 1} ${s.flipV ? -1 : 1})"` : ''
  return (fill.def ? `<defs>${fill.def}</defs>` : '') + (flip ? `<g${flip}>${body}</g>` : body)
}
const svgTag = (w: number, h: number, inner: string, style = '') => `<svg width="${r2(w)}" height="${r2(h)}" style="position:absolute;left:0;top:0;overflow:visible${style}">${inner}</svg>`

// ---------------------------------------------------------------------------
// text
// ---------------------------------------------------------------------------

export function lookCss(l: TextLook, theme: ThemeColors, scale = 1, ctx?: ShapeContext): string {
  let css = ''
  if (l.font) css += `font-family:${cssFont(l.font)},'Segoe UI',sans-serif;`
  if (l.size !== undefined) css += `font-size:${r2(l.size * PT * scale * (l.raise ? 0.66 : 1))}px;`
  if (l.color) css += `color:${ctx ? ink(chartColor(l.color, theme), ctx) : chartColor(l.color, theme)};`
  if (l.noFill) css += 'color:transparent;'
  if (l.bold !== undefined) css += `font-weight:${l.bold ? 700 : 400};`
  if (l.italic !== undefined) css += `font-style:${l.italic ? 'italic' : 'normal'};`
  if (l.underline || l.strike) css += `text-decoration:${[l.underline && 'underline', l.strike && 'line-through'].filter(Boolean).join(' ')}${l.underline === 'double' ? ' double' : ''};`
  if (l.raise) css += `vertical-align:${l.raise === 'super' ? 'super' : 'sub'};`
  if (l.shadow || l.glow) css += textShadowCss(l.shadow, l.glow, theme, scale)
  if (l.outline) css += `-webkit-text-stroke:${r2(l.outline.width * PT)}px ${chartColor(l.outline.color, theme)};`
  return css
}
const ALIGN = { left: 'left', center: 'center', right: 'right', justify: 'justify' } as const

function paraHtml(p: TextPara, at: number, look: TextLook, scale: number, ctx: ShapeContext): string {
  let css = `margin:${r2((p.before ?? 0) * PT * scale)}px 0 ${r2((p.after ?? 0) * PT * scale)}px ${r2(p.indent ?? 0)}px;text-align:${ALIGN[p.align ?? 'left']};`
  if (p.first) css += `text-indent:${r2(p.first)}px;`
  if (p.line && p.line !== 1) css += `line-height:${r2(p.line * 1.2)};`
  const run = (text: string, l: TextLook, i: number) => (text === '\n' ? `<br${ctx.editing ? ` data-r="${at}.${i}"` : ''}>` : `<span${ctx.editing ? ` data-r="${at}.${i}"` : ''} style="${esc(lookCss(l, ctx.theme, scale, ctx))}">${esc(text)}</span>`)
  let inner = p.runs.map((r, i) => run(r.text, r, i)).join('')
  const empty = !p.runs.length || p.runs[p.runs.length - 1].text === '\n'
  if (empty) inner += `<span style="${esc(lookCss({ size: look.size, ...p.end }, ctx.theme, scale))}"><br></span>`
  if (p.bullet && !ctx.editing && !(empty && p.runs.length === 0)) inner = `<span style="${esc(lookCss({ ...p.runs[0] }, ctx.theme, scale, ctx))}display:inline-block;text-indent:0;min-width:${r2(Math.max(0, -(p.first ?? 0)))}px">${esc(p.bullet)}</span>` + inner
  return `<div style="${css}"${ctx.editing ? ` data-p="${at}"` : ''}>${inner}</div>`
}

/** Paragraphs a shape shows: its own text, or that of the cell it is linked to. */
export function shownText(s: Pick<ShapeDef, 'text' | 'textLink'>, ctx: ShapeContext): ShapeText | undefined {
  if (!s.textLink || ctx.editing) return s.text
  const cell = ctx.linked?.(s.textLink)
  if (cell === undefined) return s.text
  const p = s.text?.paras[0], own = p?.runs[0]
  return { ...s.text, paras: cell.split('\n').map((text) => ({ ...p, runs: text ? [{ ...own, text }] : [] })) }
}

/** The part of the box text goes in, for the unmirrored shape. */
export function textBoxOf(s: Pick<ShapeDef, 'geom'> & Turned, w: number, h: number): Box {
  const t = s.geom ? outline(s.geom, w, h).text : { l: 0, t: 0, r: w, b: h }
  const x = s.flipH ? w - t.r : t.l, y = s.flipV ? h - t.b : t.t
  return { x, y, w: Math.max(0, t.r - t.l), h: Math.max(0, t.b - t.t) }
}
/** HTML of the paragraphs, for a div with the style of `textStyle`. */
export function parasHtml(t: ShapeText, ctx: ShapeContext): string {
  const look = { size: TEXT_SIZE, ...t.look }
  return t.paras.map((p, i) => paraHtml(p, i, look, t.scale ?? 1, ctx)).join('')
}
/** Style of the box around a shape's text and of the block with its paragraphs. */
export function textStyle(s: Pick<ShapeDef, 'geom' | 'fill'> & Turned, t: ShapeText, w: number, h: number, ctx: ShapeContext): { box: string; block: string } {
  const b = textBoxOf(s, w, h), sideways = t.turn === 'left' || t.turn === 'right'
  const bw = sideways ? b.h : b.w, bh = sideways ? b.w : b.h
  const turn = (s.flipV ? 180 : 0) + (t.turn === 'right' ? 90 : t.turn === 'left' ? -90 : 0)
  const [l, top, r, bottom] = t.insets ?? DEFAULT_INSETS, look = { size: TEXT_SIZE, color: 'tx1', ...t.look }
  const pad = t.turn === 'right' ? [r, bottom, l, top] : t.turn === 'left' ? [l, top, r, bottom] : [top, r, bottom, l]
  return {
    box: `position:absolute;box-sizing:border-box;left:${r2(b.x + (b.w - bw) / 2)}px;top:${r2(b.y + (b.h - bh) / 2)}px;width:${r2(bw)}px;height:${r2(bh)}px;padding:${pad.map((p) => `${r2(p)}px`).join(' ')};display:flex;flex-direction:column;justify-content:${t.anchor === 'middle' ? 'center' : t.anchor === 'bottom' ? 'flex-end' : 'flex-start'};${t.center ? 'align-items:center;' : ''}${turn ? `transform:rotate(${turn}deg);` : ''}${t.clip ? 'overflow:hidden;' : ''}${t.turn === 'stacked' ? 'writing-mode:vertical-rl;text-orientation:upright;' : ''}`,
    block: `flex:none;${t.wrap === false ? 'white-space:pre;' : 'white-space:pre-wrap;overflow-wrap:break-word;'}${t.wrap === false && !t.center ? `align-self:${{ left: 'flex-start', center: 'center', right: 'flex-end', justify: 'flex-start' }[t.paras[0]?.align ?? 'left']};` : ''}line-height:1.2;letter-spacing:0;${lookCss({ font: ctx.font, ...look }, ctx.theme, t.scale ?? 1, contextOn(s, ctx))}`
  }
}
export function textHtml(s: ShapeDef, w: number, h: number, ctx: ShapeContext): string {
  const t = shownText(s, ctx)
  if (!t?.paras.some((p) => p.runs.length)) return ''
  if (canWarp(t.warp) && !ctx.editing) return warpedHtml(s, t, w, h, ctx)
  const style = textStyle(s, t, w, h, ctx)
  return `<div style="${esc(style.box)}"><div style="${esc(style.block)}">${parasHtml(t, contextOn(s, ctx))}</div></div>`
}

/** Text bent into a form. It fills the room inside the margins; a paragraph is a line. */
function warpedHtml(s: ShapeDef, t: ShapeText, w: number, h: number, ctx: ShapeContext): string {
  const b = textBoxOf(s, w, h), [l, top, r, bottom] = t.insets ?? DEFAULT_INSETS, base = { size: TEXT_SIZE, color: 'tx1', font: ctx.font, ...t.look }, on = contextOn(s, ctx)
  const span = (x: TextLook & { text: string }): string => {
    const v = { ...base, ...x }, shadow = textShadowCss(v.shadow, v.glow, ctx.theme, 1)
    return `<tspan fill="${v.noFill ? 'none' : ink(chartColor(v.color, ctx.theme), on)}" font-family="${esc(`${cssFont(v.font)},'Segoe UI',sans-serif`)}"${v.bold ? ' font-weight="700"' : ''}${v.italic ? ' font-style="italic"' : ''}${v.underline ? ' text-decoration="underline"' : ''}${v.outline ? ` stroke="${chartColor(v.outline.color, ctx.theme)}" stroke-width="${r2(v.outline.width * PT)}"` : ''}${shadow ? ` style="${shadow}"` : ''}>${esc(x.text)}</tspan>`
  }
  const rows = t.paras.flatMap((p) => { const out = ['']; for (const x of p.runs) if (x.text === '\n') out.push(''); else out[out.length - 1] += span(x); return out }).filter(Boolean)
  const bw = Math.max(1, b.w - l - r), bh = Math.max(1, b.h - top - bottom), size = Math.max(...t.paras.flatMap((p) => p.runs.map((x) => x.size ?? base.size))) * PT
  return `<div style="position:absolute;left:${r2(b.x + l)}px;top:${r2(b.y + top)}px;width:${r2(bw)}px;height:${r2(bh)}px"><svg width="${r2(bw)}" height="${r2(bh)}" style="display:block;overflow:visible">${warpSvg(t.warp!, rows, bw, bh, size)}</svg></div>`
}

// ---------------------------------------------------------------------------
// whole objects
// ---------------------------------------------------------------------------

/** Style that puts a box of `w` x `h` at its place. */
export const placeCss = (p: Box & { rot?: number }): string => `position:absolute;left:${r2(p.x)}px;top:${r2(p.y)}px;width:${r2(p.w)}px;height:${r2(p.h)}px;${p.rot ? `transform:rotate(${r2(p.rot)}deg);` : ''}`

/** A shape, line, or object that is only shown. Flips are those of its place on the sheet. */
export function shapeHtml(s: ShapeDef, w: number, h: number, ctx: ShapeContext, turned: Turned = s): string {
  if (s.kind === 'group') return ''
  if (s.kind === 'other') return otherHtml(s, w, h, ctx)
  const at = { ...s, flipH: turned.flipH, flipV: turned.flipV }
  const o = outline(s.geom ?? { preset: 'rect' }, w, h), shadow = shadowCss(s.shadow, ctx.theme), effect = effectFilter(s, w, h, ctx.theme), inner = outlineSvg(o, at, w, h, ctx.theme, ctx)
  const text = textHtml(at, w, h, ctx), bare = shadow && text && !(s.fill && !s.fill.none) && !(s.line && !s.line.none)
  // Without an area or a line it is the words that throw the shadow.
  const html = svgTag(w, h, effect ? `<defs>${effect.def}</defs><g filter="url(#${effect.id})">${inner}</g>` : inner, shadow ? `;filter:${shadow}` : '') + (bare ? `<div style="position:absolute;inset:0;filter:${shadow}">${text}</div>` : text)
  return s.reflection ? `<div class="mirrored" style="position:absolute;inset:0;${reflectionCss(s.reflection)}">${html}</div>` : html
}

function otherHtml(s: ShapeDef, w: number, h: number, ctx: ShapeContext): string {
  const o = s.other!
  if (o.parts?.length && o.space?.w && o.space.h) {
    const sx = w / o.space.w, sy = h / o.space.h
    return o.parts.map((p) => {
      const b = p.inGroup!, box = { x: b.x * sx, y: b.y * sy, w: b.w * sx, h: b.h * sy, rot: p.rot }
      return `<div style="${placeCss(box)}">${shapeHtml(p, box.w, box.h, ctx)}</div>`
    }).join('')
  }
  return `<div style="position:absolute;inset:0;box-sizing:border-box;border:1px dashed #A6A6A6;background:rgba(242,242,242,.85);color:#595959;font:12px/1.3 'Segoe UI',sans-serif;display:flex;align-items:center;justify-content:center;text-align:center;overflow:hidden;padding:2px">${esc(o.what)}</div>`
}

/** HTML of cells, `w` x `h` px large. */
export interface CellsPicture { html: string; w: number; h: number }
/** A picture with its crop, outline, line and shadow. `cells`: what a linked picture shows now, in place of its last picture. */
export function imageHtml(im: ImageDef, w: number, h: number, theme: ThemeColors, turned: Turned = im, cells?: CellsPicture): string {
  if (!cells && !IMAGE.test(im.src)) return ''
  const [l, t, r, b] = im.crop ?? [0, 0, 0, 0], kw = Math.max(0.001, 1 - l - r), kh = Math.max(0.001, 1 - t - b)
  const cut = im.geom && im.geom.preset !== 'rect' ? outline(im.geom, w, h) : undefined
  const clip = cut ? `clip-path:path(evenodd,'${pathData(cut.paths.filter((p) => p.fill !== 'none').flatMap((p) => p.segs))}');` : ''
  const flip = turned.flipH || turned.flipV ? `transform:scale(${turned.flipH ? -1 : 1},${turned.flipV ? -1 : 1});` : '', shadow = shadowCss(im.shadow, theme), effect = effectFilter(im, w, h, theme)
  const img = cells ? `<div style="position:absolute;left:0;top:0;width:${r2(cells.w)}px;height:${r2(cells.h)}px;background:#fff;transform-origin:0 0;transform:translate(${r2((-l / kw) * w)}px,${r2((-t / kh) * h)}px) scale(${(w / kw / (cells.w || 1)).toFixed(4)},${(h / kh / (cells.h || 1)).toFixed(4)})">${cells.html}</div>` : `<img alt="" draggable="false" src="${im.src}" style="position:absolute;max-width:none;left:${r2((-l / kw) * 100)}%;top:${r2((-t / kh) * 100)}%;width:${r2(100 / kw)}%;height:${r2(100 / kh)}%${im.transparency ? `;opacity:${r2(1 - im.transparency)}` : ''}">`
  const line = im.line && !im.line.none && im.line.color ? svgTag(w, h, outlineSvg(outline(im.geom ?? { preset: 'rect' }, w, h), { line: im.line }, w, h, theme)) : ''
  const filter = [effect && `url(#${effect.id})`, shadow].filter(Boolean).join(' '), whole = `<div style="position:absolute;inset:0;${flip}"><div style="position:absolute;inset:0;overflow:hidden;${clip}">${img}</div>${line}</div>`
  if (!filter && !im.reflection) return whole
  return `${effect ? `<svg width="0" height="0" style="position:absolute"><defs>${effect.def}</defs></svg>` : ''}<div style="position:absolute;inset:0;${filter ? `filter:${filter};` : ''}${reflectionCss(im.reflection)}">${whole}</div>`
}
