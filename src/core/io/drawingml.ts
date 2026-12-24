/** DrawingML pieces of chart parts: colours, fills, lines, text formats, both ways. */
import { chartForm } from '../charts/colors'
import type { ChartColor, DashStyle, FillFormat, Gradient, LineFormat, ShapeFormat, TextFormat } from '../charts/types'
import { escapeXml } from './ooxml'
import { child, children, findAll, local, type XNode } from './xmlTree'

export const EMU_PT = 12700

// ---------------------------------------------------------------------------
// writing
// ---------------------------------------------------------------------------

export function colorXml(c: ChartColor, transparency?: number): string {
  const [base, ...mods] = chartForm(c.trim()).split(/\s+/)
  let inner = mods.map((m) => { const [n, v] = m.split(':'); return `<a:${n} val="${v}"/>` }).join('')
  if (transparency) inner += `<a:alpha val="${Math.round((1 - transparency) * 100000)}"/>`
  const [tag, v] = /^#?[0-9a-f]{6}$/i.test(base) ? ['srgbClr', base.replace('#', '').toUpperCase()] : ['schemeClr', base]
  return inner ? `<a:${tag} val="${v}">${inner}</a:${tag}>` : `<a:${tag} val="${v}"/>`
}
export const solidXml = (c: ChartColor, transparency?: number): string => `<a:solidFill>${colorXml(c, transparency)}</a:solidFill>`

const pct = (v: number) => Math.round(v * 100000)
export function gradientXml(g: Gradient): string {
  const [x, y] = g.center ?? [0.5, 0.5], stops = [...g.stops].sort((a, b) => a.at - b.at).map((s) => `<a:gs pos="${pct(s.at)}">${colorXml(s.color, s.transparency)}</a:gs>`).join('')
  const way = g.path ? `<a:path path="${g.path}"><a:fillToRect l="${pct(x)}" t="${pct(y)}" r="${pct(1 - x)}" b="${pct(1 - y)}"/></a:path>` : `<a:lin ang="${Math.round((((g.angle ?? 0) % 360) + 360) % 360 * 60000)}" scaled="0"/>`
  return `<a:gradFill flip="none" rotWithShape="1"><a:gsLst>${stops}</a:gsLst>${way}</a:gradFill>`
}

/** Fill of a shape; `auto` null = no fill by default, undefined = say nothing. */
export function fillXml(f: FillFormat | undefined, auto: ChartColor | null | undefined): string {
  if (f?.none) return '<a:noFill/>'
  if (f?.gradient?.stops.length) return gradientXml(f.gradient)
  const c = f?.color ?? auto
  return c ? solidXml(c, f?.transparency) : c === null ? '<a:noFill/>' : ''
}
export function lnXml(l: LineFormat | undefined, auto: ChartColor | null | undefined, width = 0.75, round = false): string {
  const g = l?.gradient?.stops.length ? gradientXml(l.gradient) : ''
  if (l?.none || (l?.color === undefined && auto === null && !g)) return '<a:ln><a:noFill/></a:ln>'
  const c = l?.color ?? auto
  if (!c && !g && l?.width === undefined && !l?.dash) return ''
  return `<a:ln w="${Math.round((l?.width ?? width) * EMU_PT)}"${round ? ' cap="rnd"' : ''}>${g || (c ? solidXml(c, l?.transparency) : '')}${l?.dash ? `<a:prstDash val="${l.dash}"/>` : ''}${round ? '<a:round/>' : ''}</a:ln>`
}
export function spPrXml(f: ShapeFormat | undefined, fill: ChartColor | null | undefined, line: ChartColor | null | undefined, width?: number, tag = 'c:spPr'): string {
  const inner = fillXml(f?.fill, fill) + lnXml(f?.line, line, width)
  return inner ? `<${tag}>${inner}</${tag}>` : ''
}

/** Attributes and contents of a:defRPr / a:rPr. */
function runXml(tag: string, t: TextFormat | undefined, size: number, color: ChartColor | undefined, lang = false): string {
  const attrs = `${lang ? ' lang="en-US"' : ''} sz="${Math.round((t?.size ?? size) * 100)}" b="${t?.bold ? 1 : 0}"${t?.italic ? ' i="1"' : ''}`
  const c = t?.color ?? color, font = t?.font ? `<a:latin typeface="${escapeXml(t.font)}"/><a:cs typeface="${escapeXml(t.font)}"/>` : ''
  return c || font ? `<a:${tag}${attrs}>${c ? solidXml(c) : ''}${font}</a:${tag}>` : `<a:${tag}${attrs}/>`
}
const bodyPr = (rotation: number | undefined) => (rotation === undefined ? '<a:bodyPr/>' : `<a:bodyPr rot="${Math.round(rotation * 60000)}" vert="horz"/>`)
export const txPrXml = (t: TextFormat | undefined, size: number, color: ChartColor | undefined, rotation?: number, tag = 'c:txPr'): string =>
  `<${tag}>${bodyPr(rotation)}<a:lstStyle/><a:p><a:pPr>${runXml('defRPr', t, size, color)}</a:pPr><a:endParaRPr lang="en-US"/></a:p></${tag}>`
export function richXml(text: string, t: TextFormat | undefined, size: number, color: ChartColor | undefined, rotation?: number): string {
  const paras = text.split('\n').map((line) => `<a:p><a:pPr>${runXml('defRPr', t, size, color)}</a:pPr>${line ? `<a:r>${runXml('rPr', t, size, color, true)}<a:t>${escapeXml(line)}</a:t></a:r>` : '<a:endParaRPr lang="en-US"/>'}</a:p>`).join('')
  return `<c:rich>${bodyPr(rotation)}<a:lstStyle/>${paras}</c:rich>`
}

// ---------------------------------------------------------------------------
// reading
// ---------------------------------------------------------------------------

const PRESET: Record<string, string> = { black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#008000', blue: '#0000FF', yellow: '#FFFF00', gray: '#808080', grey: '#808080', orange: '#FFA500', purple: '#800080' }
const SCHEME = new Set(['tx1', 'tx2', 'bg1', 'bg2', 'dk1', 'dk2', 'lt1', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'])
/** The theme colours a chart's own colour map gives other names (Excel writes both). */
const SAME: Record<string, string> = { lt1: 'bg1', dk1: 'tx1', lt2: 'bg2', dk2: 'tx2' }
const MODS = new Set(['lumMod', 'lumOff', 'satMod', 'satOff', 'shade', 'tint'])

/** The colour in a fill (or any element holding one), with its transparency. `ph` stands in for the placeholder colour of a theme's formats. */
export function colorOf(holder: XNode | undefined, ph?: ChartColor): { color: ChartColor; transparency?: number } | null {
  const c = holder?.children.find((k) => /Clr$/.test(local(k.name)))
  if (!c) return null
  const kind = local(c.name), v = c.attrs.val ?? ''
  let base: string | undefined
  if (kind === 'srgbClr' && /^[0-9a-f]{6}$/i.test(v)) base = '#' + v.toUpperCase()
  else if (kind === 'schemeClr' && SCHEME.has(v)) base = SAME[v] ?? v
  else if (kind === 'schemeClr' && v === 'phClr') base = ph
  else if (kind === 'sysClr') base = '#' + (c.attrs.lastClr ?? (v === 'window' ? 'FFFFFF' : '000000')).toUpperCase()
  else if (kind === 'prstClr') base = PRESET[v]
  else if (kind === 'scrgbClr') base = '#' + ['r', 'g', 'b'].map((k) => Math.max(0, Math.min(255, Math.round((parseFloat(c.attrs[k] ?? '0') / (c.attrs[k]?.endsWith('%') ? 100 : 100000)) * 255))).toString(16).padStart(2, '0')).join('').toUpperCase()
  if (!base) return null
  let transparency: number | undefined
  for (const m of c.children) {
    const name = local(m.name)
    if (MODS.has(name)) base += ` ${name}:${m.attrs.val}`
    else if (name === 'alpha') { const t = 1 - Number(m.attrs.val) / 100000; if (t > 0) transparency = Math.round(t * 1000) / 1000 }
  }
  return { color: base, ...(transparency ? { transparency } : {}) }
}

const share = (v: string | undefined) => (v?.endsWith('%') ? Number(v.slice(0, -1)) / 100 : (Number(v) || 0) / 100000)
/** A gradient; `color` is its first one. */
export function readGradient(k: XNode, paint: (holder: XNode) => { color: ChartColor; transparency?: number } | null | undefined = colorOf): { color: ChartColor; gradient: Gradient } | undefined {
  const stops = children(child(k, 'gsLst'), 'gs').flatMap((g) => { const c = paint(g); return c ? [{ at: share(g.attrs.pos), ...c }] : [] })
  if (!stops.length) return undefined
  const lin = child(k, 'lin'), way = child(k, 'path'), color = stops[0].color
  if (!way) return { color, gradient: { stops, ...(lin ? { angle: (Number(lin.attrs.ang) || 0) / 60000 } : {}) } }
  const r = child(way, 'fillToRect')?.attrs ?? {}, l = share(r.l), t = share(r.t)
  return { color, gradient: { stops, path: (['circle', 'rect', 'shape'] as const).find((p) => p === way.attrs.path) ?? 'circle', center: [(l + 1 - share(r.r)) / 2, (t + 1 - share(r.b)) / 2] } }
}
/** Fill of a shape's properties; patterns are taken by their foreground. */
export function readFill(spPr: XNode | undefined): FillFormat | undefined {
  for (const k of spPr?.children ?? []) {
    const name = local(k.name)
    if (name === 'noFill') return { none: true }
    if (name === 'solidFill') return colorOf(k) ?? undefined
    if (name === 'gradFill') return readGradient(k)
    if (name === 'pattFill') return colorOf(child(k, 'fgClr')) ?? undefined
  }
  return undefined
}
export const DASHES = new Set<string>(['solid', 'sysDot', 'sysDash', 'dash', 'dashDot', 'lgDash', 'lgDashDot', 'lgDashDotDot'])
export function readLine(spPr: XNode | undefined): LineFormat | undefined {
  const ln = child(spPr, 'ln')
  if (!ln) return undefined
  const fill = readFill(ln)
  if (fill?.none) return { none: true }
  const out: LineFormat = { ...fill }
  const w = Number(ln.attrs.w)
  if (ln.attrs.w && Number.isFinite(w)) out.width = Math.round((w / EMU_PT) * 100) / 100
  let dash = child(ln, 'prstDash')?.attrs.val
  if (dash === 'sysDashDot') dash = 'dashDot'
  if (dash === 'sysDashDotDot') dash = 'lgDashDotDot'
  if (dash && dash !== 'solid' && DASHES.has(dash)) out.dash = dash as DashStyle
  return out
}
/** Drop what equals the automatic format; undefined when nothing is left. */
export function lessAuto(l: LineFormat | undefined, color: ChartColor | null | undefined, width?: number, dash?: DashStyle): LineFormat | undefined {
  if (!l) return undefined
  if (l.none) return color === null ? undefined : l
  const out = { ...l }
  if (out.color !== undefined && out.color === color && !out.transparency) delete out.color
  if (out.width !== undefined && width !== undefined && Math.abs(out.width - width) < 0.01) delete out.width
  if (dash && out.dash === dash) delete out.dash
  return Object.keys(out).length ? out : undefined
}
export function lessAutoFill(f: FillFormat | undefined, color: ChartColor | null | undefined): FillFormat | undefined {
  if (!f) return undefined
  if (f.none) return color === null ? undefined : f
  return f.color === color && !f.transparency && !f.gradient ? undefined : f
}
export function shapeOf(fill: FillFormat | undefined, line: LineFormat | undefined): ShapeFormat | undefined {
  return fill || line ? { ...(fill ? { fill } : {}), ...(line ? { line } : {}) } : undefined
}

/** First run format of a txPr or rich text, without what is automatic. */
export function readText(tx: XNode | undefined, size: number, color?: ChartColor | null): TextFormat | undefined {
  if (!tx) return undefined
  const def = findAll(tx, 'defRPr')[0], run = findAll(tx, 'rPr')[0]
  const get = (name: string) => run?.attrs[name] ?? def?.attrs[name]
  const out: TextFormat = {}
  const sz = Number(get('sz')) / 100
  if (sz > 0 && Math.abs(sz - size) > 0.01) out.size = sz
  if (get('b') === '1' || get('b') === 'true') out.bold = true
  if (get('i') === '1' || get('i') === 'true') out.italic = true
  const c = (child(run, 'solidFill') && colorOf(child(run, 'solidFill'))) || colorOf(child(def, 'solidFill'))
  if (c && c.color !== color) out.color = c.color
  const font = (child(run, 'latin') ?? child(def, 'latin'))?.attrs.typeface
  if (font && !font.startsWith('+')) out.font = font
  return Object.keys(out).length ? out : undefined
}
export function readRotation(tx: XNode | undefined): number | undefined {
  const rot = child(tx, 'bodyPr')?.attrs.rot
  if (rot === undefined) return undefined
  const d = Number(rot) / 60000
  // -1000 degrees is Excel's way to write "automatic".
  return Number.isFinite(d) && Math.abs(d) <= 90 ? d : undefined
}
/** All text of a rich text, paragraphs as lines. */
export function plainText(rich: XNode | undefined): string {
  if (!rich) return ''
  const paras = findAll(rich, 'p')
  return paras.length ? paras.map((p) => p.children.map((k) => (local(k.name) === 'br' ? '\n' : findAll(k, 't').map((t) => t.text).join(''))).join('')).join('\n') : findAll(rich, 't').map((t) => t.text).join('')
}
