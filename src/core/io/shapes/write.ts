/**
 * Drawing objects as DrawingML. `objectXml` makes the element of a shape, line, picture or group from
 * the model; `mergeObject` puts what changed since import into the element the file had, so effects,
 * 3-D formats, extensions and ids the model does not know stay (the rule of preserve/xml.ts merge3).
 * Relationships are written as what they stand for ("pic:<key>", "link:<target>"); the package writer
 * turns them into ids.
 */
import { dashArray } from '../../charts/shapes'
import type { ImageDef } from '../../model/types'
import type { ArrowHead, Box, ObjectAnchor, ObjectProps, ShapeDef, ShapeEffects, ShapeFill, ShapeLine, ShapeText, TextLook, TextPara, TextRun, Turned } from '../../shapes/types'
import { DEFAULT_INSETS, TEXT_SIZE } from '../../shapes/render'
import { colorXml, EMU_PT, solidXml } from '../drawingml'
import { escapeXml } from '../ooxml'
import { encodeXString } from '../strings'
import { clone, elementsOf, kid, kidsNamed, local, merge3, parseEl, serialize, setAttr, walk, type El } from '../preserve/xml'
import { geomXml } from './geom'

const PX = 9525
const emu = (v: number) => Math.round(v * PX)
const pts = (v: number) => Math.round(v * EMU_PT)
const pct = (v: number) => Math.round(v * 100000)
const at = (name: string, v: string | number | undefined | false) => (v === undefined || v === false || v === '' ? '' : ` ${name}="${typeof v === 'number' ? v : escapeXml(v)}"`)

export interface WriteOptions {
  /** cNvPr id of this object, and of the shapes a connector is glued to. */
  id: number
  fileId?: (id: string) => number | undefined
  /** Origin of the coordinates of the group it is in, px. */
  base?: { x: number; y: number }
  /** Unturned box on the sheet of an object that is in no group, px; not for merging. */
  box?: Box
  /** Written into the text of a linked shape until Excel reads the cell. */
  linked?: string
  /** Key of a picture's own bitmap, or of a picture used as a fill. */
  picture?: (src: string) => string | undefined
  /** Slicers and timelines: which one of the file it shows. */
  slicer?: { list: 'pivot' | 'table' | 'timeline'; name: string }
  /** Own style element: colours of text and lines need not be repeated on every run. */
  fresh?: boolean
}

// ---------------------------------------------------------------------------
// formats
// ---------------------------------------------------------------------------

function fillXml(f: ShapeFill | undefined, o: WriteOptions): string {
  if (!f || f.none) return '<a:noFill/>'
  const g = f.gradient
  if (g?.stops.length) {
    const [x, y] = g.center ?? [0.5, 0.5], stops = [...g.stops].sort((a, b) => a.at - b.at).map((s) => `<a:gs pos="${pct(s.at)}">${colorXml(s.color, s.transparency)}</a:gs>`).join('')
    const way = g.path ? `<a:path path="${g.path}"><a:fillToRect l="${pct(x)}" t="${pct(y)}" r="${pct(1 - x)}" b="${pct(1 - y)}"/></a:path>` : `<a:lin ang="${Math.round((((g.angle ?? 0) % 360) + 360) % 360 * 60000)}" scaled="0"/>`
    return `<a:gradFill flip="none" rotWithShape="1"><a:gsLst>${stops}</a:gsLst>${way}</a:gradFill>`
  }
  if (f.pattern) return `<a:pattFill prst="${escapeXml(f.pattern.name)}"><a:fgClr>${colorXml(f.color ?? '#000000')}</a:fgClr><a:bgClr>${colorXml(f.pattern.back)}</a:bgClr></a:pattFill>`
  const key = f.picture && o.picture?.(f.picture.src)
  if (f.picture && key !== undefined) return `<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="pic:${key}">${f.transparency ? `<a:alphaModFix amt="${pct(1 - f.transparency)}"/>` : ''}</a:blip><a:srcRect/>${f.picture.tile ? '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>' : '<a:stretch><a:fillRect/></a:stretch>'}</a:blipFill>`
  return f.color ? solidXml(f.color, f.transparency) : '<a:noFill/>'
}
const headXml = (tag: string, h: ArrowHead | undefined) => (h ? `<a:${tag} type="${h.type}"${at('w', h.width)}${at('len', h.length)}/>` : '')
function lineXml(l: ShapeLine | undefined): string {
  if (!l || l.none || !l.color) return '<a:ln><a:noFill/></a:ln>'
  return `<a:ln w="${pts(l.width ?? 0.75)}"${at('cap', l.cap)}>${solidXml(l.color, l.transparency)}${l.dash && dashArray(l.dash, 1) ? `<a:prstDash val="${l.dash}"/>` : ''}${headXml('headEnd', l.start)}${headXml('tailEnd', l.end)}</a:ln>`
}
function effectsXml({ shadow: s, glow, softEdge, reflection: r }: ShapeEffects): string {
  if (!s && !glow && !softEdge && !r) return '<a:effectLst/>'
  const tag = s?.inner ? 'innerShdw' : 'outerShdw'
  return `<a:effectLst>${glow ? `<a:glow rad="${pts(glow.size)}">${colorXml(glow.color, glow.transparency)}</a:glow>` : ''}${s ? shadowXml(s, tag) : ''}` +
    `${r ? `<a:reflection blurRad="${pts(r.blur ?? 0)}" stA="${pct(1 - (r.transparency ?? 0))}" endPos="${pct(r.size ?? 1)}" dist="${pts(r.distance ?? 0)}" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>` : ''}${softEdge ? `<a:softEdge rad="${pts(softEdge)}"/>` : ''}</a:effectLst>`
}
function shadowXml(s: NonNullable<ShapeEffects['shadow']>, tag: string): string {
  return `<a:${tag} blurRad="${pts(s.blur ?? 0)}" dist="${pts(s.distance ?? 0)}" dir="${Math.round((s.angle ?? 0) * 60000)}"${s.inner ? '' : ' algn="tl" rotWithShape="0"'}>${colorXml(s.color, s.transparency)}</a:${tag}>`
}

// ---------------------------------------------------------------------------
// text
// ---------------------------------------------------------------------------

function lookXml(tag: string, l: TextLook, base: TextLook, fresh = false): string {
  const v = { ...base, ...l }
  if (fresh && l.color === undefined) delete v.color
  const attrs = ` lang="en-US" sz="${Math.round((v.size ?? TEXT_SIZE) * 100)}"${v.bold === undefined ? '' : ` b="${v.bold ? 1 : 0}"`}${v.italic === undefined ? '' : ` i="${v.italic ? 1 : 0}"`}${v.underline ? ` u="${v.underline === 'double' ? 'dbl' : 'sng'}"` : ''}${v.strike ? ' strike="sngStrike"' : ''}${v.raise ? ` baseline="${v.raise === 'super' ? 30000 : -25000}"` : ''}`
  const font = v.font ? `<a:latin typeface="${escapeXml(v.font)}"/><a:cs typeface="${escapeXml(v.font)}"/>` : ''
  const inner = `${v.outline ? `<a:ln w="${pts(v.outline.width)}">${solidXml(v.outline.color)}</a:ln>` : ''}${v.noFill ? '<a:noFill/>' : v.color ? solidXml(v.color) : ''}${v.shadow || v.glow ? effectsXml({ shadow: v.shadow, glow: v.glow }) : ''}${font}`
  return inner ? `<a:${tag}${attrs}>${inner}</a:${tag}>` : `<a:${tag}${attrs}/>`
}
const ALGN = { left: 'l', center: 'ctr', right: 'r', justify: 'just' } as const
function bulletXml(b: string | undefined): string {
  if (b === undefined) return ''
  const m = /^(\()?(?:\d+|([a-z]+)|([A-Z]+))([.)])$/.exec(b)
  if (!m) return `<a:buFont typeface="Arial"/><a:buChar char="${escapeXml(b)}"/>`
  return `<a:buFont typeface="+mj-lt"/><a:buAutoNum type="${m[2] ? 'alphaLc' : m[3] ? 'alphaUc' : 'arabic'}${m[1] ? 'ParenBoth' : m[4] === ')' ? 'ParenR' : 'Period'}"/>`
}
function runXml(r: TextRun, base: TextLook, fresh: boolean): string {
  if (r.text === '\n') return `<a:br>${lookXml('rPr', r, base, fresh)}</a:br>`
  return `<a:r>${lookXml('rPr', r, base, fresh)}<a:t>${escapeXml(r.text)}</a:t></a:r>`
}
function paraXml(p: TextPara, base: TextLook, fresh: boolean): string {
  const attrs = `${p.indent ? ` marL="${emu(p.indent)}"` : ''}${p.first ? ` indent="${emu(p.first)}"` : ''}${p.align ? ` algn="${ALGN[p.align]}"` : ''}`
  const inner = `${p.line ? `<a:lnSpc><a:spcPct val="${pct(p.line)}"/></a:lnSpc>` : ''}${p.before ? `<a:spcBef><a:spcPts val="${Math.round(p.before * 100)}"/></a:spcBef>` : ''}${p.after ? `<a:spcAft><a:spcPts val="${Math.round(p.after * 100)}"/></a:spcAft>` : ''}${bulletXml(p.bullet)}`
  return `<a:p>${attrs || inner ? `<a:pPr${attrs}>${inner}</a:pPr>` : ''}${p.runs.map((r) => runXml(r, base, fresh)).join('')}${p.runs.length ? '' : lookXml('endParaRPr', p.end ?? {}, base, fresh)}</a:p>`
}
function textXml(t: ShapeText | undefined, o: WriteOptions): string {
  const look = t?.look ?? {}, [l, top, r, b] = t?.insets ?? DEFAULT_INSETS
  const insets = t?.insets ? ` lIns="${emu(l)}" tIns="${emu(top)}" rIns="${emu(r)}" bIns="${emu(b)}"` : ''
  const vert = t?.turn === 'right' ? ' vert="vert"' : t?.turn === 'left' ? ' vert="vert270"' : t?.turn === 'stacked' ? ' vert="wordArtVert"' : ''
  const fit = t?.fit === 'shape' ? '<a:spAutoFit/>' : t?.fit === 'text' ? `<a:normAutofit${t.scale ? ` fontScale="${pct(t.scale)}"` : ''}/>` : ''
  const body = `<a:bodyPr${t?.clip ? ' vertOverflow="clip" horzOverflow="clip"' : ''}${vert} wrap="${t?.wrap === false ? 'none' : 'square'}"${insets} rtlCol="0" anchor="${t?.anchor === 'middle' ? 'ctr' : t?.anchor === 'bottom' ? 'b' : 't'}"${t?.center ? ' anchorCtr="1"' : ''}`
  let paras = (t?.paras.length ? t.paras : [{ runs: [] }]).map((p) => paraXml(p, look, !!o.fresh)).join('')
  if (o.linked !== undefined) {
    const p = t?.paras[0], run = p?.runs[0] ?? {}
    paras = `<a:p>${p?.align ? `<a:pPr algn="${ALGN[p.align]}"/>` : ''}<a:fld id="{B7D8A1C5-2F0E-4A54-9C35-0D3C1F6E2A01}" type="TxLink">${lookXml('rPr', run, look, !!o.fresh)}<a:pPr/><a:t>${escapeXml(o.linked || ' ')}</a:t></a:fld></a:p>`
  }
  const warp = t?.warp ? `<a:prstTxWarp prst="${escapeXml(t.warp.preset)}"><a:avLst>${t.warp.adj !== undefined ? `<a:gd name="${/Wave/.test(t.warp.preset) ? 'adj1' : 'adj'}" fmla="val ${pct(t.warp.adj)}"/>` : ''}</a:avLst></a:prstTxWarp>` : ''
  return `<xdr:txBody>${body}${fit || warp ? `>${warp}${fit}</a:bodyPr>` : '/>'}<a:lstStyle/>${paras}</xdr:txBody>`
}

// ---------------------------------------------------------------------------
// elements
// ---------------------------------------------------------------------------

function namePart(o: ObjectProps, id: number, name: string): string {
  const attrs = `id="${id}"${at('name', o.name ?? name)}${at('descr', o.alt)}${at('title', o.altTitle)}${o.hidden ? ' hidden="1"' : ''}`
  return o.link ? `<xdr:cNvPr ${attrs}><a:hlinkClick r:id="${escapeXml(`link:${o.link.target}`)}"${at('tooltip', o.link.tooltip)}/></xdr:cNvPr>` : `<xdr:cNvPr ${attrs}/>`
}
function xfrmXml(o: ObjectProps & Turned, w: WriteOptions, tag = 'a:xfrm', more = ''): string {
  const b = o.inGroup ? { ...o.inGroup, x: o.inGroup.x + (w.base?.x ?? 0), y: o.inGroup.y + (w.base?.y ?? 0) } : w.box ?? { x: 0, y: 0, w: 0, h: 0 }
  return `<${tag}${o.rot ? ` rot="${Math.round(o.rot * 60000)}"` : ''}${o.flipH ? ' flipH="1"' : ''}${o.flipV ? ' flipV="1"' : ''}><a:off x="${emu(b.x)}" y="${emu(b.y)}"/><a:ext cx="${emu(b.w)}" cy="${emu(b.h)}"/>${more}</${tag}>`
}
const styleXml = (color: string | undefined, line: boolean) => `<xdr:style><a:lnRef idx="${line ? 1 : 0}"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor">${colorXml(color ?? 'tx1')}</a:fontRef></xdr:style>`

/** Each kind for the programs that know it; the others show a box that says what is missing. */
const SLICERS = {
  pivot: { ns: 'a14="http://schemas.microsoft.com/office/drawing/2010/main"', uri: 'http://schemas.microsoft.com/office/drawing/2010/slicer', tag: 'sle:slicer', text: 'This shape represents a slicer. Slicers are supported in Excel 2010 or later.' },
  table: { ns: 'sle15="http://schemas.microsoft.com/office/drawing/2012/slicer"', uri: 'http://schemas.microsoft.com/office/drawing/2010/slicer', tag: 'sle:slicer', text: 'This shape represents a table slicer. Table slicers are supported in Excel 2013 or later.' },
  timeline: { ns: 'tsle="http://schemas.microsoft.com/office/drawing/2012/timeslicer"', uri: 'http://schemas.microsoft.com/office/drawing/2012/timeslicer', tag: 'tsle:timeslicer', text: 'Timeline: Works in Excel 2013 or higher. Do not move or resize.' }
}
function slicerXml(o: ShapeDef, w: WriteOptions, name: string): string {
  const { ns, uri, tag, text } = SLICERS[w.slicer!.list], prefix = tag.slice(0, tag.indexOf(':'))
  return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:${ns} Requires="${ns.slice(0, ns.indexOf('='))}">` +
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${namePart(o, w.id, name)}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>${o.inGroup ? xfrmXml(o, w, 'xdr:xfrm') : '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'}` +
    `<a:graphic><a:graphicData uri="${uri}"><${tag} xmlns:${prefix}="${uri}" name="${escapeXml(encodeXString(w.slicer!.name))}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>` +
    `<mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr>${xfrmXml(o, w)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr>` +
    `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>${text}</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>`
}

/** The element of an object. Groups come without their members: they go where <members/> stands. */
export function objectXml(o: ShapeDef | ImageDef, w: WriteOptions, name = ''): string {
  if ('src' in o) {
    const [l, t, r, b] = o.crop ?? [0, 0, 0, 0], crop = o.crop ? `<a:srcRect${l ? ` l="${pct(l)}"` : ''}${t ? ` t="${pct(t)}"` : ''}${r ? ` r="${pct(r)}"` : ''}${b ? ` b="${pct(b)}"` : ''}/>` : ''
    const camera = o.source ? `<a:extLst><a:ext uri="{84589F7E-364E-4C9E-8A38-B11213B215E9}"><a14:cameraTool xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" cellRange="${escapeXml(o.source)}"${w.fresh ? ` spid="_x0000_s${w.id}"` : ''}/></a:ext></a:extLst>` : ''
    return `<xdr:pic${at('macro', o.macro)}><xdr:nvPicPr>${namePart(o, w.id, name)}<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/>${camera}</xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="pic:">${o.transparency ? `<a:alphaModFix amt="${pct(1 - o.transparency)}"/>` : ''}</a:blip>${crop}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>${xfrmXml(o, w)}${geomXml(o.geom)}${o.line || !w.fresh ? lineXml(o.line) : ''}${o.shadow || o.glow || o.softEdge || o.reflection || !w.fresh ? effectsXml(o) : ''}</xdr:spPr></xdr:pic>`
  }
  if (o.kind === 'group') {
    const s = o.space ?? { w: 0, h: 0 }
    return `<xdr:grpSp><xdr:nvGrpSpPr>${namePart(o, w.id, name)}<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>${xfrmXml(o, w, 'a:xfrm', `<a:chOff x="0" y="0"/><a:chExt cx="${emu(s.w)}" cy="${emu(s.h)}"/>`)}</xdr:grpSpPr><members/></xdr:grpSp>`
  }
  if (o.kind === 'slicer' && w.slicer) return slicerXml(o, w, name)
  if (o.kind === 'control') {
    const worded = ['checkBox', 'optionButton', 'groupBox', 'label', 'button'].includes(o.control?.type ?? '')
    const spid = `<a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" spid="_x0000_s${w.id}"/></a:ext></a:extLst>`
    return `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${w.id}"${at('name', o.name ?? name)}${at('descr', o.alt)} hidden="1">${spid}</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr bwMode="auto">${o.inGroup ? xfrmXml(o, w) : '<a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>'}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fillXml(o.fill, w)}${lineXml(o.line)}</xdr:spPr>${worded ? textXml(o.text, w) : ''}</xdr:sp>`
  }
  if (o.kind === 'line') {
    const end = (tag: string, e: { id: string; site: number } | undefined) => { const id = e && w.fileId?.(e.id); return id === undefined ? '' : `<a:${tag} id="${id}" idx="${e!.site}"/>` }
    const ends = end('stCxn', o.ends?.start) + end('endCxn', o.ends?.end)
    return `<xdr:cxnSp macro="${escapeXml(o.macro ?? '')}"><xdr:nvCxnSpPr>${namePart(o, w.id, name)}${ends ? `<xdr:cNvCxnSpPr>${ends}</xdr:cNvCxnSpPr>` : '<xdr:cNvCxnSpPr/>'}</xdr:nvCxnSpPr><xdr:spPr>${xfrmXml(o, w)}${geomXml(o.geom)}${lineXml(o.line)}${effectsXml(o)}</xdr:spPr>${w.fresh ? styleXml(undefined, true) : ''}</xdr:cxnSp>`
  }
  return `<xdr:sp macro="${escapeXml(o.macro ?? '')}" textlink="${escapeXml(o.textLink ?? '')}"><xdr:nvSpPr>${namePart(o, w.id, name)}<xdr:cNvSpPr${o.textBox ? ' txBox="1"' : ''}/></xdr:nvSpPr><xdr:spPr>${xfrmXml(o, w)}${geomXml(o.geom)}${fillXml(o.fill, w)}${lineXml(o.line)}${effectsXml(o)}</xdr:spPr>${w.fresh ? styleXml(o.text?.look?.color, false) : ''}${textXml(o.text, w)}</xdr:sp>`
}

export const cornersXml = (a: ObjectAnchor): string => (['from', 'to'] as const).map((t) => `<xdr:${t}><xdr:col>${a[t].col}</xdr:col><xdr:colOff>${emu(a[t].dx ?? 0)}</xdr:colOff><xdr:row>${a[t].row}</xdr:row><xdr:rowOff>${emu(a[t].dy ?? 0)}</xdr:rowOff></xdr:${t}>`).join('')
/** An anchor holding <object/>. `corners` are those the object has now. */
export function frameXml(corners: ObjectAnchor, o: ObjectProps): string {
  const keep = corners.at ? ' editAs="absolute"' : corners.ext ? ' editAs="oneCell"' : ''
  return `<xdr:twoCellAnchor${keep}>${cornersXml(corners)}<object/><xdr:clientData${o.locked === false ? ' fLocksWithSheet="0"' : ''}${o.noPrint ? ' fPrintsWithSheet="0"' : ''}/></xdr:twoCellAnchor>`
}

// ---------------------------------------------------------------------------
// merging
// ---------------------------------------------------------------------------

const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'], EFFECTS = ['effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst']
const RUN = ['ln', ...FILLS, 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']
const ORDER: Record<string, readonly string[]> = {
  sp: ['nvSpPr', 'spPr', 'style', 'txBody'], cxnSp: ['nvCxnSpPr', 'spPr', 'style'], pic: ['nvPicPr', 'blipFill', 'spPr', 'style'],
  spPr: ['xfrm', 'custGeom', 'prstGeom', ...FILLS, 'ln', ...EFFECTS], grpSpPr: ['xfrm', ...FILLS, ...EFFECTS], ln: [...FILLS, 'prstDash', 'custDash', 'round', 'bevel', 'miter', 'headEnd', 'tailEnd', 'extLst'],
  effectLst: ['blur', 'fillOverlay', 'glow', 'innerShdw', 'outerShdw', 'prstShdw', 'reflection', 'softEdge'], rPr: RUN, endParaRPr: RUN,
  pPr: ['lnSpc', 'spcBef', 'spcAft', 'buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buSzPts', 'buFontTx', 'buFont', 'buNone', 'buAutoNum', 'buChar', 'buBlip', 'tabLst', 'defRPr', 'extLst'],
  cNvPr: ['hlinkClick', 'hlinkHover', 'extLst'], cNvCxnSpPr: ['cxnSpLocks', 'stCxn', 'endCxn', 'extLst'], cNvPicPr: ['picLocks', 'extLst'], bodyPr: ['prstTxWarp', 'noAutofit', 'normAutofit', 'spAutoFit', 'scene3d', 'sp3d', 'flatTx', 'extLst'],
  blipFill: ['blip', 'srcRect', 'tile', 'stretch'], r: ['rPr', 't'], fld: ['rPr', 'pPr', 't']
}
/** One of several elements that exclude each other: a changed one replaces whichever the file has. */
const GROUPS: Record<string, string> = { custGeom: 'geom', prstGeom: 'geom', prstTxWarp: 'warp', noAutofit: 'fit', normAutofit: 'fit', spAutoFit: 'fit', buNone: 'bullet', buAutoNum: 'bullet', buChar: 'bullet', buBlip: 'bullet', outerShdw: 'shadow', innerShdw: 'shadow', prstShdw: 'shadow', ...Object.fromEntries(FILLS.map((f) => [f, 'fill'])), ...Object.fromEntries(['srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'scrgbClr', 'hslClr'].map((c) => [c, 'color'])) }
const ATOMIC = new Set(Object.keys(GROUPS).filter((k) => !/Shdw$/.test(k)))

/**
 * Pairs two lists: equal items first (longest common subsequence), then what is left between them in
 * order. Returns for every item of `now` the index in `was`, or -1.
 */
export function pair(was: readonly string[], now: readonly string[]): number[] {
  const n = was.length, m = now.length, len = Array.from({ length: n + 1 }, () => new Uint16Array(m + 1))
  if (n * m > 250_000) return now.map((_, i) => (i < n ? i : -1))
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) len[i][j] = was[i] === now[j] ? len[i + 1][j + 1] + 1 : Math.max(len[i + 1][j], len[i][j + 1])
  const out = new Array<number>(m).fill(-1)
  let i = 0, j = 0, i0 = 0, j0 = 0
  const between = (i1: number, j1: number) => { for (let a = i0, b = j0; a < i1 && b < j1; a++, b++) out[b] = a }
  while (i < n && j < m) {
    if (was[i] === now[j]) { between(i, j); out[j++] = i++; i0 = i; j0 = j } else if (len[i + 1][j] >= len[i][j + 1]) i++
    else j++
  }
  between(n, m)
  return out
}

const RUNS = new Set(['r', 'br', 'fld'])
/** `raw` with what changed between the two versions of the model. */
export function mergeObject(raw: El, was: ShapeDef | ImageDef, now: ShapeDef | ImageDef, w: WriteOptions): El {
  const plain = { ...w, linked: undefined }, relinked = (was as ShapeDef).textLink !== (now as ShapeDef).textLink
  const a = parseEl(objectXml(was, plain)), b = parseEl(objectXml(now, relinked ? w : plain)), keys = new Map<El, string>()
  // Paragraphs and runs have no names: line up the three versions. raw and `was` match one for one.
  const label = (r: El[], x: El[], y: El[], sub?: (r: El | undefined, x: El, y: El) => void) => {
    const to = pair(x.map(serialize), y.map(serialize))
    r.forEach((e, i) => keys.set(e, `#${i}`))
    x.forEach((e, i) => keys.set(e, `#${i}`))
    y.forEach((e, i) => { keys.set(e, to[i] < 0 ? `+${i}` : `#${to[i]}`); if (to[i] >= 0) sub?.(r[to[i]], x[to[i]], e) })
  }
  const body = (e: El) => kidsNamed(kid(e, 'txBody'), 'p'), runs = (p: El | undefined) => elementsOf(p).filter((k) => RUNS.has(local(k.name)))
  if (local(raw.name) === 'sp') label(body(raw), body(a), body(b), (r, x, y) => label(runs(r), runs(x), runs(y)))
  const out = merge3(raw, a, b, { order: ORDER, atomic: ATOMIC, key: (e) => keys.get(e) ?? GROUPS[local(e.name)] ?? local(e.name) })
  // A paragraph starts with its properties and ends with those of its end.
  for (const p of kidsNamed(kid(out, 'txBody'), 'p')) {
    const first = kid(p, 'pPr'), last = kid(p, 'endParaRPr')
    p.kids = [...(first ? [first] : []), ...p.kids.filter((k) => k !== first && k !== last), ...(last ? [last] : [])]
  }
  const tx = kid(out, 'txBody')
  // The text of a cell is a field, own text is runs.
  if (tx && relinked) tx.kids = [...elementsOf(tx).filter((p) => local(p.name) !== 'p'), ...kidsNamed(kid(b, 'txBody'), 'p').map(clone)]
  if (tx && !kidsNamed(tx, 'p').length) tx.kids.push(...elementsOf(kid(b, 'txBody')).filter((p) => local(p.name) === 'p').map(clone))
  return out
}

/** Name, alternative text, visibility and link of an object whose content is not ours (a chart, SmartArt …). */
export function mergeProps(raw: El, was: ObjectProps & Turned, now: ObjectProps & Turned, w: WriteOptions): void {
  let done = false
  walk(raw, (e, parent) => {
    if (done || local(e.name) !== 'cNvPr' || !parent) return
    done = true
    const next = merge3(e, parseEl(namePart(was, w.id, '')), parseEl(namePart(now, w.id, '')), { order: ORDER })
    e.attrs = next.attrs
    e.kids = next.kids
  })
  if (was.macro !== now.macro && raw.attrs.macro !== undefined) setAttr(raw, 'macro', now.macro ?? '')
  if (!now.inGroup || JSON.stringify([was.inGroup, was.rot, was.flipH, was.flipV]) === JSON.stringify([now.inGroup, now.rot, now.flipH, now.flipV])) return
  walk(raw, (e, parent) => { if (local(e.name) === 'xfrm' && parent && /^(graphicFrame|spPr|contentPart)$/.test(local(parent.name))) e.kids = elementsOf(parseEl(xfrmXml(now, w))) })
}

/** Position and size of a top-level object in its own element; Excel goes by the anchor, other programs by this. */
export function setBox(el: El, box: Box): void {
  const pr = kid(el, 'spPr') ?? kid(el, 'grpSpPr'), xfrm = kid(pr, 'xfrm')
  if (!xfrm) return
  const off = kid(xfrm, 'off'), ext = kid(xfrm, 'ext')
  if (off) { setAttr(off, 'x', emu(box.x)); setAttr(off, 'y', emu(box.y)) }
  if (ext) { setAttr(ext, 'cx', emu(box.w)); setAttr(ext, 'cy', emu(box.h)) }
}
/** Origin of the coordinates of a group element's members, px. */
export function groupBase(el: El): { x: number; y: number } {
  const xfrm = kid(kid(el, 'grpSpPr'), 'xfrm'), off = kid(xfrm, 'chOff') ?? kid(xfrm, 'off')
  return { x: (Number(off?.attrs.x) || 0) / PX, y: (Number(off?.attrs.y) || 0) / PX }
}
