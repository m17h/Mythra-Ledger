/** Shape geometry between DrawingML (a:prstGeom, a:custGeom) and the text form of shapes/geometry.ts. */
import { defaultAdjust, isPreset } from '../../shapes/geometry'
import type { ShapeGeom } from '../../shapes/types'
import { escapeXml } from '../ooxml'
import { child, children, local, type XNode } from '../xmlTree'

const OPS: Record<string, string> = { val: '', '*/': '*', '+-': '+', '+/': '/', '?:': '?' }
const BACK: Record<string, string> = { '*': '*/', '+': '+-', '/': '+/', '?': '?:' }

export function readGeom(spPr: XNode | undefined): ShapeGeom | undefined {
  const pre = child(spPr, 'prstGeom'), own = child(spPr, 'custGeom')
  if (pre) {
    const preset = pre.attrs.prst ?? 'rect', adj: Record<string, number> = {}, auto = defaultAdjust({ preset })
    for (const g of children(child(pre, 'avLst'), 'gd')) {
      const v = Number(/^\s*val\s+(-?[\d.]+)/.exec(g.attrs.fmla ?? '')?.[1])
      if (Number.isFinite(v) && auto[g.attrs.name] !== v) adj[g.attrs.name] = v
    }
    return { preset: isPreset(preset) ? preset : 'rect', ...(Object.keys(adj).length ? { adj } : {}) }
  }
  return own ? { path: pack(own) } : undefined
}

/** The same packing as scripts/make-presets.mjs. */
function pack(g: XNode): string {
  const names = new Map<string, string>()
  // Names become words without separators; everything else in the text is ours.
  const word = (v: string | undefined) => (v ?? '0').replace(/[\s;|:,$]/g, '_') || '0'
  const ref = (v: string | undefined) => names.get(v ?? '') ?? word(v)
  const av = children(child(g, 'avLst'), 'gd').map((d) => `${word(d.attrs.name)} ${Number((d.attrs.fmla ?? '').replace(/^\s*val\s+/, '')) || 0}`)
  let n = 0
  const gd = children(child(g, 'gdLst'), 'gd').map((d) => {
    const [op, ...args] = (d.attrs.fmla ?? 'val 0').trim().split(/\s+/)
    const out = [OPS[op] ?? word(op), ...args.map(ref)].filter((x) => x !== '').join(' ')
    names.set(d.attrs.name ?? '', `$${(n++).toString(36)}`)
    return out
  })
  const pos = (h: XNode) => { const p = child(h, 'pos')?.attrs ?? {}; return `${ref(p.x)} ${ref(p.y)}` }
  const or = (v: string | undefined) => (v === undefined ? '-' : ref(v))
  const ah = (child(g, 'ahLst')?.children ?? []).flatMap((h) => {
    const a = h.attrs, k = local(h.name)
    if (k === 'ahXY') return [`x ${[a.gdRefX, a.minX, a.maxX, a.gdRefY, a.minY, a.maxY].map(or).join(' ')} ${pos(h)}`]
    return k === 'ahPolar' ? [`p ${[a.gdRefR, a.minR, a.maxR, a.gdRefAng, a.minAng, a.maxAng].map(or).join(' ')} ${pos(h)}`] : []
  })
  const cx = children(child(g, 'cxnLst'), 'cxn').map((c) => `${ref(c.attrs.ang)} ${pos(c)}`)
  const r = child(g, 'rect')?.attrs
  const LETTER: Record<string, string> = { moveTo: 'M', lnTo: 'L', cubicBezTo: 'C', quadBezTo: 'Q' }
  const paths = children(child(g, 'pathLst'), 'path').map((p) => {
    const cmd = p.children.map((c) => {
      const k = local(c.name)
      if (k === 'close') return 'Z'
      if (k === 'arcTo') return `A ${[c.attrs.wR, c.attrs.hR, c.attrs.stAng, c.attrs.swAng].map(ref).join(' ')}`
      return LETTER[k] ? `${LETTER[k]} ${children(c, 'pt').map((t) => `${ref(t.attrs.x)} ${ref(t.attrs.y)}`).join(' ')}` : ''
    })
    const off = p.attrs.stroke === '0' || p.attrs.stroke === 'false'
    return `${[p.attrs.w ? word(p.attrs.w) : '', p.attrs.h ? word(p.attrs.h) : '', p.attrs.fill && p.attrs.fill !== 'norm' ? word(p.attrs.fill) : '', off ? '0' : ''].join(',')}:${cmd.filter(Boolean).join(' ')}`
  })
  return [av.join(';'), gd.join(';'), ah.join(';'), cx.join(';'), r ? [r.l, r.t, r.r, r.b].map(ref).join(' ') : '', paths.join(';')].join('|')
}

export function geomXml(g: ShapeGeom | undefined): string {
  if (g?.path === undefined) {
    const auto = defaultAdjust({ preset: g?.preset ?? 'rect' }), adj = g?.adj
    // Excel wants all values of a shape once one is there.
    const gds = adj && Object.keys(adj).length ? Object.keys(auto).map((n) => `<a:gd name="${escapeXml(n)}" fmla="val ${Math.round(adj[n] ?? auto[n])}"/>`).join('') : ''
    return `<a:prstGeom prst="${escapeXml(g?.preset ?? 'rect')}">${gds ? `<a:avLst>${gds}</a:avLst>` : '<a:avLst/>'}</a:prstGeom>`
  }
  const [av = '', gd = '', ah = '', cx = '', rect = '', paths = ''] = g.path.split('|'), list = (s: string) => (s ? s.split(';') : [])
  const ref = (v: string) => escapeXml(v.startsWith('$') ? `g${parseInt(v.slice(1), 36)}` : v)
  const wrap = (tag: string, inner: string) => (inner ? `<a:${tag}>${inner}</a:${tag}>` : `<a:${tag}/>`)
  const pt = (x: string, y: string, tag = 'pt') => `<a:${tag} x="${ref(x)}" y="${ref(y)}"/>`
  const opt = (name: string, v: string) => (v === '-' ? '' : ` ${name}="${ref(v)}"`)
  const avs = list(av).map((s) => { const [n, v] = s.split(' '); return `<a:gd name="${escapeXml(n)}" fmla="val ${g.adj?.[n] ?? v}"/>` }).join('')
  const gds = list(gd).map((s, i) => {
    const p = s.split(' '), value = p.length === 1
    return `<a:gd name="g${i}" fmla="${[value ? 'val' : BACK[p[0]] ?? p[0], ...(value ? p : p.slice(1)).map(ref)].join(' ')}"/>`
  }).join('')
  const ahs = list(ah).map((s) => {
    const [k, a, a0, a1, b, b0, b1, x, y] = s.split(' '), polar = k === 'p', [m, o] = polar ? ['R', 'Ang'] : ['X', 'Y'], tag = polar ? 'ahPolar' : 'ahXY'
    return `<a:${tag}${opt(`gdRef${m}`, a)}${opt(`min${m}`, a0)}${opt(`max${m}`, a1)}${opt(`gdRef${o}`, b)}${opt(`min${o}`, b0)}${opt(`max${o}`, b1)}>${pt(x, y, 'pos')}</a:${tag}>`
  }).join('')
  const cxs = list(cx).map((s) => { const [a, x, y] = s.split(' '); return `<a:cxn ang="${ref(a)}">${pt(x, y, 'pos')}</a:cxn>` }).join('')
  const r = rect.split(' '), box = r.length === 4 ? r : ['0', '0', 'r', 'b']
  const TAG: Record<string, string> = { M: 'moveTo', L: 'lnTo', C: 'cubicBezTo', Q: 'quadBezTo' }
  const body = list(paths).map((s) => {
    const at = s.indexOf(':'), [w, h, fill, stroke] = s.slice(0, at).split(',')
    let inner = '', cmd = '', args: string[] = []
    const flush = () => {
      if (cmd === 'Z') inner += '<a:close/>'
      else if (cmd === 'A') inner += `<a:arcTo wR="${ref(args[0])}" hR="${ref(args[1])}" stAng="${ref(args[2])}" swAng="${ref(args[3])}"/>`
      else if (cmd) { let pts = ''; for (let i = 0; i + 1 < args.length; i += 2) pts += pt(args[i], args[i + 1]); inner += `<a:${TAG[cmd]}>${pts}</a:${TAG[cmd]}>` }
      args = []
    }
    for (const t of s.slice(at + 1).split(' ')) if (/^[MLCQAZ]$/.test(t)) { flush(); cmd = t } else if (t) args.push(t)
    flush()
    return `<a:path${w ? ` w="${ref(w)}"` : ''}${h ? ` h="${ref(h)}"` : ''}${fill ? ` fill="${escapeXml(fill)}"` : ''}${stroke === '0' ? ' stroke="0"' : ''}>${inner}</a:path>`
  }).join('')
  return `<a:custGeom>${wrap('avLst', avs)}${wrap('gdLst', gds)}${wrap('ahLst', ahs)}${wrap('cxnLst', cxs)}<a:rect l="${ref(box[0])}" t="${ref(box[1])}" r="${ref(box[2])}" b="${ref(box[3])}"/>${wrap('pathLst', body)}</a:custGeom>`
}
