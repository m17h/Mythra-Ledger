/**
 * Clipboard text formats: TSV (Excel-compatible) and HTML tables.
 * Pure TS (no DOM) — unit tested. HTML is parsed with a small tolerant scanner so
 * it works in tests and handles Excel / Google Sheets / generic web tables.
 */
import type { CellStyle, FontStyle, RichRun } from '@core/model/types'
import { mergeFont, sameFormat, type DeepReadonly } from '@core/model/styles'
import { segments, type Runs } from '@core/model/richText'
import { mainColor } from '../grid/fills'
import type { RangeAddress } from '@core/model/address'

// ---------------------------------------------------------------------------
// TSV
// ---------------------------------------------------------------------------

function quoteField(s: string): string {
  return /[\t\n\r"]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s
}

export function toTSV(grid: string[][]): string {
  return grid.map((row) => row.map(quoteField).join('\t')).join('\r\n') + '\r\n'
}

/** Parse TSV like Excel: quoted fields may contain tabs/newlines; trailing newline ignored. */
export function parseTSV(text: string): string[][] {
  const rows: string[][] = []
  let row: string[] = []
  let field = ''
  let i = 0
  let atFieldStart = true
  const t = text.replace(/\r\n?/g, '\n')
  while (i < t.length) {
    const ch = t[i]
    if (atFieldStart && ch === '"') {
      // quoted field, only if it closes properly before a delimiter
      let j = i + 1
      let val = ''
      let closed = false
      while (j < t.length) {
        if (t[j] === '"') {
          if (t[j + 1] === '"') { val += '"'; j += 2; continue }
          closed = true
          j++
          break
        }
        val += t[j++]
      }
      if (closed && (j >= t.length || t[j] === '\t' || t[j] === '\n')) {
        field = val
        i = j
        atFieldStart = false
        continue
      }
    }
    atFieldStart = false
    if (ch === '\t') {
      row.push(field)
      field = ''
      atFieldStart = true
    } else if (ch === '\n') {
      row.push(field)
      rows.push(row)
      row = []
      field = ''
      atFieldStart = true
    } else field += ch
    i++
  }
  if (field !== '' || row.length) {
    row.push(field)
    rows.push(row)
  }
  return rows
}

// ---------------------------------------------------------------------------
// HTML export
// ---------------------------------------------------------------------------

export interface HtmlCell {
  text: string
  css?: string
  /** The text in pieces with a look of their own. */
  runs?: { text: string; css: string; vert?: 'sup' | 'sub' }[]
  colspan?: number
  rowspan?: number
  /** Skip (covered by a merge). */
  covered?: boolean
}

export function escapeHtml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

const textHtml = (s: string) => escapeHtml(s).replace(/\n/g, '<br>')
const runHtml = (r: NonNullable<HtmlCell['runs']>[number]) => `<span style="${escapeHtml(r.css)}">${r.vert ? `<${r.vert}>${textHtml(r.text)}</${r.vert}>` : textHtml(r.text)}</span>`

/** The pieces of a formatted text for `HtmlCell.runs`. Colours and fonts must be real ones; `base` is the workbook's font. */
export function runsToHtml(text: string, runs: Runs, cellFont: DeepReadonly<FontStyle> | undefined, base: { name: string; size: number }): NonNullable<HtmlCell['runs']> {
  return segments(text, runs).map((s) => {
    const f = s.font ?? cellFont ?? {}
    const deco = [f.underline ? 'underline' : '', f.strike ? 'line-through' : ''].join(' ').trim() || 'none'
    // Whatever the reader's own style is: a run says everything about itself.
    const css = `color:${f.color ?? '#000000'};font-size:${f.size ?? base.size}pt;font-weight:${f.bold ? 'bold' : 'normal'};font-style:${f.italic ? 'italic' : 'normal'};text-decoration:${deco};font-family:${f.name ?? base.name}`
    return { text: s.text, css, ...(f.vertAlign ? { vert: f.vertAlign === 'superscript' ? 'sup' as const : 'sub' as const } : {}) }
  })
}

export function toHTML(grid: HtmlCell[][]): string {
  const rows = grid
    .map(
      (row) =>
        '<tr>' +
        row
          .filter((c) => !c.covered)
          .map((c) => {
            const attrs = `${c.colspan && c.colspan > 1 ? ` colspan="${c.colspan}"` : ''}${c.rowspan && c.rowspan > 1 ? ` rowspan="${c.rowspan}"` : ''}${c.css ? ` style="${escapeHtml(c.css)}"` : ''}`
            return `<td${attrs}>${c.runs ? c.runs.map(runHtml).join('') : textHtml(c.text)}</td>`
          })
          .join('') +
        '</tr>'
    )
    .join('')
  return `<html><body><table cellspacing="0" style="border-collapse:collapse">${rows}</table></body></html>`
}

/** CSS for a cell style (used when copying to other apps). */
export function styleToCss(s: DeepReadonly<CellStyle>): string {
  const parts: string[] = []
  const f = s.font
  if (f?.bold) parts.push('font-weight:bold')
  if (f?.italic) parts.push('font-style:italic')
  const deco = [f?.underline ? 'underline' : '', f?.strike ? 'line-through' : ''].filter(Boolean).join(' ')
  if (deco) parts.push(`text-decoration:${deco}`)
  if (f?.color) parts.push(`color:${f.color}`)
  if (f?.name) parts.push(`font-family:${f.name}`)
  if (f?.size) parts.push(`font-size:${f.size}pt`)
  const fill = mainColor(s.fill)
  if (fill) parts.push(`background-color:${fill}`)
  const h = s.alignment?.horizontal
  if (h && h !== 'general') parts.push(`text-align:${h === 'centerContinuous' ? 'center' : h}`)
  const v = s.alignment?.vertical
  if (v) parts.push(`vertical-align:${v === 'middle' ? 'middle' : v}`)
  if (s.alignment?.wrapText) parts.push('white-space:normal')
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const e = s.border?.[side]
    if (e) parts.push(`border-${side}:${e.style === 'thick' ? '2px' : e.style === 'medium' ? '1.5px' : '1px'} ${e.style === 'dashed' || e.style === 'dotted' ? e.style : e.style === 'double' ? 'double' : 'solid'} ${e.color ?? '#000'}`)
  }
  return parts.join(';')
}

// ---------------------------------------------------------------------------
// HTML import
// ---------------------------------------------------------------------------

export interface ParsedCell {
  text: string
  style?: CellStyle
  /** Number format hint from Excel's mso-number-format. */
  numberFormat?: string
  /** Formatting of parts of the text. */
  runs?: RichRun[]
}

export interface ParsedTable {
  cells: (ParsedCell | null)[][]
  merges: RangeAddress[]
}

const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', '#39': "'" }

export function decodeEntities(s: string): string {
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+\d*);/gi, (m, e: string) => {
    if (e[0] === '#') {
      const code = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)
      return Number.isFinite(code) ? String.fromCodePoint(code) : m
    }
    return ENTITIES[e.toLowerCase()] ?? m
  })
}

function parseCssDecls(css: string): Record<string, string> {
  const out: Record<string, string> = {}
  for (const decl of css.split(';')) {
    const i = decl.indexOf(':')
    if (i < 0) continue
    out[decl.slice(0, i).trim().toLowerCase()] = decl.slice(i + 1).trim()
  }
  return out
}

function cssColor(v: string | undefined): string | undefined {
  if (!v) return undefined
  v = v.trim().replace(/!important/, '').trim()
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(v)
  if (hex) {
    const h = hex[1].length === 3 ? hex[1].split('').map((c) => c + c).join('') : hex[1]
    return '#' + h.toUpperCase()
  }
  const rgb = /^rgba?\((\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\)$/i.exec(v)
  if (rgb) {
    if (rgb[4] !== undefined && parseFloat(rgb[4]) === 0) return undefined
    return '#' + [rgb[1], rgb[2], rgb[3]].map((n) => Math.min(255, +n).toString(16).padStart(2, '0')).join('').toUpperCase()
  }
  const named: Record<string, string> = { black: '#000000', white: '#FFFFFF', red: '#FF0000', blue: '#0000FF', green: '#008000', yellow: '#FFFF00', gray: '#808080', grey: '#808080' }
  return named[v.toLowerCase()]
}

function declsToStyle(d: Record<string, string>): { style?: CellStyle; numberFormat?: string } {
  const s: CellStyle = {}
  const font: NonNullable<CellStyle['font']> = {}
  const fw = d['font-weight']
  if (fw && (fw === 'bold' || parseInt(fw, 10) >= 600)) font.bold = true
  if (d['font-style'] === 'italic') font.italic = true
  const deco = d['text-decoration'] ?? d['text-decoration-line']
  if (deco?.includes('underline')) font.underline = 'single'
  if (deco?.includes('line-through')) font.strike = true
  const color = cssColor(d['color'])
  if (color && color !== '#000000') font.color = color
  const size = d['font-size']
  if (size) {
    const pt = /([\d.]+)pt/.exec(size)
    const px = /([\d.]+)px/.exec(size)
    if (pt) font.size = parseFloat(pt[1])
    else if (px) font.size = Math.round(parseFloat(px[1]) * 0.75 * 2) / 2
  }
  const family = d['font-family']
  if (family) font.name = family.split(',')[0].replace(/["']/g, '').trim()
  if (Object.keys(font).length) s.font = font
  const bg = cssColor(d['background-color'] ?? d['background'])
  if (bg && bg !== '#FFFFFF') s.fill = { color: bg }
  const ta = d['text-align']
  if (ta === 'center' || ta === 'right' || ta === 'left' || ta === 'justify') s.alignment = { horizontal: ta }
  const va = d['vertical-align']
  if (va === 'top' || va === 'middle' || va === 'bottom') s.alignment = { ...s.alignment, vertical: va }
  if (d['white-space'] === 'normal' && d['mso-wrap'] !== undefined) s.alignment = { ...s.alignment, wrapText: true }
  let numberFormat: string | undefined
  const nf = d['mso-number-format']
  if (nf) numberFormat = decodeEntities(nf.replace(/^["']|["']$/g, '').replace(/\\(.)/g, '$1'))
  return { style: Object.keys(s).length ? s : undefined, numberFormat }
}

function attr(tag: string, name: string): string | undefined {
  const m = new RegExp(`\\b${name}\\s*=\\s*("([^"]*)"|'([^']*)'|([^\\s>]+))`, 'i').exec(tag)
  return m ? (m[2] ?? m[3] ?? m[4]) : undefined
}

/** What CSS changes about a font; undefined values take something back (font-weight: normal). */
function cssFontPatch(d: Record<string, string>): FontStyle {
  const p: FontStyle = {}
  const weight = d['font-weight'], deco = d['text-decoration'] ?? d['text-decoration-line']
  if (weight) p.bold = weight === 'bold' || parseInt(weight, 10) >= 600 || undefined
  if (d['font-style']) p.italic = d['font-style'] === 'italic' || undefined
  if (deco) { p.underline = deco.includes('underline') ? 'single' : undefined; p.strike = deco.includes('line-through') || undefined }
  if (d.color) { const c = cssColor(d.color); p.color = c === '#000000' ? undefined : c }
  const { font } = declsToStyle({ ...(d['font-size'] ? { 'font-size': d['font-size'] } : {}), ...(d['font-family'] ? { 'font-family': d['font-family'] } : {}) }).style ?? {}
  Object.assign(p, font)
  const v = d['vertical-align']
  if (v === 'super' || v === 'sub') p.vertAlign = v === 'super' ? 'superscript' : 'subscript'
  return p
}
const TAG_FONT: Record<string, FontStyle> = {
  b: { bold: true }, strong: { bold: true }, i: { italic: true }, em: { italic: true }, u: { underline: 'single' }, ins: { underline: 'single' },
  s: { strike: true }, strike: { strike: true }, del: { strike: true }, sup: { vertAlign: 'superscript' }, sub: { vertAlign: 'subscript' }
}

/** The fonts of the pieces of a cell's content, for the text `htmlToText` makes of it. */
function htmlRuns(inner: string, text: string, cellFont: FontStyle, classCss: Map<string, Record<string, string>>): RichRun[] | undefined {
  if (!/<(?!br\b|\/|p\b|div\b|!)[a-z]/i.test(inner)) return undefined
  const stack: { tag: string; font: FontStyle }[] = []
  let out = '', font = cellFont
  const runs: RichRun[] = []
  const add = (s: string) => {
    for (const ch of s.replace(/\r/g, '')) {
      const c = ch !== '\n' && /[ \t\f\v]/.test(ch) ? ' ' : ch
      if (c === ' ' && out.endsWith(' ')) continue
      if (!runs.length || !sameFormat(runs[runs.length - 1].font, font)) runs.push({ at: out.length, font })
      out += c
    }
  }
  for (const m of inner.replace(/<style[\s\S]*?<\/style>/gi, '').matchAll(/<(\/?)([a-z][\w:-]*)([^>]*)>|<[^>]*>|[^<]+|</gi)) {
    const tag = m[2]?.toLowerCase()
    if (!tag) { if (m[0][0] !== '<' || m[0] === '<') add(decodeEntities(m[0])); continue }
    if (tag === 'br') { add('\n'); continue }
    if (m[1]) {
      const at = stack.map((s) => s.tag).lastIndexOf(tag)
      if (at >= 0) { font = stack[at].font; stack.length = at }
      if (tag === 'p' || tag === 'div') add('\n')
    } else if (!m[3].endsWith('/')) {
      stack.push({ tag, font })
      const decls: Record<string, string> = {}
      for (const k of (attr(m[3], 'class') ?? '').split(/\s+/)) Object.assign(decls, classCss.get(k) ?? {})
      if (tag === 'font') { const c = attr(m[3], 'color'), f = attr(m[3], 'face'); if (c) decls.color = c; if (f) decls['font-family'] = f }
      Object.assign(decls, parseCssDecls(decodeEntities(attr(m[3], 'style') ?? '')))
      font = mergeFont(mergeFont(font, TAG_FONT[tag] ?? {}), cssFontPatch(decls))
    }
  }
  // Trimmed like the text itself.
  const lead = /^\n* ?/.exec(out)![0].length
  if (out.slice(lead).replace(/\n+$/, '').replace(/ $/, '') !== text) return undefined
  const shifted = runs.map((r) => ({ ...r, at: Math.max(0, r.at - lead) })).filter((r, i, all) => r.at < text.length && all[i + 1]?.at !== r.at)
  return shifted.length ? shifted : undefined
}

function htmlToText(inner: string): string {
  let s = inner.replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div)>/gi, '\n')
  s = s.replace(/<style[\s\S]*?<\/style>/gi, '').replace(/<[^>]+>/g, '')
  s = decodeEntities(s).replace(/\r/g, '')
  // collapse whitespace except explicit newlines (HTML semantics)
  s = s.split('\n').map((l) => l.replace(/[ \t\f\v]+/g, ' ')).join('\n')
  return s.replace(/^\n+|\n+$/g, '').replace(/^ | $/g, '')
}

/** Parse the first <table> in an HTML clipboard payload. Returns null when there is no table. */
export function parseHTMLTable(html: string): ParsedTable | null {
  const tableStart = html.search(/<table[\s>]/i)
  if (tableStart < 0) return null
  // class rules from <style> (Excel uses .xl65 { ... })
  const classCss = new Map<string, Record<string, string>>()
  for (const sm of html.matchAll(/<style[^>]*>([\s\S]*?)<\/style>/gi)) {
    const css = sm[1].replace(/<!--|-->/g, '')
    for (const rule of css.matchAll(/([^{}]+)\{([^}]*)\}/g)) {
      const decls = parseCssDecls(rule[2])
      for (const sel of rule[1].split(',')) {
        const cm = /\.([\w-]+)\s*$/.exec(sel.trim())
        if (cm) classCss.set(cm[1], { ...(classCss.get(cm[1]) ?? {}), ...decls })
      }
    }
  }
  const tableEnd = html.slice(tableStart).search(/<\/table>/i)
  const body = tableEnd >= 0 ? html.slice(tableStart, tableStart + tableEnd) : html.slice(tableStart)
  const cells: (ParsedCell | null)[][] = []
  const merges: RangeAddress[] = []
  const occupied = new Set<string>()
  let r = -1
  const rowRe = /<tr\b[^>]*>([\s\S]*?)(?=<tr\b|$)/gi
  for (const rm of body.matchAll(rowRe)) {
    r++
    const rowHtml = rm[1]
    let c = 0
    const cellRe = /<(td|th)\b([^>]*)>([\s\S]*?)(?=<\/t[dh]>|<t[dh]\b|<\/tr>|$)/gi
    for (const cm of rowHtml.matchAll(cellRe)) {
      while (occupied.has(`${r},${c}`)) c++
      const tagAttrs = cm[2]
      const colspan = Math.max(1, parseInt(attr(tagAttrs, 'colspan') ?? '1', 10) || 1)
      const rowspan = Math.max(1, parseInt(attr(tagAttrs, 'rowspan') ?? '1', 10) || 1)
      let decls: Record<string, string> = {}
      const cls = attr(tagAttrs, 'class')
      if (cls) for (const k of cls.split(/\s+/)) Object.assign(decls, classCss.get(k) ?? {})
      const inline = attr(tagAttrs, 'style')
      if (inline) decls = { ...decls, ...parseCssDecls(decodeEntities(inline)) }
      const inner = cm[3]
      if (cm[1].toLowerCase() === 'th' && !decls['font-weight']) decls['font-weight'] = 'bold'
      const parsed = declsToStyle(decls), { numberFormat } = parsed, text = htmlToText(inner)
      let style = parsed.style
      let runs = htmlRuns(inner, text, style?.font ?? {}, classCss)
      if (runs?.length === 1) {
        // All of the text looks the same: that is the cell's font.
        const font = Object.fromEntries(Object.entries(runs[0].font ?? {}).filter(([, v]) => v !== undefined)) as FontStyle
        if (Object.keys(font).length) style = { ...style, font }
        runs = undefined
      }
      if (!cells[r]) cells[r] = []
      cells[r][c] = { text, style, numberFormat, ...(runs ? { runs } : {}) }
      if (colspan > 1 || rowspan > 1) merges.push({ start: { row: r, col: c }, end: { row: r + rowspan - 1, col: c + colspan - 1 } })
      for (let i = 0; i < rowspan; i++) for (let j = 0; j < colspan; j++) occupied.add(`${r + i},${c + j}`)
      c += colspan
    }
    if (!cells[r]) cells[r] = []
  }
  const width = Math.max(0, ...cells.map((row) => row.length))
  const norm = cells.map((row) => Array.from({ length: width }, (_, i) => row[i] ?? null))
  // drop trailing completely-empty rows
  while (norm.length && norm[norm.length - 1].every((c) => !c || c.text === '')) norm.pop()
  if (!norm.length) return null
  return { cells: norm, merges }
}
