/**
 * Excel header/footer strings: `&L…&C…&R…` sections with field codes.
 *   &P page   &N pages   &D date   &T time   &F file name   &Z file path   &A sheet name   && literal &
 *   &B bold   &I italic   &U underline   &E double underline   &S strikethrough   &X/&Y super/subscript
 *   &"Font,Style"   &nn font size   &KRRGGBB colour   &P+n / &P-n page offset   &G picture (ignored)
 * Text before any section code belongs to the centre section.
 */
import { formatNumber } from '../format'
import { region, US } from '../locale/region'
import { dateToSerial } from '../model/dates'

export type Section = 'left' | 'center' | 'right'
export interface HfRun { text: string; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; size?: number; font?: string; color?: string; vertAlign?: 'superscript' | 'subscript' }
export type HfSections = Record<Section, HfRun[]>

export interface HfContext {
  page: number
  pages: number
  sheet: string
  /** File name without folder, e.g. "Book1.xlsx". */
  file: string
  /** Full path ("&Z" prints the folder). */
  path?: string | null
  now?: Date
  formatDate?: (d: Date) => string
  formatTime?: (d: Date) => string
}

/** Split into raw section strings (codes still present). */
export function splitSections(source: string | undefined): Record<Section, string> {
  const out: Record<Section, string> = { left: '', center: '', right: '' }
  if (!source) return out
  let current: Section = 'center'
  let i = 0
  while (i < source.length) {
    const ch = source[i]
    if (ch === '&' && i + 1 < source.length) {
      const next = source[i + 1]
      if (next === 'L' || next === 'C' || next === 'R') {
        current = next === 'L' ? 'left' : next === 'C' ? 'center' : 'right'
        i += 2
        continue
      }
      // Keep any other code (including &&) intact for the formatter.
      out[current] += ch + next
      i += 2
      continue
    }
    out[current] += ch
    i++
  }
  return out
}

/** Join raw sections back into one Excel string (empty sections are omitted). */
export function joinSections(s: Partial<Record<Section, string>>): string {
  return (s.left ? '&L' + s.left : '') + (s.center ? '&C' + s.center : '') + (s.right ? '&R' + s.right : '')
}

const pad = (n: number) => String(n).padStart(2, '0')
const serial = (d: Date) => dateToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()) + (d.getHours() * 60 + d.getMinutes()) / 1440
const defaultDate = (d: Date) => formatNumber(serial(d), 'm/d/yyyy').text
const defaultTime = (d: Date) => (region() === US ? `${d.getHours() % 12 || 12}:${pad(d.getMinutes())} ${d.getHours() < 12 ? 'AM' : 'PM'}` : formatNumber(serial(d), region().longTime.replace(':ss', '')).text)

/** Expand one raw section into formatted runs. */
export function formatSection(raw: string, ctx: HfContext): HfRun[] {
  const runs: HfRun[] = []
  let style: Omit<HfRun, 'text'> = {}
  let text = ''
  const flush = () => { if (text) { runs.push({ ...style, text }); text = '' } }
  const setStyle = (patch: Omit<HfRun, 'text'>) => { flush(); style = { ...style, ...patch } }
  const now = ctx.now ?? new Date()
  let i = 0
  while (i < raw.length) {
    const ch = raw[i]
    if (ch !== '&' || i + 1 >= raw.length) { text += ch; i++; continue }
    const code = raw[i + 1]
    i += 2
    switch (code) {
      case '&': text += '&'; break
      case 'P': case 'p': {
        // &P+3 / &P-1 offsets the page number.
        const m = /^([+-])(\d+)/.exec(raw.slice(i))
        let n = ctx.page
        if (m) { n += (m[1] === '+' ? 1 : -1) * Number(m[2]); i += m[0].length }
        text += String(n)
        break
      }
      case 'N': case 'n': text += String(ctx.pages); break
      case 'D': case 'd': text += (ctx.formatDate ?? defaultDate)(now); break
      case 'T': case 't': text += (ctx.formatTime ?? defaultTime)(now); break
      case 'F': case 'f': text += ctx.file; break
      case 'A': case 'a': text += ctx.sheet; break
      case 'Z': case 'z': {
        const p = ctx.path ?? ''
        const cut = Math.max(p.lastIndexOf('/'), p.lastIndexOf('\\'))
        text += cut >= 0 ? p.slice(0, cut + 1) : ''
        break
      }
      case 'G': case 'g': break
      case 'B': case 'b': setStyle({ bold: !style.bold }); break
      case 'I': case 'i': setStyle({ italic: !style.italic }); break
      case 'U': case 'u': case 'E': case 'e': setStyle({ underline: !style.underline }); break
      case 'S': case 's': setStyle({ strike: !style.strike }); break
      case 'X': case 'x': setStyle({ vertAlign: style.vertAlign === 'superscript' ? undefined : 'superscript' }); break
      case 'Y': case 'y': setStyle({ vertAlign: style.vertAlign === 'subscript' ? undefined : 'subscript' }); break
      case '"': {
        const end = raw.indexOf('"', i)
        const spec = end < 0 ? raw.slice(i) : raw.slice(i, end)
        i = end < 0 ? raw.length : end + 1
        const [font, fstyle = ''] = spec.split(',')
        const patch: Omit<HfRun, 'text'> = {}
        if (font && font !== '-') patch.font = font
        if (/bold/i.test(fstyle)) patch.bold = true
        else if (/regular/i.test(fstyle)) { patch.bold = false; patch.italic = false }
        if (/italic/i.test(fstyle)) patch.italic = true
        setStyle(patch)
        break
      }
      case 'K': case 'k': {
        const m = /^[0-9A-Fa-f]{6}/.exec(raw.slice(i))
        if (m) { setStyle({ color: '#' + m[0].toUpperCase() }); i += 6 }
        else { const t = /^\d{2}[+-]\d{3}/.exec(raw.slice(i)); if (t) i += t[0].length }
        break
      }
      default:
        if (/\d/.test(code)) {
          const m = /^\d*/.exec(raw.slice(i))!
          setStyle({ size: Number(code + m[0]) })
          i += m[0].length
        } else text += '&' + code
    }
  }
  flush()
  return runs
}

export function formatHeaderFooter(source: string | undefined, ctx: HfContext): HfSections {
  const raw = splitSections(source)
  return { left: formatSection(raw.left, ctx), center: formatSection(raw.center, ctx), right: formatSection(raw.right, ctx) }
}

export const sectionText = (runs: HfRun[]): string => runs.map(r => r.text).join('')

/** Plain-text rendering (all sections joined) for dropdown labels. */
export function headerFooterLabel(source: string | undefined, ctx: HfContext): string {
  const s = formatHeaderFooter(source, ctx)
  return [s.left, s.center, s.right].map(sectionText).filter(Boolean).join(', ') || '(none)'
}

/** Excel's built-in header/footer choices. */
export const HF_PRESETS: string[] = [
  '',
  '&CPage &P',
  '&CPage &P of &N',
  '&C&A',
  '&LConfidential&C&D&RPage &P',
  '&C&F',
  '&C&Z&F',
  '&CPage &P, &A',
  '&CPage &P, &F',
  '&C&F, Page &P',
  '&C&A, Page &P',
  '&C&A&RPage &P'
]

// ----- editing a section in place ------------------------------------------------------------

/** Look of a whole section: the codes in front of its first word. */
export interface SectionLook { font?: string; bold?: boolean; italic?: boolean; size?: number; underline?: 'U' | 'E'; strike?: boolean; vert?: 'X' | 'Y'; /** RRGGBB, or a theme colour as in the file. */ color?: string }

/** Take the codes of its look off a raw section. Codes further on stay in the text. */
export function takeLook(raw: string): { look: SectionLook; text: string } {
  const look: SectionLook = {}
  let rest = raw, m: RegExpExecArray | null
  for (;;) {
    if ((m = /^&"([^",]*)(?:,([^"]*))?"/.exec(rest))) { if (m[1] && m[1] !== '-') look.font = m[1]; look.bold = /bold/i.test(m[2] ?? '') || undefined; look.italic = /italic/i.test(m[2] ?? '') || undefined }
    else if ((m = /^&(\d{1,3}) ?/.exec(rest))) look.size = Number(m[1])
    else if ((m = /^&[Kk]([0-9A-Fa-f]{6}|\d{2}[+-]\d{3})/.exec(rest))) look.color = m[1].toUpperCase()
    else if ((m = /^&[Bb]/.exec(rest))) look.bold = !look.bold || undefined
    else if ((m = /^&[Ii]/.exec(rest))) look.italic = !look.italic || undefined
    else if ((m = /^&([UuEe])/.exec(rest))) { const u = m[1].toUpperCase() as 'U' | 'E'; look.underline = look.underline === u ? undefined : u }
    else if ((m = /^&[Ss]/.exec(rest))) look.strike = !look.strike || undefined
    else if ((m = /^&([XxYy])/.exec(rest))) { const v = m[1].toUpperCase() as 'X' | 'Y'; look.vert = look.vert === v ? undefined : v }
    else break
    rest = rest.slice(m[0].length)
  }
  return { look: Object.fromEntries(Object.entries(look).filter(([, v]) => v !== undefined)), text: rest }
}
export function putLook(look: SectionLook, text: string): string {
  if (!text) return ''
  const style = [look.bold && 'Bold', look.italic && 'Italic'].filter(Boolean).join(' ')
  const codes = (look.font || style ? `&"${look.font ?? '-'},${style || 'Regular'}"` : '') + (look.underline ? `&${look.underline}` : '') + (look.strike ? '&S' : '') + (look.vert ? `&${look.vert}` : '') + (look.color ? `&K${look.color}` : '')
  // After a size or a colour, digits of the text itself need a space before them, as Excel puts it.
  return look.size ? `${codes}&${look.size}${/^\d/.test(text) ? ' ' : ''}${text}` : codes + text
}

/** Fields as Excel shows them while a header is edited. */
const FIELDS: [string, string][] = [['P', 'Page'], ['N', 'Pages'], ['D', 'Date'], ['T', 'Time'], ['Z', 'Path'], ['F', 'File'], ['A', 'Tab'], ['G', 'Picture']]
export const showFields = (raw: string): string => raw.replace(/&(&|[A-Za-z])/g, (all, c: string) => { const f = FIELDS.find(([k]) => k === c.toUpperCase()); return f ? `&[${f[1]}]` : all })
export const readFields = (shown: string): string => shown.replace(/&\[([A-Za-z]+)\]/g, (all, name: string) => { const f = FIELDS.find(([, n]) => n.toLowerCase() === name.toLowerCase()); return f ? `&${f[0]}` : all })
