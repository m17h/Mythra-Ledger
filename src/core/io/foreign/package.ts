/**
 * Other spreadsheet formats are opened by turning them into an .xlsx package in memory, which then
 * goes through the ordinary import: whatever that handles (themes, charts, spills, both document
 * modes, loading in steps) works for them too. This is the part all readers share: collecting
 * styles, texts, cells and sheet settings, and writing them as SpreadsheetML.
 */
import JSZip from 'jszip'
import { colToLetters, MAX_COLS, MAX_ROWS } from '../../model/address'
import type { WorkbookLink } from '../../links/model'
import { linkPart } from '../linksXml'
import { escapeXml } from '../ooxml'
import { encodeXString } from '../strings'

/** Without what XML has no way to hold: control characters, halves of characters. */
const clean = (s: string): string => s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '')
export const attr = (s: string): string => escapeXml(clean(s)).replace(/[\t\n\r]/g, (c) => `&#${c.charCodeAt(0)};`)
/** Text of an element of any XML. */
export const plainXml = (s: string): string => escapeXml(clean(s))
/** Text of an element, with characters XML cannot hold escaped as Excel does. */
export const xmlText = (s: string): string => escapeXml(clean(encodeXString(s)))
export const attrs = (o: Record<string, string | number | boolean | undefined>): string =>
  Object.entries(o).map(([k, v]) => (v === undefined || v === false ? '' : ` ${k}="${v === true ? 1 : typeof v === 'number' ? v : attr(v)}"`)).join('')
const tag = (name: string, a: Record<string, string | number | boolean | undefined>, body = ''): string => (body ? `<${name}${attrs(a)}>${body}</${name}>` : `<${name}${attrs(a)}/>`)

export const a1 = (row: number, col: number): string => colToLetters(col) + (row + 1)
export interface Rect { r1: number; r2: number; c1: number; c2: number }
export const rectText = (r: Rect): string => (r.r1 === r.r2 && r.c1 === r.c2 ? a1(r.r1, r.c1) : `${a1(r.r1, r.c1)}:${a1(r.r2, r.c2)}`)
export const validRect = (r: Rect): boolean => r.r1 <= r.r2 && r.c1 <= r.c2 && r.r1 >= 0 && r.c1 >= 0 && r.r2 < MAX_ROWS && r.c2 < MAX_COLS

// ---- styles ------------------------------------------------------------------------------------

export interface Color { rgb?: string; theme?: number; tint?: number }
export interface Font { name?: string; size?: number; bold?: boolean; italic?: boolean; strike?: boolean; underline?: string; color?: Color; vert?: string; family?: number; charset?: number; scheme?: string }
export interface Edge { style: string; color?: Color }
export interface Border { left?: Edge; right?: Edge; top?: Edge; bottom?: Edge; diagonal?: Edge; up?: boolean; down?: boolean }
export interface Align { horizontal?: string; vertical?: string; wrapText?: boolean; shrinkToFit?: boolean; indent?: number; textRotation?: number; readingOrder?: number; justifyLastLine?: boolean }

export const BORDERS = ['none', 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot']
export const PATTERNS = ['none', 'solid', 'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625']
export const HALIGN = ['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed']
export const VALIGN = ['top', 'center', 'bottom', 'justify', 'distributed']
export const UNDERLINES: Record<number, string> = { 1: 'single', 2: 'double', 0x21: 'singleAccounting', 0x22: 'doubleAccounting' }

export const colorXml = (name: string, c: Color | undefined): string => (c ? tag(name, { rgb: c.rgb, theme: c.theme, tint: c.tint || undefined }) : '')
/** `run`: as the formatting of a piece of text. */
export function fontXml(f: Font, run = false): string {
  const name = f.name ? tag(run ? 'rFont' : 'name', { val: f.name }) : ''
  const body = (f.bold ? '<b/>' : '') + (f.italic ? '<i/>' : '') + (f.strike ? '<strike/>' : '') + (f.underline ? (f.underline === 'single' ? '<u/>' : tag('u', { val: f.underline })) : '') + (f.vert ? tag('vertAlign', { val: f.vert }) : '') +
    (f.size ? tag('sz', { val: f.size }) : '') + colorXml('color', f.color) + name + (f.family ? tag('family', { val: f.family }) : '') + (f.charset && f.charset !== 1 ? tag('charset', { val: f.charset }) : '') + (f.scheme ? tag('scheme', { val: f.scheme }) : '')
  return run ? `<rPr>${body}</rPr>` : `<font>${body}</font>`
}
/** In a cell, `fg` is the colour of a solid fill; in a differential format, `bg` is. */
export const fillXml = (pattern: string | undefined, fg?: Color, bg?: Color): string => `<fill>${tag('patternFill', { patternType: pattern }, colorXml('fgColor', fg) + colorXml('bgColor', bg))}</fill>`
export const gradientXml = (type: 'linear' | 'path', a: { degree?: number; left?: number; right?: number; top?: number; bottom?: number }, stops: { at: number; color: Color }[]): string =>
  `<fill>${tag('gradientFill', { type: type === 'path' ? 'path' : undefined, degree: a.degree || undefined, left: a.left || undefined, right: a.right || undefined, top: a.top || undefined, bottom: a.bottom || undefined }, stops.map((s) => tag('stop', { position: s.at }, colorXml('color', s.color))).join(''))}</fill>`
export const borderXml = (b: Border): string => `<border${attrs({ diagonalUp: b.up, diagonalDown: b.down })}>${(['left', 'right', 'top', 'bottom', 'diagonal'] as const).map((k) => { const e = b[k]; return e && e.style !== 'none' ? tag(k, { style: e.style }, colorXml('color', e.color)) : `<${k}/>` }).join('')}</border>`
export function alignXml(a: Align): string {
  const o = { horizontal: a.horizontal === 'general' ? undefined : a.horizontal, vertical: a.vertical === 'bottom' ? undefined : a.vertical, textRotation: a.textRotation || undefined, wrapText: a.wrapText, indent: a.indent || undefined, shrinkToFit: a.shrinkToFit, readingOrder: a.readingOrder || undefined, justifyLastLine: a.justifyLastLine }
  return Object.values(o).some((v) => v) ? tag('alignment', o) : ''
}

class Pool {
  readonly list: string[]
  private ids = new Map<string, number>()
  constructor(first: string[] = []) { this.list = []; for (const f of first) this.id(f) }
  id(xml: string): number {
    let i = this.ids.get(xml)
    if (i === undefined) { i = this.list.length; this.list.push(xml); this.ids.set(xml, i) }
    return i
  }
  xml(name: string): string { return this.list.length ? `<${name} count="${this.list.length}">${this.list.join('')}</${name}>` : '' }
}

export interface XfParts { font: string; fill: string; border: string; numFmt: number; align?: string; unlocked?: boolean; hidden?: boolean; style?: number }
export class Styles {
  private fonts: Pool
  private fills = new Pool([fillXml('none'), fillXml('gray125')])
  private borders = new Pool([borderXml({})])
  private numFmts = new Map<string, number>()
  private codes = new Map<number, string>()
  private xfs = new Pool()
  private base: string[] = []
  private named: string[] = []
  readonly dxfs = new Pool()
  constructor(normal: string) { this.fonts = new Pool([normal]) }
  /** Id for a format the file defines. Built-in ones (below 50) keep their numbers unless redefined. */
  format(code: string): number {
    let id = this.numFmts.get(code)
    if (id === undefined) { id = 164 + this.numFmts.size; this.numFmts.set(code, id); this.codes.set(id, code) }
    return id
  }
  private xf(p: XfParts, extra: string): string {
    const inner = (p.align ?? '') + (p.unlocked || p.hidden ? tag('protection', { locked: p.unlocked ? '0' : undefined, hidden: p.hidden }) : '')
    const a = `<xf numFmtId="${p.numFmt}" fontId="${this.fonts.id(p.font)}" fillId="${this.fills.id(p.fill)}" borderId="${this.borders.id(p.border)}"${extra} applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"${p.align ? ' applyAlignment="1"' : ''}${p.unlocked || p.hidden ? ' applyProtection="1"' : ''}`
    return inner ? `${a}>${inner}</xf>` : `${a}/>`
  }
  /** Index for a cell's `s`. */
  cell(p: XfParts): number { return this.xfs.id(this.xf(p, ` xfId="${p.style ?? 0}"`)) }
  /** A named cell style; returns what XfParts.style wants. The first one must be Normal. */
  style(name: string, p: XfParts, a: { builtinId?: number; iLevel?: number; customBuiltin?: boolean; hidden?: boolean } = {}): number {
    const i = this.base.length
    this.base.push(this.xf(p, ''))
    this.named.push(tag('cellStyle', { name, xfId: String(i), builtinId: a.builtinId === undefined ? undefined : String(a.builtinId), iLevel: a.iLevel, customBuiltin: a.customBuiltin, hidden: a.hidden }))
    return i
  }
  xml(): string {
    if (!this.base.length) throw new Error('No Normal style')
    if (!this.xfs.list.length) this.xfs.id(this.base[0].replace(/ applyNumberFormat/, ' xfId="0" applyNumberFormat'))
    const formats = [...this.codes].map(([id, code]) => tag('numFmt', { numFmtId: id, formatCode: encodeXString(code) }))
    return `${XML}<styleSheet xmlns="${MAIN}">${formats.length ? `<numFmts count="${formats.length}">${formats.join('')}</numFmts>` : ''}${this.fonts.xml('fonts')}${this.fills.xml('fills')}${this.borders.xml('borders')}<cellStyleXfs count="${this.base.length}">${this.base.join('')}</cellStyleXfs>${this.xfs.xml('cellXfs')}<cellStyles count="${this.named.length}">${this.named.join('')}</cellStyles>${this.dxfs.xml('dxfs') || '<dxfs count="0"/>'}</styleSheet>`
  }
}

// ---- cells -------------------------------------------------------------------------------------

export interface RowInfo { height?: number; /** The height follows from the contents. */ auto?: boolean; hidden?: boolean; level?: number; collapsed?: boolean; style?: number }
/** What a cell shows: number, text (index into the shared texts, or a formula's result), logical value, error or nothing. */
export type Cached = { n: number } | { s: number } | { str: string } | { b: boolean } | { e: string } | null

/** The rows of a sheet. Cells usually arrive in order; when they do not, a later one for the same place wins. */
export class Rows {
  private rows = new Map<number, { info: string; cols: number[]; xml: string[]; sorted: boolean }>()
  cells = 0
  private row(r: number) {
    let row = this.rows.get(r)
    if (!row) this.rows.set(r, (row = { info: '', cols: [], xml: [], sorted: true }))
    return row
  }
  info(r: number, i: RowInfo): void {
    if (r >= MAX_ROWS) return
    const a = attrs({ s: i.style ? String(i.style) : undefined, customFormat: !!i.style, ht: i.height, customHeight: i.height !== undefined && !i.auto, hidden: i.hidden, outlineLevel: i.level || undefined, collapsed: i.collapsed })
    if (a) this.row(r).info = a
  }
  /** `f`: formula text, or a whole <f> element. */
  cell(r: number, c: number, s: number, v: Cached, f?: string, more = ''): void {
    if (r >= MAX_ROWS || c >= MAX_COLS) return
    const row = this.row(r), last = row.cols.length ? row.cols[row.cols.length - 1] : -1
    let t = '', body = ''
    if (v) {
      if ('n' in v) body = Number.isFinite(v.n) ? `<v>${v.n}</v>` : ''
      else if ('s' in v) { t = ' t="s"'; body = `<v>${v.s}</v>` }
      else if ('str' in v) { t = ' t="str"'; body = `<v>${xmlText(v.str)}</v>` }
      else if ('b' in v) { t = ' t="b"'; body = `<v>${v.b ? 1 : 0}</v>` }
      else { t = ' t="e"'; body = `<v>${escapeXml(v.e)}</v>` }
    }
    if (f !== undefined) body = (f.startsWith('<f') ? f : `<f>${xmlText(f)}</f>`) + body
    if (c <= last) row.sorted = false
    this.cells++
    row.cols.push(c)
    row.xml.push(`<c r="${a1(r, c)}"${s ? ` s="${s}"` : ''}${t}${more}${body ? `>${body}</c>` : '/>'}`)
  }
  *xml(): Generator<string> {
    const order = [...this.rows.keys()]
    for (let i = 1; i < order.length; i++) if (order[i] < order[i - 1]) { order.sort((a, b) => a - b); break }
    let out = ''
    for (const r of order) {
      const row = this.rows.get(r)!
      let xml = row.xml
      if (!row.sorted) { const last = new Map(row.cols.map((c, i) => [c, i])); xml = [...last].sort((a, b) => a[0] - b[0]).map(([, i]) => row.xml[i]) }
      out += `<row r="${r + 1}"${row.info}>${xml.join('')}</row>`
      if (out.length > 1 << 20) { yield out; out = '' }
    }
    yield out
  }
}

/** Shared texts: plain ones and runs with their own formatting. */
export class Texts {
  readonly list: string[] = []
  private plain = new Map<string, number>()
  add(s: string): number {
    let i = this.plain.get(s)
    if (i === undefined) { i = this.list.length; this.list.push(`<si><t xml:space="preserve">${xmlText(s)}</t></si>`); this.plain.set(s, i) }
    return i
  }
  /** `runs`: where each run starts and its <rPr>; text before the first looks like the cell. */
  rich(s: string, runs: { at: number; font: string }[]): number {
    const cuts = runs.filter((r, i) => r.at < s.length && !(runs[i + 1] && runs[i + 1].at <= r.at))
    if (!cuts.length) return this.add(s)
    const piece = (text: string, font: string): string => (text ? `<r>${font}<t xml:space="preserve">${xmlText(text)}</t></r>` : '')
    this.list.push(`<si>${piece(s.slice(0, cuts[0].at), '')}${cuts.map((r, i) => piece(s.slice(r.at, cuts[i + 1]?.at), r.font)).join('')}</si>`)
    return this.list.length - 1
  }
}

// ---- workbook ----------------------------------------------------------------------------------

/** Parts of a worksheet, in the order the file format wants them. */
const SECTIONS = ['sheetPr', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetProtection', 'protectedRanges', 'autoFilter', 'mergeCells', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'drawing', 'tableParts', 'extLst'] as const
type Section = Exclude<(typeof SECTIONS)[number], 'sheetData'>

export class OutSheet {
  state: 'visible' | 'hidden' | 'veryHidden' = 'visible'
  readonly rows = new Rows()
  readonly parts: Partial<Record<Section, string>> = {}
  readonly comments: { row: number; col: number; author: string; text: string }[] = []
  readonly merges: Rect[] = []
  private links: string[] = []
  private rels: string[] = []
  constructor(public name: string) {}
  add(section: Section, xml: string): void { this.parts[section] = (this.parts[section] ?? '') + xml }
  rel(type: string, target: string, external = false): string {
    const id = `rId${this.rels.length + 1}`
    this.rels.push(tag('Relationship', { Id: id, Type: `${DOC_REL}/${type}`, Target: target, TargetMode: external ? 'External' : undefined }))
    return id
  }
  link(at: Rect, to: { url?: string; location?: string; tooltip?: string }): void {
    if (!validRect(at) || (!to.url && !to.location)) return
    const id = to.url ? this.rel('hyperlink', to.url, true) : undefined
    this.links.push(tag('hyperlink', { ref: rectText(at), 'r:id': id, location: to.location || undefined, tooltip: to.tooltip || undefined }))
  }
  finish(index: number, files: Map<string, string[] | string | Uint8Array>): void {
    if (this.links.length) this.parts.hyperlinks = `<hyperlinks>${this.links.join('')}</hyperlinks>`
    if (this.merges.length) this.parts.mergeCells = `<mergeCells count="${this.merges.length}">${this.merges.map((m) => `<mergeCell ref="${rectText(m)}"/>`).join('')}</mergeCells>`
    if (this.comments.length) {
      this.rel('comments', `../comments${index}.xml`)
      const authors = [...new Set(this.comments.map((c) => c.author))]
      files.set(`xl/comments${index}.xml`, `${XML}<comments xmlns="${MAIN}"><authors>${authors.map((a) => `<author>${xmlText(a)}</author>`).join('')}</authors><commentList>${this.comments.map((c) => `<comment ref="${a1(c.row, c.col)}" authorId="${authors.indexOf(c.author)}"><text><t xml:space="preserve">${xmlText(c.text)}</t></text></comment>`).join('')}</commentList></comments>`)
    }
    const xml = [`${XML}<worksheet xmlns="${MAIN}" xmlns:r="${DOC_REL}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">`]
    for (const s of SECTIONS) if (s === 'sheetData') xml.push('<sheetData>', ...this.rows.xml(), '</sheetData>'); else if (this.parts[s]) xml.push(this.parts[s]!)
    xml.push('</worksheet>')
    files.set(`xl/worksheets/sheet${index}.xml`, xml)
    if (this.rels.length) files.set(`xl/worksheets/_rels/sheet${index}.xml.rels`, `${XML}<Relationships xmlns="${PKG_REL}">${this.rels.join('')}</Relationships>`)
  }
}

export interface OutName { name: string; text: string; sheet?: number; hidden?: boolean; comment?: string }
export class OutBook {
  readonly sheets: OutSheet[] = []
  readonly names: OutName[] = []
  /** Other workbooks, by the numbers formulas have for them ('[1]Sheet1'!A1 is the first). */
  readonly links: WorkbookLink[] = []
  readonly texts = new Texts()
  readonly lost = new Lost()
  styles!: Styles
  theme?: string | Uint8Array
  date1904 = false
  activeTab = 0
  /** Attributes of <workbookProtection>, <fileSharing> and <calcPr>. */
  protection?: Record<string, string | undefined>
  sharing?: Record<string, string | boolean | undefined>
  calc: Record<string, string | number | boolean | undefined> = {}
  title = ''
  /** xl/vbaProject.bin is among the files. */
  macros = false
  codeName?: string
  author = ''
  /** Further parts, by their path. */
  readonly files = new Map<string, string[] | string | Uint8Array>()
  readonly types: string[] = []

  /** Excel's rules for sheet names; other programs are less strict. Returns the name used. */
  sheet(name: string): OutSheet {
    let clean = name.replace(/[\\/?*[\]:\u0000]/g, '_').replace(/^'+|'+$/g, '').slice(0, 31) || `Sheet${this.sheets.length + 1}`
    const taken = new Set(this.sheets.map((s) => s.name.toLowerCase()))
    for (let i = 2, base = clean; taken.has(clean.toLowerCase()); i++) clean = `${base.slice(0, 27)} (${i})`.slice(0, 31)
    const s = new OutSheet(clean)
    this.sheets.push(s)
    return s
  }

  async package(): Promise<Uint8Array> {
    if (!this.sheets.length) this.sheet('Sheet1')
    if (this.sheets.every((s) => s.state !== 'visible')) this.sheets[0].state = 'visible'
    const files = this.files
    this.sheets.forEach((s, i) => s.finish(i + 1, files))
    const sheets = this.sheets.map((s, i) => tag('sheet', { name: s.name, sheetId: i + 1, state: s.state === 'visible' ? undefined : s.state, 'r:id': `rId${i + 1}` })).join('')
    const names = this.names.map((n) => `<definedName${attrs({ name: n.name, localSheetId: n.sheet === undefined ? undefined : String(n.sheet), hidden: n.hidden, comment: n.comment })}>${xmlText(n.text)}</definedName>`).join('')
    const n = this.sheets.length, linkRel = (i: number) => n + 5 + i
    files.set('xl/workbook.xml', `${XML}<workbook xmlns="${MAIN}" xmlns:r="${DOC_REL}">${this.sharing ? tag('fileSharing', this.sharing) : ''}<workbookPr${attrs({ date1904: this.date1904, codeName: this.codeName })}/>${this.protection ? tag('workbookProtection', this.protection) : ''}<bookViews><workbookView activeTab="${this.activeTab < this.sheets.length ? this.activeTab : 0}"/></bookViews><sheets>${sheets}</sheets>${this.links.length ? `<externalReferences>${this.links.map((_, i) => tag('externalReference', { 'r:id': `rId${linkRel(i)}` })).join('')}</externalReferences>` : ''}${names ? `<definedNames>${names}</definedNames>` : ''}${tag('calcPr', { calcId: 191029, ...this.calc })}</workbook>`)
    const rel = (id: number, type: string, target: string) => tag('Relationship', { Id: `rId${id}`, Type: `${DOC_REL}/${type}`, Target: target })
    this.links.forEach((link, i) => {
      const part = `xl/externalLinks/externalLink${i + 1}.xml`, { xml, rels } = linkPart(link, undefined)
      files.set(part, xml)
      files.set(`xl/externalLinks/_rels/externalLink${i + 1}.xml.rels`, `${XML}<Relationships xmlns="${PKG_REL}">${rels.map((r) => tag('Relationship', { Id: r.id, Type: r.type, Target: r.target, TargetMode: 'External' })).join('')}</Relationships>`)
      this.types.push(`<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>`)
    })
    files.set('xl/_rels/workbook.xml.rels', `${XML}<Relationships xmlns="${PKG_REL}">${this.sheets.map((_, i) => rel(i + 1, 'worksheet', `worksheets/sheet${i + 1}.xml`)).join('')}${rel(n + 1, 'styles', 'styles.xml')}${rel(n + 2, 'sharedStrings', 'sharedStrings.xml')}${this.theme ? rel(n + 3, 'theme', 'theme/theme1.xml') : ''}${this.macros ? `<Relationship Id="rId${n + 4}" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>` : ''}${this.links.map((_, i) => rel(linkRel(i), 'externalLink', `externalLinks/externalLink${i + 1}.xml`)).join('')}</Relationships>`)
    if (this.theme) files.set('xl/theme/theme1.xml', this.theme)
    files.set('xl/styles.xml', this.styles.xml())
    files.set('xl/sharedStrings.xml', [`${XML}<sst xmlns="${MAIN}" uniqueCount="${this.texts.list.length}">`, ...this.texts.list, '</sst>'])
    files.set('docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">${this.title ? `<dc:title>${xmlText(this.title)}</dc:title>` : ''}${this.author ? `<dc:creator>${xmlText(this.author)}</dc:creator>` : ''}</cp:coreProperties>`)
    files.set('_rels/.rels', `${XML}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${DOC_REL}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`)
    const type = (part: string, kind: string) => `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.${kind}+xml"/>`
    files.set('[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${['png', 'jpeg', 'jpg', 'gif', 'bmp', 'emf', 'wmf', 'svg'].map((e) => `<Default Extension="${e}" ContentType="image/${e === 'jpg' ? 'jpeg' : e === 'emf' || e === 'wmf' ? `x-${e}` : e === 'svg' ? 'svg+xml' : e}"/>`).join('')}${this.macros ? '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/><Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>' : type('xl/workbook.xml', 'spreadsheetml.sheet.main')}${this.sheets.map((s, i) => type(`xl/worksheets/sheet${i + 1}.xml`, 'spreadsheetml.worksheet') + (s.comments.length ? type(`xl/comments${i + 1}.xml`, 'spreadsheetml.comments') : '')).join('')}${type('xl/styles.xml', 'spreadsheetml.styles')}${type('xl/sharedStrings.xml', 'spreadsheetml.sharedStrings')}${this.theme ? type('xl/theme/theme1.xml', 'theme') : ''}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${this.types.join('')}</Types>`)
    const zip = new JSZip(), encoder = new TextEncoder()
    for (const [name, data] of files) zip.file(name, data instanceof Uint8Array ? data : concat((Array.isArray(data) ? chunks(data) : [data]).map((s) => encoder.encode(s))))
    return zip.generateAsync({ type: 'uint8array', compression: 'STORE' })
  }
}
/** Joins small strings so that they are not encoded one by one. */
function* chunksOf(list: string[]): Generator<string> {
  let out = ''
  for (const s of list) { out += s; if (out.length > 1 << 20) { yield out; out = '' } }
  yield out
}
const chunks = (list: string[]): string[] => [...chunksOf(list)]
export function concat(parts: Uint8Array[]): Uint8Array {
  if (parts.length === 1) return parts[0]
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const p of parts) { out.set(p, at); at += p.length }
  return out
}

export const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
export const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
export const DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'

// ---- what did not come over ----------------------------------------------------------------------

const LOST = {
  macros: ['macros', 'macros'], charts: ['a chart', 'charts'], chartSheets: ['a chart sheet', 'chart sheets'], pivots: ['a PivotTable (its cells are there)', 'PivotTables (their cells are there)'],
  pictures: ['a picture', 'pictures'], objects: ['a shape or control', 'shapes and controls'], links: ['a formula with data of another program or file that could not be read (its value is there)', 'formulas with data of other programs or files that could not be read (their values are there)'],
  formulas: ['a formula Mythra Ledger cannot read (its value is there)', 'formulas Mythra Ledger cannot read (their values are there)'], macroSheets: ['a macro or dialog sheet', 'macro and dialog sheets'],
  rules: ['a conditional format', 'conditional formats'], slicers: ['a slicer', 'slicers'], tables: ['a table (its cells are there)', 'tables (their cells are there)'], scenarios: ['a scenario', 'scenarios'], connections: ['data connections', 'data connections'], sparklines: ['sparklines', 'sparklines'], damaged: ['a damaged part of the file', 'damaged parts of the file']
} as const
export type LostKind = keyof typeof LOST

/** Counts what a reader leaves out, for one notice to the user. */
export class Lost {
  private counts = new Map<LostKind, number>()
  add(kind: LostKind, n = 1): void { if (n > 0) this.counts.set(kind, (this.counts.get(kind) ?? 0) + n) }
  count(kind: LostKind): number { return this.counts.get(kind) ?? 0 }
  /** "2 charts", "macros" ... */
  list(): string[] {
    return (Object.keys(LOST) as LostKind[]).filter((k) => this.counts.has(k)).map((k) => { const n = this.counts.get(k)!; return n === 1 || LOST[k][0] === LOST[k][1] ? LOST[k][0] : `${n} ${LOST[k][1]}` })
  }
}
