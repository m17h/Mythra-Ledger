/** Workbooks as OpenDocument spreadsheets (.ods), for Excel, LibreOffice and Google Sheets. */
import JSZip from 'jszip'
import { formatAddress, MAX_COLS, MAX_ROWS, parseAddress, type RangeAddress } from '../../model/address'
import { formatCellValue, isDateFormat, isTimeFormat } from '../../format'
import { ICON_SET_SIZES } from '../../format/conditional'
import { mapStructured, structuredToA1 } from '../../engine/structured'
import { findCellStyle, NORMAL } from '../../model/cellStyles'
import { isTableFormula } from '../../model/dataTable'
import { normalizeGroups } from '../../model/outline'
import { heightInPoints, isAutoHeight } from '../../model/rowHeight'
import { runsOf, segments } from '../../model/richText'
import { resolveColor, resolveStyle } from '../../model/theme'
import { SNAP_ERR, SNAP_FALSE, SNAP_NUM, SNAP_SPILLED, SNAP_STR, SNAP_TRUE, type Sheet } from '../../model/sheet'
import type { DeepReadonly } from '../../model/styles'
import type { CellStyle, CellValue, ConditionalFormatRule, DataValidation, FontStyle, RowColGroup } from '../../model/types'
import type { Workbook } from '../../model/workbook'
import { paperOf } from '../../print/paper'
import { attrs, concat, plainXml, XML } from './package'
import { changesXml, fontLook, lookOf, lookXml, ncName, NumberStyles, plainFill, pt, type Look } from './odsLook'
import { odsFilterXml } from './odsFilter'
import { duration, serial } from './odsTime'
import { linkRefs } from '../../links/text'
import { linkIri, rangeToOpen, toOpen } from './openFormula'
import { modelFormulas } from '../fileFormulas'

export interface OdsOptions { activeSheetId?: string }
export interface OdsExport {
  bytes: Uint8Array
  /** What the file does not have, in words for one notice. */
  lost: string[]
}

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" xmlns:ooo="http://openoffice.org/2004/office" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" office:version="1.3"'

const LOST = {
  charts: ['1 chart', 'charts'], pictures: ['1 picture', 'pictures'], pivots: ['1 PivotTable (its cells are there)', 'PivotTables (their cells are there)'], sparklines: ['sparklines', 'sparklines'], scenarios: ['1 scenario', 'scenarios'],
  tables: ['1 table (its cells and filter buttons are there)', 'tables (their cells are there)'], formulas: ['1 formula (its value is there)', 'formulas (their values are there)'], hidden: ['1 hidden formula (its value is there)', 'hidden formulas (their values are there)'],
  rules: ['1 conditional format', 'conditional formats'], checks: ['1 data validation rule', 'data validation rules'], filters: ['1 filter condition (its rows stay hidden)', 'filter conditions (their rows stay hidden)'],
  names: ['1 defined name', 'defined names'], fills: ['gradient and pattern fills (saved as plain colors)', 'gradient and pattern fills (saved as plain colors)'], breaks: ['page breaks', 'page breaks'], ranges: ['ranges that may be edited on a protected sheet', 'ranges that may be edited on a protected sheet'],
  passwords: ['1 protection password (the protection is there, without it)', 'protection passwords (the protection is there, without them)']
} as const
type LostKind = keyof typeof LOST

const DAY = 86_400_000
const pad = (n: number, w = 2): string => String(n).padStart(w, '0')
/** Hours, minutes and seconds of a part of a day; `carry` when it rounds up to a whole one. */
function clock(part: number): { h: number; m: number; s: string; carry: boolean } {
  let n = Math.round(part * 86400e3)
  const carry = n >= 86400e3
  if (carry) n = 0
  // Excel takes the digits after the point for thousandths, however many there are.
  return { h: Math.floor(n / 3600e3), m: Math.floor(n / 60e3) % 60, s: pad(Math.floor(n / 1000) % 60) + (n % 1000 ? `.${pad(n % 1000, 3)}` : ''), carry }
}
/** ISO forms are only used when they mean exactly the number that is there. */
function dateText(n: number): string | undefined {
  if (n < 1 || n >= 2958466 || (n >= 60 && n < 61)) return undefined
  const t = clock(n - Math.floor(n)), day = Math.floor(n) + (t.carry ? 1 : 0), d = new Date((day < 60 ? day + 1 - 25569 : day - 25569) * DAY)
  const text = `${pad(d.getUTCFullYear(), 4)}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}T${pad(t.h)}:${pad(t.m)}:${t.s}`
  return serial(text, false) === n ? text : undefined
}
function timeText(n: number): string | undefined {
  if (n < 0 || n > 1e5) return undefined
  const t = clock(n - Math.floor(n)), text = `PT${pad((Math.floor(n) + (t.carry ? 1 : 0)) * 24 + t.h)}H${pad(t.m)}M${t.s}S`
  return duration(text) === n ? text : undefined
}

/** Text with the white space XML would swallow. */
const spaced = (s: string): string => plainXml(s).replace(/^ | $| {2,}/g, (x) => (x.length > 1 ? ` <text:s${attrs({ 'text:c': x.length > 2 ? x.length - 1 : undefined })}/>` : '<text:s/>')).replace(/\t/g, '<text:tab/>')
const paragraphs = (s: string): string => s.split(/\r\n|\r|\n/).map((l) => `<text:p>${spaced(l)}</text:p>`).join('')

/** Numbered texts, each kept once. */
class Pool {
  private map = new Map<string, string>()
  xml = ''
  constructor(private prefix: string) {}
  id(key: string, make: (name: string) => string): string {
    let name = this.map.get(key)
    if (name === undefined) { this.map.set(key, (name = this.prefix + (this.map.size + 1))); this.xml += make(name) }
    return name
  }
}
class Text {
  parts: Uint8Array[] = []
  private buf = ''
  private enc = new TextEncoder()
  add(s: string): void { this.buf += s; if (this.buf.length > 1 << 20) this.flush() }
  flush(): void { if (this.buf) { this.parts.push(this.enc.encode(this.buf)); this.buf = '' } }
}

interface Overlay { rect: RangeAddress; rule?: number; check?: string }
interface CellOut { col: number; own: number; value: CellValue; formula?: string; array?: RangeAddress; spilled: boolean }

export async function exportOds(wb: Workbook, options: OdsOptions = {}): Promise<OdsExport> {
  wb.endTrial()
  return new Writer(wb, options).write()
}

class Writer {
  /** A sheet that only holds a chart has nothing this file could show. */
  private get sheets(): Sheet[] { const list = this.wb.sheets.filter((s) => !s.props.chartSheet); return list.length ? list : this.wb.sheets }
  private lost = new Map<LostKind, number>()
  private numbers = new NumberStyles()
  private common = ''
  private rules = new Pool('cf')
  private cells = new Pool('ce')
  private rows = new Pool('ro')
  private cols = new Pool('co')
  private texts = new Pool('T')
  private checks = new Pool('val')
  private sheetStyles = ''
  private layouts = ''
  private masters = ''
  private fonts = new Set<string>()
  private base: DeepReadonly<FontStyle>
  private normal: Look
  private named = new Map<string, { id: string; look: Look }>()
  private kinds = new Map<string, 'date' | 'time' | 'percentage' | 'currency' | 'float'>()
  private out = new Text()

  constructor(private wb: Workbook, private options: OdsOptions) {
    this.fileFormula = modelFormulas(wb)
    this.base = resolveStyle({ font: wb.props.defaultFont }, wb.theme).font!
    const normal = findCellStyle(wb.props, NORMAL.name)?.style ?? {}
    this.normal = this.look(resolveStyle(normal, wb.theme))
    this.named.set('Default', { id: 'Default', look: this.normal })
    this.common += `<style:style${attrs({ 'style:name': 'Default', 'style:family': 'table-cell', 'style:data-style-name': this.numbers.name(normal.numberFormat) })}>${lookXml(this.normal)}</style:style>`
  }
  private miss(kind: LostKind, n = 1): void { if (n > 0) this.lost.set(kind, (this.lost.get(kind) ?? 0) + n) }
  private look(s: DeepReadonly<CellStyle>): Look { const l = lookOf(s, this.base); this.fonts.add(l.text['style:font-name']); return l }

  // ---- styles ----
  private parent(name: string | undefined): { id: string; look: Look } {
    const s = name === undefined ? undefined : findCellStyle(this.wb.props, name)
    if (!s || s.builtinId === 0) return this.named.get('Default')!
    let p = this.named.get(s.name)
    if (!p) {
      const style = resolveStyle(s.style, this.wb.theme)
      p = { id: ncName(s.name), look: this.look(style) }
      this.named.set(s.name, p)
      this.common += `<style:style${attrs({ 'style:name': p.id, 'style:display-name': s.name, 'style:family': 'table-cell', 'style:parent-style-name': 'Default', 'style:data-style-name': this.numbers.name(style.numberFormat) })}>${lookXml(p.look, this.normal)}</style:style>`
    }
    return p
  }
  /** Name of the automatic style for a style of the model, with the rules that apply to the cell. */
  private cellStyle(id: number, rules: number[], maps: string[]): string {
    return this.cells.id(`${id}|${rules.map((i) => maps[i]).join('|')}`, (name) => {
      const own = this.wb.styles.get(id), style = resolveStyle(own, this.wb.theme), parent = this.parent(own.named)
      if (style.fill?.gradient || (style.fill?.pattern && style.fill.pattern !== 'solid')) this.lost.set('fills', 1)
      return `<style:style${attrs({ 'style:name': name, 'style:family': 'table-cell', 'style:parent-style-name': parent.id, 'style:data-style-name': this.numbers.name(style.numberFormat) })}>${lookXml(this.look(style), parent.look)}${rules.map((i) => maps[i]).join('')}</style:style>`
    })
  }
  private ruleStyle(s: DeepReadonly<CellStyle>): string {
    const style = resolveStyle(s, this.wb.theme), xml = changesXml(style), data = style.numberFormat && style.numberFormat !== 'General' ? this.numbers.name(style.numberFormat) : undefined
    if (style.fill && !plainFill(style)) this.lost.set('fills', 1)
    return this.rules.id(`${data}|${xml}`, (name) => `<style:style${attrs({ 'style:name': name, 'style:family': 'table-cell', 'style:parent-style-name': 'Default', 'style:data-style-name': data })}>${xml}</style:style>`)
  }
  private kind(code: string | undefined): 'date' | 'time' | 'percentage' | 'currency' | 'float' {
    const key = code ?? 'General'
    let k = this.kinds.get(key)
    if (!k) { const n = this.numbers.kind(key); this.kinds.set(key, (k = isTimeFormat(key) && n !== 'date' ? 'time' : isDateFormat(key) ? 'date' : n === 'percentage' || n === 'currency' ? n : 'float')) }
    return k
  }

  // ---- formulas ----
  private fileFormula: ReturnType<typeof modelFormulas>
  /** Table references as plain ones: tables are no part of the format. */
  private plain(formula: string, sheet: Sheet | undefined, row: number | null): string {
    const tables = this.sheets.flatMap((s) => s.props.tables.map((t) => ({ s, t })))
    if (!tables.length || !/[[\w]/.test(formula)) return formula
    const find = (name: string | undefined) => tables.find((x) => x.t.name.toLowerCase() === name?.toLowerCase())
    return mapStructured(formula, (spec) => { const x = find(spec.table); return x ? structuredToA1(x.t, spec, row, x.s === sheet ? undefined : x.s.name) : null }, (name) => !!find(name))
  }
  private open(formula: string, sheet: Sheet | undefined, row: number | null): string | undefined {
    const f = toOpen(this.plain(formula, sheet, row), this.wb.links)
    if (f !== undefined) for (const { link } of linkRefs(formula)) this.linked.add(link - 1)
    return f
  }
  /** Links that formulas in the file have. */
  private linked = new Set<number>()
  /** Their values, as sheets nobody sees: `'file:///C:/x.ods'#Sheet1`. */
  private linkedSheets(): void {
    const done = new Set<string>()
    for (const i of [...this.linked].sort((a, b) => a - b)) for (const s of this.wb.links[i]?.sheets ?? []) {
      const iri = linkIri(this.wb.links[i]), name = `'${iri}'#${s.name}`, c = s.cells
      if (!c || done.has(name)) continue
      done.add(name)
      this.out.add(`<table:table${attrs({ 'table:name': name, 'table:print': 'false', 'table:style-name': 'ta_extref' })}><table:table-source${attrs({ 'xlink:type': 'simple', 'xlink:href': iri, 'table:table-name': s.name, 'table:mode': 'copy-results-only' })}/><table:table-column${attrs({ 'table:number-columns-repeated': c.cols.reduce((a, b) => Math.max(a, b), 0) + 1 })}/>`)
      let next = 0
      for (let k = 0; k < c.rows.length;) {
        const row = c.rows[k]
        if (row > next) this.out.add(`<table:table-row${attrs({ 'table:number-rows-repeated': row - next })}><table:table-cell/></table:table-row>`)
        this.out.add('<table:table-row>')
        for (let col = 0; k < c.rows.length && c.rows[k] === row; k++) {
          if (c.cols[k] > col) this.out.add(`<table:table-cell${attrs({ 'table:number-columns-repeated': c.cols[k] - col })}/>`)
          const v = c.values[k], text = typeof v === 'object' && v ? v.code : String(v)
          this.out.add(`<table:table-cell${attrs(typeof v === 'number' ? { 'office:value-type': 'float', 'office:value': text } : typeof v === 'boolean' ? { 'office:value-type': 'boolean', 'office:boolean-value': text } : { 'office:value-type': 'string', 'office:string-value': text, 'calcext:value-type': typeof v === 'object' ? 'error' : undefined })}>${paragraphs(typeof v === 'boolean' ? text.toUpperCase() : text)}</table:table-cell>`)
          col = c.cols[k] + 1
        }
        this.out.add('</table:table-row>')
        next = row + 1
      }
      this.out.add(`${c.rows.length ? '' : '<table:table-row><table:table-cell/></table:table-row>'}</table:table>`)
    }
  }
  /** A formula inside a condition. */
  private inner(formula: string, sheet: Sheet, row: number): string {
    const f = this.open(formula.replace(/^=/, ''), sheet, row)
    if (f === undefined) throw new Error('formula')
    return f.slice(4)
  }

  // ---- the parts of the file ----
  async write(): Promise<OdsExport> {
    const { wb } = this, visible = this.sheets
    this.miss('charts', wb.sheets.length - visible.length)
    const it = wb.props.iterativeCalc
    this.out.add(`<office:spreadsheet${attrs({ 'table:structure-protected': wb.props.protection?.structure ? 'true' : undefined })}><table:calculation-settings table:case-sensitive="false" table:search-criteria-must-apply-to-whole-cell="true" table:use-wildcards="true" table:use-regular-expressions="false" table:automatic-find-labels="false">${it?.enabled ? `<table:iteration${attrs({ 'table:status': 'enable', 'table:steps': it.maxIterations, 'table:maximum-difference': it.maxChange })}/>` : ''}</table:calculation-settings>`)
    if (wb.props.protection?.password) this.miss('passwords')
    // Validation rules come before the sheets that use them.
    const checks = new Map(visible.map((s) => [s, this.validations(s)]))
    if (this.checks.xml) this.out.add(`<table:content-validations>${this.checks.xml}</table:content-validations>`)
    visible.forEach((s, i) => this.sheet(s, i, checks.get(s)!))
    const names = this.names(undefined)
    if (this.linked.size) {
      this.sheetStyles += '<style:style style:name="ta_extref" style:family="table"><style:table-properties table:display="false"/></style:style>'
      this.linkedSheets()
    }
    if (names) this.out.add(`<table:named-expressions>${names}</table:named-expressions>`)
    const lists = visible.map((s) => this.lists(s)).join('')
    if (lists) this.out.add(`<table:database-ranges>${lists}</table:database-ranges>`)
    this.out.add('</office:spreadsheet></office:body></office:document-content>')
    this.out.flush()

    const enc = new TextEncoder(), faces = `<office:font-face-decls>${[...this.fonts].map((f) => `<style:font-face${attrs({ 'style:name': f, 'svg:font-family': /^[\w-]+$/.test(f) ? f : `'${f.replace(/'/g, '')}'` })}/>`).join('')}</office:font-face-decls>`
    const head = `${XML}<office:document-content ${NS}>${faces}<office:automatic-styles>${this.cells.xml}${this.cols.xml}${this.rows.xml}${this.sheetStyles}${this.texts.xml}</office:automatic-styles><office:body>`
    const files: [string, Uint8Array, string][] = [
      ['content.xml', concat([enc.encode(head), ...this.out.parts]), 'text/xml'],
      ['styles.xml', enc.encode(`${XML}<office:document-styles ${NS}>${faces}<office:styles>${this.numbers.xml}${this.common}${this.rules.xml}</office:styles><office:automatic-styles>${this.layouts}</office:automatic-styles><office:master-styles>${this.masters}</office:master-styles></office:document-styles>`), 'text/xml'],
      ['meta.xml', enc.encode(`${XML}<office:document-meta ${NS}><office:meta><meta:generator>MythraLedger</meta:generator>${wb.props.title ? `<dc:title>${plainXml(wb.props.title)}</dc:title>` : ''}</office:meta></office:document-meta>`), 'text/xml'],
      ['settings.xml', enc.encode(this.settings()), 'text/xml']
    ]
    const type = 'application/vnd.oasis.opendocument.spreadsheet', zip = new JSZip()
    // First, and not compressed: programs recognise the file by it.
    zip.file('mimetype', type, { compression: 'STORE' })
    for (const [name, data] of files) zip.file(name, data)
    zip.file('META-INF/manifest.xml', `${XML}<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${type}"/>${files.map(([n, , t]) => `<manifest:file-entry manifest:full-path="${n}" manifest:media-type="${t}"/>`).join('')}</manifest:manifest>`, { createFolders: false })
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } })
    return { bytes, lost: (Object.keys(LOST) as LostKind[]).filter((k) => this.lost.has(k)).map((k) => { const n = this.lost.get(k)!; return n === 1 || LOST[k][0] === LOST[k][1] ? LOST[k][0] : `${n} ${LOST[k][1]}` }) }
  }

  private settings(): string {
    const item = (name: string, type: string, v: string | number | boolean) => `<config:config-item config:name="${name}" config:type="${type}">${plainXml(String(v))}</config:config-item>`
    const tables = this.sheets.map((s) => {
      const p = s.props, x = p.freeze?.cols ?? 0, y = p.freeze?.rows ?? 0
      return `<config:config-item-map-entry${attrs({ 'config:name': p.name })}>${item('HorizontalSplitMode', 'short', x ? 2 : 0)}${item('VerticalSplitMode', 'short', y ? 2 : 0)}${item('HorizontalSplitPosition', 'int', x)}${item('VerticalSplitPosition', 'int', y)}${item('ActiveSplitRange', 'short', x && y ? 3 : x ? 1 : 2)}${item('PositionLeft', 'int', 0)}${item('PositionRight', 'int', x)}${item('PositionTop', 'int', 0)}${item('PositionBottom', 'int', y)}${item('ZoomType', 'short', 0)}${item('ZoomValue', 'int', Math.round(p.zoom * 100))}${item('ShowGrid', 'boolean', p.showGridlines !== false)}${item('HasColumnRowHeaders', 'boolean', p.showHeaders !== false)}</config:config-item-map-entry>`
    }).join('')
    const active = this.sheets.find((s) => s.id === this.options.activeSheetId) || this.sheets.find((s) => !s.props.hidden) || this.sheets[0]
    return `${XML}<office:document-settings ${NS}><office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>${item('ViewId', 'string', 'view1')}<config:config-item-map-named config:name="Tables">${tables}</config:config-item-map-named>${item('ActiveTable', 'string', active?.name ?? '')}</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>`
  }

  private names(scope: Sheet | undefined): string {
    const { printTitlesCols: cols, printTitlesRows: rows } = scope?.props.print ?? {}
    // Excel wants a name for the titles; other programs take them from the header rows and columns.
    let xml = ''
    if (scope && (cols || rows)) {
      const list = [cols && { r1: 0, r2: MAX_ROWS - 1, c1: cols[0], c2: cols[1] }, rows && { r1: rows[0], r2: rows[1], c1: 0, c2: MAX_COLS - 1 }].filter((r) => !!r).map((r) => rangeToOpen(scope.name, r, true)), name = { 'table:name': 'Print_Titles', 'table:base-cell-address': home(scope) }
      xml = list.length === 1 ? `<table:named-range${attrs({ ...name, 'table:cell-range-address': list[0] })}/>` : `<table:named-expression${attrs({ ...name, 'table:expression': `of:=${list.map((r) => `[${r}]`).join('~')}` })}/>`
    }
    for (const n of this.wb.names.values()) {
      if (n.hidden || n.scopeSheetId !== scope?.id) continue
      const f = this.open(n.formula, undefined, null), base = home(scope ?? this.sheets[0])
      if (f === undefined) { this.miss('names'); continue }
      const range = /^of:=\[([^[\]]+)\]$/.exec(f)?.[1]
      xml += range && !range.includes('#') ? `<table:named-range${attrs({ 'table:name': n.name, 'table:base-cell-address': base, 'table:cell-range-address': range })}/>` : `<table:named-expression${attrs({ 'table:name': n.name, 'table:base-cell-address': base, 'table:expression': f })}/>`
    }
    return xml
  }

  /** Filter buttons and what they hide. */
  private lists(s: Sheet): string {
    const p = s.props, one = (name: string | undefined, r: RangeAddress, buttons: boolean, xml: string) => `<table:database-range${attrs({ 'table:name': name, 'table:target-range-address': rangeToOpen(s.name, rectOf(r)), 'table:display-filter-buttons': buttons ? 'true' : undefined })}>${xml}</table:database-range>`
    const filter = (r: RangeAddress, columns: Parameters<typeof odsFilterXml>[0], offset: number) => { const f = odsFilterXml(columns, offset); this.miss('filters', f.lost); return { r, xml: f.xml } }
    let xml = '', shown = !!p.autoFilter
    // Excel only takes a filter from a list without a name.
    if (p.autoFilter) { const f = filter(p.autoFilter.range, p.autoFilter.columns, p.autoFilter.range.start.col); xml += one(undefined, f.r, true, f.xml) }
    for (const t of p.tables) {
      const buttons = t.headerRow && t.filterButton !== false, area = { start: t.range.start, end: { ...t.range.end, row: t.range.end.row - (t.totalsRow ? 1 : 0) } }
      xml += one(buttons && !shown ? undefined : t.name, area, buttons, t.filter ? filter(area, t.filter.columns, 0).xml : '')
      shown ||= buttons
    }
    this.miss('tables', p.tables.length)
    return xml
  }

  private validations(s: Sheet): Overlay[] {
    const out: Overlay[] = []
    for (const v of s.props.dataValidations) {
      if (!v.ranges.length) continue
      const at = v.ranges[0].start
      let condition: string | undefined
      try { condition = this.condition(v, s, at.row) } catch { this.miss('checks'); continue }
      const base = cellText(s, at), body = `<table:help-message${attrs({ 'table:title': v.promptTitle || undefined, 'table:display': 'true' })}>${v.prompt ? paragraphs(v.prompt) : ''}</table:help-message><table:error-message${attrs({ 'table:message-type': v.errorStyle ?? 'stop', 'table:title': v.errorTitle || undefined, 'table:display': String(v.showErrorAlert !== false) })}>${v.errorMessage ? paragraphs(v.errorMessage) : ''}</table:error-message>`
      const id = this.checks.id(v.id + s.id, (name) => `<table:content-validation${attrs({ 'table:name': name, 'table:condition': condition, 'table:allow-empty-cell': String(v.allowBlank !== false), 'table:base-cell-address': base, 'table:display-list': v.type === 'list' ? (v.showDropdown === false ? 'none' : 'unsorted') : undefined })}>${body}</table:content-validation>`)
      for (const r of v.ranges) out.push({ rect: r, check: id })
    }
    return out
  }
  private condition(v: DeepReadonly<DataValidation>, s: Sheet, row: number): string | undefined {
    const f = (i: number) => this.inner(v.formulas[i] ?? '', s, row)
    if (v.type === 'any') return undefined
    if (v.type === 'custom') return `of:is-true-formula(${f(0)})`
    if (v.type === 'list') {
      const text = v.formulas[0] ?? '', quoted = /^"(.*)"$/s.exec(text)?.[1].replace(/""/g, '"')
      const list = quoted ?? (/^=|[$!(]|^[A-Z]{1,3}\d+(:|$)/.test(text) || !text.includes(',') ? undefined : text)
      return `of:cell-content-is-in-list(${list !== undefined ? list.split(',').map((x) => `"${x.trim().replace(/"/g, '""')}"`).join(';') : f(0)})`
    }
    const op = v.operator ?? 'between', compare = { equal: '=', notEqual: '!=', greaterThan: '>', lessThan: '<', greaterThanOrEqual: '>=', lessThanOrEqual: '<=', between: '', notBetween: '' }[op], text = v.type === 'textLength'
    const test = compare ? `cell-content${text ? '-text-length' : ''}()${compare}${f(0)}` : `cell-content${text ? '-text-length' : ''}-is-${op === 'between' ? '' : 'not-'}between(${f(0)},${f(1)})`
    return text ? `of:${test}` : `of:cell-content-is-${{ whole: 'whole-number', decimal: 'decimal-number', date: 'date', time: 'time' }[v.type]}() and ${test}`
  }

  /** Rules of a sheet: as maps of the cells' styles, which every program reads, and as LibreOffice's own, which know more kinds. */
  private conditional(s: Sheet): { maps: string[]; overlays: Overlay[]; xml: string } {
    const maps: string[] = [], overlays: Overlay[] = []
    let xml = ''
    for (const cf of [...s.props.conditionalFormats].sort((a, b) => a.priority - b.priority)) {
      if (!cf.ranges.length) continue
      const at = cf.ranges[0].start, base = cellText(s, at)
      let own = '', maptext = ''
      for (const rule of cf.rules) {
        try {
          if (rule.type === 'colorScale' || rule.type === 'dataBar' || rule.type === 'iconSet') { own += this.graphic(rule); continue }
          const style = this.ruleStyle(rule.style), c = this.ruleTexts(rule, s, at.row, formatAddress(at), cf.ranges)
          maptext += `<style:map${attrs({ 'style:condition': c.map, 'style:apply-style-name': style, 'style:base-cell-address': base })}/>`
          own += `<calcext:condition${attrs({ 'calcext:apply-style-name': style, 'calcext:value': c.own, 'calcext:base-cell-address': base })}/>`
        } catch { this.miss('rules') }
      }
      if (maptext) { maps.push(maptext); for (const rect of cf.ranges) overlays.push({ rect, rule: maps.length - 1 }) }
      if (own) xml += `<calcext:conditional-format${attrs({ 'calcext:target-range-address': cf.ranges.map((r) => rangeToOpen(s.name, rectOf(r))).join(' ') })}>${own}</calcext:conditional-format>`
    }
    return { maps, overlays, xml: xml && `<calcext:conditional-formats>${xml}</calcext:conditional-formats>` }
  }
  private ruleTexts(r: Exclude<ConditionalFormatRule, { type: 'colorScale' | 'dataBar' | 'iconSet' }>, s: Sheet, row: number, cell: string, ranges: readonly RangeAddress[]): { map: string; own: string } {
    const f = (x: string) => this.inner(x, s, row), truth = (x: string, own?: string) => { const t = f(x); return { map: `of:is-true-formula(${t})`, own: own ?? `formula-is(${t})` } }
    const all = ranges.map((x) => formatAddress(x.start).replace(/([A-Z]+)(\d+)/, '$$$1$$$2') + ':' + formatAddress(x.end).replace(/([A-Z]+)(\d+)/, '$$$1$$$2')).join(','), text = 'text' in r ? `"${r.text.replace(/"/g, '""')}"` : ''
    switch (r.type) {
      case 'cellIs': {
        const v = r.values.map(f), op = { equal: '=', notEqual: '!=', greaterThan: '>', lessThan: '<', greaterThanOrEqual: '>=', lessThanOrEqual: '<=', between: '', notBetween: '' }[r.operator]
        if (op) return { map: `of:cell-content()${op}${v[0]}`, own: `${op}${v[0]}` }
        const no = r.operator === 'between' ? '' : 'not-'
        return { map: `of:cell-content-is-${no}between(${v[0]},${v[1]})`, own: `${no}between(${v[0]},${v[1]})` }
      }
      case 'expression': return truth(r.formula)
      case 'containsText': return r.operator === 'contains' ? truth(`NOT(ISERROR(SEARCH(${text},${cell})))`, `contains-text(${text})`) : r.operator === 'notContains' ? truth(`ISERROR(SEARCH(${text},${cell}))`, `not-contains-text(${text})`) : r.operator === 'beginsWith' ? truth(`LEFT(${cell},LEN(${text}))=${text}`, `begins-with(${text})`) : truth(`RIGHT(${cell},LEN(${text}))=${text}`, `ends-with(${text})`)
      case 'blanks': return truth(`LEN(TRIM(${cell}))${r.not ? '>' : '='}0`)
      case 'duplicateValues': return truth(`AND(NOT(ISBLANK(${cell})),${all.split(',').map((a) => `COUNTIF(${a},${cell})`).join('+')}${r.unique ? '=' : '>'}1)`, r.unique ? 'unique' : 'duplicate')
      case 'aboveAverage': return truth(`AND(ISNUMBER(${cell}),${cell}${r.below ? '<' : '>'}AVERAGE(${all}))`, `${r.below ? 'below' : 'above'}-average`)
      case 'top10': {
        const list = ranges.length > 1 ? `(${all})` : all, n = r.percent ? `MAX(1,INT(COUNT(${all})*${r.rank}/100))` : `MIN(${r.rank},COUNT(${all}))`
        return truth(`AND(ISNUMBER(${cell}),${cell}${r.bottom ? `<=SMALL(${list},${n})` : `>=LARGE(${list},${n})`})`, `${r.bottom ? 'bottom' : 'top'}-${r.percent ? 'percent' : 'elements'}(${r.rank})`)
      }
    }
  }
  private graphic(r: Extract<ConditionalFormatRule, { type: 'colorScale' | 'dataBar' | 'iconSet' }>): string {
    const color = (c: string) => (resolveColor(c, this.wb.theme.colors) ?? '#000000').slice(0, 7)
    if (r.type === 'colorScale') return `<calcext:color-scale>${r.stops.map((stop, i) => {
      const [type, value] = stop.split(/:(.*)/s), kind = { min: 'minimum', max: 'maximum', percentile: 'percentile', percent: 'percent', num: 'number' }[type]
      if (!kind) throw new Error('stop')
      return `<calcext:color-scale-entry${attrs({ 'calcext:value': value ?? '0', 'calcext:type': kind, 'calcext:color': color(r.colors[i]) })}/>`
    }).join('')}</calcext:color-scale>`
    if (r.type === 'dataBar') return `<calcext:data-bar${attrs({ 'calcext:max-length': '90', 'calcext:min-length': '10', 'calcext:positive-color': color(r.color), 'calcext:negative-color': '#ff0000', 'calcext:axis-color': '#000000', 'calcext:gradient': r.gradient === false ? 'false' : undefined })}><calcext:formatting-entry calcext:value="0" calcext:type="minimum"/><calcext:formatting-entry calcext:value="0" calcext:type="maximum"/></calcext:data-bar>`
    const n = ICON_SET_SIZES[r.iconSet]
    if (!n || r.reverse) throw new Error('icons')
    return `<calcext:icon-set${attrs({ 'calcext:icon-set-type': r.iconSet, 'calcext:show-value': r.showValue === false ? 'false' : undefined })}>${Array.from({ length: n }, (_, i) => `<calcext:formatting-entry calcext:value="${Math.round((i * 100) / n)}" calcext:type="percent"/>`).join('')}</calcext:icon-set>`
  }

  // ---- sheets ----
  private sheet(s: Sheet, index: number, checks: Overlay[]): void {
    const p = s.props, { out } = this, print = p.print, rules = this.conditional(s), id = `ta${index + 1}`
    this.miss('charts', p.charts.length); this.miss('pictures', p.images.length); this.miss('pivots', p.pivots?.length ?? 0); this.miss('sparklines', p.sparklines?.length ?? 0); this.miss('scenarios', p.scenarios?.length ?? 0)
    if (p.protectedRanges?.length) this.miss('ranges')
    if (print?.rowBreaks?.length || print?.colBreaks?.length) this.miss('breaks')
    this.page(s, index)
    this.sheetStyles += `<style:style${attrs({ 'style:name': id, 'style:family': 'table', 'style:master-page-name': `mp${index + 1}` })}><style:table-properties${attrs({ 'table:display': String(!p.hidden), 'style:writing-mode': p.rightToLeft ? 'rl-tb' : 'lr-tb', 'table:tab-color': p.tabColor && resolveColor(p.tabColor, this.wb.theme.colors)?.slice(0, 7) })}/></style:style>`
    const areas = [print?.printArea, ...(print?.printArea ? print.extraPrintAreas ?? [] : [])].filter((r): r is RangeAddress => !!r), protection = p.protection?.enabled ? p.protection : undefined
    out.add(`<table:table${attrs({ 'table:name': p.name, 'table:style-name': id, 'table:protected': protection ? 'true' : undefined, 'table:print-ranges': areas.length ? areas.map((r) => rangeToOpen(s.name, rectOf(r))).join(' ') : undefined })}>`)
    if (protection) {
      if (protection.password || protection.passwordHash) this.miss('passwords')
      const can = (v: boolean | undefined, or = false) => String(v ?? or)
      out.add(`<table:table-protection${attrs({ 'table:select-protected-cells': can(protection.allowSelectLockedCells, true), 'table:select-unprotected-cells': can(protection.allowSelectUnlockedCells, true), 'table:insert-columns': can(protection.allowInsertColumns), 'table:insert-rows': can(protection.allowInsertRows), 'table:delete-columns': can(protection.allowDeleteColumns), 'table:delete-rows': can(protection.allowDeleteRows), 'table:use-autofilter': can(protection.allowAutoFilter), 'table:use-pivot': can(protection.allowPivotTables) })}/>`)
    }
    const columnStyle = this.columns(s)
    this.body(s, [...rules.overlays, ...checks], rules.maps, columnStyle, !!protection)
    const names = this.names(s)
    if (names) out.add(`<table:named-expressions>${names}</table:named-expressions>`)
    out.add(`${rules.xml}</table:table>`)
  }

  /** Writes runs of lines inside the groups and the print titles they belong to. */
  private nest(axis: 'row' | 'column', groups: readonly RowColGroup[], titles: readonly [number, number] | undefined) {
    const open: RowColGroup[] = [], sorted = [...groups].sort((a, b) => a.start - b.start || a.level - b.level)
    let header = false
    return (at: number, xml: string): void => {
      const want = sorted.filter((g) => at >= g.start && at <= g.end), top = !!titles && at >= titles[0] && at <= titles[1]
      let same = 0
      while (same < open.length && open[same] === want[same]) same++
      const change = same < open.length || same < want.length
      if (header && (!top || change)) { this.out.add(`</table:table-header-${axis}s>`); header = false }
      while (open.length > same) { open.pop(); this.out.add(`</table:table-${axis}-group>`) }
      while (open.length < want.length) { const g = want[open.length]; open.push(g); this.out.add(`<table:table-${axis}-group${attrs({ 'table:display': g.collapsed ? 'false' : undefined })}>`) }
      if (top && !header) { this.out.add(`<table:table-header-${axis}s>`); header = true }
      this.out.add(xml)
    }
  }
  /** Returns the model style of the cells of a column that say nothing else. */
  private columns(s: Sheet): (col: number) => number {
    const p = s.props, marks = new Set([0, MAX_COLS]), mark = (a: number, b: number) => { marks.add(a); marks.add(Math.min(MAX_COLS, b + 1)) }, groups = normalizeGroups(p.colGroups), titles = p.print?.printTitlesCols
    for (const c of [...s.colWidths.keys(), ...s.hiddenCols, ...s.colStyles.keys()]) mark(c, c)
    for (const g of groups) mark(g.start, g.end)
    if (titles) mark(titles[0], titles[1])
    const list = [...marks].filter((c) => c <= MAX_COLS).sort((a, b) => a - b), put = this.nest('column', groups, titles)
    for (let i = 0; i + 1 < list.length; i++) {
      const c = list[i], width = this.cols.id(pt(s.colWidths.get(c) ?? p.defaultColWidth).replace('pt', ''), (name) => `<style:style style:name="${name}" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="${pt((s.colWidths.get(c) ?? p.defaultColWidth) * 0.75)}"/></style:style>`), n = list[i + 1] - c
      put(c, `<table:table-column${attrs({ 'table:style-name': width, 'table:number-columns-repeated': n > 1 ? n : undefined, 'table:default-cell-style-name': this.cellStyle(s.colStyles.get(c) ?? 0, [], []), 'table:visibility': s.hiddenCols.has(c) ? 'collapse' : undefined })}/>`)
    }
    put(-1, '')
    return (c) => s.colStyles.get(c) ?? 0
  }

  private body(s: Sheet, overlays: Overlay[], maps: string[], columnStyle: (col: number) => number, isProtected: boolean): void {
    const p = s.props, marks = new Set([0, MAX_ROWS]), mark = (a: number, b: number) => { marks.add(a); marks.add(Math.min(MAX_ROWS, b + 1)) }, groups = normalizeGroups(p.rowGroups), titles = p.print?.printTitlesRows
    for (const r of [...s.rowHeights.keys(), ...s.hiddenRows, ...s.rowStyles.keys()]) mark(r, r)
    if (p.hiddenFrom !== undefined) mark(p.hiddenFrom, MAX_ROWS - 1)
    for (const g of groups) mark(g.start, g.end)
    if (titles) mark(titles[0], titles[1])
    for (const o of overlays) mark(o.rect.start.row, o.rect.end.row)
    for (const m of p.merges) { mark(m.start.row, m.start.row); mark(m.start.row, m.end.row) }
    const byRow = <T>(map: { entries(): Iterable<[number, T]> }) => { const out = new Map<number, Map<number, T>>(); for (const [k, v] of map.entries()) { const r = Math.floor(k / MAX_COLS), c = k - r * MAX_COLS, row = out.get(r); mark(r, r); if (row) row.set(c, v); else out.set(r, new Map([[c, v]])) } return out }
    const notes = byRow(s.comments), links = byRow(s.hyperlinks)

    // Dynamic arrays: the file knows arrays of a fixed size, so they get the size they have now.
    const spills = new Map<number, RangeAddress>(), used = s.usedRange(), band = 4096
    for (let b = used ? Math.floor(used.start.row / band) : 1; used && b * band <= used.end.row; b++) {
      const snap = s.snapshotBlock(b)
      for (let i = 0; i < snap.keys.length; i++) {
        if (!(snap.flags[i] & SNAP_SPILLED)) continue
        const dr = Math.floor(snap.keys[i] / MAX_COLS), at = { row: b * band + dr, col: snap.keys[i] - dr * MAX_COLS }, from = s.getCell(at.row, at.col)?.spillParent
        if (!from) continue
        const k = from.row * MAX_COLS + from.col, r = spills.get(k)
        if (r) { r.end.row = Math.max(r.end.row, at.row); r.end.col = Math.max(r.end.col, at.col) } else spills.set(k, { start: from, end: { ...at } })
      }
    }

    const lines = [...marks].filter((r) => r <= MAX_ROWS).sort((a, b) => a - b), put = this.nest('row', groups, titles)
    const starts = [...overlays].sort((a, b) => a.rect.start.row - b.rect.start.row), merges = [...p.merges].sort((a, b) => a.start.row - b.start.row)
    let active: Overlay[] = [], joined: RangeAddress[] = [], nextOverlay = 0, nextMerge = 0, waiting: { at: number; n: number; open: string; body: string } | null = null
    const flush = () => { if (waiting) put(waiting.at, waiting.open.replace('>', `${attrs({ 'table:number-rows-repeated': waiting.n > 1 ? waiting.n : undefined })}>`) + (waiting.body || '<table:table-cell/>') + '</table:table-row>'); waiting = null }
    const row = (r: number, n: number, cells: CellOut[]) => {
      if (active.length) active = active.filter((o) => o.rect.end.row >= r)
      while (nextOverlay < starts.length && starts[nextOverlay].rect.start.row <= r) { const o = starts[nextOverlay++]; if (o.rect.end.row >= r) active.push(o) }
      if (joined.length) joined = joined.filter((m) => m.end.row >= r)
      while (nextMerge < merges.length && merges[nextMerge].start.row <= r) { const m = merges[nextMerge++]; if (m.end.row >= r) joined.push(m) }
      const own = !isAutoHeight(s.rowHeights.get(r)), height = s.rowHeights.has(r) ? heightInPoints(s.rowHeights.get(r)!) / 0.75 : p.defaultRowHeight, style = this.rows.id(`${height}|${own}`, (name) => `<style:style style:name="${name}" style:family="table-row"><style:table-row-properties style:row-height="${pt(height * 0.75)}" style:use-optimal-row-height="${!own}" fo:break-before="auto"/></style:style>`)
      const filtered = s.hiddenRows.has(r) && [p.autoFilter?.range, ...p.tables.filter((t) => t.filter).map((t) => t.range)].some((f) => f && r > f.start.row && r <= f.end.row)
      const open = `<table:table-row${attrs({ 'table:style-name': style, 'table:visibility': s.hiddenRows.has(r) ? (filtered ? 'filter' : 'collapse') : undefined })}>`, body = this.row(s, r, cells, { active, joined, notes: notes.get(r), links: links.get(r), spills, maps, columnStyle, isProtected })
      if (waiting && !cells.length && waiting.open === open && waiting.body === body && waiting.at + waiting.n === r && !groups.some((g) => g.start === r || g.end + 1 === r) && !(titles && (titles[0] === r || titles[1] + 1 === r))) { waiting.n += n; return }
      flush()
      waiting = { at: r, n, open, body }
      // Rows with contents never stand for others.
      if (cells.length) flush()
    }
    // Lines between two marks are the same, except for the cells in them.
    let l = 0
    const upTo = (r: number) => { while (l + 1 < lines.length && lines[l] < r) { const end = Math.min(lines[l + 1], r); row(lines[l], end - lines[l], []); if (end === lines[l + 1]) l++; else { lines[l] = end; break } } }
    for (let b = used ? Math.floor(used.start.row / band) : 1; used && b * band <= used.end.row; b++) {
      const snap = s.snapshotBlock(b)
      for (let i = 0; i < snap.keys.length; ) {
        const dr = Math.floor(snap.keys[i] / MAX_COLS), r = b * band + dr, cells: CellOut[] = []
        for (; i < snap.keys.length && Math.floor(snap.keys[i] / MAX_COLS) === dr; i++) {
          const t = snap.tags[i], v = snap.nums[i], col = snap.keys[i] - dr * MAX_COLS
          cells.push({ col, own: snap.styles[i], spilled: !!(snap.flags[i] & SNAP_SPILLED), formula: snap.formulas[i], array: snap.arrays.get(i), value: t === SNAP_NUM ? v : t === SNAP_STR ? snap.strings[v] : t === SNAP_TRUE ? true : t === SNAP_FALSE ? false : t === SNAP_ERR ? (s.getCell(r, col)?.value ?? null) : null })
        }
        upTo(r)
        row(r, 1, cells)
        if (lines[l] === r) { if (lines[l + 1] === r + 1) l++; else lines[l] = r + 1 }
      }
    }
    upTo(MAX_ROWS)
    flush()
    put(-1, '')
  }

  private row(s: Sheet, r: number, cells: CellOut[], x: { active: Overlay[]; joined: RangeAddress[]; notes?: Map<number, { author?: string; text: string; replies?: readonly { author?: string; text: string }[] }>; links?: Map<number, { target: string }>; spills: Map<number, RangeAddress>; maps: string[]; columnStyle: (col: number) => number; isProtected: boolean }): string {
    const rowStyle = s.rowStyles.get(r), at = new Map(cells.map((c) => [c.col, c])), marks = new Set<number>([0]), mark = (a: number, b: number) => { marks.add(a); marks.add(b + 1) }
    for (const c of cells) mark(c.col, c.col)
    for (const o of x.active) mark(o.rect.start.col, o.rect.end.col)
    for (const m of x.joined) { mark(m.start.col, m.start.col); mark(m.start.col, m.end.col) }
    for (const c of [...(x.notes?.keys() ?? []), ...(x.links?.keys() ?? [])]) mark(c, c)
    if (rowStyle !== undefined) marks.add(MAX_COLS)
    const list = [...marks].filter((c) => c <= MAX_COLS).sort((a, b) => a - b)
    let out = ''
    for (let i = 0; i + 1 < list.length; i++) {
      const c = list[i], n = list[i + 1] - c, cell = at.get(c), rules: number[] = []
      let check: string | undefined
      for (const o of x.active) if (o.rect.start.col <= c && o.rect.end.col >= c) { if (o.rule !== undefined) { if (!rules.includes(o.rule)) rules.push(o.rule) } else check ??= o.check }
      rules.sort((a, b) => a - b)
      const base = x.columnStyle(c), own = cell?.own || rowStyle || base, name = own === base && !rules.length && rowStyle === undefined && !cell ? undefined : this.cellStyle(own, rules, x.maps), merged = x.joined.find((m) => m.start.col <= c && m.end.col >= c), covered = merged && (merged.start.row !== r || merged.start.col !== c)
      const a = { 'table:style-name': name, 'table:content-validation-name': check, 'table:number-columns-repeated': n > 1 ? n : undefined, ...(merged && !covered && { 'table:number-columns-spanned': merged.end.col - merged.start.col + 1, 'table:number-rows-spanned': merged.end.row - merged.start.row + 1 }) }
      const content = this.cell(s, r, c, cell, own, x.links?.get(c), x), note = x.notes?.get(c), tag = covered ? 'table:covered-table-cell' : 'table:table-cell'
      const body = (note ? `<office:annotation>${note.author ? `<dc:creator>${plainXml(note.author)}</dc:creator>` : ''}${paragraphs([note.text, ...(note.replies ?? []).map((y) => `${y.author ? `${y.author}: ` : ''}${y.text}`)].join('\n'))}</office:annotation>` : '') + content.body
      out += `<${tag}${attrs({ ...a, ...content.attrs })}${body ? `>${body}</${tag}>` : '/>'}`
    }
    return out
  }

  private cell(s: Sheet, r: number, c: number, cell: CellOut | undefined, styleId: number, link: { target: string } | undefined, x: { spills: Map<number, RangeAddress>; isProtected: boolean }): { attrs: Record<string, string | number | undefined>; body: string } {
    if (!cell || (cell.value === null && cell.formula === undefined)) return { attrs: {}, body: '' }
    const style = this.wb.styles.get(styleId), { value } = cell, a: Record<string, string | number | undefined> = {}
    if (cell.formula !== undefined) {
      let f: string | undefined
      // LibreOffice, too, takes one cell of a range where one value is expected, unless the formula is a matrix.
      const w = cell.array ? { text: cell.formula, dynamic: false } : this.fileFormula(cell.formula, s.id)
      if (x.isProtected && style.protection?.hidden) this.miss('hidden')
      else if (isTableFormula(cell.formula) || (f = this.open(w.text, s, r)) === undefined) this.miss('formulas')
      if (f !== undefined) {
        const area = cell.array ?? x.spills.get(r * MAX_COLS + c) ?? (w.dynamic ? { start: { row: r, col: c }, end: { row: r, col: c } } : undefined)
        a['table:formula'] = f
        if (area) { a['table:number-matrix-columns-spanned'] = area.end.col - area.start.col + 1; a['table:number-matrix-rows-spanned'] = area.end.row - area.start.row + 1 }
      }
    }
    if (value === null) return { attrs: a, body: '' }
    if (typeof value === 'number') {
      const kind = this.kind(style.numberFormat), date = kind === 'date' ? dateText(value) : undefined, time = kind === 'time' ? timeText(value) : undefined
      if (date) { a['office:value-type'] = 'date'; a['office:date-value'] = date } else if (time) { a['office:value-type'] = 'time'; a['office:time-value'] = time }
      else { a['office:value-type'] = kind === 'percentage' || kind === 'currency' ? kind : 'float'; a['office:value'] = String(value) }
    } else if (typeof value === 'boolean') { a['office:value-type'] = 'boolean'; a['office:boolean-value'] = String(value) }
    else if (typeof value === 'string') { a['office:value-type'] = 'string'; if (cell.formula !== undefined) a['office:string-value'] = value }
    else { a['office:value-type'] = 'string'; a['office:string-value'] = value.code; a['calcext:value-type'] = 'error'; a['table:formula'] ??= `of:=${value.code}` }

    const runs = runsOf(style, value, cell.formula)
    let body: string
    if (runs) {
      const lines: string[] = [''], base = fontLook(resolveStyle(style, this.wb.theme).font, this.base)
      for (const seg of segments(value as string, runs)) {
        const look = seg.font ? fontLook(resolveStyle({ font: seg.font }, this.wb.theme).font, this.base) : base, own = attrs(Object.fromEntries(Object.entries(look).filter(([k, v]) => base[k] !== v))), id = own && this.texts.id(own, (name) => `<style:style style:name="${name}" style:family="text"><style:text-properties${own}/></style:style>`)
        if (id) this.fonts.add(look['style:font-name'])
        seg.text.split(/\r\n|\r|\n/).forEach((t, i) => { if (i) lines.push(''); if (t) lines[lines.length - 1] += id ? `<text:span text:style-name="${id}">${spaced(t)}</text:span>` : spaced(t) })
      }
      body = lines.map((t) => `<text:p>${t}</text:p>`).join('')
    } else body = paragraphs(typeof value === 'string' ? value : typeof value === 'object' ? value.code : formatCellValue(value, style.numberFormat).text)
    if (link) { const url = attrs({ 'xlink:href': target(link.target), 'xlink:type': 'simple' }); body = body.replace(/<text:p>(.+?)<\/text:p>/gs, `<text:p><text:a${url}>$1</text:a></text:p>`) }
    return { attrs: a, body }
  }

  // ---- printing ----
  private page(s: Sheet, index: number): void {
    const p = s.props.print, m = p?.margins ?? { top: 0.75, bottom: 0.75, left: 0.7, right: 0.7, header: 0.3, footer: 0.3 }, inch = (n: number) => `${Math.round(Math.max(0, n) * 1e4) / 1e4}in`, paper = paperOf(p), wide = p?.orientation === 'landscape'
    const fit = p?.fitToWidth !== undefined || p?.fitToHeight !== undefined, center = p?.centerHorizontally ? (p.centerVertically ? 'both' : 'horizontal') : p?.centerVertically ? 'vertical' : 'none'
    const band = (kind: 'header' | 'footer') => `<style:${kind}-style><style:header-footer-properties${attrs({ 'fo:min-height': inch(m[kind === 'header' ? 'top' : 'bottom'] - m[kind]), 'fo:margin-left': '0in', 'fo:margin-right': '0in', [kind === 'header' ? 'fo:margin-bottom' : 'fo:margin-top']: '0in' })}/></style:${kind}-style>`
    this.layouts += `<style:page-layout style:name="pm${index + 1}"><style:page-layout-properties${attrs({
      'fo:page-width': inch(wide ? paper.height : paper.width), 'fo:page-height': inch(wide ? paper.width : paper.height), 'style:print-orientation': wide ? 'landscape' : 'portrait', 'fo:margin-top': inch(Math.min(m.header, m.top)), 'fo:margin-bottom': inch(Math.min(m.footer, m.bottom)), 'fo:margin-left': inch(m.left), 'fo:margin-right': inch(m.right),
      'style:print-page-order': p?.pageOrder === 'overThenDown' ? 'ltr' : 'ttb', 'style:first-page-number': p?.firstPageNumber !== undefined ? String(p.firstPageNumber) : 'continue', 'style:table-centering': center,
      'style:print': `objects charts drawings${p?.gridlines ? ' grid' : ''}${p?.headings ? ' headers' : ''}`, ...(fit ? { 'style:scale-to-X': String(p?.fitToWidth ?? 1), 'style:scale-to-Y': String(p?.fitToHeight ?? 1) } : { 'style:scale-to': `${p?.scale ?? 100}%` })
    })}/>${band('header')}${band('footer')}</style:page-layout>`
    const part = (tag: string, text: string | undefined, on = true) => (on && text ? `<style:${tag}>${headline(text)}</style:${tag}>` : `<style:${tag} style:display="false"/>`)
    // A header without text still takes its place on the page, as it does in Excel.
    this.masters += `<style:master-page style:name="mp${index + 1}" style:page-layout-name="pm${index + 1}">${(['header', 'footer'] as const).map((k) => (p?.[k] ? part(k, p[k]) : `<style:${k}/>`) + part(`${k}-left`, k === 'header' ? p?.evenHeader : p?.evenFooter, !!p?.differentOddEven) + (p?.differentFirst ? part(`${k}-first`, k === 'header' ? p.firstHeader : p.firstFooter) : '')).join('')}</style:master-page>`
  }
}

const rectOf = (r: DeepReadonly<RangeAddress>) => ({ r1: r.start.row, r2: r.end.row, c1: r.start.col, c2: r.end.col })
const cellText = (s: Sheet, a: { row: number; col: number }): string => rangeToOpen(s.name, { r1: a.row, r2: a.row, c1: a.col, c2: a.col }).split(/:(?=[^:]*$)/)[0]
/** The address relative names count from. */
const home = (s: Sheet): string => rangeToOpen(s.name, { r1: 0, r2: 0, c1: 0, c2: 0 }, true).split(/:(?=[^:]*$)/)[0]
/** Links to places in the workbook are written `#Sheet2.B1`. */
function target(url: string): string {
  const m = /^#(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?$/i.exec(url)
  if (!m) return url
  const from = parseAddress(m[3].replace(/\$/g, '')), sheet = m[1]?.replace(/''/g, "'") ?? m[2]
  if (!from) return url
  const cell = m[3].replace(/\$/g, '').toUpperCase(), to = m[4] ? `:${m[4].replace(/\$/g, '').toUpperCase()}` : ''
  return sheet === undefined ? `#${cell}${to}` : `#${rangeToOpen(sheet, { r1: 0, r2: 0, c1: 0, c2: 0 }).split(/:(?=[^:]*$)/)[0].replace(/A1$/, '')}${cell}${to}`
}
const FIELDS: Record<string, string> = { P: '<text:page-number>1</text:page-number>', N: '<text:page-count>1</text:page-count>', A: '<text:sheet-name>Sheet1</text:sheet-name>', D: '<text:date/>', T: '<text:time/>', F: '<text:file-name/>' }
/** Header or footer from Excel's codes; fonts and sizes inside them are left out. */
function headline(codes: string): string {
  const parts: Record<string, string[]> = { L: [''], C: [''], R: [''] }
  let at = 'C'
  for (const m of codes.matchAll(/&"[^"]*"|&K[\da-f]{6}|&\d+|&(.)|\r?\n|[^&\r\n]+/gis)) {
    const list = parts[at], code = m[1]?.toUpperCase()
    if (code && 'LCR'.includes(code)) at = code
    else if (code === '&') list[list.length - 1] += '&amp;'
    else if (code && FIELDS[code]) list[list.length - 1] += FIELDS[code]
    else if (/^\r?\n$/.test(m[0])) list.push('')
    else if (!m[0].startsWith('&')) list[list.length - 1] += spaced(m[0])
  }
  const region = (k: string, name: string) => (parts[k].some(Boolean) ? `<style:region-${name}>${parts[k].map((t) => `<text:p>${t}</text:p>`).join('')}</style:region-${name}>` : '')
  return parts.L.some(Boolean) || parts.R.some(Boolean) ? region('L', 'left') + region('C', 'center') + region('R', 'right') : parts.C.map((t) => `<text:p>${t}</text:p>`).join('')
}
