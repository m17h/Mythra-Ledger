/** .ods workbooks (OpenDocument), as LibreOffice, Excel and Google Sheets write them. */
import { pixelsToChars } from '../colWidths'
import { pathFromTarget, type LinkCells, type WorkbookLink } from '../../links/model'
import { MAX_COLS, MAX_ROWS } from '../../model/address'
import type { CellValue, ErrorCode } from '../../model/types'
import { unescapeXml } from '../ooxml'
import { barXml, COMPARE, ICON_SETS, iconsXml, ruleXml, scaleXml, validationXml, VALID_OPS, type CfRule, type Point } from './look'
import { Damaged } from './bytes'
import { odsFilter } from './odsFilter'
import { OdsStyles, points } from './odsStyles'
import { duration, serial } from './odsTime'
import { address, addressText, cut, fromOpen, OTHER, rangesOf, rectOf, type Books, type Shift } from './openFormula'
import { attrs, colorXml, fontXml, OutBook, rectText, validRect, xmlText, type Cached, type OutSheet, type Rect } from './package'
import { NoFormula, quoteSheet } from './ptg'
import { below, kid, kids, Pull, type XmlNode } from './pull'
import { openZip } from './zip'

export async function odsToPackage(file: Uint8Array): Promise<OutBook> {
  const zip = openZip(file)
  if (/<manifest:encryption-data\b/.test(await zip.text('META-INF/manifest.xml'))) throw new Error('This .ods workbook is protected with a password, which Mythra Ledger cannot open. Save it without a password, or as .xlsx, in the program it was made with.')
  const book = new OdsBook(), type = await zip.text('mimetype')
  if (type && !type.includes('spreadsheet')) throw new Error('This OpenDocument file is not a spreadsheet.')
  const generator = await zip.text('meta.xml')
  book.trusted = /<meta:generator>\s*(MicrosoftOffice|LibreOffice|MythraLedger)/.test(generator)
  const meta = new Pull(generator)
  while (meta.next()) if (meta.name === 'dc:title') { book.out.title = plain(meta.tree()); break }
  if (zip.names().some((n) => /^(Basic|Scripts)\/.+\.(xml|py|js|bsh)$/i.test(n) && !/script-l[cb]\.xml$/i.test(n))) book.out.lost.add('macros')
  book.styleSheet(await zip.text('styles.xml'))
  book.content(await zip.text('content.xml'))
  if (zip.has('settings.xml')) book.settings(await zip.text('settings.xml'))
  return book.out
}

const LIMITS = { linked: 1_000_000, filled: 5_000_000, blank: 1_000_000, hidden: 100_000 }
const plain = (n: XmlNode | undefined): string => {
  let out = ''
  for (const k of n?.kids ?? []) out += typeof k === 'string' ? k : plain(k)
  return out.trim()
}
const number = (s: string | undefined, or: number): number => { const n = s === undefined || s === '' ? NaN : Number(s); return Number.isFinite(n) ? n : or }
const times = (s: string | undefined, most: number): number => Math.min(most, Math.max(1, Math.trunc(number(s, 1))))
interface Text { text: string; runs: { at: number; style?: string }[]; url?: string }
/** Paragraphs of a cell or a note. Runs of white space count as one, as in web pages. */
function textOf(n: XmlNode): Text {
  const out: Text = { text: '', runs: [] }
  const walk = (x: XmlNode, style: string | undefined, start: number) => {
    for (const k of x.kids) {
      if (typeof k === 'string') { let s = k.replace(/[ \t\r\n]+/g, ' '); if (s[0] === ' ' && (out.text.length === start || out.text.endsWith(' '))) s = s.slice(1); out.text += s; continue }
      if (k.name === 'text:s') out.text += ' '.repeat(times(k.a['text:c'], 32767))
      else if (k.name === 'text:tab') out.text += '\t'
      else if (k.name === 'text:line-break') out.text += '\n'
      else if (k.name === 'text:span') { out.runs.push({ at: out.text.length, style: k.a['text:style-name'] }); walk(k, k.a['text:style-name'], start); out.runs.push({ at: out.text.length, style }) }
      else if (k.name === 'office:annotation' || k.name === 'text:note') continue
      else { if (k.name === 'text:a') out.url ??= k.a['xlink:href']; walk(k, style, start) }
      if (out.text.length > 40_000) return
    }
  }
  let first = true
  for (const p of kids(n)) if (p.name === 'text:p' || p.name === 'text:h') { if (!first) out.text += '\n'; first = false; walk(p, undefined, out.text.length) }
  out.text = out.text.slice(0, 32767)
  return out
}

interface Sheet { name: string; out: OutSheet; areas: Map<string, Rect[]>; checks: Map<string, Rect[]>; rules: boolean; cf: string; priority: number }

class OdsBook {
  readonly out = new OutBook()
  private styles = new OdsStyles()
  private sheets: Sheet[] = []
  private validations = new Map<string, XmlNode>()
  private filled = 0
  private blank = 0
  /** Saved values were calculated by a program that gets them right. */
  trusted = false

  private guard(fn: () => void): void {
    try { fn() } catch (e) { if (!(e instanceof Damaged) && !(e instanceof RangeError) && !(e instanceof NoFormula)) throw e; this.out.lost.add('damaged') }
  }
  styleSheet(xml: string): void {
    const p = new Pull(xml)
    while (p.next()) if (/^office:(font-face-decls|styles|automatic-styles|master-styles)$/.test(p.name)) this.guard(() => this.styles.read(p.tree()))
  }
  /** Name of a sheet here. */
  private sheetName = (name: string): string => this.sheets.find((s) => s.name === name)?.out.name ?? this.renamed.get(name) ?? name
  private renamed = new Map<string, string>()
  /** Where the copies of sheets of other files are among the links: by file, then the sheets. */
  private books = new Map<string, { number: number; link: WorkbookLink }>()
  private linked = 0
  private book = (file: string, sheet: string): number => {
    const b = this.books.get(file)
    if (!b || !b.link.sheets.some((s) => s.name === sheet)) throw new NoFormula('link')
    return b.number
  }
  private formula(s: string, shift?: Shift, books?: Books): string | undefined {
    try { return fromOpen(s, this.sheetName, shift, books) } catch (e) {
      if (!(e instanceof NoFormula)) throw e
      this.out.lost.add(e.message === 'link' ? 'links' : 'formulas')
      return undefined
    }
  }

  content(xml: string): void {
    const p = new Pull(xml), { out } = this
    // Formulas name sheets that come later, so the names are needed first.
    for (const m of xml.matchAll(/<table:table [^>]*?table:name="([^"]*)"/g)) { const name = new Pull(`<x table:name="${m[1]}"/>`); name.next(); const s = name.attrs()['table:name'] ?? ''; if (OTHER.test(s)) this.copyOf(s); else this.renamed.set(s, s.replace(/[\\/?*[\]:]/g, '_').slice(0, 31)) }
    let started = false, spreadsheet = false
    for (let kind = p.next(); kind; kind = p.next()) {
      if (kind !== 'open') continue
      if (/^office:(font-face-decls|styles|automatic-styles)$/.test(p.name)) { this.guard(() => this.styles.read(p.tree())); continue }
      if (p.name === 'office:spreadsheet') { spreadsheet = true; if (p.attrs()['table:structure-protected'] === 'true') this.structure(p.attrs()) }
      if (!p.name.startsWith('table:')) continue
      if (!started) { started = true; out.styles = this.styles.start() }
      switch (p.name) {
        case 'table:calculation-settings': this.guard(() => { const n = p.tree(), day = kid(n, 'table:null-date')?.a['table:date-value'] ?? kid(n, 'table:null-date')?.a['table:date-value-type']; out.date1904 = !!day?.startsWith('1904'); const it = kid(n, 'table:iteration'); if (it?.a['table:status'] === 'enable') out.calc = { ...out.calc, iterate: true, iterateCount: times(it.a['table:steps'], 32767), iterateDelta: number(it.a['table:maximum-difference'], 0.001) } }); break
        case 'table:content-validations': this.guard(() => { for (const v of kids(p.tree(), 'table:content-validation')) this.validations.set(v.a['table:name'] ?? '', v) }); break
        case 'table:table': this.table(p); break
        case 'table:named-expressions': this.guard(() => this.names(p.tree())); break
        case 'table:database-ranges': this.guard(() => { for (const n of kids(p.tree(), 'table:database-range')) this.guard(() => this.database(n)) }); break
        case 'table:data-pilot-tables': this.guard(() => out.lost.add('pivots', kids(p.tree(), 'table:data-pilot-table').length)); break
        case 'table:tracked-changes': case 'table:dde-links': case 'table:consolidation': p.skip(); break
      }
    }
    if (!spreadsheet) throw new Error('This .ods workbook is damaged: its contents cannot be read.')
    if (!started) out.styles = this.styles.start()
    if (p.cut) out.lost.add('damaged')
    if (!this.trusted) out.calc.fullCalcOnLoad = true
    for (const s of this.sheets) {
      this.guard(() => this.rules(s))
      this.guard(() => this.checks(s))
    }
  }

  /** The sheet of a link that a table named `'file:///C:/x.ods'#Sheet1` holds the values of. */
  private copyOf(name: string): WorkbookLink['sheets'][number] {
    const [, quoted, rest] = OTHER.exec(name)!, file = quoted.replace(/''/g, "'"), sheet = /^\$?'(.*)'$/s.exec(rest)?.[1].replace(/''/g, "'") ?? rest.replace(/^\$/, '')
    let b = this.books.get(file)
    if (!b) {
      const path = pathFromTarget(file), link: WorkbookLink = { path: /^[a-z]:/i.test(path) ? path.replace(/\//g, '\\') : path, sheets: [], names: [] }
      this.books.set(file, b = { number: this.out.links.push(link), link })
    }
    let s = b.link.sheets.find((x) => x.name === sheet)
    if (!s) b.link.sheets.push(s = { name: sheet })
    return s
  }
  private copy(p: Pull, name: string): void {
    const cells: LinkCells = { rows: [], cols: [], values: [] }
    this.copyOf(name).cells = cells
    if (p.empty) return
    let row = 0
    for (;;) {
      const kind = p.next()
      if (!kind || (kind === 'close' && p.name === 'table:table')) return
      if (kind === 'close' || /^table:table-(?:rows|header-rows|row-group)$/.test(p.name)) continue
      if (p.name !== 'table:table-row') { if (!p.empty) p.skip(); continue }
      const tall = times(p.attrs()['table:number-rows-repeated'], MAX_ROWS), values: { col: number; value: CellValue }[] = []
      let col = 0
      for (const c of p.empty ? [] : kids(p.tree())) {
        const wide = times(c.a['table:number-columns-repeated'], MAX_COLS), v = this.value(c.a, c.a['office:value-type'] ?? c.a['calcext:value-type'], textOf(c))
        const value: CellValue = !v ? null : 'n' in v ? v.n : 'str' in v ? v.str : 'b' in v ? v.b : 'e' in v ? { type: 'error', code: v.e as ErrorCode } : null
        if (value !== null) for (let i = 0; i < wide && col + i < MAX_COLS && values.length < LIMITS.linked; i++) values.push({ col: col + i, value })
        col += wide
      }
      if (values.length) for (let r = row; r < Math.min(row + tall, MAX_ROWS); r++) {
        if ((this.linked += values.length) > LIMITS.linked) { this.out.lost.add('damaged'); break }
        for (const x of values) { cells.rows.push(r); cells.cols.push(x.col); cells.values.push(x.value) }
      }
      row += tall
    }
  }

  private table(p: Pull): void {
    const a = p.attrs(), name = a['table:name'] ?? ''
    // Copies of cells in other files that formulas refer to.
    if (OTHER.test(name)) { this.guard(() => this.copy(p, name)); return }
    const out = this.out.sheet(name), look = this.styles.get('table', a['table:style-name']), t = this.styles.props('table', a['table:style-name'])
    const sheet: Sheet = { name, out, areas: new Map(), checks: new Map(), rules: false, cf: '', priority: 1 }
    this.sheets.push(sheet)
    if (t['table:display'] === 'false') out.state = 'hidden'
    const tab = t['table:tab-color'] ?? t['tableooo:tab-color'] ?? t['loext:tab-color'], rtl = t['style:writing-mode'] === 'rl-tb'
    if (tab && /^#[\da-f]{6}$/i.test(tab)) out.parts.sheetPr = `<sheetPr>${colorXml('tabColor', { rgb: 'FF' + tab.slice(1).toUpperCase() })}</sheetPr>`
    this.view(out, { rightToLeft: rtl })
    if (look?.master) this.guard(() => this.page(out, look.master!))
    if (a['table:protected'] === 'true') this.protect(out, a, undefined)
    if (a['table:print-ranges'] && a['table:print'] !== 'false') { const list = rangesOf(a['table:print-ranges']).filter((r) => validRect(r.rect)); if (list.length) this.printName(out, '_xlnm.Print_Area', list.map((r) => fixed(out.name, r.rect)).join(',')) }

    const cols: { at: number; n: number; width?: number; hidden: boolean; level: number; style?: string }[] = [], rowInfo: { at: number; n: number; auto?: boolean; height?: number; hidden: boolean; level: number }[] = [], titles: { rows?: [number, number]; cols?: [number, number] } = {}
    let col = 0, row = 0, colLevel = 0, rowLevel = 0, headCols = -1, headRows = -1
    const hiddenGroups: boolean[] = []
    while (p.name !== '') {
      const kind = p.next()
      if (!kind) break
      if (kind === 'close') {
        if (p.name === 'table:table') break
        if (p.name === 'table:table-column-group') { colLevel--; hiddenGroups.pop() } else if (p.name === 'table:table-row-group') { rowLevel--; hiddenGroups.pop() }
        else if (p.name === 'table:table-header-columns' && headCols >= 0 && col > headCols) { titles.cols ??= [headCols, col - 1]; headCols = -1 } else if (p.name === 'table:table-header-rows' && headRows >= 0 && row > headRows) { titles.rows ??= [headRows, row - 1]; headRows = -1 }
        continue
      }
      switch (p.name) {
        case 'table:table-column': {
          const c = p.attrs(), n = Math.min(times(c['table:number-columns-repeated'], MAX_COLS), MAX_COLS - col), w = points(this.styles.props('table-column', c['table:style-name'])['style:column-width'])
          if (n > 0) cols.push({ at: col, n, width: w === undefined ? undefined : pixelsToChars(Math.round(w / 0.75)), hidden: hides(c), level: Math.min(7, Math.max(0, colLevel)), style: c['table:default-cell-style-name'] })
          col += Math.max(0, n)
          if (!p.empty) p.skip()
          break
        }
        case 'table:table-row': {
          const r = p.attrs(), n = Math.min(times(r['table:number-rows-repeated'], MAX_ROWS), MAX_ROWS - row), look = this.styles.props('table-row', r['table:style-name']), h = points(look['style:row-height'])
          if (!p.empty) this.guard(() => this.row(p, sheet, row, n, cols, r['table:default-cell-style-name']))
          if (n > 0) rowInfo.push({ at: row, n, auto: look['style:use-optimal-row-height'] === 'true', height: h === undefined ? undefined : Math.min(409.5, Math.round(h * 100) / 100), hidden: hides(r), level: Math.min(7, Math.max(0, rowLevel)) })
          row += Math.max(0, n)
          break
        }
        case 'table:table-column-group': if (!p.empty) { colLevel++; hiddenGroups.push(p.attrs()['table:display'] === 'false') } break
        case 'table:table-row-group': if (!p.empty) { rowLevel++; hiddenGroups.push(p.attrs()['table:display'] === 'false') } break
        case 'table:table-header-columns': headCols = col; break
        case 'table:table-header-rows': headRows = row; break
        case 'table:table-columns': case 'table:table-rows': break
        case 'table:named-expressions': this.guard(() => this.names(p.tree(), out)); break
        case 'table:table-protection': case 'loext:table-protection': this.guard(() => this.protect(out, a, p.tree().a)); break
        case 'calcext:conditional-formats': this.guard(() => { sheet.rules = true; for (const f of kids(p.tree(), 'calcext:conditional-format')) this.guard(() => this.rule(sheet, f)) }); break
        case 'table:shapes': this.guard(() => { for (const k of kids(p.tree())) this.drawing(k) }); break
        case 'table:scenario': this.out.lost.add('scenarios'); if (!p.empty) p.skip(); break
        default: if (!p.empty) p.skip()
      }
    }
    this.sizes(out, cols, rowInfo)
    if (titles.rows || titles.cols) this.printName(out, '_xlnm.Print_Titles', [titles.cols && fixed(out.name, { r1: 0, r2: MAX_ROWS - 1, c1: titles.cols[0], c2: titles.cols[1] }), titles.rows && fixed(out.name, { r1: titles.rows[0], r2: titles.rows[1], c1: 0, c2: MAX_COLS - 1 })].filter(Boolean).join(','))
  }
  private printName(out: OutSheet, name: string, text: string): void {
    const sheet = this.out.sheets.indexOf(out)
    if (!this.out.names.some((n) => n.sheet === sheet && n.name === name)) this.out.names.push({ name, text, sheet })
  }
  /** The size most rows and columns have is the default; the others are listed. */
  private sizes(out: OutSheet, cols: { at: number; n: number; width?: number; hidden: boolean; level: number; style?: string }[], rows: { at: number; n: number; auto?: boolean; height?: number; hidden: boolean; level: number }[]): void {
    const usual = (list: { n: number; size?: number; hidden: boolean }[]): number | undefined => { const sums = new Map<number, number>(); for (const x of list) if (x.size && !x.hidden) sums.set(x.size, (sums.get(x.size) ?? 0) + x.n); return [...sums].sort((a, b) => b[1] - a[1])[0]?.[0] }
    const width = usual(cols.map((c) => ({ ...c, size: c.width }))), height = usual(rows.map((r) => ({ ...r, size: r.height })))
    let xml = ''
    for (const c of cols) {
      const s = this.styles.cell(c.style), last = c.at + c.n >= MAX_COLS
      if (c.width === width && !c.hidden && !c.level && !s) continue
      xml += `<col${attrs({ min: c.at + 1, max: c.at + c.n, width: c.width || width || 64 / 7, style: s || undefined, customWidth: true, hidden: c.hidden && !(last && c.at === 0), outlineLevel: c.level || undefined })}/>`
    }
    if (xml) out.parts.cols = `<cols>${xml}</cols>`
    for (const r of rows) {
      if (!r.hidden && !r.level && (r.height === undefined || r.height === height)) continue
      if (r.n > LIMITS.hidden) continue
      for (let k = 0; k < r.n; k++) out.rows.info(r.at + k, { height: r.height === height || r.hidden ? undefined : r.height, auto: r.auto, hidden: r.hidden, level: r.level })
    }
    out.parts.sheetFormatPr = `<sheetFormatPr${attrs({ defaultRowHeight: height ?? 15, customHeight: height !== undefined, defaultColWidth: width })}/>`
  }

  private row(p: Pull, sheet: Sheet, row: number, repeat: number, cols: { at: number; n: number; style?: string }[], rowStyle: string | undefined): void {
    const { out, styles } = { out: sheet.out, styles: this.styles }
    let col = 0, k = 0
    for (;;) {
      const kind = p.next()
      if (!kind || kind === 'close') return
      const covered = p.name === 'table:covered-table-cell'
      if (!covered && p.name !== 'table:table-cell') { if (!p.empty) p.skip(); continue }
      const cell: XmlNode = p.empty ? { name: p.name, a: p.attrs(), kids: [] } : p.tree(), a = cell.a
      const n = Math.min(times(a['table:number-columns-repeated'], MAX_COLS), MAX_COLS - col), at = col
      col += Math.max(0, n)
      if (n <= 0 || repeat <= 0) continue
      const own = a['table:style-name'], area: Rect = { r1: row, r2: row + repeat - 1, c1: at, c2: at + n - 1 }
      if (own !== undefined && styles.get('table-cell', own)?.maps.length) add(sheet.areas, own, area)
      const check = a['table:content-validation-name']
      if (check !== undefined) add(sheet.checks, check, area)
      const type = a['office:value-type'] ?? a['calcext:value-type'], hasText = cell.kids.length > 0
      for (const x of kids(cell)) if (x.name.startsWith('draw:')) this.drawing(x)
      const note = kid(cell, 'office:annotation')
      if (note) { const t = textOf(note).text; if (t) out.comments.push({ row, col: at, author: plain(kid(note, 'dc:creator')), text: t }) }
      const down = times(a['table:number-rows-spanned'], MAX_ROWS), right = times(a['table:number-columns-spanned'], MAX_COLS)
      if ((down > 1 || right > 1) && !covered) { const m = { r1: row, r2: row + down - 1, c1: at, c2: at + right - 1 }; if (validRect(m)) out.merges.push(m) }

      let value: Cached = null, text: Text | undefined
      if (type || a['table:formula'] || hasText) { text = textOf(cell); value = this.value(a, type, text) }
      const formula = a['table:formula']
      if (value === null && formula === undefined) {
        // Empty cells matter when they do not look like the rest of the column.
        for (let c = at; c < at + n; ) {
          while (k + 1 < cols.length && cols[k].at + cols[k].n <= c) k++
          const run = cols[k], end = Math.min(at + n, run && run.at <= c ? run.at + run.n : at + n), base = styles.cell(run?.style), s = own !== undefined || rowStyle !== undefined ? styles.cell(own ?? rowStyle) : base
          if (s !== base) {
            if (n > 4096 && repeat <= LIMITS.hidden) { for (let r = 0; r < repeat; r++) out.rows.info(row + r, { style: s }) }
            else if ((this.blank += (end - c) * repeat) <= LIMITS.blank) { for (let r = 0; r < repeat; r++) for (let x = c; x < end; x++) out.rows.cell(row + r, x, s, null) }
          }
          c = end
        }
        continue
      }
      while (k + 1 < cols.length && cols[k].at + cols[k].n <= at) k++
      const s = styles.cell(own ?? rowStyle ?? cols[k]?.style)
      if (text?.url) this.link(out, area, text.url)
      let f: string | undefined
      if (formula !== undefined) {
        f = this.formula(formula, undefined, this.book)
        const tall = a['table:number-matrix-rows-spanned'], wide = a['table:number-matrix-columns-spanned']
        if (f !== undefined && (tall || wide)) { const r = { r1: row, r2: row + times(tall, MAX_ROWS) - 1, c1: at, c2: at + times(wide, MAX_COLS) - 1 }; if (validRect(r)) f = `<f t="array" ref="${rectText(r)}">${xmlText(f)}</f>` }
      }
      if (text && value && 'str' in value && formula === undefined) value = { s: this.rich(text, value.str, own ?? rowStyle ?? cols[k]?.style) }
      const total = n * repeat
      if (total > 1 && (this.filled += total) > LIMITS.filled) { this.out.lost.add('damaged'); out.rows.cell(row, at, s, value, f); continue }
      for (let r = 0; r < repeat; r++) for (let c = 0; c < n; c++) out.rows.cell(row + r, at + c, s, value, f)
    }
  }
  private value(a: Record<string, string>, type: string | undefined, text: Text): Cached {
    const calc = a['calcext:value-type'] ?? type
    if (calc === 'error') { const e = /#(?:N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!)/.exec(a['office:string-value'] || text.text)?.[0]; return { e: e ?? '#VALUE!' } }
    switch (type) {
      case 'float': case 'percentage': case 'currency': { const n = number(a['office:value'], NaN); return Number.isFinite(n) ? { n } : null }
      case 'date': { const n = serial(a['office:date-value'] ?? '', this.out.date1904); return n === undefined ? (text.text ? { str: text.text } : null) : { n } }
      case 'time': { const n = duration(a['office:time-value'] ?? ''); return n === undefined ? null : { n } }
      case 'boolean': return { b: a['office:boolean-value'] === 'true' }
      default: { const s = a['office:string-value'] ?? text.text; return s || type === 'string' ? (s || a['table:formula'] !== undefined ? { str: s.slice(0, 32767) } : null) : null }
    }
  }
  private rich(t: Text, s: string, style: string | undefined): number {
    if (!t.runs.length || t.text !== s) return this.out.texts.add(s)
    const base = this.styles.props('table-cell', style), own = fontXml(this.styles.font(base), true)
    const runs = t.runs.map((r) => ({ at: r.at, font: r.style === undefined ? own : fontXml(this.styles.font({ ...base, ...this.styles.get('text', r.style)?.a }), true) }))
    return runs.every((r) => r.font === own) ? this.out.texts.add(s) : this.out.texts.rich(s, runs[0].at > 0 ? [{ at: 0, font: own }, ...runs] : runs)
  }
  private link(out: OutSheet, at: Rect, url: string): void {
    if (!url.startsWith('#')) { out.link(at, { url }); return }
    let location = url.slice(1)
    try { location = decodeURIComponent(location) } catch { /* as it is */ }
    try { const a = address(location); location = addressText({ ...a, from: { ...a.from, absCol: false, absRow: false } }, undefined, this.sheetName) } catch (e) { if (!(e instanceof NoFormula)) throw e }
    out.link(at, { location })
  }
  private drawing(n: XmlNode): void {
    const has = (name: string) => n.name === name || !below(n, name).next().done
    if (has('draw:object') || has('draw:object-ole')) this.out.lost.add('charts')
    else if (has('draw:image')) this.out.lost.add('pictures')
    else if (/^draw:/.test(n.name)) this.out.lost.add('objects')
  }

  private names(root: XmlNode, out?: OutSheet): void {
    const sheet = out && this.out.sheets.indexOf(out)
    for (const n of kids(root)) this.guard(() => {
      const name = n.a['table:name'], range = n.a['table:cell-range-address'], text = n.a['table:expression']
      if (!name) return
      const base = n.a['table:base-cell-address'], from = base ? address(base).from : undefined, shift = from ? { row: -(from.row ?? 0), col: -(from.col ?? 0) } : undefined
      const f = range !== undefined ? cut(range, ' ').filter(Boolean).map((r) => addressText(address(r), shift, this.sheetName)).join(',') : text !== undefined ? this.formula(text, shift, this.book) : undefined
      if (!f) return
      if (name === 'Print_Area' || name === 'Print_Titles') { if (out) this.printName(out, `_xlnm.${name}`, f.replace(/(^|[!:,])\$?([A-Z]{1,3})\$?(\d+)/g, '$1$$$2$$$3')); return }
      if (/^(_xlnm|_xlfn)|^_FilterDatabase$/i.test(name)) return
      this.out.names.push({ name, text: f, sheet: sheet === -1 ? undefined : sheet })
    })
  }
  private database(n: XmlNode): void {
    const target = rangesOf(n.a['table:target-range-address'] ?? '')[0], filter = kid(n, 'table:filter')
    if (!target || !validRect(target.rect) || (n.a['table:display-filter-buttons'] !== 'true' && !filter)) return
    const s = this.sheets.find((x) => x.name === target.sheet)
    if (s && !s.out.parts.autoFilter) {
      s.out.parts.autoFilter = odsFilter(target.rect, filter)
      this.out.names.push({ name: '_xlnm._FilterDatabase', text: fixed(s.out.name, target.rect), sheet: this.out.sheets.indexOf(s.out), hidden: true })
    }
  }

  // ---- rules that depend on contents ----
  /** What `cell-content()>5` and its like ask for; formulas moved by `shift`. */
  private condition(text: string, shift: Shift): { op: string; formulas: string[]; kind?: string } | undefined {
    let s = text.trim().replace(/^of:=?|^msoxl:/, ''), kind: string | undefined
    const f = (x: string) => { const t = this.formula('of:=' + x.trim(), shift); if (t === undefined) throw new NoFormula('formula'); return t }
    const m = /^cell-content-is-(whole-number|decimal-number|date|time|text)\(\)(?:\s+and\s+)?/.exec(s)
    if (m) { kind = m[1]; s = s.slice(m[0].length); if (!s) return { op: '', formulas: [], kind } }
    const call = /^([\w-]+)\((.*)\)$/s.exec(s)
    if (call && /^(is-true-formula|formula-is|cell-content-is-in-list|(?:cell-content|cell-content-text-length|value)-is-(?:not-)?between|between|not-between|is-duplicate|unique|top-elements|bottom-elements|begins-with|ends-with|contains-text|not-contains-text)$/.test(call[1])) {
      const args = split(call[2]), name = call[1]
      if (/between$/.test(name)) return { op: /not-between$/.test(name) ? 'notBetween' : 'between', formulas: args.slice(0, 2).map(f), kind: /text-length/.test(name) ? 'text-length' : kind }
      return { op: name, formulas: name === 'cell-content-is-in-list' ? [args.length > 1 || /^"/.test(args[0] ?? '') ? `"${args.map((x) => x.trim().replace(/^"|"$/g, '')).join(',')}"` : f(args[0] ?? '')] : args.map(f), kind }
    }
    const cmp = /^(?:cell-content\(\)|cell-content-text-length\(\)|value\(\))?\s*(<=|>=|!=|<>|=|<|>)\s*(.+)$/s.exec(s)
    if (cmp) return { op: { '=': 'equal', '!=': 'notEqual', '<>': 'notEqual', '>': 'greaterThan', '<': 'lessThan', '>=': 'greaterThanOrEqual', '<=': 'lessThanOrEqual' }[cmp[1]]!, formulas: [f(cmp[2])], kind: s.startsWith('cell-content-text-length') ? 'text-length' : kind }
    return undefined
  }
  private shift(base: string | undefined, list: Rect[]): Shift {
    const from = base ? address(base).from : undefined
    return from ? { row: Math.min(...list.map((r) => r.r1)) - (from.row ?? 0), col: Math.min(...list.map((r) => r.c1)) - (from.col ?? 0) } : { row: 0, col: 0 }
  }
  private put(s: Sheet, where: Rect[], rule: CfRule | string): void {
    s.cf += `<conditionalFormatting sqref="${where.map(rectText).join(' ')}">${typeof rule === 'string' ? rule : ruleXml(rule)}</conditionalFormatting>`
  }
  private conditional(s: Sheet, where: Rect[], condition: string, apply: string, base: string | undefined): void {
    const dxf = this.styles.dxf(apply), shift = this.shift(base, where), text = condition.trim().replace(/^of:=?/, ''), simple = { dxfId: dxf === undefined ? undefined : String(dxf), priority: s.priority++ }
    const plainRule = (a: Record<string, string | number | boolean | undefined>) => this.put(s, where, `<cfRule${attrs({ ...a, ...simple })}/>`)
    let m: RegExpExecArray | null
    if (text === 'duplicate') return plainRule({ type: 'duplicateValues' })
    if (text === 'unique') return plainRule({ type: 'uniqueValues' })
    if ((m = /^(top|bottom)-(elements|percent)\((\d+)\)$/.exec(text))) return plainRule({ type: 'top10', bottom: m[1] === 'bottom', percent: m[2] === 'percent', rank: Number(m[3]) })
    if ((m = /^(above|below)(-equal)?-average$/.exec(text))) return plainRule({ type: 'aboveAverage', aboveAverage: m[1] === 'below' ? '0' : undefined, equalAverage: !!m[2] })
    const cell = (() => { const a = Math.min(...where.map((r) => r.r1)), b = Math.min(...where.map((r) => r.c1)); return rectText({ r1: a, r2: a, c1: b, c2: b }) })()
    if ((m = /^(begins-with|ends-with|contains-text|not-contains-text)\((.*)\)$/s.exec(text))) {
      const arg = this.formula('of:=' + m[2], shift), word = /^"((?:[^"]|"")*)"$/.exec(arg ?? '')?.[1].replace(/""/g, '"')
      if (arg !== undefined && word !== undefined) {
        const [type, operator, f] = ({ 'begins-with': ['beginsWith', 'beginsWith', `LEFT(${cell},LEN(${arg}))=${arg}`], 'ends-with': ['endsWith', 'endsWith', `RIGHT(${cell},LEN(${arg}))=${arg}`], 'contains-text': ['containsText', 'containsText', `NOT(ISERROR(SEARCH(${arg},${cell})))`], 'not-contains-text': ['notContainsText', 'notContains', `ISERROR(SEARCH(${arg},${cell}))`] } as Record<string, string[]>)[m[1]]
        return this.put(s, where, `<cfRule${attrs({ type, operator, text: word, ...simple })}><formula>${xmlText(f)}</formula></cfRule>`)
      }
    }
    if (text === 'is-error' || text === 'is-no-error') return this.put(s, where, `<cfRule${attrs({ type: text === 'is-error' ? 'containsErrors' : 'notContainsErrors', ...simple })}><formula>${text === 'is-error' ? '' : 'NOT('}ISERROR(${cell})${text === 'is-error' ? '' : ')'}</formula></cfRule>`)
    let c: ReturnType<OdsBook['condition']>
    try { c = this.condition(text, shift) } catch (e) { if (!(e instanceof NoFormula)) throw e }
    if (!c) { this.out.lost.add('rules'); return }
    const op = COMPARE.indexOf(c.op)
    if (op > 0) this.put(s, where, { type: 'cellIs', op, formulas: c.formulas, dxf, priority: simple.priority })
    else if (c.op === 'is-true-formula' || c.op === 'formula-is') this.put(s, where, { type: 'expression', op: 0, formulas: c.formulas, dxf, priority: simple.priority })
    else this.out.lost.add('rules')
  }
  /** Rules as LibreOffice adds them, which has more kinds than the standard. */
  private rule(s: Sheet, n: XmlNode): void {
    const where = rangesOf(n.a['calcext:target-range-address'] ?? '').map((r) => r.rect).filter(validRect)
    if (!where.length) return
    const point = (e: XmlNode): Point => { const type = { minimum: 2, 'auto-minimum': 2, maximum: 3, 'auto-maximum': 3, number: 1, percent: 4, percentile: 5, formula: 7 }[e.a['calcext:type'] ?? 'number'] ?? 1, value = e.a['calcext:value'] ?? ''; return type === 7 ? { type, formula: this.formula(value.startsWith('of:') ? value : 'of:=' + value.replace(/^=/, '')) } : { type, value: number(value, 0) } }
    const color = (v: string | undefined) => ({ rgb: 'FF' + (/^#([\da-f]{6})$/i.exec(v ?? '')?.[1] ?? '000000').toUpperCase() }), graphic = (type: 'colorScale' | 'dataBar' | 'iconSet', xml: string) => this.put(s, where, { type: 'expression', op: 0, formulas: [], priority: s.priority++, graphic: { type, xml } })
    for (const k of kids(n)) {
      if (k.name === 'calcext:condition') this.conditional(s, where, k.a['calcext:value'] ?? '', k.a['calcext:apply-style-name'] ?? '', k.a['calcext:base-cell-address'])
      else if (k.name === 'calcext:color-scale') { const list = kids(k, 'calcext:color-scale-entry').slice(0, 3); if (list.length > 1) graphic('colorScale', scaleXml(list.map(point), list.map((e) => color(e.a['calcext:color'])))) }
      else if (k.name === 'calcext:data-bar') { const list = kids(k, 'calcext:formatting-entry').slice(0, 2); if (list.length === 2) graphic('dataBar', barXml(list.map(point), color(k.a['calcext:positive-color']), { min: number(k.a['calcext:min-length'], 10), max: number(k.a['calcext:max-length'], 90), showValue: k.a['calcext:show-value'] !== 'false' })) }
      else if (k.name === 'calcext:icon-set') { const set = ICON_SETS.findIndex((x) => x.toLowerCase() === (k.a['calcext:icon-set-type'] ?? '').toLowerCase()), list = kids(k, 'calcext:formatting-entry').slice(0, 5); if (set >= 0 && list.length === Number(ICON_SETS[set][0])) graphic('iconSet', iconsXml(set, list.map(point), { reverse: false, showValue: k.a['calcext:show-value'] !== 'false' })); else this.out.lost.add('rules') }
      else if (k.name === 'calcext:date-is') {
        const period = { today: 'today', yesterday: 'yesterday', tomorrow: 'tomorrow', 'last-7-days': 'last7Days', 'this-week': 'thisWeek', 'last-week': 'lastWeek', 'next-week': 'nextWeek', 'this-month': 'thisMonth', 'last-month': 'lastMonth', 'next-month': 'nextMonth' }[k.a['calcext:date'] ?? ''], dxf = this.styles.dxf(k.a['calcext:style'] ?? '')
        if (period) this.put(s, where, `<cfRule${attrs({ type: 'timePeriod', dxfId: dxf === undefined ? undefined : String(dxf), priority: s.priority++, timePeriod: period })}/>`); else this.out.lost.add('rules')
      }
    }
  }
  /** Rules of the standard: conditions of the cells' styles. */
  private rules(s: Sheet): void {
    if (!s.rules) {
      const groups = new Map<string, { m: { condition: string; apply: string; base?: string }; where: Rect[] }>()
      for (const [style, where] of s.areas) for (const m of this.styles.get('table-cell', style)?.maps ?? []) { const key = `${m.condition}|${m.apply}|${m.base ?? ''}`, g = groups.get(key); if (g) g.where.push(...where); else groups.set(key, { m, where: [...where] }) }
      for (const { m, where } of groups.values()) this.guard(() => this.conditional(s, joined(where), m.condition, m.apply, m.base))
    }
    if (s.cf) s.out.parts.conditionalFormatting = s.cf
  }
  private checks(s: Sheet): void {
    let xml = '', n = 0
    for (const [name, list] of s.checks) {
      const v = this.validations.get(name)
      if (!v) continue
      const where = joined(list), help = kid(v, 'table:help-message'), error = kid(v, 'table:error-message'), show = v.a['table:display-list']
      let c: ReturnType<OdsBook['condition']>
      try { c = v.a['table:condition'] ? this.condition(v.a['table:condition'], this.shift(v.a['table:base-cell-address'], where)) : { op: '', formulas: [] } } catch (e) { if (!(e instanceof NoFormula)) throw e }
      if (!c) { this.out.lost.add('formulas'); continue }
      const list1 = c.op === 'cell-content-is-in-list', custom = c.op === 'is-true-formula' || c.op === 'formula-is', op = VALID_OPS.indexOf(c.op)
      const type = list1 ? 3 : custom ? 7 : c.kind ? { 'whole-number': 1, 'decimal-number': 2, date: 4, time: 5, 'text-length': 6, text: 0 }[c.kind] ?? 0 : c.formulas.length ? 2 : 0
      xml += validationXml({ type, style: Math.max(0, ['stop', 'warning', 'information'].indexOf(error?.a['table:message-type'] ?? 'stop')), dropdown: show !== 'none', blank: v.a['table:allow-empty-cell'] !== 'false', input: help?.a['table:display'] === 'true', error: error?.a['table:display'] === 'true', op: Math.max(0, op), titles: [help?.a['table:title'] ?? '', error?.a['table:title'] ?? ''], texts: [help ? textOf(help).text : '', error ? textOf(error).text : ''], formulas: c.formulas, sqref: where.map(rectText).join(' ') })
      n++
    }
    if (n) s.out.parts.dataValidations = `<dataValidations count="${n}">${xml}</dataValidations>`
  }

  // ---- sheet settings ----
  private structure(a: Record<string, string>): void {
    const key = a['table:protection-key']
    this.out.protection = { lockStructure: '1', ...(key && { workbookAlgorithmName: digest(a['table:protection-key-digest-algorithm']), workbookHashValue: key, workbookSaltValue: '', workbookSpinCount: '0' }) }
  }
  private protect(out: OutSheet, a: Record<string, string>, may: Record<string, string> | undefined): void {
    if (a['table:protected'] !== 'true') return
    const key = a['table:protection-key'], yes = (k: string) => may?.[`table:${k}`] === 'true' || may?.[`loext:${k}`] === 'true'
    // Without a list both programs let people select everything.
    const select = (k: string) => (may && !yes(k) ? '1' : undefined)
    out.parts.sheetProtection = `<sheetProtection${attrs({ algorithmName: key ? digest(a['table:protection-key-digest-algorithm']) : undefined, hashValue: key || undefined, saltValue: key ? '' : undefined, spinCount: key ? '0' : undefined, sheet: true, objects: true, scenarios: true, selectLockedCells: select('select-protected-cells'), selectUnlockedCells: select('select-unprotected-cells'), insertColumns: yes('insert-columns') ? '0' : undefined, insertRows: yes('insert-rows') ? '0' : undefined, deleteColumns: yes('delete-columns') ? '0' : undefined, deleteRows: yes('delete-rows') ? '0' : undefined, autoFilter: yes('use-autofilter') ? '0' : undefined, pivotTables: yes('use-pivot') ? '0' : undefined })}/>`
  }
  private page(out: OutSheet, master: string): void {
    const m = this.styles.masters.get(master), layout = this.styles.layouts.get(m?.a['style:page-layout-name'] ?? '')
    if (!m || !layout) return
    const p = kid(layout, 'style:page-layout-properties')?.a ?? {}, inch = (s: string | undefined) => { const n = points(s); return n === undefined ? undefined : Math.round((n / 72) * 1e4) / 1e4 }
    const band = (kind: 'header' | 'footer') => {
      const n = kid(m, `style:${kind}`), on = !!n && n.a['style:display'] !== 'false', size = kid(kid(layout, `style:${kind}-style`), 'style:header-footer-properties')?.a
      const side = kind === 'header' ? 'top' : 'bottom', outer = inch(p[`fo:margin-${side}`] ?? p['fo:margin']) ?? 0.75, high = on && size ? inch(size['svg:height'] ?? size['fo:min-height']) ?? 0 : 0
      const shown = (tag: string) => { const x = kid(m, tag); return x && x.a['style:display'] !== 'false' ? headline(x) : undefined }
      return { outer, all: outer + high, odd: on ? headline(n!) : '', even: shown(`style:${kind}-left`), first: shown(`style:${kind}-first`) }
    }
    const head = band('header'), foot = band('footer')
    out.parts.pageMargins = `<pageMargins${attrs({ left: inch(p['fo:margin-left'] ?? p['fo:margin']) ?? 0.7, right: inch(p['fo:margin-right'] ?? p['fo:margin']) ?? 0.7, top: head.all, bottom: foot.all, header: head.outer, footer: foot.outer })}/>`
    const even = !!(head.even || foot.even), first = !!(head.first || foot.first), el = (tag: string, s: string | undefined) => (s ? `<${tag}>${xmlText(s)}</${tag}>` : '')
    if (head.odd || foot.odd || even || first) out.parts.headerFooter = `<headerFooter${attrs({ differentOddEven: even, differentFirst: first })}>${el('oddHeader', head.odd)}${el('oddFooter', foot.odd)}${el('evenHeader', head.even)}${el('evenFooter', foot.even)}${el('firstHeader', head.first)}${el('firstFooter', foot.first)}</headerFooter>`
    const w = points(p['fo:page-width']), h = points(p['fo:page-height']), size = w && h ? PAPERS.find(([, a, b]) => Math.abs(Math.min(w, h) - a) < 4 && Math.abs(Math.max(w, h) - b) < 4)?.[0] : undefined
    const scale = Math.round(number(/^[\d.]+/.exec(p['style:scale-to'] ?? '')?.[0], 100)), x = p['style:scale-to-X'], y = p['style:scale-to-Y'], pages = p['style:scale-to-pages'], fit = x !== undefined || y !== undefined || pages !== undefined, start = p['style:first-page-number'], from = start && start !== 'continue' ? times(start, 32767) : undefined
    out.parts.pageSetup = `<pageSetup${attrs({ paperSize: size, scale: scale >= 10 && scale <= 400 && scale !== 100 ? scale : undefined, orientation: p['style:print-orientation'] === 'landscape' ? 'landscape' : p['style:print-orientation'] === 'portrait' ? 'portrait' : undefined, firstPageNumber: from, useFirstPageNumber: from !== undefined, fitToWidth: fit && Number(x ?? 1) !== 1 ? String(Math.trunc(number(x, 1))) : undefined, fitToHeight: fit && Number(y ?? (pages ?? 0)) !== 1 ? String(Math.trunc(number(y ?? pages, 0))) : undefined, pageOrder: p['style:print-page-order'] === 'ltr' ? 'overThenDown' : undefined })}/>`
    if (fit) out.parts.sheetPr = out.parts.sheetPr?.replace('</sheetPr>', '<pageSetUpPr fitToPage="1"/></sheetPr>') ?? '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
    const center = p['style:table-centering'] ?? 'none', print = p['style:print']?.split(' ') ?? []
    if (center !== 'none' || print.includes('grid') || print.includes('headers')) out.parts.printOptions = `<printOptions${attrs({ horizontalCentered: center === 'both' || center === 'horizontal', verticalCentered: center === 'both' || center === 'vertical', headings: print.includes('headers'), gridLines: print.includes('grid') })}/>`
  }
  private view(out: OutSheet, a: Record<string, string | number | boolean | undefined>, pane = ''): void { out.parts.sheetViews = `<sheetViews><sheetView${attrs(a)} workbookViewId="0">${pane}</sheetView></sheetViews>` }
  /** LibreOffice keeps frozen panes and the like in a part of its own. */
  settings(xml: string): void {
    this.guard(() => {
      const p = new Pull(xml)
      while (p.next()) if (p.name === 'config:config-item-map-named' && p.attrs()['config:name'] === 'Tables') break
      if (p.name !== 'config:config-item-map-named') return
      for (const e of kids(p.tree(), 'config:config-item-map-entry')) {
        const s = this.sheets.find((x) => x.name === e.a['config:name'])
        if (!s) continue
        const v = Object.fromEntries(kids(e, 'config:config-item').map((k) => [k.a['config:name'] ?? '', plain(k)])), frozen = (k: string, most: number) => (v[`${k}SplitMode`] === '2' ? Math.min(most - 1, Math.max(0, Math.trunc(number(v[`${k}SplitPosition`], 0)))) : 0)
        const x = frozen('Horizontal', MAX_COLS), y = frozen('Vertical', MAX_ROWS), zoom = Math.round(number(v.ZoomValue, 100)), right = Math.max(x, Math.trunc(number(v.PositionRight, x))), bottom = Math.max(y, Math.trunc(number(v.PositionBottom, y)))
        this.view(s.out, { rightToLeft: /rightToLeft="1"/.test(s.out.parts.sheetViews ?? ''), showGridLines: v.ShowGrid === 'false' ? '0' : undefined, showZeros: v.ShowZeroValues === 'false' ? '0' : undefined, showRowColHeaders: v.HasColumnRowHeaders === 'false' ? '0' : undefined, zoomScale: zoom >= 10 && zoom <= 400 && zoom !== 100 ? zoom : undefined }, x || y ? `<pane${attrs({ xSplit: x || undefined, ySplit: y || undefined, topLeftCell: rectText({ r1: y ? bottom : 0, r2: y ? bottom : 0, c1: x ? right : 0, c2: x ? right : 0 }), activePane: x && y ? 'bottomRight' : x ? 'topRight' : 'bottomLeft', state: 'frozen' })}/>` : '')
      }
    })
    const active = unescapeXml(/config:name="ActiveTable"[^>]*>([^<]*)</.exec(xml)?.[1] ?? ''), i = this.sheets.findIndex((s) => s.name === active)
    if (i >= 0) this.out.activeTab = i
  }
}

const digest = (how = ''): string => (/sha1$/i.test(how) || !how ? 'SHA-1' : /sha256$/i.test(how) ? 'SHA-256' : /sha512$/i.test(how) ? 'SHA-512' : how)
const hides = (a: Record<string, string>): boolean => a['table:visibility'] === 'collapse' || a['table:visibility'] === 'filter'
const add = (m: Map<string, Rect[]>, key: string, r: Rect): void => {
  const list = m.get(key)
  if (!list) { m.set(key, [r]); return }
  const last = list[list.length - 1]
  // Cells of a column come one row at a time.
  if (last.c1 === r.c1 && last.c2 === r.c2 && last.r2 + 1 === r.r1) last.r2 = r.r2
  else if (last.r1 === r.r1 && last.r2 === r.r2 && last.c2 + 1 === r.c1) last.c2 = r.c2
  else list.push(r)
}
/** Fewer, bigger rectangles. */
function joined(list: Rect[]): Rect[] {
  const out: Rect[] = []
  for (const r of [...list].sort((a, b) => a.c1 - b.c1 || a.c2 - b.c2 || a.r1 - b.r1)) { const last = out[out.length - 1]; if (last && last.c1 === r.c1 && last.c2 === r.c2 && last.r2 + 1 >= r.r1) last.r2 = Math.max(last.r2, r.r2); else out.push({ ...r }) }
  out.sort((a, b) => a.r1 - b.r1 || a.r2 - b.r2 || a.c1 - b.c1)
  const wide: Rect[] = []
  for (const r of out) { const last = wide[wide.length - 1]; if (last && last.r1 === r.r1 && last.r2 === r.r2 && last.c2 + 1 >= r.c1) last.c2 = Math.max(last.c2, r.c2); else wide.push(r) }
  return wide
}
const fixed = (sheet: string, r: Rect): string => {
  const [a, b = a] = rectText(r).split(':'), dollar = (s: string) => s.replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2')
  return `${quoteSheet(sheet)}!${r.r1 === 0 && r.r2 === MAX_ROWS - 1 ? `$${a.replace(/\d+/, '')}:$${b.replace(/\d+/, '')}` : r.c1 === 0 && r.c2 === MAX_COLS - 1 ? `$${r.r1 + 1}:$${r.r2 + 1}` : a === b ? dollar(a) : `${dollar(a)}:${dollar(b)}`}`
}
/** Arguments of a condition: cut at commas and semicolons outside brackets and quotes. */
function split(s: string): string[] {
  const out: string[] = []
  let depth = 0, quote = '', from = 0
  for (let i = 0; i < s.length; i++) {
    const c = s[i]
    if (quote) { if (c === quote) quote = '' } else if (c === '"' || c === "'") quote = c
    else if (c === '(' || c === '[' || c === '{') depth++; else if (c === ')' || c === ']' || c === '}') depth--
    else if ((c === ',' || c === ';') && !depth) { out.push(s.slice(from, i)); from = i + 1 }
  }
  out.push(s.slice(from))
  return out
}
/** Excel's codes for a header or footer. */
function headline(n: XmlNode): string {
  const walk = (x: XmlNode): string => x.kids.map((k) => typeof k === 'string' ? k.replace(/[ \t\r\n]+/g, ' ').replace(/&/g, '&&') : k.name === 'text:s' ? ' '.repeat(times(k.a['text:c'], 100)) : FIELDS[k.name] ?? walk(k)).join('')
  const lines = (x: XmlNode) => kids(x).filter((k) => k.name === 'text:p' || k.name === 'text:h').map(walk).join('\n'), region = (k: string) => { const r = kid(n, `style:region-${k}`); return r ? lines(r) : '' }
  const l = region('left'), c = region('center') || lines(n), r = region('right')
  return ((l && `&L${l}`) + (c && `&C${c}`) + (r && `&R${r}`)).slice(0, 255)
}
const FIELDS: Record<string, string> = { 'text:page-number': '&P', 'text:page-count': '&N', 'text:sheet-name': '&A', 'text:date': '&D', 'text:time': '&T', 'text:title': '&F', 'text:file-name': '&F' }
/** Paper sizes by Excel's number, in points. */
const PAPERS: [number, number, number][] = [[1, 612, 792], [5, 612, 1008], [3, 792, 1224], [7, 522, 756], [8, 842, 1191], [9, 595, 842], [11, 420, 595], [12, 729, 1032], [13, 516, 729], [20, 297, 684], [27, 312, 624]]
