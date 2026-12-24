/**
 * .xls workbooks (Excel 97-2003, and Excel 5/95): a compound file whose "Workbook" stream is a list
 * of records, the workbook's own first and then those of every sheet. A record that makes no sense
 * is left out and counted; the rest of the file is still read.
 */
import { Cfb } from '../cfb'
import { BUILTIN_THEMES } from '../../model/themes'
import { themeToXml } from '../themeXml'
import { BookLink, linkError, virtualPath } from './bookLinks'
import { Bytes, Damaged, errorText, rkValue, utf16 } from './bytes'
import { barXml, BUILTIN_NAMES, iconsXml, Palette, ruleXml, scaleXml, styleName, validationXml, type CfRule, type Point } from './look'
import { a1, attrs, colorXml, fontXml, concat, OutBook, rectText, Styles, validRect, xmlText, type Cached, type Color, type Font, type OutSheet, type Rect } from './package'
import { formulaText, NoFormula, quoteSheet, type FormulaContext } from './ptg'
import { Pieces, records, whole, XlsText, type Rec } from './xlsRecords'
import { openZip } from './zip'
import { readCfColor, readDxf, readFont, readXf, readXfExt, xfParts, type Xf } from './xlsStyles'

/** The file needs a password (or, `cipher`, uses an encryption nobody here knows). */
export class XlsEncrypted extends Error {}

const BOF = 0x809, EOF = 0x0a
interface Tab { name: string; at: number; kind: number; state: number; out?: OutSheet; index: number }
interface Formula { code: Uint8Array; extra: Uint8Array }
interface Shared extends Formula { rect: Rect }
interface Link { self: boolean; addin: boolean; names: string[]; /** Another workbook. */ book?: BookLink }
/** Excel 5 names a sheet in each such record: one of this workbook, or one of another. */
interface OldSheet { name?: string; book?: BookLink; sheet?: string; addin?: boolean; /** Names it uses there. */ names: string[] }

export async function xlsToPackage(file: Uint8Array): Promise<OutBook> {
  const cfb = new Cfb(file), stream = cfb.stream('Workbook') ?? cfb.stream('Book')
  if (!stream?.length) throw new Error('This file is not an Excel workbook.')
  const book = new XlsBook(stream)
  if (cfb.names().some((n) => n.startsWith('_vba_project_cur/'))) book.out.lost.add('macros')
  const out = book.read()
  if (book.themeZip) {
    // A theme other than the default one comes as a package of its own.
    try {
      const zip = openZip(concat(book.themeZip)), name = zip.names().find((n) => /theme\/theme\d*\.xml$/i.test(n))
      if (name) out.theme = await zip.bytes(name)
    } catch { /* Excel's own colours will do. */ }
  }
  return out
}

/** SqRef-like lists: rows, then columns. */
const rect = (r: Bytes, narrow = false): Rect => { const r1 = r.u16(), r2 = r.u16(); return narrow ? { r1, r2, c1: r.u8(), c2: r.u8() } : { r1, r2, c1: r.u16(), c2: r.u16() } }
const rects = (r: Bytes, n: number): Rect[] => { const out: Rect[] = []; for (; n > 0; n--) { const x = rect(r); if (validRect(x)) out.push(x) } return out }
const cString = (s: string): string => { const i = s.indexOf('\0'); return i < 0 ? s : s.slice(0, i) }

class XlsBook {
  readonly out = new OutBook()
  private biff: 5 | 8
  private text: XlsText
  private palette = new Palette()
  private tabs: Tab[] = []
  private fonts: Font[] = []
  private formats = new Map<number, string>()
  private xfs: Xf[] = []
  private strings: number[] = []
  private links: Link[] = []
  private xti: { book: number; first: number; last: number }[] = []
  /** Excel 5: sheets named by EXTERNSHEET records. */
  private own: OldSheet[] = []
  /** The workbook whose values follow. */
  private linked?: BookLink
  private names: { name: string; builtin: boolean; hidden: boolean; sheet: number; on?: string; f: Formula; func: boolean; comment?: string }[] = []
  /** Cell format number -> `s`. */
  private s = new Map<number, number>()
  private styleOf = new Map<number, number>()
  private ctx: FormulaContext

  constructor(private readonly b: Uint8Array) {
    const r = new Bytes(b)
    const id = r.u16()
    r.skip(2)
    const version = id === BOF ? r.u16() : 0
    if (version !== 0x600 && version !== 0x500) throw new Error('This workbook was saved by Excel 4 or older, which Mythra Ledger cannot open. Save it as .xlsx in Excel first.')
    this.biff = version === 0x600 ? 8 : 5
    this.text = new XlsText(this.biff)
    this.ctx = {
      biff: this.biff, ansi: this.text.ansi,
      sheets: (i) => {
        const x = this.xti[i], link = x && this.links[x.book]
        if (link?.book) return link.book.sheets(x.first, x.last)
        if (!link?.self) throw new NoFormula('link')
        return this.sheets(x.first, x.last)
      },
      sheets5: (i, first, last) => {
        if (i < 0) return this.sheets((first << 16) >> 16, (last << 16) >> 16)
        const x = this.own[i - 1]
        if (x?.book && x.sheet !== undefined) return `[${x.book.number}]${x.sheet}`
        if (x?.name === undefined) throw new NoFormula('link')
        return x.name
      },
      name: (i) => { const n = this.names[i - 1]; if (!n) throw new NoFormula('name'); return n.builtin ? '_xlnm.' + n.name : n.name },
      nameX: (sheet, i) => {
        if (this.biff === 5) {
          if (sheet < 0) return this.ctx.name(i)
          const x = this.own[sheet - 1], n = x?.names[i - 1]
          if (n === undefined || !(x.book || x.addin)) throw new NoFormula('link')
          return x.book ? `'[${x.book.number}]'!${n}` : n
        }
        const x = this.xti[sheet], link = x && this.links[x.book]
        if (link?.addin) { const n = link.names[i - 1]; if (n) return n }
        if (link?.book) return link.book.name(i)
        if (!link?.self) throw new NoFormula('link')
        const n = this.names[i - 1], tab = n && this.tabs[n.sheet - 1]
        if (!n) throw new NoFormula('name')
        return tab ? `${quoteSheet(tab.out?.name ?? tab.name)}!${n.name}` : n.name
      }
    }
  }
  private sheets(first: number, last: number): string | null {
    const a = this.tabs[first], b = this.tabs[last]
    if (first < 0 || last < 0 || !a || !b) return null
    const name = (t: Tab) => t.out?.name ?? t.name
    return a === b ? name(a) : `${name(a)}:${name(b)}`
  }
  /** Runs one record; a damaged one costs only itself. */
  private guard(fn: () => void): void {
    try { fn() } catch (e) {
      if (!(e instanceof Damaged) && !(e instanceof RangeError)) throw e
      this.out.lost.add('damaged')
    }
  }
  /** Formula text, or undefined with the reason counted. */
  formula(f: Formula, at?: { row: number; col: number }): string | undefined {
    try { return formulaText(f.code, f.extra, this.ctx, at) } catch (e) {
      if (!(e instanceof NoFormula) && !(e instanceof Damaged)) throw e
      this.out.lost.add(e.message === 'link' ? 'links' : 'formulas')
      return undefined
    }
  }

  read(): OutBook {
    this.globals()
    if (!this.tabs.length) this.searchSheets()
    for (const t of this.tabs) {
      if (t.kind === 0) { t.out = this.out.sheet(t.name); t.out.state = t.state === 1 ? 'hidden' : t.state === 2 ? 'veryHidden' : 'visible'; t.index = this.out.sheets.length - 1 }
      else if (t.kind !== 6) this.out.lost.add(t.kind === 2 ? 'chartSheets' : 'macroSheets')
    }
    if (!this.out.sheets.length) throw new Error('This workbook has no worksheets that Mythra Ledger could open.')
    this.styles()
    this.definedNames()
    for (const t of this.tabs) if (t.out) new XlsSheet(this, t.out, t.index).read(records(this.b, t.at))
    for (const b of this.books) b.finish()
    const active = this.tabs[this.out.activeTab]
    this.out.activeTab = active?.out ? active.index : 0
    return this.out
  }

  /** The list of sheets is damaged: their beginnings can still be told by their contents. */
  private searchSheets(): void {
    const { b } = this, version = this.biff === 8 ? 6 : 5
    for (let at = b.indexOf(9); at >= 0 && at + 8 <= b.length && this.tabs.length < 1000; at = b.indexOf(9, at + 1)) if (b[at + 1] === 8 && b[at + 3] === 0 && b[at + 4] === 0 && b[at + 5] === version && b[at + 6] === 0x10 && b[at + 7] === 0) this.tabs.push({ at, state: 0, kind: 0, name: `Sheet${this.tabs.length + 1}`, index: -1 })
    if (!this.tabs.length) throw new Error('This workbook is damaged and cannot be opened.')
    this.out.lost.add('damaged')
  }
  private globals(): void {
    const sst: Uint8Array[][] = [], ext = new Map<number, Uint8Array>()
    let checked = false, themeVersion = -1, theme: Uint8Array[] = [], depth = 0
    // The palette comes after the fonts and formats that use it.
    for (const rec of records(this.b, 0)) { if (rec.id === EOF) break; if (rec.id === 0x92) this.guard(() => this.readPalette(new Bytes(whole(rec)))) }
    for (const rec of records(this.b, 0)) {
      if (rec.id === EOF && --depth <= 0) break
      if (rec.id === BOF) depth++
      this.guard(() => {
        const r = new Bytes(whole(rec))
        switch (rec.id) {
          case 0x2f: throw new XlsEncrypted('This workbook is protected with a password.')
          case 0x42: this.text.page(r.u16()); break
          case 0x22: this.out.date1904 = r.u16() === 1; break
          case 0x3d: r.skip(10); this.out.activeTab = r.u16(); break
          case 0x85: { const at = r.u32(), state = r.u8() & 3, kind = r.u8(); this.tabs.push({ at, state, kind: this.biff === 5 && kind > 6 ? 0 : kind, name: this.text.short(r), index: -1 }); break }
          case 0x31: this.fonts.push(readFont(r, this.biff, this.palette, this.text)); break
          case 0x41e: { const id = r.u16(); this.formats.set(id, this.biff === 8 ? this.text.long(r) : this.text.short(r)); break }
          case 0xe0: this.xfs.push(readXf(r, this.biff, this.palette)); break
          case 0xfc: sst.push([rec.data, ...rec.more]); break
          case 0x1ae: {
            const sheets = r.u16(), kind = r.u16(), link: Link = { self: kind === 0x401, addin: kind === 0x3a01, names: [] }
            this.links.push(link)
            this.linked = undefined
            if (link.self || link.addin) break
            const to = virtualPath(this.text.chars(r, kind))
            if (to) { link.book = this.linked = this.otherBook(to.path); for (let i = 0; i < sheets; i++) link.book.link.sheets.push({ name: this.text.long(r) }) }
            break
          }
          case 0x17: case 0x23: case 0x59: case 0x5a: this.linkRecord(rec.id, r); break
          case 0x18: this.name(r); break
          case 0x894: { r.skip(12); const n = r.u16(), m = r.u16(), name = this.text.chars(r, n), hit = this.names.find((x) => x.name === name); if (hit) hit.comment = this.text.chars(r, m); break }
          case 0x12: if (r.u16()) this.protect({ lockStructure: '1' }); break
          case 0x19: if (r.u16()) this.protect({ lockWindows: '1' }); break
          case 0x13: { const hash = r.u16(); if (hash) this.protect({ workbookPassword: hash.toString(16).toUpperCase().padStart(4, '0') }); break }
          case 0x5b: {
            const advice = r.u16() !== 0, hash = r.u16()
            if (advice || hash) this.out.sharing = { readOnlyRecommended: advice, userName: r.left ? (this.biff === 8 ? this.text.long(r) : this.text.short(r)) || undefined : undefined, reservationPassword: hash ? hash.toString(16).toUpperCase().padStart(4, '0') : undefined }
            break
          }
          case 0x87c: checked = true; break
          case 0x87d: r.skip(14); ext.set(r.u16(), r.bytes(r.left)); break
          case 0x896: r.skip(12); themeVersion = r.u32(); theme = [r.bytes(r.left)]; break
          case 0x87f: if (theme.length) { r.skip(12); theme.push(r.bytes(r.left)) } break
          case 0x1c1: this.recalculated = true; break
        }
      })
    }
    // Excel calculates files of programs that did not say with which version they did.
    if (!this.recalculated) this.out.calc.fullCalcOnLoad = true
    this.guard(() => { for (const x of sst) this.sharedStrings(x) })
    // Colours of themes hold only as long as an older Excel has not changed the formats since.
    if (checked) for (const [i, data] of ext) this.guard(() => { const x = this.xfs[i]; if (x) x.ext = readXfExt(new Bytes(data), this.palette) })
    if (theme.length && theme[0].length) this.themeZip = theme
    else if (themeVersion >= 0) this.out.theme = themeToXml(BUILTIN_THEMES.find((t) => t.name === 'Office 2007 - 2010')!)
  }
  private readPalette(r: Bytes): void {
    const n = Math.min(56, r.u16())
    for (let i = 0; i < n; i++) { const c = [r.u8(), r.u8(), r.u8()]; r.skip(1); this.palette.colors[i] = 'FF' + c.map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase() }
  }
  private recalculated = false
  /** A little package of its own around the theme part. */
  themeZip?: Uint8Array[]
  private protect(a: Record<string, string>): void { this.out.protection = { ...this.out.protection, ...a } }

  /** Every sheet of an Excel 5 file has such a list of its own. */
  resetSheets(): void { this.own = []; this.linked = undefined }
  /** What other sheets and workbooks formulas refer to, and the values last read from those. */
  linkRecord(id: number, r: Bytes): void {
    if (id === 0x17) this.externSheet(r)
    else if (id === 0x23) this.externName(r)
    else if (id === 0x59) { const n = r.i16(); this.linked?.table(this.biff === 8 ? r.u16() : this.linked.link.sheets.findIndex((s) => s.name === this.own[this.own.length - 1]?.sheet), n < 0) }
    else {
      const last = r.u8(), first = r.u8(), row = r.u16()
      for (let col = first; col <= last; col++) {
        const type = r.u8()
        if (type === 1) this.linked?.cell(row, col, r.f64())
        else if (type === 2) this.linked?.cell(row, col, this.biff === 8 ? this.text.long(r) : this.text.short(r))
        else { const v = r.u8(); r.skip(7); this.linked?.cell(row, col, type === 4 ? v !== 0 : type === 16 ? linkError(v) : null) }
      }
    }
  }
  private otherBook(path: string): BookLink {
    const link = { path, sheets: [], names: [] }, book = new BookLink(link, this.out.links.push(link))
    this.books.push(book)
    return book
  }
  private books: BookLink[] = []
  private externSheet(r: Bytes): void {
    if (this.biff === 8) { for (let n = r.u16(); n > 0; n--) this.xti.push({ book: r.u16(), first: r.i16(), last: r.i16() }); return }
    const n = r.u8(), kind = r.u8(), x: OldSheet = { names: [] }
    this.own.push(x)
    this.linked = undefined
    if (kind === 3) { x.name = this.text.ansi(r.bytes(n)); return }
    if (kind === 0x3a) { x.addin = true; return }
    r.at--
    const to = kind > 2 || kind === 1 ? virtualPath(this.text.ansi(r.bytes(r.left === n + 1 ? r.left : Math.min(n, r.left))), true) : undefined
    if (!to) return
    // One record for every sheet; each sheet of this workbook has a list of its own.
    const same = this.books.find((b) => b.link.path === to.path) ?? this.otherBook(to.path)
    x.book = this.linked = same
    x.sheet = to.sheet
    if (to.sheet !== undefined && !same.link.sheets.some((s) => s.name === to.sheet)) same.link.sheets.push({ name: to.sheet })
  }
  private externName(r: Bytes): void {
    const flags = r.u16(), on = r.u16()
    r.skip(2)
    const text = this.text.short(r), name = flags & 1 && BUILTIN_NAMES[text.charCodeAt(0)] ? `_xlnm.${BUILTIN_NAMES[text.charCodeAt(0)]}` : text
    if (this.biff === 8) { this.links[this.links.length - 1]?.names.push(name); this.linked?.addName(name, on, r.left >= 2 ? r.bytes(r.u16()) : undefined); return }
    const x = this.own[this.own.length - 1], names = this.linked?.link.names
    x?.names.push(name)
    if (names && !names.some((n) => n.name === name)) names.push({ name })
  }
  private name(r: Bytes): void {
    const flags = r.u16()
    r.skip(1)
    const n = r.u8(), size = r.u16()
    // Excel 5 has the sheet as a place in its list of sheet names, which came before; the sheets come later.
    const named = r.u16(), sheet = r.u16(), on = this.biff === 5 && named ? this.own[named - 1]?.name ?? '' : undefined
    r.skip(4)
    const text = this.text.chars(r, n), builtin = !!(flags & 0x20) || text === '_FilterDatabase'
    this.names.push({ name: flags & 0x20 ? BUILTIN_NAMES[text.charCodeAt(0)] ?? text : text, builtin, hidden: !!(flags & 1), func: !!(flags & 0x0a), sheet, on, f: { code: r.bytes(size), extra: r.bytes(r.left) } })
  }
  private sharedStrings(pieces: Uint8Array[]): void {
    const r = new Pieces(pieces)
    r.skip(4)
    for (let n = r.u32(); n > 0; n--) { const { text, runs } = r.rich(); this.strings.push(this.richText(text, runs)) }
  }
  richText(text: string, runs: [number, number][]): number {
    return runs.length ? this.out.texts.rich(text, runs.map(([at, f]) => ({ at, font: fontXml(this.fonts[f > 4 ? f - 1 : f] ?? this.fonts[0] ?? {}, true) }))) : this.out.texts.add(text)
  }
  string(i: number): number | undefined { return this.strings[i] }

  private styles(): void {
    const styles = (this.out.styles = new Styles(fontXml(this.fonts[0] ?? { name: 'Arial', size: 10 })))
    const parts = (x: Xf) => xfParts(x, this.fonts, (id) => this.format(id))
    const plain = { font: fontXml(this.fonts[0] ?? {}), fill: '<fill><patternFill patternType="none"/></fill>', border: '<border><left/><right/><top/><bottom/><diagonal/></border>', numFmt: 0 }
    this.styleOf.set(0, styles.style('Normal', this.xfs[0] ? parts(this.xfs[0]) : plain, { builtinId: 0 }))
    const seen = new Set(['normal'])
    let last = -1
    for (const rec of records(this.b, 0)) {
      if (rec.id === EOF) break
      if (rec.id !== 0x293) continue
      this.guard(() => {
        const r = new Bytes(whole(rec)), head = r.u16(), i = head & 0xfff, x = this.xfs[i]
        if (!x || i === 0) return
        const builtin = !!(head & 0x8000), id = builtin ? r.u8() : -1, level = builtin ? r.u8() : 0, name = builtin ? styleName(id, level) : this.biff === 8 ? this.text.long(r) : this.text.short(r)
        if (!name || seen.has(name.toLowerCase())) return
        seen.add(name.toLowerCase())
        last = styles.style(name, parts(x), builtin ? { builtinId: id, iLevel: id === 1 || id === 2 ? level : undefined } : {})
        this.styleOf.set(i, last)
      })
    }
    // Number 15 is the format of cells that have none; `s="0"` must mean the same.
    const normal = this.xfs[15] ?? this.xfs.find((x) => !x.style)
    if (normal) styles.cell({ ...parts(normal), style: this.styleOf.get(normal.parent) ?? 0 })
    else styles.cell(plain)
  }
  private format(id: number): number {
    const code = this.formats.get(id)
    // Numbers below 50 are the same in .xlsx; a text that comes with them depends on the country.
    return code === undefined || (id > 0 && id < 50 && ![5, 6, 7, 8, 41, 42, 43, 44].includes(id) && !/["\\[]/.test(code)) ? (id < 50 ? id : 0) : id === 0 ? 0 : this.out.styles.format(code)
  }
  /** `s` attribute of a cell format. */
  cellStyle(i: number): number {
    let s = this.s.get(i)
    if (s === undefined) {
      const x = this.xfs[i]
      s = x ? this.out.styles.cell({ ...xfParts(x, this.fonts, (id) => this.format(id)), style: this.styleOf.get(x.style ? i : x.parent) ?? 0 }) : 0
      this.s.set(i, s)
    }
    return s
  }
  dxf(r: Bytes, size?: number): number { return this.out.styles.dxfs.id(readDxf(r, this.palette, this.text, (id) => this.formats.get(id), (code) => this.out.styles.format(code), size)) }
  color(r: Bytes): Color | undefined { return readCfColor(r, this.palette) }
  paletteColor(i: number): Color | undefined { return this.palette.color(i) }
  textOf(): XlsText { return this.text }
  version(): 5 | 8 { return this.biff }

  private definedNames(): void {
    for (const n of this.names) {
      if (n.on !== undefined) n.sheet = this.tabs.findIndex((t) => t.name === n.on) + 1 || -1
      // Names of newer functions, and of macros, are only there for formulas.
      if (n.func || n.name.startsWith('_xl')) continue
      const tab = n.sheet ? this.tabs[n.sheet - 1] : undefined
      if (n.sheet && !tab?.out) continue
      if (n.builtin && !['Print_Area', 'Print_Titles', '_FilterDatabase', 'Criteria', 'Extract'].includes(n.name)) continue
      if (!n.f.code.length) continue
      const text = this.formula(n.f)
      if (text === undefined) continue
      if (n.builtin && n.name === '_FilterDatabase' && tab) this.filters.set(tab.index, text)
      this.out.names.push({ name: n.builtin ? '_xlnm.' + n.name : n.name, text, sheet: tab?.index, hidden: n.hidden, comment: n.comment })
    }
  }
  /** Range of each sheet's AutoFilter. */
  readonly filters = new Map<number, string>()
}

interface Pending { row: number; col: number; s: number; value: Cached; f: Formula; waits: boolean }

class XlsSheet {
  private shared = new Map<number, Shared>()
  private pending: Pending | null = null
  private notes = new Map<number, string>()
  private object = -1
  private formats = new Map<number, { sqref: string; at: { row: number; col: number }; rules: { rule: CfRule; id: number }[] }>()
  private rules: { sqref: string; rule: CfRule }[] = []
  private group = -1
  private view: Record<string, string | number | boolean | undefined> = {}
  private pane = ''
  private protection: Record<string, string | undefined> | null = null
  private locks: Record<string, string | undefined> = {}
  private allowed = 0
  private margins: Record<string, number> = {}
  private setup: Record<string, string | number | undefined> = {}
  private page: Record<string, boolean> = {}
  private header = ''
  private footer = ''
  private hf: { a: string; xml: string } = { a: '', xml: '' }
  private widths: { default?: number; exact?: number } = {}
  private filterCols: string[] = []
  private filterList: { col: number; left: number; values: string[] } | null = null
  private sheetPr = { a: '', tab: '', outline: '', fit: false }
  private cols: string[] = []
  private valid: string[] = []
  private ranges: string[] = []
  private links: { rect: Rect; to: { url?: string; location?: string; tooltip?: string } }[] = []
  private arrays = new Set<number>()

  constructor(private book: XlsBook, private out: OutSheet, private index: number) {}
  private get lost() { return this.book.out.lost }

  read(list: Iterable<Rec>): void {
    let depth = 0
    this.book.resetSheets()
    for (const rec of list) {
      if (rec.id === BOF) { if (depth++ > 0) this.lost.add('charts'); continue }
      if (rec.id === EOF) { if (--depth <= 0) break; continue }
      if (depth !== 1) { if (depth <= 0) break; continue }
      try { this.record(rec) } catch (e) {
        if (!(e instanceof Damaged) && !(e instanceof RangeError)) throw e
        this.lost.add('damaged')
      }
    }
    this.flush()
    this.finish()
  }

  private put(row: number, col: number, xf: number, value: Cached, f?: string, more?: string): void { this.out.rows.cell(row, col, this.book.cellStyle(xf), value, f, more) }

  private flush(): void {
    const p = this.pending
    if (!p) return
    this.pending = null
    let text: string | undefined
    if (p.f.code[0] === 1 || p.f.code[0] === 2) {
      const r = new Bytes(p.f.code)
      r.skip(1)
      const row = r.u16(), col = this.book.version() === 5 ? r.u8() : r.u16(), key = row * 65536 + col, own = p.row * 65536 + p.col
      if (p.f.code[0] === 2 || this.arrays.has(key)) { if (key !== own) { this.out.rows.cell(p.row, p.col, p.s, p.value); return } }
      const shared = this.shared.get(key) ?? this.shared.get(own)
      if (this.arrays.has(own) && shared) {
        text = this.book.formula(shared)
        if (text !== undefined) { this.out.rows.cell(p.row, p.col, p.s, p.value, `<f t="array" ref="${rectText(shared.rect)}">${xmlText(text)}</f>`); return }
      } else if (shared) text = this.book.formula(shared, { row: p.row, col: p.col })
      else if (this.table) { const t = this.table; this.table = null; this.out.rows.cell(p.row, p.col, p.s, p.value, t); return }
      else this.lost.add('formulas')
    } else text = this.book.formula(p.f)
    this.out.rows.cell(p.row, p.col, p.s, p.value, text)
  }
  private table: string | null = null

  private record(rec: Rec): void {
    const text = this.book.textOf(), biff = this.book.version(), r = new Bytes(rec.id === 0x1b6 ? rec.data : whole(rec))
    // What belongs to a formula follows it directly.
    if (this.pending && rec.id !== 0x4bc && rec.id !== 0xbc && rec.id !== 0x221 && rec.id !== 0x21 && rec.id !== 0x236 && rec.id !== 0x207) this.flush()
    switch (rec.id) {
      // ---- cells
      case 0xfd: { const row = r.u16(), col = r.u16(), xf = r.u16(), s = this.book.string(r.u32()); this.put(row, col, xf, s === undefined ? null : { s }); break }
      case 0x27e: { const row = r.u16(), col = r.u16(), xf = r.u16(); this.put(row, col, xf, { n: rkValue(r.i32()) }); break }
      case 0x203: { const row = r.u16(), col = r.u16(), xf = r.u16(); this.put(row, col, xf, { n: r.f64() }); break }
      case 0xbd: { const row = r.u16(); for (let col = r.u16(); r.left >= 8; col++) { const xf = r.u16(); this.put(row, col, xf, { n: rkValue(r.i32()) }) } break }
      case 0x201: { const row = r.u16(), col = r.u16(); this.put(row, col, r.u16(), null); break }
      case 0xbe: { const row = r.u16(); for (let col = r.u16(); r.left >= 4; col++) this.put(row, col, r.u16(), null); break }
      case 0x204: { const row = r.u16(), col = r.u16(), xf = r.u16(); this.put(row, col, xf, { s: this.book.out.texts.add(text.long(r)) }); break }
      case 0xd6: {
        const row = r.u16(), col = r.u16(), xf = r.u16(), s = text.long(r), runs: [number, number][] = []
        for (let n = biff === 5 ? r.u8() : r.u16(); n > 0; n--) runs.push(biff === 5 ? [r.u8(), r.u8()] : [r.u16(), r.u16()])
        this.put(row, col, xf, { s: this.book.richText(s, runs) })
        break
      }
      case 0x205: { const row = r.u16(), col = r.u16(), xf = r.u16(), v = r.u8(); this.put(row, col, xf, r.u8() ? { e: errorText(v) } : { b: v !== 0 }); break }
      case 0x06: case 0x206: case 0x406: {
        const row = r.u16(), col = r.u16(), s = this.book.cellStyle(r.u16()), raw = r.bytes(8)
        r.skip(6)
        const code = r.bytes(r.u16()), special = raw[6] === 0xff && raw[7] === 0xff
        const value: Cached = !special ? { n: new Bytes(raw).f64() } : raw[0] === 1 ? { b: raw[2] !== 0 } : raw[0] === 2 ? { e: errorText(raw[2]) } : { str: '' }
        this.pending = { row, col, s, value, f: { code, extra: r.bytes(r.left) }, waits: special && raw[0] === 0 }
        break
      }
      case 0x207: if (this.pending?.waits) { const n = r.u16(); this.pending.value = { str: biff === 5 ? text.ansi(r.bytes(n)) : new Pieces([rec.data.subarray(3), ...rec.more]).chars(n, !!(r.u8() & 1)) } } break
      case 0x4bc: case 0xbc: {
        const range = rect(r, true)
        r.skip(2)
        const s = { rect: range, code: r.bytes(r.u16()), extra: r.bytes(r.left) }
        this.shared.set(range.r1 * 65536 + range.c1, s)
        // Cells point to the first cell of the group, which need not be a corner of its range.
        const p = this.pending
        if (p && p.f.code[0] === 1) { const e = new Bytes(p.f.code).skip(1); this.shared.set(e.u16() * 65536 + (biff === 5 ? e.u8() : e.u16()), s) }
        break
      }
      case 0x221: case 0x21: {
        const range = rect(r, true)
        r.skip(6)
        const key = range.r1 * 65536 + range.c1
        this.shared.set(key, { rect: range, code: r.bytes(r.u16()), extra: r.bytes(r.left) })
        this.arrays.add(key)
        break
      }
      case 0x236: {
        const range = rect(r, true), flags = r.u16(), r1 = a1(r.u16(), r.u16()), r2 = a1(r.u16(), r.u16()), two = !!(flags & 8)
        this.table = `<f${attrs({ t: 'dataTable', ref: rectText(range), dt2D: two, dtr: two || !!(flags & 4), r1, r2: two ? r2 : undefined })}/>`
        break
      }
      case 0x17: case 0x23: case 0x59: case 0x5a: if (biff === 5) this.book.linkRecord(rec.id, r); break
      // ---- rows and columns
      case 0x208: {
        const row = r.u16()
        r.skip(4)
        const height = r.u16()
        r.skip(4)
        const flags = r.u16(), xf = r.u16() & 0xfff
        this.out.rows.info(row, { height: height & 0x8000 ? undefined : (height & 0x7fff) / 20, auto: !(flags & 0x40), hidden: !!(flags & 0x20), level: flags & 7, collapsed: !!(flags & 0x10), style: flags & 0x80 ? this.book.cellStyle(xf) : undefined })
        break
      }
      case 0x7d: {
        const c1 = r.u16(), c2 = Math.min(255, r.u16()), width = r.u16() / 256, s = this.book.cellStyle(r.u16()), flags = r.u16()
        if (c1 <= c2) this.cols.push(`<col${attrs({ min: c1 + 1, max: c2 + 1, width, style: s || undefined, customWidth: !!(flags & 2) || undefined, hidden: !!(flags & 1), outlineLevel: (flags >> 8) & 7 || undefined, collapsed: !!(flags & 0x1000) })}/>`)
        break
      }
      case 0x55: this.widths.default = r.u16(); break
      case 0x99: this.widths.exact = r.u16() / 256; break
      case 0x225: { const flags = r.u16(), h = r.u16() / 20; this.rowHeight = { h, custom: !!(flags & 1), hidden: !!(flags & 2) }; break }
      case 0x81: { const f = r.u16(); if (!(f & 0x40) || !(f & 0x80)) this.sheetPr.outline = `<outlinePr${attrs({ summaryBelow: f & 0x40 ? undefined : '0', summaryRight: f & 0x80 ? undefined : '0' })}/>`; this.sheetPr.fit = !!(f & 0x100); if (f & 0x10) this.lost.add('macroSheets'); break }
      case 0x862: {
        r.skip(12)
        const size = r.u32(), icv = r.u32() & 127
        const color = size >= 0x28 && r.left >= 20 ? (r.skip(4), this.book.color(r)) : this.book.paletteColor(icv)
        if (icv !== 127 || color?.theme !== undefined) this.sheetPr.tab = colorXml('tabColor', color)
        break
      }
      // ---- view
      case 0x23e: {
        const f = r.u16()
        this.view = { showFormulas: !!(f & 1), showGridLines: f & 2 ? undefined : '0', showRowColHeaders: f & 4 ? undefined : '0', showZeros: f & 0x10 ? undefined : '0', rightToLeft: !!(f & 0x40), showOutlineSymbols: f & 0x80 ? undefined : '0', view: f & 0x800 ? 'pageBreakPreview' : undefined }
        this.frozen = !!(f & 8)
        break
      }
      case 0xa0: { const a = r.u16(), b = r.u16(); if (b) this.view.zoomScale = Math.min(400, Math.max(10, Math.round((a / b) * 100))); break }
      case 0x41: { const x = r.u16(), y = r.u16(), row = r.u16(), col = r.u16(); if (this.frozen && (x || y)) this.pane = `<pane${attrs({ xSplit: x || undefined, ySplit: y || undefined, topLeftCell: a1(row, col), activePane: x && y ? 'bottomRight' : x ? 'topRight' : 'bottomLeft', state: 'frozen' })}/>`; break }
      case 0xe5: for (const m of rects(r, r.u16())) this.out.merges.push(m); break
      // ---- links, notes, objects
      case 0x1b8: this.link(r); break
      case 0x800: { r.skip(2); const at = rect(r), tip = cString(utf16(r.bytes(r.left & ~1))); const l = this.links.find((x) => x.rect.r1 === at.r1 && x.rect.c1 === at.c1); if (l) l.to.tooltip = tip; break }
      case 0x5d: this.objectRecord(r); break
      case 0x1b6: { r.skip(10); const n = r.u16(); if (this.object >= 0 && n && rec.more.length) { const p = new Pieces(rec.more), wide = !!(p.u8() & 1); this.notes.set(this.object, p.chars(n, wide)) } break }
      case 0x1c: this.note(r); break
      case 0xb0: this.lost.add('pivots'); break
      case 0x872: this.lost.add('tables'); break
      case 0xaf: this.lost.add('scenarios'); break
      // ---- protection
      case 0x12: if (r.u16()) this.protection = { ...this.protection, sheet: '1' }; break
      case 0x13: { const hash = r.u16(); if (hash) this.protection = { ...this.protection, password: hash.toString(16).toUpperCase().padStart(4, '0') }; break }
      case 0x63: if (r.u16()) this.locks.objects = '1'; break
      case 0xdd: if (r.u16()) this.locks.scenarios = '1'; break
      case 0x867: { r.skip(12); if (r.u16() === 2) { r.skip(5); this.allowed = r.left >= 4 ? r.u32() : 0x4400; this.enhanced = true } break }
      case 0x868: this.editRange(r); break
      // ---- rules
      case 0x1be: this.validation(r); break
      case 0x1b0: this.conditions(r); break
      case 0x879: r.skip(12); this.conditions(r); break
      case 0x1b1: { const g = this.formats.get(this.group); if (g) { const rule = this.condition(r, g.at, false); if (rule) g.rules.push({ rule, id: g.rules.length }) } break }
      case 0x87a: { r.skip(12); const g = this.formats.get(this.group); const at = this.extended ?? g; if (at) { const rule = this.condition(r, at.at, true); if (rule) this.rules.push({ sqref: at.sqref, rule }) } this.extended = null; break }
      case 0x87b: this.conditionExt(r); break
      // ---- filter
      case 0x9e: this.filter(r); break
      case 0x87e: {
        r.skip(12)
        const col = r.u16(), hide = r.u32() !== 0, kind = r.u32()
        r.skip(4)
        const count = r.u32()
        this.filterList = kind === 0 && count && !hide ? { col, left: count, values: [] } : null
        break
      }
      case 0x87f: {
        const l = this.filterList
        if (!l || l.left <= 0) break
        r.skip(12)
        const v = this.operand(r, () => text.chars(r, this.operandLength))
        l.values.push(v ? v.value : '')
        if (--l.left === 0) { this.filterCols.push(`<filterColumn colId="${l.col}"><filters${l.values.includes('') ? ' blank="1"' : ''}>${l.values.filter(Boolean).map((x) => `<filter${attrs({ val: x })}/>`).join('')}</filters></filterColumn>`); this.filterList = null }
        break
      }
      // ---- page
      case 0x26: this.margins.left = r.f64(); break
      case 0x27: this.margins.right = r.f64(); break
      case 0x28: this.margins.top = r.f64(); break
      case 0x29: this.margins.bottom = r.f64(); break
      case 0x14: if (r.left) this.header = biff === 8 ? text.long(r) : text.short(r); break
      case 0x15: if (r.left) this.footer = biff === 8 ? text.long(r) : text.short(r); break
      case 0x83: this.page.horizontalCentered = r.u16() === 1; break
      case 0x84: this.page.verticalCentered = r.u16() === 1; break
      case 0x2a: this.page.headings = r.u16() === 1; break
      case 0x2b: this.page.gridLines = r.u16() === 1; break
      case 0x1b: case 0x1a: {
        const breaks: string[] = []
        for (let n = r.u16(); n > 0; n--) { breaks.push(`<brk id="${r.u16()}" max="${rec.id === 0x1b ? 16383 : 1048575}" man="1"/>`); if (biff === 8) r.skip(4) }
        if (breaks.length) { const name = rec.id === 0x1b ? 'rowBreaks' : 'colBreaks'; this.out.parts[name] = `<${name} count="${breaks.length}" manualBreakCount="${breaks.length}">${breaks.join('')}</${name}>` }
        break
      }
      case 0xa1: {
        const paper = r.u16(), scale = r.u16(), start = r.i16(), w = r.u16(), h = r.u16(), f = r.u16()
        r.skip(4)
        this.margins.header = r.f64(); this.margins.footer = r.f64()
        this.setup = { ...(f & 4 ? {} : { paperSize: paper || undefined, scale: scale >= 10 && scale <= 400 && scale !== 100 ? scale : undefined, orientation: f & 0x40 ? undefined : f & 2 ? 'portrait' : 'landscape' }), firstPageNumber: f & 0x80 ? start : undefined, useFirstPageNumber: f & 0x80 ? 1 : undefined, fitToWidth: w === 1 ? undefined : w, fitToHeight: h === 1 ? undefined : h, pageOrder: f & 1 ? 'overThenDown' : undefined, blackAndWhite: f & 8 ? 1 : undefined, cellComments: f & 0x20 ? (f & 0x200 ? 'atEnd' : 'asDisplayed') : undefined, draft: f & 16 ? 1 : undefined }
        break
      }
      case 0x89c: {
        r.skip(28)
        const f = r.u16(), n = [r.u16(), r.u16(), r.u16(), r.u16()], [eh, ef, fh, ff] = n.map((k) => (k ? text.chars(r, k) : ''))
        const el = (name: string, s: string) => (s ? `<${name}>${xmlText(s)}</${name}>` : '')
        this.hf = { a: attrs({ differentOddEven: !!(f & 1), differentFirst: !!(f & 2), scaleWithDoc: f & 4 ? undefined : '0', alignWithMargins: f & 8 ? undefined : '0' }), xml: el('evenHeader', eh) + el('evenFooter', ef) + el('firstHeader', fh) + el('firstFooter', ff) }
        break
      }
      // ---- calculation settings, the same in every sheet
      case 0x0d: { const m = r.i16(); if (m !== 1) this.book.out.calc.calcMode = m === 0 ? 'manual' : 'autoNoTable'; break }
      case 0x11: if (r.u16()) this.book.out.calc.iterate = true; break
      case 0x0c: { const n = r.u16(); if (n !== 100) this.book.out.calc.iterateCount = n; break }
      case 0x10: { const d = r.f64(); if (d !== 0.001 && d > 0) this.book.out.calc.iterateDelta = d; break }
    }
  }
  private frozen = false
  private enhanced = false
  private rowHeight?: { h: number; custom: boolean; hidden: boolean }
  private extended: { sqref: string; at: { row: number; col: number } } | null = null

  private objectRecord(r: Bytes): void {
    if (this.book.version() === 5) { r.skip(4); const type = r.u16(), id = r.u16(); this.object = id; this.countObject(type, 0); return }
    if (r.u16() !== 0x15) return
    r.skip(2)
    const type = r.u16()
    this.object = r.u16()
    this.countObject(type, r.u16())
  }
  private countObject(type: number, flags: number): void {
    // 0: a group; 5: a chart, counted when its own records follow; 0x19: a note; drop-down arrows belong to filters and lists.
    if (type === 0 || type === 5 || type === 0x19 || (type === 0x14 && (flags & 0x100 || this.book.version() === 5))) return
    this.lost.add(type === 8 ? 'pictures' : 'objects')
  }
  private note(r: Bytes): void {
    const row = r.u16(), col = r.u16(), text = this.book.textOf()
    if (this.book.version() === 5) {
      const total = r.u16(), part = text.ansi(r.bytes(r.left))
      const last = this.out.comments[this.out.comments.length - 1]
      if (row === 0xffff) { if (last) last.text += part } else this.out.comments.push({ row, col, author: '', text: part.slice(0, total) })
      return
    }
    r.skip(2)
    const id = r.u16(), author = r.left > 2 ? text.long(r) : ''
    this.out.comments.push({ row, col, author, text: this.notes.get(id) ?? '' })
  }
  private link(r: Bytes): void {
    const at = rect(r)
    r.skip(20)
    const flags = r.u32(), str = () => { const n = r.u32(); if (n > r.left / 2) throw new Damaged(); return cString(r.utf16(n)) }
    if (flags & 0x10) str()
    if (flags & 0x80) str()
    let url: string | undefined
    if (flags & 1) {
      if (flags & 0x100) url = str()
      else {
        const id = r.u32()
        r.skip(12)
        if (id === 0x79eac9e0) url = cString(utf16(r.bytes(r.u32() & ~1)))
        else if (id === 0x303) {
          const up = r.u16(), short = r.bytes(r.u32())
          r.skip(24)
          const more = r.u32()
          let path = cString(new XlsText(5).ansi(short))
          if (more) { const n = r.u32(); r.skip(2); path = utf16(r.bytes(n & ~1)) }
          url = '../'.repeat(up) + path
          if (/^([a-z]:|\\\\)/i.test(path)) url = 'file:///' + path
        } else return
      }
    }
    const location = flags & 8 ? str() : undefined
    this.links.push({ rect: at, to: { url: url || undefined, location } })
  }

  private validation(r: Bytes): void {
    const f = r.u32(), text = this.book.textOf(), part = () => { const s = text.long(r); return s === '\0' ? '' : s }
    const titles: [string, string] = [part(), part()], texts: [string, string] = [part(), part()], codes: Uint8Array[] = []
    for (let i = 0; i < 2; i++) { const n = r.u16(); r.skip(2); codes.push(r.bytes(n)) }
    const list = rects(r, r.u16())
    if (!list.length) return
    const at = { row: Math.min(...list.map((x) => x.r1)), col: Math.min(...list.map((x) => x.c1)) }
    const formulas = codes.map((code) => (code.length ? this.book.formula({ code, extra: new Uint8Array(0) }, at) : undefined))
    if (codes[0].length && formulas[0] === undefined) return
    // A list typed into the dialog is separated by zeros here.
    if ((f & 15) === 3 && f & 0x80) formulas[0] = formulas[0]?.replace(/\0/g, ',')
    this.valid.push(validationXml({ type: f & 15, style: (f >> 4) & 7, dropdown: !(f & 0x200), blank: !!(f & 0x100), input: !!(f & 0x40000), error: !!(f & 0x80000), op: (f >> 20) & 15, titles, texts, formulas, sqref: list.map(rectText).join(' ') }))
  }

  private conditions(r: Bytes): void {
    r.skip(2)
    const id = r.u16() >> 1
    r.skip(8)
    const list = rects(r, r.u16())
    this.group = id
    if (!list.length) return
    this.formats.set(id, { sqref: list.map(rectText).join(' '), at: { row: Math.min(...list.map((x) => x.r1)), col: Math.min(...list.map((x) => x.c1)) }, rules: [] })
  }
  private condition(r: Bytes, at: { row: number; col: number }, modern: boolean): CfRule | null {
    const type = r.u8(), op = r.u8(), n1 = r.u16(), n2 = r.u16()
    let dxf: number | undefined
    if (modern) dxf = this.dxf12(r)
    else dxf = this.book.dxf(r)
    const none = new Uint8Array(0), codes = [r.bytes(n1), r.bytes(n2)].filter((c) => c.length)
    const formulas = codes.map((code) => this.book.formula({ code, extra: none }, at))
    if (formulas.some((f) => f === undefined)) return null
    const rule: CfRule = { type: type === 1 ? 'cellIs' : 'expression', op, formulas: formulas as string[], dxf, priority: 0 }
    if (!modern) return type === 1 || type === 2 ? rule : null
    r.skip(r.u16())
    rule.stop = !!(r.u8() & 1)
    rule.priority = r.u16()
    rule.template = r.u16()
    rule.params = r.bytes(r.u8())
    const point = (): Point => { const type = r.u8(), code = r.bytes(r.u16()), p: Point = { type }; if (code.length) p.formula = this.book.formula({ code, extra: none }, at); else if (type !== 2 && type !== 3) p.value = r.f64(); return p }
    if (type === 3) {
      r.skip(3)
      const n = r.u8(), m = r.u8()
      r.skip(1)
      const points: Point[] = [], colors: Color[] = []
      for (let i = 0; i < Math.min(n, 3); i++) { points.push(point()); r.skip(8) }
      for (let i = 0; i < Math.min(m, 3); i++) { r.skip(8); colors.push(this.book.color(r) ?? { rgb: 'FFFFFFFF' }) }
      rule.graphic = { type: 'colorScale', xml: scaleXml(points, colors) }
    } else if (type === 4) {
      r.skip(3)
      const f = r.u8(), min = r.u8(), max = r.u8(), color = this.book.color(r)
      rule.graphic = { type: 'dataBar', xml: barXml([point(), point()], color, { min, max, showValue: !!(f & 2) }) }
    } else if (type === 6) {
      r.skip(3)
      const n = r.u8(), set = r.u8(), f = r.u8(), points: Point[] = []
      for (let i = 0; i < Math.min(n, 5); i++) { const p = point(); p.above = r.u8() !== 0; r.skip(4); points.push(p) }
      rule.graphic = { type: 'iconSet', xml: iconsXml(set, points, { reverse: !!(f & 4), showValue: !(f & 1) }) }
    } else if (type === 5) { r.skip(3); const f = r.u8(), n = r.u16(); rule.template = 5; rule.params = Uint8Array.of(f, n & 255, n >> 8, 0) }
    return rule
  }
  private dxf12(r: Bytes): number | undefined {
    const n = r.u32()
    if (!n) { r.skip(2); return undefined }
    return this.book.dxf(new Bytes(r.bytes(n)), n)
  }
  /** Priority and kind of a rule from the older records, or the place of the newer rule that follows. */
  private conditionExt(r: Bytes): void {
    r.skip(12)
    const modern = r.u32() !== 0, g = this.formats.get(r.u16())
    if (!g) return
    if (modern) { this.extended = g; return }
    const at = r.u16()
    r.skip(1)
    const template = r.u8(), priority = r.u16(), flags = r.u8(), rule = g.rules[at]?.rule
    if (!rule) return
    rule.priority = priority; rule.template = template; rule.stop = !!(flags & 2)
    if (r.u8()) { const d = this.dxf12(r); if (d !== undefined) rule.dxf = d }
    rule.params = r.bytes(Math.min(r.left, r.left ? r.u8() : 0))
  }

  private operandLength = 0
  private operand(r: Bytes, late?: () => string): { op: number; value: string; type: number } | null {
    const type = r.u8(), op = r.u8(), d = new Bytes(r.bytes(8))
    this.operandLength = 0
    if (type === 0) return null
    if (type === 2) return { type, op, value: String(rkValue(d.i32())) }
    if (type === 4) return { type, op, value: String(d.f64()) }
    if (type === 6) { d.skip(4); this.operandLength = d.u8(); return { type, op, value: late ? late() : '' } }
    if (type === 8) { const v = d.u8(); return { type, op, value: d.u8() ? errorText(v) : v ? 'TRUE' : 'FALSE' } }
    return { type, op, value: '' }
  }
  private filter(r: Bytes): void {
    const col = r.u16(), f = r.u16(), text = this.book.textOf(), sizes: number[] = []
    const read = () => { const o = this.operand(r); sizes.push(this.operandLength); return o }
    const ops = [read(), read()]
    ops.forEach((o, i) => { if (o?.type === 6) o.value = text.chars(r, sizes[i]) })
    let xml: string
    if (f & 0x10) xml = `<top10${attrs({ top: f & 0x20 ? undefined : '0', percent: !!(f & 0x40), val: f >> 7 })}/>`
    else {
      const list = ops.filter((o) => !!o)
      if (!list.length) return
      const names = ['', 'lessThan', 'equal', 'lessThanOrEqual', 'greaterThan', 'notEqual', 'greaterThanOrEqual']
      if (list.every((o) => o.op === 2 && !/[*?~]/.test(o.value)) && (f & 3 || list.length === 1)) xml = `<filters${list.some((o) => o.type === 12) ? ' blank="1"' : ''}>${list.filter((o) => o.type !== 12).map((o) => `<filter${attrs({ val: o.value })}/>`).join('')}</filters>`
      else xml = `<customFilters${f & 3 ? '' : ' and="1"'}>${list.map((o) => `<customFilter${attrs({ operator: o.type === 14 ? 'notEqual' : o.op === 2 ? undefined : names[o.op], val: o.type === 14 ? ' ' : o.value })}/>`).join('')}</customFilters>`
    }
    this.filterCols.push(`<filterColumn colId="${col}">${xml}</filterColumn>`)
  }
  private editRange(r: Bytes): void {
    r.skip(12)
    if (r.u16() !== 2) return
    r.skip(5)
    const n = r.u16()
    r.skip(6)
    const list = rects(r, n), security = r.u32(), hash = r.u32(), name = this.book.textOf().long(r)
    void security
    if (list.length) this.ranges.push(`<protectedRange${attrs({ password: hash ? (hash & 0xffff).toString(16).toUpperCase().padStart(4, '0') : undefined, sqref: list.map(rectText).join(' '), name })}/>`)
  }

  private finish(): void {
    const { out } = this, parts = out.parts
    parts.sheetPr = `<sheetPr>${this.sheetPr.tab}${this.sheetPr.outline}${this.sheetPr.fit ? '<pageSetUpPr fitToPage="1"/>' : ''}</sheetPr>`
    parts.sheetViews = `<sheetViews><sheetView${attrs({ ...this.view, workbookViewId: 0 })}>${this.pane}</sheetView></sheetViews>`
    const w = this.widths.exact ?? (this.widths.default !== undefined && this.widths.default !== 8 ? (this.widths.default * 7 + 5) / 7 : undefined), h = this.rowHeight
    parts.sheetFormatPr = `<sheetFormatPr${attrs({ defaultColWidth: w, defaultRowHeight: h?.h || 12.75, customHeight: h?.custom, zeroHeight: h?.hidden })}/>`
    if (this.cols.length) parts.cols = `<cols>${this.cols.join('')}</cols>`
    if (this.protection) {
      const names = ['objects', 'scenarios', 'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'selectLockedCells', 'sort', 'autoFilter', 'pivotTables', 'selectUnlockedCells']
      const allow = this.enhanced ? this.allowed : 0x4400, bits: Record<string, string | undefined> = {}
      names.forEach((n, i) => { const may = !!(allow & (1 << i)); if (n === 'selectLockedCells' || n === 'selectUnlockedCells') bits[n] = may ? undefined : '1'; else if (i > 1) bits[n] = may ? '0' : undefined })
      parts.sheetProtection = `<sheetProtection${attrs({ ...this.protection, ...this.locks, ...bits })}/>`
    }
    if (this.ranges.length) parts.protectedRanges = `<protectedRanges>${this.ranges.join('')}</protectedRanges>`
    const range = /!?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/.exec(this.book.filters.get(this.index) ?? '')?.[1]
    if (range) parts.autoFilter = `<autoFilter ref="${range.replace(/\$/g, '')}">${this.filterCols.join('')}</autoFilter>`
    // Rules without a priority of their own come in the order of the file.
    const rules = [...[...this.formats.values()].flatMap((g) => g.rules.map((x) => ({ sqref: g.sqref, rule: x.rule }))), ...this.rules]
    let next = Math.max(0, ...rules.map((x) => x.rule.priority))
    for (const x of rules) x.rule.priority ||= ++next
    parts.conditionalFormatting = rules.map((x) => `<conditionalFormatting sqref="${x.sqref}">${ruleXml(x.rule)}</conditionalFormatting>`).join('')
    if (this.valid.length) parts.dataValidations = `<dataValidations count="${this.valid.length}">${this.valid.join('')}</dataValidations>`
    for (const l of this.links) out.link(l.rect, l.to)
    if (Object.values(this.page).some(Boolean)) parts.printOptions = `<printOptions${attrs({ horizontalCentered: this.page.horizontalCentered, verticalCentered: this.page.verticalCentered, headings: this.page.headings, gridLines: this.page.gridLines })}/>`
    const m = this.margins
    parts.pageMargins = `<pageMargins${attrs({ left: m.left ?? 0.75, right: m.right ?? 0.75, top: m.top ?? 1, bottom: m.bottom ?? 1, header: m.header ?? 0.5, footer: m.footer ?? 0.5 })}/>`
    parts.pageSetup = `<pageSetup${attrs(this.setup)}/>`
    if (this.header || this.footer || this.hf.xml || this.hf.a) parts.headerFooter = `<headerFooter${this.hf.a}>${this.header ? `<oddHeader>${xmlText(this.header)}</oddHeader>` : ''}${this.footer ? `<oddFooter>${xmlText(this.footer)}</oddFooter>` : ''}${this.hf.xml}</headerFooter>`
  }
}
