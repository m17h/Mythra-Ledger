/**
 * .xlsb workbooks: the package of an .xlsx file with its main parts as binary records. Parts that are
 * XML there too (themes, drawings, charts, pictures) and the macros are taken over as they are.
 */
import { decodeXString } from '../strings'
import { attributes, elements } from '../ooxml'
import { resolveTarget, relsPathOf } from '../fast/zipReader'
import { relationships } from '../fast/scanPackage'
import { pathFromTarget } from '../../links/model'
import { BookLink, linkError } from './bookLinks'
import { Bytes, Damaged, errorText, rkValue } from './bytes'
import { barXml, iconsXml, Palette, ruleXml, scaleXml, styleName, validationXml, type CfRule, type Point } from './look'
import { a1, alignXml, attr, attrs, BORDERS, borderXml, colorXml, fillXml, fontXml, gradientXml, HALIGN, OutBook, PATTERNS, rectText, Styles, UNDERLINES, VALIGN, validRect, xmlText, MAIN, XML, type Border, type Cached, type Color, type Edge, type Font, type OutSheet, type Rect, type XfParts } from './package'
import { formulaText, NoFormula, quoteSheet, type FormulaContext } from './ptg'
import { openZip, type Zip } from './zip'

interface Formula { code: Uint8Array; extra: Uint8Array }
interface Table { id: number; name: string; columns: string[]; path: string }

/** Records of a binary part: number and size are written seven bits to a byte. */
function* parts(b: Uint8Array): Generator<[number, Bytes]> {
  for (let at = 0; at + 2 <= b.length;) {
    let id = b[at++]
    if (id & 0x80) id = (id & 0x7f) | ((b[at++] & 0x7f) << 7)
    let size = 0
    for (let k = 0; k < 4; k++) { const x = b[at++]; size += (x & 0x7f) << (7 * k); if (!(x & 0x80)) break }
    if (!(at + size <= b.length)) throw new Damaged()
    yield [id, new Bytes(b.subarray(at, at + size))]
    at += size
  }
}

const str = (r: Bytes): string => { const n = r.u32(); if (n > r.left / 2) throw new Damaged(); return r.utf16(n) }
/** Text that may be missing. */
const maybe = (r: Bytes): string => { const n = r.u32(); if (n === 0xffffffff) return ''; if (n > r.left / 2) throw new Damaged(); return r.utf16(n) }
const rect = (r: Bytes): Rect => ({ r1: r.u32(), r2: r.u32(), c1: r.u32(), c2: r.u32() })
const rects = (r: Bytes): Rect[] => { const out: Rect[] = [], n = r.u32(); if (n > r.left / 16) throw new Damaged(); for (let i = 0; i < n; i++) { const x = rect(r); if (validRect(x)) out.push(x) } return out }
const formula = (r: Bytes): Formula => ({ code: r.bytes(r.u32()), extra: r.left >= 4 ? r.bytes(r.u32()) : new Uint8Array(0) })
const base64 = (b: Uint8Array): string => btoa(String.fromCharCode(...b))

export async function xlsbToPackage(file: Uint8Array): Promise<OutBook> {
  const book = new XlsbBook(openZip(file))
  return book.read()
}

class XlsbBook {
  readonly out = new OutBook()
  private palette = new Palette()
  private tabs: { name: string; path?: string; state: number; type: string; out?: OutSheet; index: number }[] = []
  private links: { kind: 'self' | 'same' | 'addin' | 'other'; rel?: string; /** Another workbook. */ book?: BookLink }[] = []
  private xti: { book: number; first: number; last: number }[] = []
  private names: { name: string; f: Formula; sheet: number; flags: number; comment: string }[] = []
  private tables = new Map<number, Table>()
  readonly fonts: Font[] = []
  private s: number[] = []
  readonly strings: number[] = []
  readonly ctx: FormulaContext

  constructor(readonly zip: Zip) {
    this.ctx = {
      biff: 12,
      sheets: (i) => {
        const x = this.xti[i], link = x && this.links[x.book], kind = link?.kind
        if (link?.book) return link.book.sheets(x.first, x.last)
        if (kind !== 'self' && kind !== 'same') throw new NoFormula('link')
        const a = this.tabs[x.first], b = this.tabs[x.last]
        if (!a || !b) return null
        const name = (t: typeof a) => t.out?.name ?? t.name
        return a === b ? name(a) : `${name(a)}:${name(b)}`
      },
      name: (i) => { const n = this.names[i - 1]; if (!n) throw new NoFormula('name'); return n.flags & 0x20 ? '_xlnm.' + n.name : n.name },
      nameX: (sheet, i) => {
        const x = this.xti[sheet], link = x && this.links[x.book]
        if (link?.book) return link.book.name(i)
        if (link?.kind !== 'self') throw new NoFormula('link')
        const n = this.names[i - 1], tab = n && this.tabs[n.sheet]
        if (!n) throw new NoFormula('name')
        return tab ? `${quoteSheet(tab.out?.name ?? tab.name)}!${n.name}` : n.name
      },
      table: (id) => this.tables.get(id)
    }
  }
  /** Runs one record; a damaged one costs only itself. */
  guard(fn: () => void): void {
    try { fn() } catch (e) {
      if (!(e instanceof Damaged) && !(e instanceof RangeError)) throw e
      this.out.lost.add('damaged')
    }
  }
  /** All records of a part, each guarded; those of later versions, inside "future record" blocks, are passed over. */
  records(b: Uint8Array | undefined, fn: (id: number, r: Bytes) => void): void {
    if (!b) return
    let future = 0
    this.guard(() => {
      for (const [id, r] of parts(b)) {
        if (id === 35) future++
        else if (id === 36) future = Math.max(0, future - 1)
        else if (!future) this.guard(() => fn(id, r))
      }
    })
  }
  text(f: Formula, at?: { row: number; col: number }): string | undefined {
    try { return formulaText(f.code, f.extra, this.ctx, at) } catch (e) {
      if (!(e instanceof NoFormula) && !(e instanceof Damaged)) throw e
      this.out.lost.add(e.message === 'link' ? 'links' : 'formulas')
      return undefined
    }
  }
  async rels(part: string): Promise<{ id: string; type: string; target: string; external: boolean }[]> {
    return [...relationships(await this.zip.text(relsPathOf(part)))].map(([id, r]) => ({ id, type: r.type.slice(r.type.lastIndexOf('/') + 1), target: r.external ? r.target : resolveTarget(part, r.target), external: r.external }))
  }

  async read(): Promise<OutBook> {
    const root = 'xl/workbook.bin', rels = await this.rels(root), target = (type: string) => rels.find((r) => r.type === type)?.target
    this.workbook(await this.zip.bytes(root), rels)
    for (const t of this.tabs) {
      if (t.type === 'worksheet' && t.path && this.zip.has(t.path)) { t.out = this.out.sheet(t.name); t.out.state = t.state === 1 ? 'hidden' : t.state === 2 ? 'veryHidden' : 'visible'; t.index = this.out.sheets.length - 1 }
      else this.out.lost.add(t.type === 'chartsheet' ? 'chartSheets' : 'macroSheets')
    }
    if (!this.out.sheets.length) throw new Error('This workbook has no worksheets that Mythra Ledger could open.')
    const theme = target('theme')
    if (theme) this.out.theme = (await this.zip.text(theme)) || undefined
    this.styles(await this.zip.bytes(target('styles') ?? 'xl/styles.bin'))
    this.records(await this.zip.bytes(target('sharedStrings') ?? 'xl/sharedStrings.bin'), (id, r) => { if (id === 19) this.strings.push(this.richText(r)) })
    // Table names come before the formulas that use them.
    const sheetRels = new Map<OutSheet, Awaited<ReturnType<XlsbBook['rels']>>>()
    for (const t of this.tabs) if (t.out) {
      const list = await this.rels(t.path!)
      sheetRels.set(t.out, list)
      for (const r of list) if (r.type === 'table') this.tableNames(await this.zip.bytes(r.target), r.target)
    }
    for (const l of this.links) { const part = l.rel && rels.find((r) => r.id === l.rel)?.target; if (part) l.book = await this.otherBook(part) }
    this.definedNames()
    for (const t of this.tabs) if (t.out) {
      const list = sheetRels.get(t.out)!, reader = new XlsbSheet(this, t.out, new Map(list.map((r) => [r.id, r])))
      reader.read(await this.zip.bytes(t.path!))
      for (const r of list) {
        if (r.type === 'comments') this.comments(t.out, await this.zip.bytes(r.target))
        else if (r.type === 'drawing' && reader.drawing) { await this.copy(r.target); t.out.parts.drawing = `<drawing r:id="${t.out.rel('drawing', r.target.replace(/^xl\//, '../'))}"/>` }
        else if (r.type === 'pivotTable') this.out.lost.add('pivots')
        else if (r.type === 'slicer' || r.type === 'timeline') this.out.lost.add('slicers')
      }
      const tables = list.filter((r) => r.type === 'table').flatMap((r) => this.table(r.target) ?? [])
      if (tables.length) t.out.parts.tableParts = `<tableParts count="${tables.length}">${tables.map((path) => `<tablePart r:id="${t.out!.rel('table', path.replace(/^xl\//, '../'))}"/>`).join('')}</tableParts>`
    }
    const macros = target('vbaProject')
    if (macros && this.zip.has(macros)) { this.out.files.set('xl/vbaProject.bin', (await this.zip.bytes(macros))!); this.out.macros = true }
    if (rels.some((r) => r.type === 'connections')) this.out.lost.add('connections')
    const active = this.tabs[this.out.activeTab]
    this.out.activeTab = active?.out ? active.index : 0
    const core = await this.zip.text('docProps/core.xml')
    const prop = (name: string) => decodeXString(elements(core, name)[0]?.body ?? '')
    if (core) { this.out.title = unescapeText(prop('title')); this.out.author = unescapeText(prop('creator')) }
    return this.out
  }

  private workbook(b: Uint8Array | undefined, rels: { id: string; type: string; target: string }[]): void {
    if (!b) throw new Error('This workbook is damaged: its main part is missing.')
    let calculated = false
    this.records(b, (id, r) => {
      switch (id) {
        case 153: { const f = r.u32(); r.skip(4); this.out.date1904 = !!(f & 1); this.out.codeName = str(r) || undefined; break }
        case 156: { const state = r.u32() & 3; r.skip(4); const rel = maybe(r), hit = rels.find((x) => x.id === rel); this.tabs.push({ state, name: str(r), path: hit?.target, type: hit?.type ?? '', index: -1 }); break }
        case 158: r.skip(24); this.out.activeTab = r.u32(); break
        case 157: {
          calculated = r.u32() > 0
          const mode = r.u32(), count = r.u32(), delta = r.f64()
          r.skip(4)
          const f = r.u16()
          this.out.calc = { calcMode: mode === 0 ? 'manual' : mode === 2 ? 'autoNoTable' : undefined, iterateCount: count === 100 ? undefined : count, iterateDelta: delta === 0.001 ? undefined : delta, iterate: !!(f & 4), fullCalcOnLoad: !!(f & 1) }
          break
        }
        case 357: this.links.push({ kind: 'self' }); break
        case 358: this.links.push({ kind: 'same' }); break
        case 667: this.links.push({ kind: 'addin' }); break
        case 355: this.links.push({ kind: 'other', rel: maybe(r) }); break
        case 362: for (let n = Math.min(r.u32(), r.left / 12); n > 0; n--) this.xti.push({ book: r.u32(), first: r.i32(), last: r.i32() }); break
        case 39: { const flags = r.u32(); r.skip(1); const sheet = r.u32(), name = str(r), f = formula(r); this.names.push({ flags, sheet, name, f, comment: r.left >= 4 ? maybe(r) : '' }); break }
        case 534: { const hash = r.u16(); r.skip(2); const f = r.u16(); this.out.protection ??= { lockStructure: f & 1 ? '1' : undefined, lockWindows: f & 2 ? '1' : undefined, workbookPassword: hash ? hex(hash) : undefined }; break }
        case 677: { const spin = r.u32(); r.skip(4); const f = r.u16(), h = r.bytes(r.u32()), salt = r.bytes(r.u32()), name = maybe(r); this.out.protection = { lockStructure: f & 1 ? '1' : undefined, lockWindows: f & 2 ? '1' : undefined, ...(h.length ? { workbookAlgorithmName: name, workbookHashValue: base64(h), workbookSaltValue: base64(salt), workbookSpinCount: String(spin) } : {}) }; break }
        case 548: { const f = r.u16() !== 0, hash = r.u16(); this.out.sharing ??= { readOnlyRecommended: f, reservationPassword: hash ? hex(hash) : undefined, userName: maybe(r) || undefined }; break }
        case 676: { const spin = r.u32(), f = r.u32() !== 0, h = r.bytes(r.u32()), salt = r.bytes(r.u32()), name = maybe(r); this.out.sharing = { readOnlyRecommended: f, userName: r.left >= 4 ? maybe(r) || undefined : undefined, ...(h.length ? { algorithmName: name, hashValue: base64(h), saltValue: base64(salt), spinCount: String(spin) } : {}) }; break }
      }
    })
    if (!calculated) this.out.calc.fullCalcOnLoad = true
  }

  /** An externalLink part; undefined for data of other programs (DDE, OLE). */
  private async otherBook(part: string): Promise<BookLink | undefined> {
    const rels = await this.rels(part)
    let book: BookLink | undefined, row = 0, name = '', code: Uint8Array | undefined
    this.records(await this.zip.bytes(part), (id, r) => {
      if (id === 360) {
        const kind = r.u16(), rel = maybe(r), to = kind === 0 && !book ? rels.find((x) => x.id === rel)?.target : undefined
        if (to !== undefined) { const link = { path: pathFromTarget(to), sheets: [], names: [] }; book = new BookLink(link, this.out.links.push(link)) }
        return
      }
      if (!book) return
      switch (id) {
        case 359: for (let n = r.u32(); n > 0; n--) book.link.sheets.push({ name: str(r) }); break
        case 577: name = str(r); code = undefined; break
        case 585: code = r.bytes(r.u32()); break
        case 586: r.skip(2); book.addName(name, r.u32(), code); break
        case 363: { const sheet = r.u32(); book.table(sheet, !!(r.u8() & 1)); break }
        case 366: row = r.u32(); break
        case 368: book.cell(row, r.u32(), r.f64()); break
        case 369: book.cell(row, r.u32(), r.u8() !== 0); break
        case 370: book.cell(row, r.u32(), linkError(r.u8())); break
        case 371: book.cell(row, r.u32(), str(r)); break
      }
    })
    book?.finish()
    return book
  }

  color(r: Bytes): Color | undefined {
    const type = r.u8() >> 1, index = r.u8(), tint = r.i16() / 32767, rgb = [r.u8(), r.u8(), r.u8()]
    r.skip(1)
    if (type === 1) return this.palette.color(index)
    if (type === 2) return { rgb: 'FF' + rgb.map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase(), tint }
    return type === 3 && index < 12 ? { theme: index, tint } : undefined
  }
  richText(r: Bytes): number {
    const f = r.u8(), s = str(r)
    if (!(f & 1)) return this.out.texts.add(s)
    const runs: { at: number; font: string }[] = [], n = r.u32()
    if (n > r.left / 4) throw new Damaged()
    for (let i = 0; i < n; i++) { const at = r.u16(), font = this.fonts[r.u16()]; runs.push({ at, font: fontXml(font ?? {}, true) }) }
    return this.out.texts.rich(s, runs)
  }

  private styles(b: Uint8Array | undefined): void {
    const formats = new Map<number, string>(), fills: string[] = [], borders: string[] = [], base: (XfParts & { parent: number })[] = [], cells: typeof base = [], named: { xf: number; name: string; a: Parameters<Styles['style']>[2] }[] = [], dxfs: (() => string)[] = []
    let where = 0
    // Own colours of a workbook are at the end of the part.
    let own = 0
    this.records(b, (id, r) => { if (id === 565) { const c = [r.u8(), r.u8(), r.u8()]; if (own >= 8 && own < 64) this.palette.colors[own - 8] = 'FF' + c.map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase(); own++ } })
    this.records(b, (id, r) => {
      switch (id) {
        case 44: formats.set(r.u16(), str(r)); break
        case 43: this.fonts.push(this.font(r)); break
        case 45: {
          const pattern = r.u32(), fg = this.color(r), bg = this.color(r), type = r.u32(), degree = r.f64(), left = r.f64(), right = r.f64(), top = r.f64(), bottom = r.f64(), stops: { at: number; color: Color }[] = []
          for (let n = Math.min(r.u32(), 256); n > 0; n--) { const color = this.color(r) ?? { rgb: 'FFFFFFFF' }; stops.push({ color, at: r.f64() }) }
          fills.push(pattern === 0x28 && stops.length ? gradientXml(type === 1 ? 'path' : 'linear', type === 1 ? { left, right, top, bottom } : { degree }, stops) : fillXml(PATTERNS[pattern] ?? 'none', pattern ? fg : undefined, pattern ? bg : undefined))
          break
        }
        case 46: {
          const f = r.u8(), edge = (): Edge | undefined => { const n = r.u8(); r.skip(1); const color = this.color(r); return n && BORDERS[n] ? { style: BORDERS[n], color } : undefined }
          const b: Border = { down: !!(f & 1), up: !!(f & 2), top: edge(), bottom: edge(), left: edge(), right: edge(), diagonal: edge() }
          borders.push(borderXml(b))
          break
        }
        case 626: where = 1; break
        case 617: where = 2; break
        case 47: {
          const parent = r.u16(), format = r.u16(), font = r.u16(), fill = r.u16(), border = r.u16(), rotation = r.u8(), indent = r.u8(), f = r.u16()
          const xf = { parent, numFmt: format, font: String(font), fill: String(fill), border: String(border), unlocked: !(f & 0x1000), hidden: !!(f & 0x2000), align: alignXml({ horizontal: HALIGN[f & 7], vertical: VALIGN[(f >> 3) & 7], wrapText: !!(f & 64), justifyLastLine: !!(f & 128), shrinkToFit: !!(f & 256), readingOrder: (f >> 10) & 3, indent, textRotation: rotation === 255 || rotation <= 180 ? rotation : 0 }) }
          ;(where === 1 ? base : cells).push(xf)
          break
        }
        case 48: { const xf = r.u32(), f = r.u16(), builtin = r.u8(), level = r.u8(), name = str(r); named.push({ xf, name: f & 1 ? styleName(builtin, level) : name, a: f & 1 ? { builtinId: builtin, iLevel: builtin === 1 || builtin === 2 ? level : undefined, hidden: !!(f & 2), customBuiltin: !!(f & 4) } : { hidden: !!(f & 2) } }); break }
        case 507: { const bytes = r.bytes(r.left); dxfs.push(() => this.dxf(new Bytes(bytes))); break }
      }
    })
    const styles = (this.out.styles = new Styles(fontXml(this.fonts[0] ?? { name: 'Calibri', size: 11 }))), none = fillXml('none'), plain = borderXml({})
    this.format = (id) => { const code = formats.get(id); return code === undefined ? (id < 50 ? id : 0) : styles.format(code) }
    const full = (x: XfParts): XfParts => ({ ...x, font: fontXml(this.fonts[Number(x.font)] ?? this.fonts[0] ?? {}), fill: fills[Number(x.fill)] ?? none, border: borders[Number(x.border)] ?? plain, numFmt: this.format(x.numFmt) })
    const zero: XfParts = { font: '0', fill: '0', border: '0', numFmt: 0 }, ids = new Map<number, number>(), seen = new Set<string>()
    const normal = named.find((n) => n.a?.builtinId === 0)
    ids.set(normal?.xf ?? 0, styles.style('Normal', full(base[normal?.xf ?? 0] ?? zero), { builtinId: 0 }))
    seen.add('normal')
    for (const n of named) if (n !== normal && base[n.xf] && !seen.has(n.name.toLowerCase())) { seen.add(n.name.toLowerCase()); ids.set(n.xf, styles.style(n.name, full(base[n.xf]), n.a)) }
    this.s = cells.map((x) => styles.cell({ ...full(x), style: ids.get(x.parent) ?? 0 }))
    if (!this.s.length) styles.cell(full(zero))
    // Differential formats keep their numbers: rules, tables and filters refer to them.
    dxfs.forEach((make, i) => { let xml = '<dxf/>'; this.guard(() => { xml = make() }); styles.dxfs.list[i] = xml })
  }
  private format: (id: number) => number = (id) => id
  /** Cells hold 24 bits of style number and 8 of flags. */
  style(n: number): number { return this.s[n & 0xffffff] ?? 0 }
  private font(r: Bytes): Font {
    const size = r.u16() / 20, f = r.u16(), weight = r.u16(), script = r.u16(), underline = r.u8(), family = r.u8(), charset = r.u8()
    r.skip(1)
    const color = this.color(r), scheme = r.u8()
    return { size: size >= 1 && size <= 409 ? size : undefined, italic: !!(f & 2), strike: !!(f & 8), bold: weight >= 600, vert: script === 1 ? 'superscript' : script === 2 ? 'subscript' : undefined, underline: UNDERLINES[underline], family: family <= 5 ? family : 0, charset, color, scheme: scheme === 1 ? 'major' : scheme === 2 ? 'minor' : undefined, name: str(r) || undefined }
  }
  private dxf(r: Bytes): string {
    r.skip(4)
    const font: Font & { set?: boolean; plain?: string } = {}, border: Border = {}, fill: { pattern?: number; fg?: Color; bg?: Color } = {}, align: Parameters<typeof alignXml>[0] = {}, stops: { at: number; color: Color }[] = []
    let numFmt = '', id = 0, hasBorder = false, hasFill = false, protection = '', gradient: { type: number; a: number[] } | undefined, plain = ''
    for (let n = r.u16(); n > 0; n--) {
      const type = r.u16(), size = r.u16()
      if (size < 4) throw new Damaged()
      const d = new Bytes(r.bytes(size - 4)), text = () => d.utf16(d.u16())
      if (type <= 2) { hasFill = true; if (type === 0) fill.pattern = d.u8(); else if (type === 1) fill.fg = this.color(d); else fill.bg = this.color(d) }
      else if (type === 3) gradient = { type: d.u32(), a: [d.f64(), d.f64(), d.f64(), d.f64(), d.f64()] }
      else if (type === 4) { d.skip(2); const color = this.color(d); stops.push({ color: color ?? { rgb: 'FFFFFFFF' }, at: d.f64() }) }
      else if (type >= 6 && type <= 10) { hasBorder = true; const color = this.color(d), style = BORDERS[d.u16()]; border[(['top', 'bottom', 'left', 'right', 'diagonal'] as const)[type - 6]] = { style: style ?? 'none', color } }
      else if (type === 13) border.up = d.u8() !== 0
      else if (type === 14) border.down = d.u8() !== 0
      else if (type === 15) align.horizontal = HALIGN[d.u8()]
      else if (type === 16) align.vertical = VALIGN[d.u8()]
      else if (type === 17) align.textRotation = d.u8()
      else if (type === 18) align.indent = d.u16()
      else if (type === 20) align.wrapText = d.u8() !== 0
      else if (type === 22) align.shrinkToFit = d.u8() !== 0
      else if (type === 38) { id = id || 164; numFmt = text() }
      else if (type === 41) id = d.u16()
      else if (type === 43) { if (!d.u8()) protection += ' locked="0"' }
      else if (type === 44) { if (d.u8()) protection += ' hidden="1"' }
      else {
        if (type === 5) font.color = this.color(d)
        else if (type === 24) font.name = text()
        else if (type === 25) { font.bold = d.u16() >= 600; if (!font.bold) plain += '<b val="0"/>' }
        else if (type === 26) { const u = d.u16(); font.underline = UNDERLINES[u]; if (!u) plain += '<u val="none"/>' }
        else if (type === 27) { const v = d.u16(); font.vert = v === 1 ? 'superscript' : v === 2 ? 'subscript' : undefined }
        else if (type === 28) { font.italic = d.u8() !== 0; if (!font.italic) plain += '<i val="0"/>' }
        else if (type === 29) { font.strike = d.u8() !== 0; if (!font.strike) plain += '<strike val="0"/>' }
        else if (type === 36) font.size = d.u32() / 20
        else if (type === 37) { const v = d.u8(); font.scheme = v === 1 ? 'major' : v === 2 ? 'minor' : undefined }
        else continue
        font.set = true
      }
    }
    const { set, ...f } = font
    const fills = gradient && stops.length ? gradientXml(gradient.type === 1 ? 'path' : 'linear', gradient.type === 1 ? { left: gradient.a[1], right: gradient.a[2], top: gradient.a[3], bottom: gradient.a[4] } : { degree: gradient.a[0] }, stops) : hasFill ? fillXml(fill.pattern === undefined || fill.pattern === 1 ? undefined : PATTERNS[fill.pattern], fill.fg, fill.bg) : ''
    if (numFmt) id = this.out.styles.format(numFmt)
    return `<dxf>${set ? fontXml(f).replace('<font>', '<font>' + plain) : ''}${id ? `<numFmt numFmtId="${id}" formatCode="${attr(numFmt || 'General')}"/>` : ''}${fills}${alignXml(align)}${hasBorder ? borderXml(border) : ''}${protection ? `<protection${protection}/>` : ''}</dxf>`
  }

  private definedNames(): void {
    for (const n of this.names) {
      if (n.flags & 0x0a || n.name.startsWith('_xl') || !n.f.code.length) continue
      const builtin = !!(n.flags & 0x20), tab = n.sheet === 0xffffffff ? undefined : this.tabs[n.sheet]
      if (n.sheet !== 0xffffffff && !tab?.out) continue
      if (builtin && !['print_area', 'print_titles', '_filterdatabase', 'criteria', 'extract'].includes(n.name.toLowerCase())) continue
      const text = this.text(n.f)
      if (text !== undefined) this.out.names.push({ name: builtin ? '_xlnm.' + n.name : n.name, text, sheet: tab?.index, hidden: !!(n.flags & 1), comment: n.comment || undefined })
    }
  }
  private comments(out: OutSheet, b: Uint8Array | undefined): void {
    const authors: string[] = []
    let open: OutSheet['comments'][number] | null = null
    this.records(b, (id, r) => {
      if (id === 632) authors.push(str(r))
      else if (id === 635) { const author = authors[r.u32()] ?? '', at = rect(r); open = { row: at.r1, col: at.c1, author, text: '' }; if (validRect(at)) out.comments.push(open) }
      else if (id === 637 && open) { r.skip(1); open.text = str(r) }
    })
  }

  // ---- tables: names first, the part itself once formulas can be read
  private tableParts = new Map<string, Uint8Array>()
  private tableNames(b: Uint8Array | undefined, path: string): void {
    if (!b) return
    this.tableParts.set(path, b)
    const t: Table = { id: 0, name: '', columns: [], path }
    this.records(b, (id, r) => {
      if (id === 343) { r.skip(20); t.id = r.u32(); r.skip(40); maybe(r); t.name = maybe(r) }
      else if (id === 347) { r.skip(24); maybe(r); t.columns.push(maybe(r)) }
    })
    if (t.name) this.tables.set(t.id, t)
  }
  /** Writes the table as XML; its path, or undefined when it cannot be read. */
  private table(path: string): string | undefined {
    const b = this.tableParts.get(path), names = [...this.tables.values()].find((t) => t.path === path)
    if (!b || !names) { this.out.lost.add('tables'); return undefined }
    const TOTALS = ['none', 'average', 'count', 'countNums', 'max', 'min', 'sum', 'stdDev', 'var', 'custom']
    let head: Record<string, string | number | boolean | undefined> = {}, style = '', filter = '', column: { a: Record<string, string | number | undefined>; body: string } | null = null
    const columns: string[] = [], auto = new FilterReader()
    this.records(b, (id, r) => {
      if (id === 343) {
        const at = rect(r)
        r.skip(4)
        const tid = r.u32(), header = r.u32(), totals = r.u32()
        head = { id: tid, name: names.name, displayName: names.name, ref: rectText(at), headerRowCount: header ? undefined : '0', totalsRowCount: totals ? 1 : undefined, totalsRowShown: totals ? undefined : '0' }
      } else if (id === 347) {
        const cid = r.u32(), total = r.u32()
        r.skip(16)
        maybe(r)
        const name = maybe(r), label = maybe(r)
        column = { a: { id: cid, name, totalsRowFunction: total ? TOTALS[total] : undefined, totalsRowLabel: label || undefined }, body: '' }
      } else if ((id === 351 || id === 352) && column) {
        r.skip(1)
        const text = this.text(formula(r)), tag = id === 351 ? 'calculatedColumnFormula' : 'totalsRowFormula'
        if (text !== undefined) column.body += `<${tag}>${xmlText(text)}</${tag}>`
      } else if (id === 348 && column) { columns.push(`<tableColumn${attrs(column.a)}>${column.body}</tableColumn>`); column = null }
      else if (id === 513) { const f = r.u16(), name = maybe(r); style = `<tableStyleInfo${attrs({ name: name || undefined, showFirstColumn: f & 1 ? '1' : '0', showLastColumn: f & 2 ? '1' : '0', showRowStripes: f & 4 ? '1' : '0', showColumnStripes: f & 8 ? '1' : '0' })}/>` }
      else { const xml = auto.record(id, r); if (xml) filter = xml }
    })
    const file = `xl/tables/table${head.id}.xml`
    this.out.files.set(file, `${XML}<table xmlns="${MAIN}"${attrs(head)}>${filter}<tableColumns count="${columns.length}">${columns.join('')}</tableColumns>${style}</table>`)
    this.out.types.push(`<Override PartName="/${file}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`)
    return file
  }

  // ---- XML parts taken over with everything they refer to
  private copied = new Set<string>()
  private types: Map<string, string> | null = null
  private async copy(path: string): Promise<void> {
    if (this.copied.has(path) || !this.zip.has(path) || this.copied.size > 10_000) return
    this.copied.add(path)
    this.types ??= new Map(elements(await this.zip.text('[Content_Types].xml'), 'Override').map((o) => [o.attrs.PartName?.replace(/^\//, '').toLowerCase() ?? '', o.attrs.ContentType]))
    this.out.files.set(path, (await this.zip.bytes(path))!)
    const type = this.types.get(path.toLowerCase())
    if (type) this.out.types.push(`<Override PartName="/${attr(path)}" ContentType="${attr(type)}"/>`)
    const rels = relsPathOf(path)
    if (!this.zip.has(rels)) return
    this.out.files.set(rels, (await this.zip.bytes(rels))!)
    for (const r of await this.rels(path)) if (!r.external && !/\.bin$/i.test(r.target)) await this.copy(r.target)
  }
}
const hex = (n: number): string => n.toString(16).toUpperCase().padStart(4, '0')
const unescapeText = (s: string): string => attributes(`x="${s.replace(/"/g, '&quot;')}"`).x ?? ''

/** AutoFilter records, of sheets and tables. */
class FilterReader {
  private ref = ''
  private cols: string[] = []
  private col = ''
  private items: string[] = []
  private open = ''
  /** The finished <autoFilter> with its last record. */
  record(id: number, r: Bytes): string | undefined {
    switch (id) {
      case 161: { const at = rect(r); this.ref = validRect(at) ? rectText(at) : ''; this.cols = []; break }
      case 163: { const c = r.u32(), f = r.u16(); this.col = attrs({ colId: String(c), hiddenButton: !!(f & 1), showButton: f & 2 ? '0' : undefined }); this.items = []; break }
      case 165: this.open = `<filters${attrs({ blank: r.u32() !== 0 })}>`; break
      case 167: this.items.push(`<filter${attrs({ val: str(r) })}/>`); break
      case 175: { const year = r.u16(), month = r.u16(), day = r.u32(), hour = r.u16(), minute = r.u16(), second = r.u16(); r.skip(2); const g = Math.min(5, r.u32()); this.items.push(`<dateGroupItem${attrs(Object.fromEntries((['year', 'month', 'day', 'hour', 'minute', 'second'] as const).map((k, i) => [k, i <= g ? [year, month, day, hour, minute, second][i] : undefined])))} dateTimeGrouping="${['year', 'month', 'day', 'hour', 'minute', 'second'][g]}"/>`); break }
      case 166: this.items = [`${this.open}${this.items.join('')}</filters>`]; break
      case 168: { const dxf = r.u32(), cell = r.u32(); this.items.push(`<colorFilter${attrs({ dxfId: String(dxf), cellColor: cell ? undefined : '0' })}/>`); break }
      case 170: { const f = r.u8(); this.items.push(`<top10${attrs({ top: f & 1 ? undefined : '0', percent: !!(f & 2), val: r.f64() })}/>`); break }
      case 171: { const kind = DYNAMIC[r.u32()], a = r.f64(), b = r.f64(); if (kind) this.items.push(`<dynamicFilter${attrs({ type: kind, val: a || undefined, maxVal: b || undefined })}/>`); break }
      case 172: this.open = `<customFilters${attrs({ and: r.u32() !== 0 })}>`; break
      case 174: {
        const type = r.u8(), op = r.u8(), raw = r.bytes(8), v = new Bytes(raw)
        const val = type === 4 ? String(v.f64()) : type === 2 ? String(rkValue(v.i32())) : type === 6 ? str(r) : type === 8 ? (raw[1] ? errorText(raw[0]) : raw[0] ? 'TRUE' : 'FALSE') : type === 14 ? ' ' : ''
        this.items.push(`<customFilter${attrs({ operator: ['', 'lessThan', undefined, 'lessThanOrEqual', 'greaterThan', 'notEqual', 'greaterThanOrEqual'][op] || undefined, val })}/>`)
        break
      }
      case 173: this.items = [`${this.open}${this.items.join('')}</customFilters>`]; break
      case 164: this.cols.push(`<filterColumn${this.col}>${this.items.join('')}</filterColumn>`); break
      case 162: return this.ref ? `<autoFilter ref="${this.ref}">${this.cols.join('')}</autoFilter>` : undefined
    }
    return undefined
  }
}
const DYNAMIC: Record<number, string> = Object.fromEntries([[1, 'aboveAverage'], [2, 'belowAverage'], ...['tomorrow', 'today', 'yesterday', 'nextWeek', 'thisWeek', 'lastWeek', 'nextMonth', 'thisMonth', 'lastMonth', 'nextQuarter', 'thisQuarter', 'lastQuarter', 'nextYear', 'thisYear', 'lastYear', 'yearToDate', 'Q1', 'Q2', 'Q3', 'Q4', 'M1', 'M2', 'M3', 'M4', 'M5', 'M6', 'M7', 'M8', 'M9', 'M10', 'M11', 'M12'].map((n, i) => [8 + i, n] as [number, string])])

class XlsbSheet {
  private row = 0
  private col = -1
  private shared = new Map<number, { rect: Rect; f: Formula }>()
  private last: { row: number; col: number; s: number; value: Cached; f: Formula; more: string } | null = null
  private dynamic = false
  private table?: { at: number; f: string }
  drawing = false

  constructor(private book: XlsbBook, private out: OutSheet, private rels: Map<string, { target: string; external: boolean }>) {}

  read(b: Uint8Array | undefined): void {
    const { out, book } = this, parts = out.parts, filter = new FilterReader(), text = (f: Formula, at?: { row: number; col: number }) => book.text(f, at)
    let cols = '', view = '', pane = '', ranges = '', cf = '', valid = '', breaks = '', name: 'rowBreaks' | 'colBreaks' = 'rowBreaks', format: Record<string, string | number | boolean | undefined> = {}
    let sqref = '', at = { row: 0, col: 0 }, rule: CfRule | null = null, points: Point[] = [], colors: (Color | undefined)[] = [], graphic: { kind: string; o: number[] } | null = null, iso = false, sheetPr = '<sheetPr/>'
    const names = new Set<string>()
    let n = 0
    book.records(b, (id, r) => {
      // Array and shared formulas come after the cell they start in.
      if (this.last && id !== 426 && id !== 427) this.flush()
      if (id === 0) { this.rowHeader(r); return }
      if (id <= 18 || id === 62) { this.cell(id, r); return }
      switch (id) {
        case 49: this.dynamic = true; break
        case 426: case 427: {
          const range = rect(r)
          if (id === 426) r.skip(1)
          const f = formula(r)
          if (id === 426) { const p = this.last; this.last = null; if (p) { const s = validRect(range) ? text(f) : undefined; this.put(p, s === undefined ? undefined : `<f t="array" ref="${rectText(range)}">${xmlText(s)}</f>`) } }
          else this.shared.set(this.last ? this.last.row * 16384 + this.last.col : range.r1 * 16384 + range.c1, { rect: range, f })
          break
        }
        case 428: {
          const range = rect(r), r1 = a1(r.u32(), r.u32()), r2 = a1(r.u32(), r.u32()), f = r.u8(), two = !!(f & 2)
          // Comes before the first of its cells, which have only values.
          if (validRect(range)) this.table = { at: range.r1 * 16384 + range.c1, f: `<f${attrs({ t: 'dataTable', ref: rectText(range), dt2D: two, dtr: two || !!(f & 1), r1, r2: two ? r2 : undefined })}/>` }
          break
        }
        case 147: {
          const f = r.u16()
          r.skip(1)
          const tab = book.color(r)
          r.skip(8)
          const code = maybe(r)
          sheetPr = `<sheetPr${attrs({ codeName: code || undefined })}>${colorXml('tabColor', tab)}${(f & 0xc0) !== 0xc0 ? `<outlinePr${attrs({ summaryBelow: f & 0x40 ? undefined : '0', summaryRight: f & 0x80 ? undefined : '0' })}/>` : ''}${f & 0x100 ? '<pageSetUpPr fitToPage="1"/>' : ''}</sheetPr>`
          break
        }
        case 137: { const f = r.u16(), shown = r.u32(); r.skip(12); const zoom = r.u16(); if (!view) view = attrs({ showFormulas: !!(f & 2), showGridLines: f & 4 ? undefined : '0', showRowColHeaders: f & 8 ? undefined : '0', showZeros: f & 16 ? undefined : '0', rightToLeft: !!(f & 32), showOutlineSymbols: f & 256 ? undefined : '0', view: [undefined, 'pageBreakPreview', 'pageLayout'][shown], zoomScale: zoom >= 10 && zoom <= 400 && zoom !== 100 ? zoom : undefined }) || ' '; break }
        case 151: { const x = r.f64(), y = r.f64(), row = r.u32(), col = r.u32(); r.skip(4); if (r.u8() & 1 && !pane) pane = `<pane${attrs({ xSplit: x || undefined, ySplit: y || undefined, topLeftCell: a1(row, col), activePane: x && y ? 'bottomRight' : x ? 'topRight' : 'bottomLeft', state: 'frozen' })}/>`; break }
        case 485: { const w = r.u32(), chars = r.u16(), h = r.u16() / 20, f = r.u8(); format = { defaultColWidth: w !== 0xffffffff ? w / 256 : chars === 8 ? undefined : (chars * 7 + 5) / 7, defaultRowHeight: h || 15, customHeight: !!(f & 1), zeroHeight: !!(f & 2) }; break }
        case 60: { const c1 = r.u32(), c2 = r.u32(), w = r.u32() / 256, s = book.style(r.u32()), f = r.u16(); if (c1 <= c2 && c2 < 16384) cols += `<col${attrs({ min: c1 + 1, max: c2 + 1, width: w, style: s || undefined, customWidth: !!(f & 2), hidden: !!(f & 1), outlineLevel: (f >> 8) & 7 || undefined, collapsed: !!(f & 0x1000) })}/>`; break }
        case 176: { const m = rect(r); if (validRect(m)) out.merges.push(m); break }
        case 678: { const spin = r.u32(), a = this.permissions(r), hash = r.bytes(r.u32()), salt = r.bytes(r.u32()), alg = maybe(r); if (a) { iso = true; parts.sheetProtection = `<sheetProtection${attrs({ algorithmName: alg, hashValue: base64(hash), saltValue: base64(salt), spinCount: String(spin) })}${a}/>` } break }
        case 535: { const hash = r.u16(), a = this.permissions(r); if (a && !iso) parts.sheetProtection = `<sheetProtection${attrs({ password: hash ? hex(hash) : undefined })}${a}/>`; break }
        case 680: { const spin = r.u32(), ref = rects(r).map(rectText).join(' '), label = str(r); maybe(r); const hash = r.bytes(r.u32()), salt = r.bytes(r.u32()), alg = maybe(r); names.add(label); ranges += `<protectedRange${attrs({ algorithmName: alg, hashValue: base64(hash), saltValue: base64(salt), spinCount: String(spin), sqref: ref, name: label })}/>`; break }
        case 536: { const hash = r.u16(), ref = rects(r).map(rectText).join(' '), label = str(r); if (!names.has(label)) ranges += `<protectedRange${attrs({ password: hash ? hex(hash) : undefined, sqref: ref, name: label })}/>`; break }
        case 461: { r.skip(8); const list = rects(r); sqref = list.map(rectText).join(' '); at = list.length ? { row: Math.min(...list.map((x) => x.r1)), col: Math.min(...list.map((x) => x.c1)) } : at; break }
        case 463: {
          const type = r.u32(), template = r.u32(), dxf = r.u32(), priority = r.i32(), param = r.i32()
          r.skip(8)
          const f = r.u16(), sizes = [r.u32(), r.u32(), r.u32()], word = maybe(r), formulas: string[] = []
          let bad = false
          for (const k of sizes) if (k) { const s = text(formula(r), at); if (s === undefined) bad = true; else formulas.push(s) }
          rule = bad ? null : { type: type === 1 ? 'cellIs' : 'expression', op: type === 1 ? param : 0, formulas, dxf: dxf === 0xffffffff ? undefined : dxf, priority, stop: !!(f & 2), template }
          if (rule && template === 5) rule.params = Uint8Array.of((f & 8 ? 0 : 1) | (f & 16 ? 2 : 0), param & 255, (param >> 8) & 255, 0)
          else if (rule && template === 8) { rule.params = Uint8Array.of(param & 255, 0); rule.word = word || undefined }
          else if (rule && template >= 25) rule.params = Uint8Array.of(param & 255, 0)
          graphic = null
          break
        }
        case 469: graphic = { kind: 'colorScale', o: [] }; points = []; colors = []; break
        case 467: graphic = { kind: 'dataBar', o: [r.u8(), r.u8(), r.u8()] }; points = []; colors = []; break
        case 465: { const set = r.u32(); graphic = { kind: 'iconSet', o: [set, r.u16()] }; points = []; break }
        case 471: { const type = r.u32(), value = r.f64(); r.skip(4); const above = r.u32() !== 0, k = r.u32(), f = k ? text(formula(r), at) : undefined; points.push({ type, value: f === undefined ? value : undefined, formula: f, above: graphic?.kind === 'iconSet' ? above : undefined }); break }
        case 564: colors.push(book.color(r)); break
        case 464:
          if (rule && graphic) {
            const { kind, o } = graphic
            rule.graphic = kind === 'colorScale' ? { type: 'colorScale', xml: scaleXml(points, colors.map((c) => c ?? { rgb: 'FFFFFFFF' })) } : kind === 'dataBar' ? { type: 'dataBar', xml: barXml(points, colors[0], { min: o[0], max: o[1], showValue: o[2] !== 0 }) } : { type: 'iconSet', xml: iconsXml(o[0], points, { showValue: !(o[1] & 2), reverse: !!(o[1] & 4) }) }
          }
          if (rule && sqref) cf += `<conditionalFormatting sqref="${sqref}">${ruleXml(rule)}</conditionalFormatting>`
          else book.out.lost.add('rules')
          rule = null
          break
        case 64: {
          const f = r.u32(), list = rects(r), title = maybe(r), error = maybe(r), hint = maybe(r), prompt = maybe(r), first = { row: Math.min(...list.map((x) => x.r1)), col: Math.min(...list.map((x) => x.c1)) }
          if (!list.length) break
          const formulas = [formula(r), formula(r)].map((x) => (x.code.length ? text(x, first) : undefined))
          valid += validationXml({ type: f & 15, style: (f >> 4) & 7, dropdown: !(f & 0x200), blank: !!(f & 0x100), input: !!(f & 0x40000), error: !!(f & 0x80000), op: (f >> 20) & 15, titles: [hint, title], texts: [prompt, error], formulas, sqref: list.map(rectText).join(' ') })
          n++
          break
        }
        case 494: { const where = rect(r), rel = this.rels.get(maybe(r)), location = maybe(r), tooltip = maybe(r); out.link(where, { url: rel?.target, location, tooltip }); break }
        case 477: { const f = r.u16(); if (f & 15) parts.printOptions = `<printOptions${attrs({ horizontalCentered: !!(f & 1), verticalCentered: !!(f & 2), headings: !!(f & 4), gridLines: !!(f & 8) })}/>`; break }
        case 476: parts.pageMargins = `<pageMargins${attrs({ left: r.f64(), right: r.f64(), top: r.f64(), bottom: r.f64(), header: r.f64(), footer: r.f64() })}/>`; break
        case 478: {
          const paper = r.u32(), scale = r.u32()
          r.skip(12)
          const start = r.i32(), w = r.u32(), h = r.u32(), f = r.u16()
          parts.pageSetup = `<pageSetup${attrs({ paperSize: paper || undefined, scale: scale >= 10 && scale <= 400 && scale !== 100 ? scale : undefined, orientation: f & 64 ? undefined : f & 2 ? 'landscape' : 'portrait', firstPageNumber: f & 128 ? start : undefined, useFirstPageNumber: !!(f & 128), fitToWidth: w === 1 ? undefined : String(w), fitToHeight: h === 1 ? undefined : String(h), pageOrder: f & 1 ? 'overThenDown' : undefined, blackAndWhite: !!(f & 8), cellComments: f & 32 ? (f & 256 ? 'atEnd' : 'asDisplayed') : undefined, draft: !!(f & 16) })}/>`
          break
        }
        case 479: {
          const f = r.u16(), el = (tag: string) => { const s = maybe(r); return s ? `<${tag}>${xmlText(s)}</${tag}>` : '' }
          parts.headerFooter = `<headerFooter${attrs({ differentOddEven: !!(f & 1), differentFirst: !!(f & 2), scaleWithDoc: f & 4 ? undefined : '0', alignWithMargins: f & 8 ? undefined : '0' })}>${['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'].map(el).join('')}</headerFooter>`
          break
        }
        case 392: case 394: name = id === 392 ? 'rowBreaks' : 'colBreaks'; breaks = ''; break
        case 396: { const line = r.u32(); r.skip(4); breaks += `<brk id="${line}" max="${r.u32()}" man="1"/>`; break }
        case 393: case 395: { const k = breaks.split('<brk').length - 1; if (k) parts[name] = `<${name} count="${k}" manualBreakCount="${k}">${breaks}</${name}>`; break }
        case 550: this.drawing = true; break
        default: { const xml = filter.record(id, r); if (xml) parts.autoFilter = xml }
      }
    })
    this.flush()
    parts.sheetPr = sheetPr
    parts.sheetViews = `<sheetViews><sheetView${view.trimEnd()} workbookViewId="0">${pane}</sheetView></sheetViews>`
    parts.sheetFormatPr = `<sheetFormatPr${attrs({ defaultRowHeight: 15, ...format })}/>`
    if (cols) parts.cols = `<cols>${cols}</cols>`
    if (ranges) parts.protectedRanges = `<protectedRanges>${ranges}</protectedRanges>`
    if (cf) parts.conditionalFormatting = cf
    if (valid) parts.dataValidations = `<dataValidations count="${n}">${valid}</dataValidations>`
  }

  /** Attributes after the password; undefined for a sheet that is not protected. */
  private permissions(r: Bytes): string | undefined {
    if (!r.u32()) { r.skip(60); return undefined }
    const names = ['objects', 'scenarios', 'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'selectLockedCells', 'sort', 'autoFilter', 'pivotTables', 'selectUnlockedCells']
    return ' sheet="1"' + attrs(Object.fromEntries(names.map((n) => { const may = r.u32() !== 0, open = n === 'objects' || n === 'scenarios' || n.startsWith('select'); return [n, may === open ? undefined : may ? '0' : '1'] })))
  }

  private rowHeader(r: Bytes): void {
    this.row = r.u32()
    this.col = -1
    const xf = r.u32(), height = r.u16()
    r.skip(1)
    const f = r.u8()
    this.out.rows.info(this.row, { height: height / 20, auto: !(f & 32), hidden: !!(f & 16), level: f & 7, collapsed: !!(f & 8), style: f & 64 ? this.book.style(xf) : undefined })
  }
  private cell(id: number, r: Bytes): void {
    // The short forms leave out the column: it is the next one.
    const short = id >= 12 && id <= 18, kind = short ? id - 11 : id
    this.col = short ? this.col + 1 : r.u32()
    const s = this.book.style(r.u32()), at = { row: this.row, col: this.col, s, more: this.dynamic ? ' cm="1"' : '' }
    this.dynamic = false
    let value: Cached
    switch (kind) {
      case 1: value = null; break
      case 2: value = { n: rkValue(r.i32()) }; break
      case 3: case 11: value = { e: errorText(r.u8()) }; break
      case 4: case 10: value = { b: r.u8() !== 0 }; break
      case 5: case 9: value = { n: r.f64() }; break
      case 6: value = { s: this.book.out.texts.add(str(r)) }; break
      case 7: { const i = this.book.strings[r.u32()]; value = i === undefined ? null : { s: i }; break }
      case 8: value = { str: str(r) }; break
      case 62: value = { s: this.book.richText(r) }; break
      default: return
    }
    if (kind < 8 || kind > 11) {
      const f = this.table?.at === at.row * 16384 + at.col ? this.table.f : undefined
      this.out.rows.cell(at.row, at.col, s, value, f)
      return
    }
    r.skip(2)
    this.last = { ...at, value, f: formula(r) }
  }
  private put(p: NonNullable<XlsbSheet['last']>, f: string | undefined): void { this.out.rows.cell(p.row, p.col, p.s, p.value, f, f === undefined ? '' : p.more) }
  private flush(): void {
    const p = this.last
    if (!p) return
    this.last = null
    let text: string | undefined
    if (p.f.code[0] === 1 && p.f.code.length === 5) {
      const row = new Bytes(p.f.code).skip(1).u32(), col = p.f.extra.length >= 4 ? new Bytes(p.f.extra).u32() : p.col, shared = this.shared.get(row * 16384 + col)
      // Other cells of an array formula have only their value.
      if (shared && p.row >= shared.rect.r1 && p.row <= shared.rect.r2) text = this.book.text(shared.f, { row: p.row, col: p.col })
    } else if (p.f.code.length) text = this.book.text(p.f)
    this.put(p, text)
  }
}
