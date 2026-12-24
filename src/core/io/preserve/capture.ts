/**
 * Import side: decide what in an opened package the model does not hold, and keep exactly that.
 * Runs for both importers, next to buildImportedWorkbook. Parts are kept compressed and copied out
 * of the file's bytes, so the file itself can be released; nothing is inflated unless this module
 * has to look into it.
 */
import { parseRange, parseAddress, cellKey } from '../../model/address'
import type { Sheet } from '../../model/sheet'
import type { Workbook } from '../../model/workbook'
import type { ConditionalFormat, TableDef } from '../../model/types'
import { unescapeXml, unprefixMain } from '../ooxml'
import { entryData, inflateText, readCentralDirectory, relsPathOf, resolveTarget, type ZipEntry } from '../fast/zipReader'
import { relationships } from '../fast/scanPackage'
import { isPlainTheme } from '../themeXml'
import { cfBlockXml, mergedElements, pictureAnchor } from '../save/leanPackage'
import { tableXml } from '../tableXml'
import { isGeneratedChart, type NativeChart } from '../chartsXml'
import { CLAIMED, MERGED_SHEET_ELEMENTS, relKind } from './claims'
import type { FileFormulas } from '../fileFormulas'
import { isThread, postsOf } from '../../comments'
import { hasNoteFont, noteLookKey, isPlainPerson, noteShapes, OWN_NOTE, personsIn } from '../commentsXml'
import type { StyleSource } from './styles'
import type { ObjectProps } from '../../shapes/types'
import type { ReadDrawing } from '../shapes/read'
import { emptyPackage, type PreservedForeignSheet, type PreservedLoss, type PreservedObject, type PreservedPackage, type PreservedRel, type PreservedSheet } from './types'
import { READ_VALUES } from '../richValuesXml'
import { customViewKey } from '../customViewsXml'
import { attr, elementEnd, elementsOf, kid, kidsNamed, local, parseEl, serialize, sliceKids, walk, type El, type Slices } from './xml'

const NO_ROOT: Slices = { open: { name: '', attrs: {}, kids: [] }, kids: [] }

/** Differences that say nothing worth keeping a file part for (window state, revision ids, defaults). */
const TRIVIAL_ATTRS = new Set(['tabSelected', 'topLeftCell', 'zoomScaleNormal', 'colorId', 'defaultGridColor', 'workbookViewId', 'uid', 'dyDescent', 'horizontalDpi', 'verticalDpi', 'copies', 'count', 'space', 'filterPrivacy', 'defaultThemeVersion', 'date1904', 'xWindow', 'yWindow', 'windowWidth', 'windowHeight', 'activeTab', 'firstSheet', 'calcId'])
/** Attributes that say what is the case without them. */
const DEFAULT_ATTRS: Record<string, string> = { scale: '100', fitToWidth: '1', fitToHeight: '1', firstPageNumber: '1', summaryBelow: '1', summaryRight: '1', objects: '0', showGridLines: '1' }
const TRIVIAL_TAGS = new Set(['selection'])

/** True when `raw` holds something our writer's `was` does not. */
export function adds(raw: El, was: El | undefined, trivial: ReadonlySet<string> = TRIVIAL_ATTRS): boolean {
  for (const [k, v] of Object.entries(raw.attrs)) {
    if (k.startsWith('xmlns') || trivial.has(local(k)) || k === 'mc:Ignorable') continue
    const w = was?.attrs[k]
    if (w === v || (w !== undefined && sameValue(v, w)) || (w === undefined && (v === '0' || v === 'false' || v === DEFAULT_ATTRS[local(k)]))) continue
    return true
  }
  const rest = elementsOf(was)
  for (const k of elementsOf(raw)) {
    if (TRIVIAL_TAGS.has(local(k.name)) || (local(k.name) === 'extLst' && onlyIds(k))) continue
    // Repeated children pair up in order.
    const at = rest.findIndex((w) => local(w.name) === local(k.name))
    if (at < 0 ? adds(k, undefined, trivial) || !!Object.keys(k.attrs).length || !!k.kids.length : adds(k, rest.splice(at, 1)[0], trivial)) return true
  }
  return false
}
/** Extension lists that hold nothing but object ids and print resolution hints. */
const onlyIds = (ext: El) => elementsOf(ext).every((e) => elementsOf(e).every((k) => ['creationId', 'useLocalDpi', 'rowId', 'colId'].includes(local(k.name))))
const sameValue = (a: string, b: string) => (a !== '' && b !== '' && Number(a) === Number(b)) || (a === 'true' && b === '1') || (a === 'false' && b === '0')

export interface SheetSource {
  /** Worksheet XML without its cells (or with them; they are skipped). */
  xml: string
  /** Native charts read from the drawing, in order, and the model charts they became. */
  charts: { native: NativeChart; id: string }[]
  /** The drawing as it was read into the model. */
  drawing?: ReadDrawing | null
}

export class Capture {
  private entries: Map<string, ZipEntry>
  private types = new Map<string, string>()
  private defaults = new Map<string, string>()
  private texts = new Map<string, string>()
  private relsOf = new Map<string, PreservedRel[]>()
  private out: PreservedPackage
  private sheetPaths: Map<string, string>
  /** Something besides the always-present trimmings (window position, app properties) was found. */
  private significant = false

  private constructor(private bytes: Uint8Array, private workbook: Slices, readonly styles: StyleSource, sheets: { name: string; path?: string }[], private writeFormula: FileFormulas['write']) {
    this.entries = readCentralDirectory(bytes)
    this.sheetPaths = new Map(sheets.filter((s) => s.path).map((s) => [s.name, s.path!]))
    this.out = {
      parts: new Map(), rootRels: [], order: [], sheets: new Map(), core: [], app: [], macros: false, lost: [],
      book: { root: prefixed(workbook.open), rels: [], elements: [], sheetIds: {}, foreign: [], nameAttrs: {}, builtinNames: [] }
    }
  }

  /** Read everything needed up front, so that the calls below are synchronous. */
  static async open(bytes: Uint8Array, source: { workbook: string; sheets: { name: string; path?: string }[] }, styles: StyleSource, formulas: FileFormulas): Promise<Capture> {
    if (source.workbook.includes('purl.oclc.org/ooxml')) throw new Error(STRICT)
    const c = new Capture(bytes, sliceKids(unprefixMain(source.workbook)), styles, source.sheets, formulas.write)
    const types = await c.text('[Content_Types].xml')
    for (const t of types ? elementsOf(parseEl(types)) : []) {
      if (local(t.name) === 'Default') c.defaults.set((attr(t, 'Extension') ?? '').toLowerCase(), attr(t, 'ContentType') ?? '')
      else c.types.set(norm((attr(t, 'PartName') ?? '').replace(/^\//, '')), attr(t, 'ContentType') ?? '')
    }
    const actual = new Map([...c.entries.keys()].map((n) => [norm(n), n]))
    const find = (n: string) => (c.entries.has(n) ? n : actual.get(norm(n)) ?? n)
    // Relationship files are tiny and there is one per object at most: read them all.
    for (const name of c.entries.keys()) {
      const m = /^(.*?)_rels\/([^/]*)\.rels$/.exec(name)
      if (!m) continue
      const base = m[1] + m[2]
      c.relsOf.set(base, [...relationships(await c.text(name))].map(([id, r]) => (r.external ? { id, type: r.type, target: r.target } : { id, type: r.type, part: find(resolveTarget(base, r.target)) })))
    }
    const wanted = new Set<string>(['docProps/core.xml', 'docProps/app.xml', 'xl/metadata.xml', 'xl/theme/theme1.xml'])
    for (const path of c.sheetPaths.values()) for (const r of c.rels(path)) {
      if (!r.part) continue
      const k = relKind(r.type)
      if (k === 'comments' || k === 'table' || k === 'vmlDrawing') wanted.add(r.part)
      if (k !== 'drawing') continue
      wanted.add(r.part)
      for (const d of c.rels(r.part)) if (d.part && /^chart(Ex)?$/.test(relKind(d.type))) wanted.add(d.part)
    }
    for (const r of c.rels('xl/workbook.xml')) if (r.part && /^(person|rdRichValueStructure)$/.test(relKind(r.type))) wanted.add(r.part)
    for (const name of wanted) c.texts.set(name, await c.text(name))
    return c
  }

  private async text(name: string): Promise<string> { return this.texts.get(name) ?? inflateText(this.bytes, this.entries.get(name)) }
  private rels(part: string): PreservedRel[] { return this.relsOf.get(part) ?? [] }
  private typeOf(name: string): string {
    return this.types.get(norm(name)) ?? this.defaults.get(/\.([^./]+)$/.exec(name)?.[1].toLowerCase() ?? '') ?? 'application/octet-stream'
  }

  /** Keep a part and everything it points at. False when the file lacks it (a dangling relationship). */
  private keep(name: string | undefined): boolean {
    if (name === undefined) return true
    if (this.out.parts.has(name)) return true
    const e = this.entries.get(name)
    if (!e) return false
    const rels: PreservedRel[] = []
    this.out.parts.set(name, { name, contentType: this.typeOf(name), method: e.method, size: e.size, crc: e.crc, data: entryData(this.bytes, e).slice(), rels })
    for (const r of this.rels(name)) if (this.keep(r.part)) rels.push(r)
    return true
  }
  private keepRels(rels: PreservedRel[]): PreservedRel[] {
    const kept = rels.filter((r) => this.keep(r.part))
    if (kept.length) this.significant = true
    return kept
  }
  private lose(loss: PreservedLoss): void {
    const same = this.out.lost.find((l) => l.kind === loss.kind)
    if (!same) this.out.lost.push(loss)
    else for (const s of loss.sheets ?? []) if (!same.sheets?.includes(s)) (same.sheets ??= []).push(s)
  }

  // ---- worksheets -------------------------------------------------------------------------------

  /** Called inside the import transaction, once the sheet's model is complete. */
  sheet(sheet: Sheet, src: SheetSource, defaultFont: Workbook['props']['defaultFont']): void {
    this.out.order.push({ id: sheet.id, name: sheet.name })
    const path = this.sheetPaths.get(sheet.name)
    if (!path) return
    const cut = src.xml.replace(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*<\/sheetData>/, '')
    const ws = sliceKids(cut)
    const rels = this.rels(path)
    const out: PreservedSheet = { root: prefixed(ws.open), rels: [], merge: [], opaque: [], ext: [], cf: [], tables: [], notes: [] }
    let significant = false
    const generated = mergedElements(sheet, defaultFont)
    const seen = new Set<string>()
    for (const k of ws.kids) {
      if (MERGED_SHEET_ELEMENTS.has(k.tag)) {
        seen.add(k.tag)
        const raw = parseEl(k.xml), was = generated[k.tag] ? parseEl(generated[k.tag]) : undefined
        const text = serialize(raw)
        if (text === generated[k.tag]) continue
        out.merge.push({ tag: k.tag, raw: text, was: generated[k.tag] ?? '' })
        if (adds(raw, was)) significant = true
      } else if (k.tag === 'conditionalFormatting') continue
      else if (k.tag === 'extLst') {
        for (const x of sliceKids(k.xml).kids) {
          const uri = attr(sliceKids(x.xml).open, 'uri') ?? ''
          if (!CLAIMED.sheetExt.has(uri.toUpperCase())) out.ext.push({ uri, xml: x.xml })
        }
        if (out.ext.length) significant = true
      } else if (!CLAIMED.sheetElements.has(k.tag)) {
        out.opaque.push({ tag: k.tag, xml: k.xml })
        if (k.tag !== 'phoneticPr') significant = true
      }
    }
    for (const tag of Object.keys(generated)) if (!seen.has(tag)) out.merge.push({ tag, raw: '', was: generated[tag] })
    this.conditionalFormats(sheet, ws, out)
    if (this.tables(sheet, rels, out)) significant = true
    this.drawing(sheet, rels, out, src)
    // <legacyDrawing> is taken apart; the VML of header/footer pictures is a different part.
    const legacy = ws.kids.find((k) => k.tag === 'legacyDrawing')
    const legacyId = legacy && idAttr(parseEl(legacy.xml))
    this.legacyDrawing(sheet, rels, legacyId, out)
    const own = this.controls(out)
    out.rels = this.keepRels(rels.filter((r) => !CLAIMED.sheet.has(relKind(r.type)) && r.id !== legacyId && !own.has(r.id)))
    if (out.rels.length || out.cf.length || out.drawing || out.vml || out.notes.length) significant = true
    if (significant) this.significant = true
    this.out.sheets.set(sheet.id, out)
  }

  private conditionalFormats(sheet: Sheet, ws: Slices, out: PreservedSheet): void {
    const blocks = ws.kids.filter((k) => k.tag === 'conditionalFormatting')
    if (!blocks.length) return
    const dxfs = this.styles.list('dxfs')
    const rest = [...sheet.props.conditionalFormats]
    for (const b of blocks) {
      const raw = parseEl(b.xml), sqref = attr(raw, 'sqref') ?? ''
      const at = rest.findIndex((cf) => sameRanges(cf, sqref))
      if (at < 0) continue
      const cf = rest.splice(at, 1)[0]
      const rawRules = kidsNamed(raw, 'cfRule')
      // Rules our reader has no type for are missing from cf.rules; line the others up.
      let n = 0
      const rules = rawRules.map((r) => (cf.rules.length && MODEL_RULES.has(attr(r, 'type') ?? '') ? n++ : -1))
      if (n !== cf.rules.length) continue
      const plain = () => {
        const gen = kidsNamed(parseEl(cfBlockXml(cf, () => 0) || '<conditionalFormatting/>'), 'cfRule')
        return gen.length === rawRules.length && rawRules.every((r, i) => !adds(r, gen[i], RULE_TRIVIA) && serialize(r).replace(/ (dxfId|priority)="\d+"/g, '') === serialize(gen[i]).replace(/ (dxfId|priority)="\d+"/g, '') && !richDxf(dxfs[Number(r.attrs.dxfId)]))
      }
      if (!plain()) out.cf.push({ id: cf.id, xml: serialize(raw), was: JSON.stringify(cf.rules), rules })
    }
  }

  /** All tables, for slicers and PivotTables refer to them by id and name; true when one has more than the model. */
  private tables(sheet: Sheet, rels: PreservedRel[], out: PreservedSheet): boolean {
    let significant = false
    for (const r of rels) {
      if (relKind(r.type) !== 'table' || !r.part) continue
      const xml = this.texts.get(r.part)
      if (!xml) continue
      const raw = parseEl(unprefixMain(xml)), name = attr(raw, 'displayName') ?? attr(raw, 'name')
      const t: TableDef | undefined = sheet.props.tables.find((x) => x.name === name)
      if (!t) continue
      const was = tableXml(t, Number(attr(raw, 'id')) || 1, () => 0, this.writeFormula)
      if (adds(raw, parseEl(was), new Set(['uid', 'name', 'displayName'])) || this.rels(r.part).length) significant = true
      out.tables.push({ id: t.id, xml: serialize(raw), was, rels: this.keepRels(this.rels(r.part)) })
    }
    return significant
  }

  /** What the drawing says beyond the model (io/shapes/read.ts has read it already). */
  private drawing(sheet: Sheet, rels: PreservedRel[], out: PreservedSheet, src: SheetSource): void {
    const part = rels.find((r) => relKind(r.type) === 'drawing')?.part
    const xml = part && this.texts.get(part), drawn = src.drawing, p = sheet.props
    if (!drawn) return
    if (!part || !xml) {
      // Controls of the legacy drawing alone.
      if (drawn.shapes.length) out.drawing = { root: {}, objects: drawn.objects, frames: [], rels: [] }
      return
    }
    let significant = drawn.shapes.length > 0
    const images = new Map(drawn.images.map((im) => [im.id, im])), made = new Set<string>()
    const objects = drawn.objects.map((o): PreservedObject => {
      if (o.type === 'chart') {
        const native = src.charts.find((c) => c.id === o.id)?.native, def = p.charts.find((c) => c.id === o.id)
        if (def && native && !isGeneratedChart(this.texts.get(native.part) ?? '')) { significant = true; return { ...o, chart: chartKey(def) } }
        if (o.rel) made.add(o.rel)
        return { ...o, xml: '', rel: undefined }
      }
      const im = images.get(o.id), frame = drawn.frames.find((f) => f.id === o.id)
      if (im && !significant && (!frame || adds(parseEl(frame.xml.replace('<object/>', () => o.xml)), parseEl(pictureAnchor({ ...im, name: undefined }, 1, 'pic:')), PICTURE_TRIVIA))) significant = true
      return o
    })
    if (!significant) {
      // Only what our own writer makes: names it gave by itself say nothing.
      p.images = p.images.map(plainName)
      p.charts = p.charts.map(plainName)
      return
    }
    // File order is back to front for everything.
    p.images = p.images.map((im) => ({ ...im, z: images.get(im.id)?.z ?? im.z }))
    p.charts = p.charts.map((c) => ({ ...c, z: drawn.charts.get(c.id)?.z ?? c.z }))
    const root = sliceKids(xml).open, texts = objects.map((o) => o.xml).join('\n')
    // Bitmaps and links the model has are not held twice.
    const keep = this.rels(part).filter((r) => !made.has(r.id) && (!/^(image|hyperlink)$/.test(relKind(r.type)) || texts.includes(`"${r.id}"`)))
    out.drawing = { root: { ...(root.attrs.xmlns ? { xmlns: root.attrs.xmlns } : {}), ...prefixed(root) }, objects, frames: drawn.frames, rels: this.keepRels(keep) }
  }

  /** Form controls the model has: takes them out of what is kept elsewhere; their relationships. */
  private controls(out: PreservedSheet): Set<string> {
    const mine = new Set((out.drawing?.objects ?? []).flatMap((o) => (o.control ? [o.control.n] : []))), rels = new Set<string>()
    if (!mine.size) return rels
    if (out.vml) {
      out.vml.shapes = out.vml.shapes.filter((s) => { const n = /\bo:spid=["']_x0000_s(\d+)["']/.exec(s)?.[1] ?? /\bid=["']_x0000_s(\d+)["']/.exec(s)?.[1]; return !n || s.startsWith('<v:shapetype') || !mine.has(Number(n)) })
      if (out.vml.shapes.every((s) => s.startsWith('<v:shapetype'))) out.vml.shapes = []
    }
    out.opaque = out.opaque.flatMap((o) => {
      if (!/<(?:[\w.-]+:)?controls\b/.test(o.xml)) return [o]
      const root = parseEl(o.xml)
      let left = 0
      walk(root, (e) => {
        if (local(e.name) !== 'controls') return
        e.kids = elementsOf(e).filter((k) => {
          let n = 0, rel: string | undefined
          walk(k, (c) => { if (local(c.name) === 'control') { n = Number(c.attrs.shapeId); rel = idAttr(c) } })
          if (!mine.has(n)) return true
          if (rel) rels.add(rel)
          return false
        })
        left += e.kids.length
      })
      return left ? [{ tag: o.tag, xml: serialize(root) }] : []
    })
    return rels
  }

  private legacyDrawing(sheet: Sheet, rels: PreservedRel[], legacyId: string | undefined, out: PreservedSheet): void {
    const vmlRel = rels.find((r) => r.id === legacyId)
    const xml = vmlRel?.part ? this.texts.get(vmlRel.part) : undefined
    if (xml) {
      const shapes: string[] = []
      const root = /<xml\b[^>]*>/.exec(xml)
      let own = false
      for (let i = root ? root.index + root[0].length : -1; i >= 0; ) {
        const lt = xml.indexOf('<', i)
        if (lt < 0 || xml.charCodeAt(lt + 1) === 47) break
        let end: number
        if (xml.startsWith('<!--', lt)) { i = xml.indexOf('-->', lt) + 3; if (i < 3) break; continue }
        try { end = elementEnd(xml, lt) } catch { break }
        const s = xml.slice(lt, end)
        i = end
        if (s.startsWith('<o:shapelayout')) continue
        if (/ObjectType\s*=\s*["']Note["']/.test(s)) continue
        shapes.push(s)
        if (!s.startsWith('<v:shapetype')) own = true
      }
      if (own) out.vml = { root: root![0], shapes, idmaps: (/<o:idmap\b[^>]*\bdata="([^"]*)"/.exec(xml)?.[1] ?? '').split(',').map(Number).filter((n) => n > 0), rels: this.keepRels(this.rels(vmlRel!.part!)) }
    }
    const part = rels.find((r) => relKind(r.type) === 'comments')?.part
    const comments = part && this.texts.get(part)
    if (!comments || !sheet.comments.size) return
    // Comments are in the model with all they have; of notes, what another program says about the box.
    const byCell = new Map((xml ? noteShapes(xml) : []).map((s) => [cellKey(s.row, s.col), s.xml]))
    for (const list of sliceKids(unprefixMain(comments)).kids.filter((k) => k.tag === 'commentList')) for (const c of sliceKids(list.xml).kids) {
      const el = parseEl(c.xml), cell = parseAddress(attr(el, 'ref') ?? '')
      const note = cell && sheet.comments.get(cellKey(cell.row, cell.col))
      if (!cell || !note || isThread(note)) continue
      const shape = byCell.get(cellKey(cell.row, cell.col))
      const styled = /<rPr\b/.test(c.xml) && !note.rich && !hasNoteFont(c.xml)
      if (!styled && (!shape || shape.includes(OWN_NOTE))) continue
      out.notes.push({ row: cell.row, col: cell.col, text: note.text, author: note.author, rich: JSON.stringify(note.rich), look: noteLookKey(note), xml: serialize(kid(el, 'text') ?? el), shape })
    }
  }

  // ---- workbook ---------------------------------------------------------------------------------

  private chartSheets = new Map<string, NonNullable<PreservedForeignSheet['model']>>()
  /** A chart sheet that became one of the model. Called in tab order, after the worksheets. */
  chartSheet(sheet: Sheet, index: number, native: NativeChart): void {
    this.out.order.splice(index, 0, { id: sheet.id, name: sheet.name })
    this.chartSheets.set(sheet.name, { id: sheet.id, part: native.part, was: chartKey(sheet.props.charts[0]), props: JSON.stringify({ tabColor: sheet.props.tabColor, print: sheet.props.print }) })
  }

  /** After every sheet: workbook-level content. Sets wb.preserved when there is anything to keep. */
  finish(wb: Workbook): void {
    const { out, workbook } = this, book = out.book
    const wbRels = this.rels('xl/workbook.xml')
    const byName = new Map(wb.sheets.map((s) => [s.name.toLowerCase(), s.id]))
    const element = (tag: string) => workbook.kids.find((k) => k.tag === tag)?.xml
    const list = elementsOf(element('sheets') ? parseEl(element('sheets')!) : undefined)
    let last: string | undefined
    const tabIds = list.map((s) => {
      const name = attr(s, 'name') ?? '', rel = wbRels.find((r) => r.id === idAttr(s)), id = byName.get(name.toLowerCase())
      const model = this.chartSheets.get(name)
      if (id && (model || !rel || relKind(rel.type) === 'worksheet')) { book.sheetIds[id] = attr(s, 'sheetId') ?? ''; last = id }
      if (id && !model && (!rel || relKind(rel.type) === 'worksheet')) return id
      if (rel && relKind(rel.type) !== 'worksheet' && this.keep(rel.part)) {
        const f: PreservedForeignSheet = { name, state: attr(s, 'state'), sheetId: attr(s, 'sheetId') ?? '', rel, after: last, ...(model ? { model } : {}) }
        book.foreign.push(f)
        this.significant = true
        if (/macrosheet$/i.test(rel.type)) out.macros = true
      }
      return model?.id
    })
    for (const k of workbook.kids) {
      if (CLAIMED.workbookElements.has(k.tag)) continue
      const el = parseEl(k.xml)
      if (k.tag === 'calcPr') { // the model has the rest of it
        for (const a of Object.keys(el.attrs)) if (a !== 'refMode' && a !== 'fullPrecision') delete el.attrs[a]
        if (!Object.keys(el.attrs).length) continue
      }
      if (k.tag === 'workbookPr') { delete el.attrs.date1904; delete el.attrs.defaultThemeVersion }
      book.elements.push({ tag: k.tag, xml: serialize(el) })
      if (!['workbookPr', 'bookViews', 'extLst'].includes(k.tag) || adds(el, undefined)) this.significant = true
    }
    const [shown, ...others] = elementsOf(element('bookViews') ? parseEl(element('bookViews')!) : undefined).map((v) => tabIds[Number(attr(v, 'activeTab') ?? 0)])
    book.activeSheet = shown ?? tabIds[0]
    if (others.length) { book.windowSheets = others; this.significant = true }
    if (wb.props.customViews) book.customViews = Object.fromEntries(wb.props.customViews.map((v) => [v.id, { name: v.name, sheets: Object.fromEntries(Object.keys(v.sheets).map((id) => [id, customViewKey(v, id)])) }]))
    for (const n of elementsOf(element('definedNames') ? parseEl(element('definedNames')!) : undefined)) {
      const { name = '', localSheetId, comment: _comment, hidden: _hidden, ...rest } = n.attrs
      const scope = localSheetId === undefined ? undefined : tabIds[Number(localSheetId)]
      if (localSheetId !== undefined && !scope) continue
      const formula = unescapeXml(n.kids.filter((k): k is string => typeof k === 'string').join(''))
      if (name.startsWith('_xlnm.')) {
        // Print names are in the model and the filter's name is implied by <autoFilter>.
        if (!/^_xlnm\.(Print_Area|Print_Titles|_FilterDatabase)$/i.test(name)) { book.builtinNames.push({ name, scope, formula, attrs: rest }); this.significant = true }
      } else if (/^_xlchart\./i.test(name)) (book.chartNames ??= {})[name] = formula
      else if (Object.keys(rest).length) {
        book.nameAttrs[`${scope ?? ''}|${unescapeXml(name).toLowerCase()}`] = rest
        this.significant = true
      }
    }
    for (const r of wbRels) {
      const kind = relKind(r.type)
      if (kind === 'revisionHeaders') this.lose({ kind: 'revisions', message: 'The change history of this shared workbook' })
      // Pictures in cells are in the model (richValuesXml.ts). With other rich values among them all are kept.
      if (kind === 'rdRichValueStructure' && [...(this.texts.get(r.part ?? '') ?? '').matchAll(/<(?:[\w.-]+:)?s\s[^>]*?\bt="([^"]*)"/g)].some((m) => !READ_VALUES.has(m[1])) && ['sheetMetadata', 'rdRichValue'].every((k) => wbRels.some((x) => relKind(x.type) === k && x.part && this.entries.has(x.part)))) out.rich = { rels: this.keepRels(wbRels.filter((x) => RICH.test(relKind(x.type)) || relKind(x.type) === 'sheetMetadata')), known: new Map(), fields: new Map() }
    }
    // People other than the authors of comments (those who are mentioned), and accounts.
    const persons = personsIn(this.texts.get(wbRels.find((r) => relKind(r.type) === 'person')?.part ?? '') ?? '')
    if (persons.length) {
      const authors = new Set(wb.sheets.flatMap((s) => [...s.comments.values()].flatMap((c) => (c.id ? postsOf(c).map((p) => p.person) : []))))
      if (persons.some((p) => !authors.has(p.id) || !isPlainPerson(p))) { out.persons = persons; this.significant = true }
    }
    // A feature property bag with nothing but checkboxes in it is written afresh.
    const bag = (kind: string) => kind === 'FeaturePropertyBag' && this.styles.bag?.plain
    book.rels = this.keepRels(wbRels.filter((r) => !bag(relKind(r.type)) && !CLAIMED.workbook.has(relKind(r.type)) && !RICH.test(relKind(r.type)) && !book.foreign.some((f) => f.rel.id === r.id)))
    if (book.rels.some((r) => relKind(r.type) === 'vbaProject')) out.macros = true
    const rootRels = this.rels('')
    if (rootRels.some((r) => relKind(r.type) === 'origin')) this.lose({ kind: 'signature', message: 'The digital signature (it is only valid for the unchanged file)' })
    out.rootRels = this.keepRels(rootRels.filter((r) => !CLAIMED.root.has(relKind(r.type)) && relKind(r.type) !== 'thumbnail'))
    const theme = this.texts.get('xl/theme/theme1.xml')
    if (theme && !isPlainTheme(theme) && this.keep('xl/theme/theme1.xml')) { out.theme = 'xl/theme/theme1.xml'; this.significant = true }
    out.core = kidsOfProps(this.texts.get('docProps/core.xml'), (t) => !['title', 'creator', 'modified', 'lastModifiedBy'].includes(t))
    out.app = kidsOfProps(this.texts.get('docProps/app.xml'), (t) => ['Company', 'Manager', 'HyperlinkBase'].includes(t))
    if (out.app.length || out.core.some((x) => !/^<dcterms:created\b/.test(x))) this.significant = true
    out.styles = this.styles.preserved(wb.props.defaultFont)
    if (out.styles && (out.styles.tableStyles || out.styles.colors || (out.styles.ext && elementsOf(parseEl(out.styles.ext)).some((x) => elementsOf(x).some((k) => elementsOf(k).length))))) this.significant = true
    if (out.lost.length) this.significant = true
    if (!this.significant) return
    wb.preserved = out
    wb.structuralLog = []
  }

  /** The file has content of a kind this layer cannot read at all. */
  static unreadable(wb: Workbook, error: unknown): void {
    const message = error instanceof Error && error.message === STRICT
      ? 'Everything Mythra Ledger has no feature for: the file is in the “Strict Open XML” format, which it can only read'
      : 'Everything Mythra Ledger has no feature for: that part of the file is damaged'
    wb.preserved = { ...emptyPackage(wb), lost: [{ kind: 'unreadable', message }] }
    wb.structuralLog = []
  }
}

const STRICT = 'strict'
/** Part names are case-insensitive, and percent-encoded in some archives but not in others. */
const norm = (n: string): string => { try { return decodeURIComponent(n).toLowerCase() } catch { return n.toLowerCase() } }
/** Relationships of the workbook to parts about rich values. */
const RICH = /^rd[A-Z]|^rich(Data|ValueRel|Styles)/i
const MODEL_RULES = new Set(['cellIs', 'expression', 'beginsWith', 'endsWith', 'notContainsText', 'containsText', 'top10', 'aboveAverage', 'duplicateValues', 'uniqueValues', 'containsBlanks', 'notContainsBlanks', 'colorScale', 'dataBar', 'iconSet'])
const RULE_TRIVIA = new Set(['dxfId', 'priority', 'uid'])
const PICTURE_TRIVIA = new Set(['id', 'name', 'x', 'y', 'cx', 'cy', 'embed', 'cstate', 'descr', 'uid'])
const plainName = <T extends ObjectProps>(o: T): T => { if (o.name === undefined || !/^(Picture|Chart) \d+$/.test(o.name)) return o; const { name: _n, ...rest } = o; return rest as T }
/** Picture formats the grid shows and our writer puts into the file. */
export const SHOWN_IMAGE = /^data:image\/(png|jpeg|jpg|gif|bmp);base64,/

/** xmlns declarations and mc:Ignorable of a root element: what its children need to be understood. */
function prefixed(root: El): Record<string, string> {
  return Object.fromEntries(Object.entries(root.attrs).filter(([k]) => k.startsWith('xmlns:') || k === 'mc:Ignorable'))
}
/** The relationship id attribute (r:id) of an element. */
export const idAttr = (el: El): string | undefined => Object.entries(el.attrs).find(([k]) => k.includes(':') && local(k) === 'id')?.[1]
const textOfKid = (el: El | undefined, tag: string) => kid(el, tag)?.kids.join('') ?? ''

function sameRanges(cf: ConditionalFormat, sqref: string): boolean {
  const refs = sqref.split(/\s+/).map(parseRange)
  return refs.length === cf.ranges.length && refs.every((r, i) => JSON.stringify(r) === JSON.stringify(cf.ranges[i]))
}
/** A differential format with parts the model lacks. */
const richDxf = (xml: string | undefined): boolean => !!xml && /<(gradientFill|extLst|condense|extend|outline|shadow|charset)\b/.test(xml)

const kidsOfProps = (xml: string | undefined, want: (tag: string) => boolean): string[] =>
  xml ? sliceKids(xml).kids.filter((k) => want(k.tag) && !/^<[^>]*(?:\/>|><\/[^>]*>)$/.test(k.xml)).map((k) => k.xml) : []

/**
 * What "the user has not changed this chart" compares: the definition without place and identity.
 * The text also is what `was` keeps, so everything the part itself says is in it.
 */
export function chartKey(def: ObjectProps & { id: string; anchor: unknown; pivot?: { id: string } }): string {
  const { id: _id, anchor: _anchor, z: _z, name: _name, alt: _alt, altTitle: _title, hidden: _hidden, locked: _locked, noPrint: _print, link: _link, macro: _macro, group: _group, inGroup: _box, ...rest } = def
  // PivotTables get their id after the charts were read.
  return JSON.stringify(rest.pivot ? { ...rest, pivot: { ...rest.pivot, id: '' } } : rest)
}
