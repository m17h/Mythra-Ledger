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
import { decodeXString } from '../strings'
import { sameButColors } from '../chartTheme'
import { THEME1_XML } from '../save/theme1'
import { cfBlockXml, mergedElements, pictureAnchor } from '../save/leanPackage'
import { tableXml } from '../tableXml'
import { isGeneratedChart, type NativeChart } from '../chartsXml'
import { CLAIMED, MERGED_SHEET_ELEMENTS, relKind } from './claims'
import type { StyleSource } from './styles'
import type { PreservedAnchor, PreservedForeignSheet, PreservedLoss, PreservedPackage, PreservedRel, PreservedSheet, RichVariant } from './types'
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

  private constructor(private bytes: Uint8Array, private workbook: Slices, readonly styles: StyleSource, rich: Map<string, RichVariant[]>, sheets: { name: string; path?: string }[]) {
    this.entries = readCentralDirectory(bytes)
    this.sheetPaths = new Map(sheets.filter((s) => s.path).map((s) => [s.name, s.path!]))
    this.out = {
      parts: new Map(), rootRels: [], order: [], sheets: new Map(), rich, core: [], app: [], macros: false, lost: [],
      book: { root: prefixed(workbook.open), rels: [], elements: [], sheetIds: {}, foreign: [], nameAttrs: {}, builtinNames: [] }
    }
  }

  /** Read everything needed up front, so that the calls below are synchronous. */
  static async open(bytes: Uint8Array, source: { workbook: string; sheets: { name: string; path?: string }[] }, styles: StyleSource, rich: Map<string, RichVariant[]>): Promise<Capture> {
    if (source.workbook.includes('purl.oclc.org/ooxml')) throw new Error(STRICT)
    const c = new Capture(bytes, sliceKids(unprefixMain(source.workbook)), styles, rich, source.sheets)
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
  sheet(sheet: Sheet, src: SheetSource): void {
    this.out.order.push({ id: sheet.id, name: sheet.name })
    const path = this.sheetPaths.get(sheet.name)
    if (!path) return
    const cut = src.xml.replace(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*<\/sheetData>/, '')
    const ws = sliceKids(cut)
    const rels = this.rels(path)
    const out: PreservedSheet = { root: prefixed(ws.open), rels: [], merge: [], opaque: [], ext: [], cf: [], tables: [], notes: [] }
    let significant = false
    const generated = mergedElements(sheet)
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
    out.rels = this.keepRels(rels.filter((r) => !CLAIMED.sheet.has(relKind(r.type)) && r.id !== legacyId))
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
      const was = tableXml(t, Number(attr(raw, 'id')) || 1, () => 0)
      if (adds(raw, parseEl(was), new Set(['uid', 'name', 'displayName'])) || this.rels(r.part).length) significant = true
      out.tables.push({ id: t.id, xml: serialize(raw), was, rels: this.keepRels(this.rels(r.part)) })
    }
    return significant
  }

  private drawing(sheet: Sheet, rels: PreservedRel[], out: PreservedSheet, src: SheetSource): void {
    const part = rels.find((r) => relKind(r.type) === 'drawing')?.part
    const xml = part && this.texts.get(part)
    const p = sheet.props
    // Pictures the grid cannot show (EMF, WMF, TIFF …) stay in the file instead of the model.
    const images = p.images.filter((im) => SHOWN_IMAGE.test(im.src))
    if (images.length !== p.images.length) p.images = images
    if (!xml) return
    const root = sliceKids(xml)
    const drels = this.rels(part)
    const anchors: PreservedAnchor[] = []
    let significant = false
    const free = [...images]
    let at = -1
    for (const k of root.kids) {
      at++
      const z = at
      let el: El
      try { el = parseEl(k.xml) } catch { continue }
      const pic = kid(el, 'pic')
      const text = serialize(el)
      const blip = pic && kid(kid(pic, 'blipFill'), 'blip')
      const embed = blip && Object.entries(blip.attrs).find(([a]) => local(a) === 'embed')?.[1]
      if (pic && embed) {
        const from = kid(el, 'from'), n = (t: string) => Number(textOfKid(from, t)) || 0
        const i = free.findIndex((im) => im.anchor.from.row === n('row') && im.anchor.from.col === n('col') && Math.abs((im.anchor.from.dx ?? 0) * 9525 - n('colOff')) < 9525 && Math.abs((im.anchor.from.dy ?? 0) * 9525 - n('rowOff')) < 9525)
        if (i >= 0) {
          const im = free.splice(i, 1)[0]
          const alt = attr(kid(kid(pic, 'nvPicPr'), 'cNvPr'), 'descr')
          if (alt && im.alt === undefined) im.alt = alt
          anchors.push({ kind: 'image', z, xml: text, id: im.id, embed, was: JSON.stringify([im.anchor, im.alt ?? null]) })
          if (adds(el, parseEl(pictureAnchor({ ...im, name: undefined }, 1, embed)), PICTURE_TRIVIA)) significant = true
          continue
        }
      }
      const chart = src.charts.find((c) => c.native.at === at)
      if (chart) {
        const partXml = this.texts.get(chart.native.part) ?? ''
        const def = p.charts.find((c) => c.id === chart.id)
        if (def && !isGeneratedChart(partXml)) {
          anchors.push({ kind: 'chart', z, xml: text, id: chart.id, rel: chart.native.rel, was: chartKey(def), anchor: JSON.stringify(def.anchor) })
          significant = true
        } else anchors.push({ kind: 'chart', z, xml: '', id: chart.id, rel: '', was: '', anchor: '' })
        continue
      }
      anchors.push({ kind: 'opaque', z, xml: text, label: describe(el) })
      significant = true
    }
    // Pictures inside groups and alternates belong to an object that is kept whole.
    if (free.length) p.images = p.images.filter((im) => !free.includes(im))
    if (!significant) return
    // File order is back to front for everything; give the model's objects their place in it.
    const zOf = new Map(anchors.flatMap((a) => (a.kind === 'opaque' ? [] : [[a.id, a.z] as const])))
    p.images = p.images.map((im) => ({ ...im, z: zOf.get(im.id) ?? im.z }))
    p.charts = p.charts.map((c) => ({ ...c, z: zOf.get(c.id) ?? c.z }))
    const bitmaps = new Set(anchors.flatMap((a) => (a.kind === 'image' ? [a.embed] : [])))
    // The bitmaps of pictures live in the model; do not hold them twice.
    const others = drels.filter((r) => !bitmaps.has(r.id) || anchors.some((a) => a.kind === 'opaque' && a.xml.includes(`"${r.id}"`)))
    out.drawing = { root: { ...(root.open.attrs.xmlns ? { xmlns: root.open.attrs.xmlns } : {}), ...prefixed(root.open) }, anchors, rels: this.keepRels(others.filter((r) => !generatedOnly(r, anchors, src))) }
  }

  private legacyDrawing(sheet: Sheet, rels: PreservedRel[], legacyId: string | undefined, out: PreservedSheet): void {
    const vmlRel = rels.find((r) => r.id === legacyId)
    const noteShapes = new Map<number, string>()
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
        if (/ObjectType\s*=\s*["']Note["']/.test(s)) {
          const row = Number(/<x:Row>\s*(\d+)/.exec(s)?.[1]), col = Number(/<x:Column>\s*(\d+)/.exec(s)?.[1])
          if (Number.isInteger(row) && Number.isInteger(col)) noteShapes.set(cellKey(row, col), s)
          continue
        }
        shapes.push(s)
        if (!s.startsWith('<v:shapetype')) own = true
      }
      if (own) out.vml = { root: root![0], shapes, idmaps: (/<o:idmap\b[^>]*\bdata="([^"]*)"/.exec(xml)?.[1] ?? '').split(',').map(Number).filter((n) => n > 0), rels: this.keepRels(this.rels(vmlRel!.part!)) }
    }
    const part = rels.find((r) => relKind(r.type) === 'comments')?.part
    const comments = part && this.texts.get(part)
    if (!comments || !sheet.comments.size) return
    const root = sliceKids(unprefixMain(comments))
    const authors = (root.kids.filter((k) => k.tag === 'authors').flatMap((k) => sliceKids(k.xml).kids)).map((a) => decodeXString(unescapeXml(a.xml.replace(/<[^>]*>/g, ''))))
    for (const list of root.kids.filter((k) => k.tag === 'commentList')) for (const c of sliceKids(list.xml).kids) {
      const el = parseEl(c.xml), cell = parseAddress(attr(el, 'ref') ?? '')
      const note = cell && sheet.comments.get(cellKey(cell.row, cell.col))
      if (!cell || !note) continue
      const author = authors[Number(el.attrs.authorId)], thread = /^tc=(\{[^}]+\})/.exec(author ?? '')?.[1]
      const shape = noteShapes.get(cellKey(cell.row, cell.col))
      // Notes as our own writer makes them need no copy.
      const styled = /<rPr\b/.test(c.xml) || (elementsOf(kid(el, 'text')).length > 1)
      if (!thread && !styled && (!shape || shape.includes('width:97.8pt;height:59.1pt'))) continue
      out.notes.push({ row: cell.row, col: cell.col, text: note.text, author: note.author, xml: serialize(el), shape, thread })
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
    const view = element('bookViews') && kid(parseEl(element('bookViews')!), 'workbookView')
    book.activeSheet = tabIds[Number(view ? attr(view, 'activeTab') ?? 0 : 0)]
    for (const n of elementsOf(element('definedNames') ? parseEl(element('definedNames')!) : undefined)) {
      const { name = '', localSheetId, comment: _comment, ...rest } = n.attrs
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
      if (/^rd[A-Z]/.test(kind) || kind === 'richData') this.lose(DATA_TYPES)
    }
    if (/<(?:[\w.-]+:)?valueMetadata\b/.test(this.texts.get('xl/metadata.xml') ?? '')) this.lose(DATA_TYPES)
    book.rels = this.keepRels(wbRels.filter((r) => !CLAIMED.workbook.has(relKind(r.type)) && !/^rd[A-Z]|^richData/.test(relKind(r.type)) && !book.foreign.some((f) => f.rel.id === r.id)))
    if (book.rels.some((r) => relKind(r.type) === 'vbaProject')) out.macros = true
    const rootRels = this.rels('')
    if (rootRels.some((r) => relKind(r.type) === 'origin')) this.lose({ kind: 'signature', message: 'The digital signature (it is only valid for the unchanged file)' })
    out.rootRels = this.keepRels(rootRels.filter((r) => !CLAIMED.root.has(relKind(r.type)) && relKind(r.type) !== 'thumbnail'))
    const theme = this.texts.get('xl/theme/theme1.xml')
    if (theme && !sameButColors(theme, THEME1_XML) && this.keep('xl/theme/theme1.xml')) { out.theme = 'xl/theme/theme1.xml'; this.significant = true }
    out.core = kidsOfProps(this.texts.get('docProps/core.xml'), (t) => !['title', 'creator', 'modified', 'lastModifiedBy'].includes(t))
    out.app = kidsOfProps(this.texts.get('docProps/app.xml'), (t) => ['Company', 'Manager', 'HyperlinkBase'].includes(t))
    if (out.app.length || out.core.some((x) => !/^<dcterms:created\b/.test(x))) this.significant = true
    out.styles = this.styles.preserved(wb.props.defaultFont)
    if (out.styles && (out.styles.styleXfs.length > 1 || out.styles.tableStyles || out.styles.colors || (out.styles.ext && elementsOf(parseEl(out.styles.ext)).some((x) => elementsOf(x).some((k) => elementsOf(k).length))))) this.significant = true
    if (out.rich.size || out.lost.length) this.significant = true
    if (!this.significant) return
    wb.preserved = out
    wb.structuralLog = []
  }

  /** The file has content of a kind this layer cannot read at all. */
  static unreadable(wb: Workbook, rich: Map<string, RichVariant[]>, error: unknown): void {
    const message = error instanceof Error && error.message === STRICT
      ? 'Everything Mythra Ledger has no feature for: the file is in the “Strict Open XML” format, which it can only read'
      : 'Everything Mythra Ledger has no feature for: that part of the file is damaged'
    wb.preserved = {
      parts: new Map(), rootRels: [], order: wb.sheets.map((s) => ({ id: s.id, name: s.name })), sheets: new Map(), rich, core: [], app: [], macros: false,
      lost: [{ kind: 'unreadable', message }], book: { root: {}, rels: [], elements: [], sheetIds: {}, foreign: [], nameAttrs: {}, builtinNames: [] }
    }
    wb.structuralLog = []
  }
}

const STRICT = 'strict'
/** Part names are case-insensitive, and percent-encoded in some archives but not in others. */
const norm = (n: string): string => { try { return decodeURIComponent(n).toLowerCase() } catch { return n.toLowerCase() } }
const DATA_TYPES: PreservedLoss = { kind: 'data-types', message: 'Linked data types and pictures placed inside cells (their cells keep the shown value)' }
const MODEL_RULES = new Set(['cellIs', 'expression', 'beginsWith', 'endsWith', 'notContainsText', 'containsText', 'top10', 'aboveAverage', 'duplicateValues', 'uniqueValues', 'containsBlanks', 'notContainsBlanks', 'colorScale', 'dataBar', 'iconSet'])
const RULE_TRIVIA = new Set(['dxfId', 'priority', 'uid'])
const PICTURE_TRIVIA = new Set(['id', 'name', 'x', 'y', 'cx', 'cy', 'embed', 'cstate', 'descr', 'uid'])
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
/** A differential format with theme colours or parts the model lacks. */
const richDxf = (xml: string | undefined): boolean => !!xml && (/\b(theme|tint)="/.test(xml) || /<(gradientFill|scheme|extLst)\b/.test(xml))

const kidsOfProps = (xml: string | undefined, want: (tag: string) => boolean): string[] =>
  xml ? sliceKids(xml).kids.filter((k) => want(k.tag) && !/^<[^>]*(?:\/>|><\/[^>]*>)$/.test(k.xml)).map((k) => k.xml) : []

/** Relationships of charts our own writer made: they are written afresh. */
function generatedOnly(r: PreservedRel, anchors: PreservedAnchor[], src: SheetSource): boolean {
  const c = src.charts.find((x) => x.native.rel === r.id)
  return !!c && anchors.some((a) => a.kind === 'chart' && a.id === c.id && !a.xml)
}

/**
 * What "the user has not changed this chart" compares: the definition without place and identity.
 * The text also is what `was` keeps, so everything the part itself says is in it.
 */
export function chartKey(def: { id: string; anchor: unknown; z?: number; alt?: string; altTitle?: string; pivot?: { id: string } }): string {
  const { id: _id, anchor: _anchor, z: _z, alt: _alt, altTitle: _title, ...rest } = def
  // PivotTables get their id after the charts were read.
  return JSON.stringify(rest.pivot ? { ...rest, pivot: { ...rest.pivot, id: '' } } : rest)
}


/** A drawing object in plain words. */
function describe(el: El): string {
  const names = new Set<string>()
  let uri = ''
  let textBox = false
  walk(el, (e) => {
    names.add(local(e.name))
    if (local(e.name) === 'graphicData') uri = attr(e, 'uri') ?? uri
    if (local(e.name) === 'cNvSpPr' && attr(e, 'txBox') === '1') textBox = true
  })
  if (uri.includes('timeslicer')) return 'timeline'
  if (uri.includes('slicer')) return 'slicer'
  if (uri.includes('chartex') || uri.endsWith('/chart')) return 'chart'
  if (uri.includes('diagram')) return 'SmartArt graphic'
  if (names.has('compatExt')) return 'form control'
  if (names.has('contentPart')) return 'ink drawing'
  if (names.has('grpSp')) return 'group of shapes'
  if (names.has('pic')) return 'picture'
  if (textBox) return 'text box'
  return 'shape'
}
