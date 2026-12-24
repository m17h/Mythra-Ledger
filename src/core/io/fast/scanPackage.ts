/**
 * Fast xlsx scan: central directory -> workbook/rels -> styles + shared strings -> every worksheet
 * streamed through native inflate into SheetScanner. Runs in a Web Worker (renderer) or inline
 * (tests / no Worker); results are messages so both paths share one consumer.
 */
import { inflateChunks, inflateText, readCentralDirectory, relsPathOf, resolveTarget, type ZipEntry } from './zipReader'
import { findTag, parseSharedStrings, tagAttributes } from './xmlText'
import { richSharedStrings } from '../preserve/richSst'
import type { FileTable } from '../../model/dataTable'
import { dynamicByDefault, fileFormulas } from '../fileFormulas'
import { SheetScanner, type RowAttrs, type ScanCounters, type Slab } from './sheetScanner'

export interface SheetEntry {
  name: string
  state?: string
  rId: string
  /** Worksheet part; undefined for chart, dialog and macro sheets (preserve/ keeps those). */
  path?: string
}

export interface PackageMessage {
  type: 'package'
  workbookXml: string
  workbookRels: string
  sheets: SheetEntry[]
  activeTab: number
  date1904: boolean
  stylesXml: string
  /** The feature property bag that cell formats refer to. */
  bagXml?: string
  themeXml: string
  sst: string[]
  /** Shared strings with formatting inside the text: index -> content of <si>. */
  sstRich?: Map<number, string>
}
export interface SlabMessage { type: 'slab'; slab: Slab }
export interface SheetEndMessage {
  type: 'sheetEnd'
  sheet: number
  head: string
  tail: string
  rowAttrs: RowAttrs
  rowSignature: string
  dynamic: { address: string; ref?: string }[]
  rich: { address: string; vm: number }[]
  tables: FileTable[]
  /** Shared-formula masters (engine group hints). */
  shared: { row: number; col: number; ref: string; formula: string }[]
  counters: ScanCounters
}
export interface DoneMessage { type: 'done'; ms: number }
export interface ErrorMessage { type: 'error'; message: string; code?: 'zip' }
export type ScanMessage = PackageMessage | SlabMessage | SheetEndMessage | DoneMessage | ErrorMessage

export type Emit = (msg: ScanMessage, transfer?: ArrayBuffer[]) => void

/** All `<tag …>` start tags in xml with their attributes (small parts only). */
export function startTags(xml: string, local: string): Record<string, string>[] {
  const out: Record<string, string>[] = []
  for (let i = findTag(xml, local); i >= 0; ) {
    const gt = xml.indexOf('>', i)
    if (gt < 0) break
    out.push(tagAttributes(xml.slice(i + 1, xml.charCodeAt(gt - 1) === 47 ? gt - 1 : gt)))
    i = findTag(xml, local, gt + 1)
  }
  return out
}

export function relationships(relsXml: string): Map<string, { target: string; type: string; external: boolean }> {
  return new Map(startTags(relsXml, 'Relationship').map(r => [r.Id, { target: r.Target ?? '', type: r.Type ?? '', external: r.TargetMode === 'External' }]))
}

const slabTransfer = (s: Slab): ArrayBuffer[] => [s.rows, s.cols, s.kind, s.num, s.xf, s.str, s.fml, s.aux, s.flags].map(a => a.buffer as ArrayBuffer)

export async function scanPackage(bytes: Uint8Array, emit: Emit, signal?: { aborted: boolean }): Promise<void> {
  const t0 = performance.now()
  const entries = readCentralDirectory(bytes)
  const checked = new Set<string>()
  const entry = (name: string): ZipEntry | undefined => entries.get(name)
  // ExcelJS (used for the non-cell parts) only reads xl/workbook.xml, so do the same.
  const workbookPath = 'xl/workbook.xml'
  const [workbookXml, workbookRels] = await Promise.all([inflateText(bytes, entry(workbookPath)), inflateText(bytes, entry(relsPathOf(workbookPath)))])
  if (!workbookXml) throw new Error('Not an Excel workbook (xl/workbook.xml is missing)')
  const rels = relationships(workbookRels)
  const sheets: SheetEntry[] = startTags(workbookXml, 'sheet').map(s => {
    const rel = rels.get(s['r:id'])
    return { name: s.name, state: s.state, rId: s['r:id'], path: rel && !/\/(?:chartsheet|dialogsheet|\w*[mM]acrosheet)$/.test(rel.type) ? resolveTarget(workbookPath, rel.target) : undefined }
  })
  const view = startTags(workbookXml, 'workbookView')[0]
  const pr = startTags(workbookXml, 'workbookPr')[0]
  const relOfType = (suffix: string) => [...rels.values()].find(r => r.type.endsWith(suffix))
  const stylesRel = relOfType('/styles'), themeRel = relOfType('/theme'), sstRel = relOfType('/sharedStrings'), bagRel = relOfType('/FeaturePropertyBag')
  const stylesPath = stylesRel ? resolveTarget(workbookPath, stylesRel.target) : 'xl/styles.xml'
  const themePath = themeRel ? resolveTarget(workbookPath, themeRel.target) : 'xl/theme/theme1.xml'
  const sstPath = sstRel ? resolveTarget(workbookPath, sstRel.target) : 'xl/sharedStrings.xml'
  const [stylesXml, themeXml, sstXml, bagXml] = await Promise.all([inflateText(bytes, entry(stylesPath)), inflateText(bytes, entry(themePath)), inflateText(bytes, entry(sstPath)), bagRel ? inflateText(bytes, entry(resolveTarget(workbookPath, bagRel.target))) : ''])
  for (const path of [workbookPath, relsPathOf(workbookPath), stylesPath, themePath, sstPath]) checked.add(path)
  const sst = parseSharedStrings(sstXml)
  const requested = Math.max(0, Math.min(sheets.length - 1, Number(view?.activeTab ?? 0) || 0))
  const visible = (i: number) => !!sheets[i]?.path && (!sheets[i].state || sheets[i].state === 'visible')
  const activeTab = visible(requested) ? requested : Math.max(0, sheets.findIndex((_, i) => visible(i)))
  const sstRich = richSharedStrings(sstXml)
  emit({ type: 'package', workbookXml, workbookRels, sheets, activeTab, date1904: pr?.date1904 === '1' || pr?.date1904 === 'true', stylesXml, ...(bagXml ? { bagXml } : {}), themeXml, sst, ...(sstRich.size ? { sstRich } : {}) })
  let asTheyAre = false
  for (const s of sheets) if (s.state === 'veryHidden' && s.path && !asTheyAre) asTheyAre = dynamicByDefault(await inflateText(bytes, entry(s.path)))
  const formulas = fileFormulas(workbookXml, asTheyAre)
  // Active sheet first (first screen), then the rest in workbook order.
  const order = sheets.map((_, i) => i)
  if (activeTab > 0) { order.splice(activeTab, 1); order.unshift(activeTab) }
  for (const index of order) {
    if (signal?.aborted) return
    const s = sheets[index]
    if (!s.path && s.rId && rels.has(s.rId)) continue
    const e = s.path ? entry(s.path) : undefined
    const scanner = new SheetScanner({ sheet: index, formula: formulas.read(index), onSlab: slab => emit({ type: 'slab', slab }, slabTransfer(slab)) })
    if (e) {
      checked.add(e.name)
      const dec = new TextDecoder()
      let pending = ''
      for await (const chunk of inflateChunks(bytes, e, signal)) {
        pending += dec.decode(chunk, { stream: true })
        if (pending.length >= 1 << 20) { scanner.push(pending); pending = '' }
      }
      pending += dec.decode()
      if (pending) scanner.push(pending)
    }
    if (signal?.aborted) return
    const end = scanner.end()
    emit({ type: 'sheetEnd', sheet: index, head: end.head, tail: end.tail, rowAttrs: end.rowAttrs, rowSignature: end.rowSignature, dynamic: scanner.dynamic, rich: scanner.rich, shared: scanner.sharedMasters, tables: scanner.tables, counters: scanner.counters }, [end.rowAttrs.rows, end.rowAttrs.xf, end.rowAttrs.ht, end.rowAttrs.flags, end.rowAttrs.outline].map(a => a.buffer as ArrayBuffer))
  }
  // Validate even parts not otherwise needed by the scanner (drawings, images, comments, etc.).
  // Stream and discard them: never inflate an entire package into a second object graph.
  for (const e of entries.values()) if (!checked.has(e.name)) {
    for await (const _ of inflateChunks(bytes, e, signal)) { if (signal?.aborted) return }
  }
  emit({ type: 'done', ms: performance.now() - t0 })
}

