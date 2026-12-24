/**
 * Fast, progressive xlsx import.
 *
 * The cell data never goes through ExcelJS (which builds ~1 KB of objects per cell and needed
 * 6 GB / 48 s for a 200k × 20 sheet). Instead:
 *  1. `scanPackage` (Web Worker in the app, inline in tests) streams every worksheet through native
 *     inflate and an indexOf scanner, posting typed "slabs" of cells.
 *  2. Here, a tiny ExcelJS load of styles.xml alone maps cellXfs indexes to model styles, exactly
 *     as ExcelJS would have, and slabs become cells as they arrive — the first screen is visible
 *     after the first slab of the first sheet.
 *  3. When the scan ends, ExcelJS loads a skeleton of the package (every <sheetData> emptied) for
 *     the non-cell parts, which the classic importer's shared code applies (buildImportedWorkbook).
 *
 * Any failure rejects; callers fall back to the classic importer (importXlsx).
 */
import ExcelJS from 'exceljs/dist/exceljs.min.js'
import JSZip from 'jszip'
import { Workbook, newId } from '../model/workbook'
import { Sheet } from '../model/sheet'
import { MAX_COLS, parseRange, type RangeAddress } from '../model/address'
import { applyFileTables } from '../model/dataTable'
import { jsDateToSerial } from '../model/dates'
import type { Cell, CellStyle, CellValue, ErrorCode } from '../model/types'
import { hideTableFilters } from './tableXml'
import { addGroup, buildImportedWorkbook, cellarWritten, declareBuiltinNumFmts, fromExcelStyle, importContext, setImportTrust, styleBase, type SheetCellSource } from './xlsx'
import { escapeXml, forExcelJS, elements, openXml, unprefixMain } from './ooxml'
import { addLoadFormulaGroupHint } from '../engine'
import { F_ARRAY, F_CM, F_FORMULA, F_STR_RESULT, K_BOOL, K_DATE, K_ERR, K_NUM, K_SST, K_STR, type Slab } from './fast/sheetScanner'
import { relationships, scanPackage, startTags, type PackageMessage, type ScanMessage, type SheetEndMessage } from './fast/scanPackage'
import { relsPathOf, resolveTarget, ZipError } from './fast/zipReader'
import { findClose, findTag, runText } from './fast/xmlText'
import { decodeXString } from './strings'
import { materializeDefaultXf, materializeDefaultReferences } from './defaultXf'
import { removeMergeFollowers } from './fast/merges'
import { StyleSource } from './preserve/styles'
import { NO_BASE, richStyleId, type StyleBase } from './styleParts'
import { richInline } from './preserve/richSst'

type Xml = any

/** Starts a scan of `bytes`; messages arrive via `onMessage` (possibly from a Worker). */
export type ScanRunner = (bytes: Uint8Array, onMessage: (m: ScanMessage) => void) => { cancel(): void }

/** Inline runner (tests, or no Worker available). Yields between slabs so callers can render. */
export const inlineScan: ScanRunner = (bytes, onMessage) => {
  const signal = { aborted: false }
  void scanPackage(bytes, m => { if (!signal.aborted) onMessage(m) }, signal).catch(e => onMessage({ type: 'error', message: e instanceof Error ? e.message : String(e), ...(e instanceof ZipError ? { code: 'zip' as const } : {}) }))
  return { cancel: () => { signal.aborted = true } }
}

export interface FastImportOptions {
  scan?: ScanRunner
  /** Called once, with the workbook holding the first rows of the first visible sheet. */
  onFirstScreen?: (wb: Workbook) => void
  /** Called after each applied slab (cells loaded so far, estimated total). */
  onProgress?: (loaded: number, total: number) => void
  signal?: Pick<AbortSignal, 'aborted'> & Partial<Pick<AbortSignal, 'addEventListener' | 'removeEventListener'>>
  /** ms of main-thread work per task before yielding (between slabs). */
  budgetMs?: number
}

export class ImportCancelled extends Error { constructor() { super('Open cancelled') } }

/** ExcelJS's utils.isDateFmt (what made the classic importer treat a number as a date). */
export function isDateFormat(fmt: string | undefined): boolean {
  if (!fmt) return false
  const f = fmt.replace(/\[[^\]]*]/g, '').replace(/"[^"]*"/g, '')
  return /[ymdhMsb]+/.test(f)
}

const PROBE_SHEET = 'xl/worksheets/sheet1.xml'
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

export interface ProbedStyles {
  styleOf: Int32Array
  isDate: Uint8Array
  /** cellXfs entries whose style carries formatting the model has no field for (CellStyle.native). */
  native: Set<number>
}

/** Map cellXfs indexes to model style ids (+ date-format flags) through ExcelJS's own style reader. */
export async function probeStyles(wb: Workbook, pkg: Pick<PackageMessage, 'workbookXml' | 'workbookRels' | 'stylesXml' | 'themeXml'>, base: StyleBase, source = StyleSource.of(pkg.stylesXml)): Promise<ProbedStyles> {
  const xfs = elements(elements(pkg.stylesXml, 'cellXfs')[0]?.body ?? '', 'xf').length
  const styleOf = new Int32Array(Math.max(1, xfs))
  const isDate = new Uint8Array(Math.max(1, xfs))
  const native = new Set<number>()
  const normal = materializeDefaultXf(pkg.stylesXml)
  if (xfs <= 1 && normal.index === undefined) return { styleOf, isDate, native }
  const zip = new JSZip()
  const book = unprefixMain(pkg.workbookXml).replace(/<((?:[\w.-]+:)?)sheets\b[^>]*>[\s\S]*?<\/\1sheets>|<(?:[\w.-]+:)?sheets\b[^>]*\/>/, (_m, p: string = '') => `<${p}sheets><${p}sheet name="Probe" sheetId="1" r:id="rIdCellarProbe"/></${p}sheets>`).replace(/<((?:[\w.-]+:)?)definedNames\b[^>]*>[\s\S]*?<\/\1definedNames>/, '')
  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdCellarProbe" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rIdCellarStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdCellarTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>`
  let rows = ''
  for (let i = 1; i < xfs; i++) rows += `<row r="${i}"><c r="A${i}" s="${i}"/></row>`
  if (normal.index !== undefined) rows += `<row r="${xfs}"><c r="A${xfs}" s="${normal.index}"/></row>`
  zip.file('xl/workbook.xml', book.includes('r:id="rIdCellarProbe"') ? book : book.replace(/<\/((?:[\w.-]+:)?)workbook>/, '<sheets><sheet name="Probe" sheetId="1" r:id="rIdCellarProbe"/></sheets></$1workbook>'))
  zip.file('xl/_rels/workbook.xml.rels', rels)
  zip.file('xl/styles.xml', declareBuiltinNumFmts(unprefixMain(normal.styles)))
  if (pkg.themeXml) zip.file('xl/theme/theme1.xml', pkg.themeXml)
  zip.file(PROBE_SHEET, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${MAIN_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData>${rows}</sheetData></worksheet>`)
  const x: Xml = new ExcelJS.Workbook()
  await x.xlsx.load(await zip.generateAsync({ type: 'uint8array', compression: 'STORE' }))
  const ws = x.worksheets[0]
  if (!ws) throw new Error('Style probe failed')
  const read = new Map<object, CellStyle>()
  const styleAt = (i: number): Xml => ws.getCell(i === 0 ? xfs : i, 1).style
  const model = (i: number): CellStyle => {
    const style = styleAt(i)
    if (!style || typeof style !== 'object' || !Object.keys(style).length) return {}
    let s = read.get(style)
    if (!s) read.set(style, (s = fromExcelStyle(style, base)))
    return s
  }
  const natives = source.natives(model, base), extras = source.extras()
  for (let i = normal.index === undefined ? 1 : 0; i < xfs; i++) {
    if (natives[i] || extras[i]) native.add(i)
    styleOf[i] = wb.styles.intern(native.has(i) ? { ...model(i), ...extras[i], ...(natives[i] ? { native: natives[i] } : {}) } : model(i))
    if (isDateFormat(styleAt(i)?.numFmt)) isDate[i] = 1
  }
  return { styleOf, isDate, native }
}

/** Cell comments of a worksheet (Excel "notes"), from its comments part. */
export async function readComments(zip: JSZip, sheetPath: string): Promise<{ row: number; col: number; text: string; author?: string }[]> {
  const relsXml = await zip.file(relsPathOf(sheetPath))?.async('string')
  if (!relsXml) return []
  const rel = [...relationships(relsXml).values()].find(r => r.type.endsWith('/comments'))
  if (!rel) return []
  const xml = await zip.file(resolveTarget(sheetPath, rel.target))?.async('string')
  if (!xml) return []
  const authors = elements(elements(xml, 'authors')[0]?.body ?? '', 'author').map(a => decodeXString(runText(`<t>${a.body}</t>`)))
  const out: { row: number; col: number; text: string; author?: string }[] = []
  for (let i = findTag(xml, 'comment'), gt = 0; i >= 0; i = findTag(xml, 'comment', gt + 1)) {
    gt = xml.indexOf('>', i)
    if (gt < 0) break
    const attrs = startTags(xml.slice(i, gt + 1), 'comment')[0] ?? {}
    const close = xml.charCodeAt(gt - 1) === 47 ? gt : findClose(xml, 'comment', gt)
    const body = close > gt ? xml.slice(gt + 1, close) : ''
    const a = parseRange(attrs.ref ?? '')?.start
    if (a) out.push({ row: a.row, col: a.col, text: decodeXString(runText(body)), author: authors[Number(attrs.authorId)] || undefined })
  }
  return out
}

/** Hyperlink relationship targets of a worksheet (r:id -> URL). */
export async function linkTargets(zip: JSZip, sheetPath: string): Promise<Map<string, string>> {
  const relsXml = await zip.file(relsPathOf(sheetPath))?.async('string')
  const out = new Map<string, string>()
  if (!relsXml) return out
  for (const [id, r] of relationships(relsXml)) if (r.type.endsWith('/hyperlink')) out.set(id, r.target)
  return out
}

/** ISO 8601 (t="d") -> serial; times without a zone are local wall-clock, i.e. UTC here. */
function isoToSerial(s: string): number | null {
  const t = /[zZ]|[+-]\d\d:?\d\d$/.test(s) || !s.includes('T') ? s : s + 'Z'
  const d = new Date(/^\d\d:\d\d/.test(t) ? `1899-12-31T${t}` : t)
  return Number.isNaN(d.getTime()) ? null : jsDateToSerial(d)
}

/** Load a workbook with the fast path. Rejects on any error (callers fall back to importXlsx). */
export async function importXlsxFast(data: ArrayBuffer | Uint8Array, opts: FastImportOptions = {}): Promise<Workbook> {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data)
  const runner = opts.scan ?? inlineScan
  const wb = new Workbook({ empty: true })
  const META = 'Cellar metadata v1'

  let pkg: PackageMessage | null = null
  let styles: ProbedStyles | null = null
  let styleSource: StyleSource | undefined
  let base: StyleBase = NO_BASE
  const queue: ScanMessage[] = []
  const ends = new Map<number, SheetEndMessage>()
  /** Workbook sheet index -> Sheet (created on first data). */
  const sheets = new Map<number, Sheet>()
  const metaSheets = new Set<number>()
  let firstShown = false
  let loaded = 0
  let estimate = 0
  let firstSheet = -1

  let wake: (() => void) | null = null
  let failed: Error | null = null
  let done = false
  const handle = runner(bytes.slice(), m => {
    if (m.type === 'error') failed = m.code === 'zip' ? new ZipError(m.message) : new Error(m.message)
    else if (m.type === 'done') done = true
    else queue.push(m)
    wake?.()
  })
  const aborted = () => opts.signal?.aborted
  const abort = () => { handle.cancel(); wake?.() }
  opts.signal?.addEventListener?.('abort', abort, { once: true })
  const next = () => new Promise<void>(resolve => {
    // Legacy callers pass a mutable {aborted} flag instead of an AbortSignal. Poll only while
    // waiting for worker output, so that a stopped/silent worker cannot swallow cancellation.
    const timer = opts.signal && !opts.signal.addEventListener ? setTimeout(() => wake?.(), 25) : undefined
    wake = () => { clearTimeout(timer); wake = null; resolve() }
  })

  const sheetFor = (index: number): Sheet => {
    let s = sheets.get(index)
    if (s) return s
    s = new Sheet(newId('sheet'), pkg!.sheets[index].name)
    sheets.set(index, s)
    // Keep workbook order among the sheets created so far.
    const at = [...sheets.keys()].filter(i => i < index && !metaSheets.has(i)).length
    wb.loadWithoutRollback(() => wb.insertSheet(s!, Math.min(at, wb.sheets.length)))
    return s
  }

  /** Empty <c> elements at default style, per sheet: they matter inside formatted rows/columns. */
  const emptyDefaults = new Map<number, number[]>()
  const richIds = new Map<string, number>()
  const richStyle = (styleId: number, text: string, xml: string): number => {
    const key = `${styleId} ${xml}`
    let id = richIds.get(key)
    if (id === undefined) richIds.set(key, (id = richStyleId(wb, styleId, text, xml, base)))
    return id
  }
  const applySlab = (slab: Slab) => {
    const { styleOf, isDate } = styles!
    const sst = pkg!.sst
    const shift = pkg!.date1904 ? 1462 : 0
    const entry = pkg!.sheets[slab.sheet]
    // The Cellar sidecar sheet is never a user sheet.
    if (entry.state === 'veryHidden' && !sheets.has(slab.sheet) && slab.n && slab.rows[0] === 0 && slab.cols[0] === 0 && (slab.kind[0] === K_SST ? sst[slab.num[0]] : slab.strings[slab.str[0]]) === META) metaSheets.add(slab.sheet)
    if (metaSheets.has(slab.sheet)) return
    const sheet = sheetFor(slab.sheet)
    // Storage bulk-load API (no undo closures, no events); plain map writes on older models.
    const outKeys: number[] = [], outCells: Cell[] = []
    const { rows, cols, kind, num, xf, str, fml, aux, flags, strings } = slab
    const runs = slab.rich && new Map(slab.rich)
    for (let i = 0; i < slab.n; i++) {
      const x = Math.max(0, xf[i])
      let styleId = x < styleOf.length ? styleOf[x] : 0
      const f = flags[i]
      let value: CellValue = null
      switch (kind[i]) {
        case K_NUM: value = num[i] + (shift && isDate[x] ? shift : 0); break
        case K_SST: value = sst[num[i]] ?? null; break
        case K_STR: value = strings[str[i]]; break
        case K_BOOL: value = num[i] !== 0; break
        case K_ERR: value = { type: 'error', code: strings[str[i]] as ErrorCode }; break
        case K_DATE: value = isoToSerial(strings[str[i]]); break
      }
      const formula = f & F_FORMULA ? strings[fml[i]] : undefined
      if (typeof value === 'string' && formula === undefined && (pkg!.sstRich || runs)) {
        const xml = kind[i] === K_SST ? pkg!.sstRich?.get(num[i]) : runs?.get(i)
        if (xml) styleId = richStyle(styleId, value, kind[i] === K_SST ? xml : richInline(xml))
      }
      if (formula !== undefined && value === null && f & F_STR_RESULT) value = ''
      if (value === null && formula === undefined && !styleId) {
        let list = emptyDefaults.get(slab.sheet)
        if (!list) emptyDefaults.set(slab.sheet, (list = []))
        list.push(rows[i] * MAX_COLS + cols[i])
        continue
      }
      const cell: Cell = { value }
      if (formula !== undefined) {
        cell.formula = formula
        if (f & F_ARRAY && !(f & F_CM)) { const r = parseRange(strings[aux[i]]); if (r) cell.arrayRange = r }
      }
      if (styleId) cell.styleId = styleId
      outKeys.push(rows[i] * MAX_COLS + cols[i])
      outCells.push(cell)
    }
    const bulk = (sheet as Sheet & { loadCells?: (k: ArrayLike<number>, c: Cell[]) => void }).loadCells
    if (bulk) bulk.call(sheet, outKeys, outCells)
    else for (let i = 0; i < outKeys.length; i++) sheet.cells.set(outKeys[i], outCells[i])
    loaded += slab.n
    opts.onProgress?.(loaded, Math.max(estimate, loaded))
    if (!firstShown && slab.sheet === firstSheet) {
      firstShown = true
      opts.onFirstScreen?.(wb)
    }
  }

  try {
    const budget = opts.budgetMs ?? 12
    for (;;) {
      if (aborted()) throw new ImportCancelled()
      if (failed) throw failed
      if (!queue.length) {
        if (done) break
        await next()
        continue
      }
      const t0 = performance.now()
      while (queue.length && performance.now() - t0 < budget) {
        const m = queue.shift()!
        if (m.type === 'package') {
          pkg = m
          firstSheet = m.activeTab
          estimate = m.sst.length * 2
          base = styleBase(m.themeXml, m.stylesXml, m.workbookXml)
          styleSource = StyleSource.of(m.stylesXml)
          styles = await probeStyles(wb, m, base, styleSource)
        } else if (m.type === 'slab') applySlab(m.slab)
        else if (m.type === 'sheetEnd') {
          ends.set(m.sheet, m)
          if (!firstShown && m.sheet === firstSheet) {
            sheetFor(firstSheet)
            firstShown = true
            opts.onFirstScreen?.(wb)
          }
        }
      }
      // Let input/paint run between batches.
      await new Promise<void>(r => setTimeout(r, 0))
    }
    if (!pkg) throw new Error('Scan produced no package')
    if (!firstShown) { firstShown = true; opts.onFirstScreen?.(wb) }

    // ---- Non-cell parts: ExcelJS over a skeleton package (no cell data) ----
    const source = await openXml(bytes)
    const sheetXml = new Map<string, string>()
    const merges = new Map<number, RangeAddress[]>()
    pkg.sheets.forEach((s, i) => {
      const end = ends.get(i)
      if (!s.path || !end) return
      // veryHidden sheets (the Cellar sidecar) keep their (small) data: ExcelJS reads the metadata.
      if (s.state === 'veryHidden') return
      const prefix = /<([\w.-]+):worksheet\b/.exec(end.head)
      const skeleton = unprefixMain(`${end.head}<${prefix ? prefix[1] + ':' : ''}sheetData/>${end.tail}`)
      merges.set(i, elements(skeleton, 'mergeCell').map(m => parseRange(m.attrs.ref)).filter((m): m is RangeAddress => m !== null))
      source.zip.file(s.path, skeleton.replace(/<(?:[\w.-]+:)?mergeCells\b[^>]*(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?mergeCells>)/g, ''))
      sheetXml.set(s.name, skeleton)
    })
    for (const s of pkg.sheets) if (s.state === 'veryHidden' && s.path) {
      const xml = await source.zip.file(s.path)?.async('string') ?? ''
      sheetXml.set(s.name, xml)
      // Excel makes shared strings of the sidecar's text; the library gets the package without those.
      const { sst } = pkg
      if (/\bt="s"/.test(xml)) source.zip.file(s.path, xml.replace(/<((?:[\w.-]+:)?)c\b([^>]*?)\st="s"([^>]*)>\s*<(?:[\w.-]+:)?v>(\d+)<\/(?:[\w.-]+:)?v>/g, (_, p: string, before: string, after: string, i: string) => `<${p}c${before} t="inlineStr"${after}><${p}is><${p}t xml:space="preserve">${escapeXml(sst[Number(i)] ?? '')}</${p}t></${p}is>`))
    }
    source.zip.remove('xl/sharedStrings.xml')
    source.zip.remove('xl/calcChain.xml')
    const comments = new Map<number, Awaited<ReturnType<typeof readComments>>>()
    for (const [i, s] of pkg.sheets.entries()) if (s.path) comments.set(i, await readComments(source.zip, s.path))
    const stylesXml = pkg.stylesXml
    const normal = materializeDefaultXf(unprefixMain(stylesXml))
    source.zip.file('xl/styles.xml', declareBuiltinNumFmts(normal.styles))
    if (normal.index !== undefined) for (const entry of pkg.sheets) if (entry.path) {
      const xml = await source.zip.file(entry.path)?.async('string')
      if (xml) source.zip.file(entry.path, materializeDefaultReferences(xml, normal.index))
    }
    source.zip.file('xl/workbook.xml', unprefixMain(source.workbook))
    if (aborted()) throw new ImportCancelled()
    const x: Xml = new ExcelJS.Workbook()
    // A copy for the library; our own readers go on using source.zip.
    const forLibrary = await forExcelJS(source.zip)
    await hideTableFilters(forLibrary)
    await x.xlsx.load(await forLibrary.generateAsync({ type: 'uint8array', compression: 'STORE' }))
    if (aborted()) throw new ImportCancelled()
    const ctx = await importContext(x, source, stylesXml, wb, sheetXml)
    for (const [index, ranges] of merges) {
      const sheet = sheets.get(index)
      if (sheet) await removeMergeFollowers(sheet, ranges, { budgetMs: opts.budgetMs, checkCancelled: () => { if (aborted()) throw new ImportCancelled() } })
    }
    ctx.base = base
    Object.assign(ctx, { bytes, styleSource, nativeStyles: { ids: styles!.native, styleOf: styles!.styleOf } })
    const byName = new Map(pkg.sheets.map((s, i) => [s.name, i]))
    const links = new Map<number, Map<string, string>>()
    for (const i of byName.values()) {
      const path = pkg.sheets[i].path
      if (!path) continue
      links.set(i, await linkTargets(source.zip, path))
    }
    // Sheets with no cells yet, in workbook order.
    for (const ws of x.worksheets as Xml[]) {
      const i = byName.get(ws.name)
      if (i !== undefined && !metaSheets.has(i) && !sheets.has(i) && !(ws.state === 'veryHidden' && ws.getCell('A1').value === META)) sheetFor(i)
    }
    // Merged areas: only the top-left cell keeps content/style (as the classic importer).
    const cellsFor = (ws: Xml): SheetCellSource => {
      const i = byName.get(ws.name)!
      const end = ends.get(i)
      const sheet = sheets.get(i)!
      const raw = sheetXml.get(ws.name) ?? ''
      const sheetLinks = links.get(i) ?? new Map<string, string>()
      const linkIds = new Map(elements(raw, 'hyperlink').filter(h => h.attrs['r:id']).map(h => [h.attrs.ref, h.attrs['r:id']]))
      const markedRows = new Set<number>()
      return {
        sheet,
        rawXml: raw,
        markedRows,
        dynamic: end?.dynamic ?? [],
        rowSignature: ws.state === 'veryHidden' ? undefined : end?.rowSignature,
        merges: merges.get(i),
        linkTarget: ref => { const id = linkIds.get(ref); return id ? sheetLinks.get(id) : undefined },
        loadCells: (s: Sheet) => {
          const { styleOf } = styles!
          const ra = end?.rowAttrs
          if (ra) {
            // Same rule as ExcelJS's row model: ht="0" means no height.
            for (let k = 0; k < ra.rows.length; k++) {
              const r = ra.rows[k]
              if (ra.ht[k]) wb.setRowHeight(s.id, r, ra.ht[k] * 4 / 3)
              if (ra.flags[k] & 1) wb.setRowHidden(s.id, r, true)
              const xfIndex = ra.xf[k]
              const sid = xfIndex >= 0 && xfIndex < styleOf.length ? styleOf[xfIndex] : 0
              if (sid) wb.setRowStyle(s.id, r, sid)
              addGroup(s.props.rowGroups, r, ra.outline[k])
              if (ra.flags[k] & 2) markedRows.add(r)
            }
          }
          // Cell elements at default formatting inside a formatted row/column override the line
          // style (Excel: B5 set back to Normal in a bold column B): explicit-default style.
          if (s.rowStyles.size || s.colStyles.size) {
            const keys: number[] = [], fixed: Cell[] = []
            const styled = (k: number) => { const r = Math.floor(k / MAX_COLS); return !!(s.rowStyles.get(r) || s.colStyles.get(k - r * MAX_COLS)) }
            for (const [k, c] of s.cells) if (!c.styleId && styled(k)) { keys.push(k); fixed.push({ ...c, styleId: wb.styles.explicitDefault() }) }
            for (const k of emptyDefaults.get(i) ?? []) if (styled(k) && !s.cells.has(k)) { keys.push(k); fixed.push({ value: null, styleId: wb.styles.explicitDefault() }) }
            for (let x = 0; x < keys.length; x++) s.cells.set(keys[x], fixed[x])
          }
          emptyDefaults.delete(i)
          applyFileTables(end?.tables ?? [], s)
          for (const n of comments.get(i) ?? []) wb.setComment(s.id, n.row, n.col, { text: n.text, author: n.author })
          // Shared formulas: group hints for the engine's first rebuild (cells keep expanded text).
          for (const m of end?.shared ?? []) {
            const range = parseRange(m.ref)
            if (range) addLoadFormulaGroupHint(wb, s.id, { row: m.row, col: m.col }, range, m.formula)
          }
        }
      }
    }
    await buildImportedWorkbook(ctx, cellsFor)
    wb.clearHistory()
    const calcFull = /<(?:[\w.-]+:)?calcPr\b[^>]*\bfullCalcOnLoad="(?:1|true)"/.test(pkg.workbookXml)
    let uncached = 0
    for (const e of ends.values()) uncached += e.counters.uncached
    setImportTrust(wb, { cellar: metaSheets.size > 0 || await cellarWritten(source.zip, x), fullCalcOnLoad: calcFull, uncachedFormulas: uncached })
    return wb
  } catch (e) {
    handle.cancel()
    throw e
  } finally {
    opts.signal?.removeEventListener?.('abort', abort)
    handle.cancel()
  }
}
