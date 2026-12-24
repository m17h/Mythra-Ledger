/**
 * Page setup <-> OOXML (pageSetup, pageMargins, printOptions, headerFooter, rowBreaks/colBreaks,
 * sheetPr/pageSetUpPr). ExcelJS reads/writes most of these through `worksheet.pageSetup` and
 * `worksheet.headerFooter`, but drops manual page breaks and some flags, so those come straight from
 * the sheet XML on import and are spliced into it on export.
 */
import type { PrintSettings } from '../model/types'
import { colToLetters, formatRange, lettersToCol, parseRange, type RangeAddress } from '../model/address'
import { elements, escapeXml, unescapeXml } from './ooxml'

type Xml = any // ExcelJS models are untyped at this boundary.

/** Elements that make up a sheet's page setup (used for the sidecar signature). */
export const PRINT_XML_TAGS = ['pageSetup', 'pageMargins', 'printOptions', 'headerFooter', 'rowBreaks', 'colBreaks', 'pageSetUpPr']

const PAPER_CODES: Record<string, number> = { letter: 1, tabloid: 3, legal: 5, executive: 7, a3: 8, a4: 9, a5: 11, b4: 12, b5: 13 }
const truthy = (v: string | undefined) => v === '1' || v === 'true'
const num = (v: unknown) => { const n = Number(v); return v !== undefined && v !== null && v !== '' && Number.isFinite(n) ? n : undefined }

function breaksFrom(xml: string, tag: 'rowBreaks' | 'colBreaks'): number[] | undefined {
  const block = elements(xml, tag)[0]
  if (!block) return undefined
  // <brk id="n"> breaks after 1-based line n, i.e. the next page starts at 0-based index n.
  // Only man="1" breaks are manual; Excel also stores its automatic breaks (man absent or 0).
  const ids = elements(block.body, 'brk').filter(b => truthy(b.attrs.man)).map(b => Number(b.attrs.id)).filter(n => Number.isInteger(n) && n > 0)
  return ids.length ? [...new Set(ids)].sort((a, b) => a - b) : undefined
}

function drop<T extends object>(o: T): T | undefined {
  const out = Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined && v !== '' && !(Array.isArray(v) && !v.length)))
  return Object.keys(out).length ? out as T : undefined
}

/** Split a defined-name formula on top-level commas (sheet names may be quoted and contain commas). */
export function splitRefs(formula: string): string[] {
  const out: string[] = []
  let cur = '', quoted = false
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]
    if (ch === "'") {
      if (quoted && formula[i + 1] === "'") { cur += "''"; i++; continue }
      quoted = !quoted
    }
    if (ch === ',' && !quoted) { out.push(cur); cur = ''; continue }
    cur += ch
  }
  if (cur) out.push(cur)
  return out
}

/** "'Sheet 1'!$A$1:$C$5" / "Sheet1!$A:$A" / "$3:$4" -> a range. */
export function parseAreaRef(ref: string): RangeAddress | null {
  const t = ref.trim().replace(/^.*!/, '').replace(/\$/g, '').toUpperCase()
  const cols = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(t)
  if (cols) return { start: { row: 0, col: lettersToCol(cols[1]) }, end: { row: 1048575, col: lettersToCol(cols[2]) } }
  const rows = /^(\d+):(\d+)$/.exec(t)
  if (rows) return { start: { row: Number(rows[1]) - 1, col: 0 }, end: { row: Number(rows[2]) - 1, col: 16383 } }
  return parseRange(t)
}

/** All areas of a sheet's _xlnm.Print_Area defined name (Excel writes one name with comma-separated areas). */
export function printAreasFromWorkbook(workbookXml: string, sheetIndex: number): RangeAddress[] {
  const names = elements(workbookXml, 'definedName').filter(n => n.attrs.name === '_xlnm.Print_Area' && Number(n.attrs.localSheetId) === sheetIndex)
  return names.flatMap(n => splitRefs(unescapeXml(n.body).replace(/^=/, ''))).map(parseAreaRef).filter((r): r is RangeAddress => !!r)
}

const absRef = (r: RangeAddress) => `$${colToLetters(r.start.col)}$${r.start.row + 1}:$${colToLetters(r.end.col)}$${r.end.row + 1}`

/**
 * Rewrite the _xlnm.Print_Area names so each sheet has ONE name listing all its areas (ExcelJS
 * writes one name per area, which Excel treats as a duplicate). `sheets` is in workbook order.
 */
export function printAreaNames(definedNamesXml: string, sheets: { name: string; print?: PrintSettings }[]): string {
  const rest = elements(definedNamesXml, 'definedName').filter(n => n.attrs.name !== '_xlnm.Print_Area').map(n => n.source).join('')
  const areas = sheets.map((s, i) => {
    const all = s.print?.printArea ? [s.print.printArea, ...(s.print.extraPrintAreas ?? [])] : []
    if (!all.length) return ''
    const q = `'${s.name.replace(/'/g, "''")}'`
    return `<definedName name="_xlnm.Print_Area" localSheetId="${i}">${escapeXml(all.map(r => `${q}!${absRef(r)}`).join(','))}</definedName>`
  }).join('')
  return areas + rest
}

/** Build PrintSettings from ExcelJS's parsed page setup plus the raw sheet XML (and the workbook XML, for multi-area print ranges). */
export function printFromSheet(page: Xml, hf: Xml, rawXml: string, book?: { xml: string; sheetIndex: number }): PrintSettings | undefined {
  page = page ?? {}; hf = hf ?? {}
  const setup = elements(rawXml, 'pageSetup')[0]?.attrs ?? {}
  const options = elements(rawXml, 'printOptions')[0]?.attrs
  const pr = elements(rawXml, 'pageSetUpPr')[0]?.attrs
  const hfEl = elements(rawXml, 'headerFooter')[0]
  const hfText = (tag: string) => { const e = hfEl ? elements(hfEl.body, tag)[0] : undefined; return e ? unescapeXml(e.body) : undefined }
  const fit = pr ? truthy(pr.fitToPage) : !!page.fitToPage
  const rowTitles = page.printTitlesRow?.split(':').map((v: string) => Number(v.replace(/\$/g, '')))
  const colTitles = page.printTitlesColumn?.split(':').map((v: string) => lettersToCol(v.replace(/\$/g, '')))
  const firstPage = truthy(setup.useFirstPageNumber) ? num(setup.firstPageNumber) : undefined
  const scale = num(setup.scale) ?? num(page.scale)
  const fromBook = book && book.sheetIndex >= 0 ? printAreasFromWorkbook(book.xml, book.sheetIndex) : []
  const areas = fromBook.length ? fromBook : String(page.printArea ?? '').split('&&').filter(Boolean).map(parseAreaRef).filter((r): r is RangeAddress => !!r)
  return drop<PrintSettings>({
    orientation: setup.orientation === 'landscape' || setup.orientation === 'portrait' ? setup.orientation : page.orientation === 'landscape' ? 'landscape' : undefined,
    paperSize: (num(setup.paperSize) ?? num(page.paperSize)) !== undefined ? String(num(setup.paperSize) ?? num(page.paperSize)) : undefined,
    // Excel keeps fitToWidth/Height (default 1) even when "Adjust to %" is chosen; only fitToPage counts.
    fitToWidth: fit ? num(setup.fitToWidth) ?? num(page.fitToWidth) ?? 1 : undefined,
    fitToHeight: fit ? num(setup.fitToHeight) ?? num(page.fitToHeight) ?? 1 : undefined,
    scale: !fit && scale !== undefined && scale !== 100 ? scale : undefined,
    margins: page.margins ? { top: num(page.margins.top) ?? 0.75, bottom: num(page.margins.bottom) ?? 0.75, left: num(page.margins.left) ?? 0.7, right: num(page.margins.right) ?? 0.7, header: num(page.margins.header) ?? 0.3, footer: num(page.margins.footer) ?? 0.3 } : undefined,
    printArea: areas[0],
    extraPrintAreas: areas.length > 1 ? areas.slice(1) : undefined,
    printTitlesRows: rowTitles?.length === 2 && rowTitles.every(Number.isFinite) ? [rowTitles[0] - 1, rowTitles[1] - 1] : undefined,
    printTitlesCols: colTitles?.length === 2 && colTitles.every((n: number) => n >= 0) ? [colTitles[0], colTitles[1]] : undefined,
    header: hfText('oddHeader') ?? hf.oddHeader,
    footer: hfText('oddFooter') ?? hf.oddFooter,
    firstHeader: hfText('firstHeader') ?? hf.firstHeader,
    firstFooter: hfText('firstFooter') ?? hf.firstFooter,
    evenHeader: hfText('evenHeader') ?? hf.evenHeader,
    evenFooter: hfText('evenFooter') ?? hf.evenFooter,
    differentFirst: (hfEl ? truthy(hfEl.attrs.differentFirst) : !!hf.differentFirst) || undefined,
    differentOddEven: (hfEl ? truthy(hfEl.attrs.differentOddEven) : !!hf.differentOddEven) || undefined,
    // Both default to true in OOXML; keep only the non-default false.
    hfAlignWithMargins: hfEl && /^(0|false)$/.test(hfEl.attrs.alignWithMargins ?? '') ? false : undefined,
    hfScaleWithDoc: hfEl && /^(0|false)$/.test(hfEl.attrs.scaleWithDoc ?? '') ? false : undefined,
    gridlines: (options ? truthy(options.gridLines) : !!page.showGridLines) || undefined,
    headings: (options ? truthy(options.headings) : !!page.showRowColHeaders) || undefined,
    centerHorizontally: (options ? truthy(options.horizontalCentered) : !!page.horizontalCentered) || undefined,
    centerVertically: (options ? truthy(options.verticalCentered) : !!page.verticalCentered) || undefined,
    firstPageNumber: firstPage,
    pageOrder: setup.pageOrder === 'overThenDown' ? 'overThenDown' : undefined,
    blackAndWhite: truthy(setup.blackAndWhite) || undefined,
    comments: setup.cellComments === 'atEnd' || setup.cellComments === 'asDisplayed' ? setup.cellComments : undefined,
    rowBreaks: breaksFrom(rawXml, 'rowBreaks'),
    colBreaks: breaksFrom(rawXml, 'colBreaks')
  })
}

/** ExcelJS `worksheet.pageSetup` for a model page setup. */
export function excelPageSetup(q: PrintSettings, existing: Xml): Xml {
  const paperSize = q.paperSize ? PAPER_CODES[q.paperSize.toLowerCase()] ?? Number(q.paperSize) : undefined
  const fit = q.fitToWidth !== undefined || q.fitToHeight !== undefined
  return {
    ...existing,
    orientation: q.orientation,
    paperSize: paperSize !== undefined && Number.isFinite(paperSize) ? paperSize : undefined,
    fitToPage: fit,
    fitToWidth: fit ? q.fitToWidth ?? 0 : undefined,
    fitToHeight: fit ? q.fitToHeight ?? 0 : undefined,
    scale: q.scale,
    margins: q.margins,
    printArea: q.printArea ? formatRange(q.printArea) : undefined,
    printTitlesRow: q.printTitlesRows?.map(n => n + 1).join(':'),
    printTitlesColumn: q.printTitlesCols?.map(colToLetters).join(':'),
    showGridLines: q.gridlines,
    showRowColHeaders: q.headings,
    horizontalCentered: q.centerHorizontally,
    verticalCentered: q.centerVertically,
    firstPageNumber: q.firstPageNumber,
    pageOrder: q.pageOrder,
    blackAndWhite: q.blackAndWhite
  }
}

export function excelHeaderFooter(q: PrintSettings): Xml {
  return {
    differentFirst: q.differentFirst, differentOddEven: q.differentOddEven,
    oddHeader: q.header, oddFooter: q.footer,
    evenHeader: q.evenHeader, evenFooter: q.evenFooter,
    firstHeader: q.firstHeader, firstFooter: q.firstFooter
  }
}

/** Where comments print, on the sheet's <pageSetup> (ExcelJS does not know "asDisplayed"). */
export function spliceCellComments(xml: string, q: PrintSettings | undefined): string {
  if (!q?.comments) return xml
  if (/<pageSetup\b/.test(xml)) return xml.replace(/<pageSetup\b([^>]*?)(\/?)>/, (_m, a: string, close: string) => `<pageSetup${a.replace(/\s+cellComments="[^"]*"/g, '')} cellComments="${q.comments}"${close}>`)
  const at = /<pageMargins\b[^>]*?\/>/.exec(xml)
  return at ? `${xml.slice(0, at.index + at[0].length)}<pageSetup cellComments="${q.comments}"/>${xml.slice(at.index + at[0].length)}` : xml
}

/** Add alignWithMargins/scaleWithDoc="0" to the sheet's <headerFooter> (ExcelJS never writes them). */
export function spliceHeaderFooterFlags(xml: string, q: PrintSettings | undefined): string {
  const attrs = (q?.hfAlignWithMargins === false ? ' alignWithMargins="0"' : '') + (q?.hfScaleWithDoc === false ? ' scaleWithDoc="0"' : '')
  if (!attrs) return xml
  if (/<headerFooter\b/.test(xml)) return xml.replace(/<headerFooter\b([^>]*?)(\/?)>/, (_m, a: string, close: string) => `<headerFooter${a.replace(/\s+(alignWithMargins|scaleWithDoc)="[^"]*"/g, '')}${attrs}${close}>`)
  // CT_Worksheet order: printOptions, pageMargins, pageSetup, headerFooter.
  const after = /<pageSetup\b[^>]*?(?:\/>|>[\s\S]*?<\/pageSetup>)|<pageMargins\b[^>]*?\/>/g
  let last: RegExpExecArray | null = null, m: RegExpExecArray | null
  while ((m = after.exec(xml))) last = m
  if (!last) return xml
  const at = last.index + last[0].length
  return xml.slice(0, at) + `<headerFooter${attrs}/>` + xml.slice(at)
}

/** Replace the sheet XML's manual page breaks with the model's (CT_Worksheet order: after headerFooter). */
export function spliceBreaks(xml: string, q: PrintSettings | undefined): string {
  let out = xml.replace(/<(rowBreaks|colBreaks)\b[^>]*?(?:\/>|>[\s\S]*?<\/\1>)/g, '')
  const block = (tag: string, ids: number[] | undefined, max: number) => ids?.length
    ? `<${tag} count="${ids.length}" manualBreakCount="${ids.length}">${ids.map(id => `<brk id="${id}" max="${max}" man="1"/>`).join('')}</${tag}>`
    : ''
  const breaks = block('rowBreaks', q?.rowBreaks, 16383) + block('colBreaks', q?.colBreaks, 1048575)
  if (!breaks) return out
  const anchor = /<(?:customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b|<\/worksheet>/
  out = out.replace(anchor, m => breaks + m)
  return out
}

export const DEFAULT_PAGE = '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup orientation="portrait" horizontalDpi="4294967295" verticalDpi="4294967295" scale="100" fitToWidth="1" fitToHeight="1"/>'
/** Page setup elements of a sheet, but for the breaks. */
export function pageXml(q: PrintSettings | undefined): string {
  if (!q) return DEFAULT_PAGE
  const ps = excelPageSetup(q, {})
  const opts = `${q.gridlines ? ' gridLines="1"' : ''}${q.headings ? ' headings="1"' : ''}${q.centerHorizontally ? ' horizontalCentered="1"' : ''}${q.centerVertically ? ' verticalCentered="1"' : ''}`
  const m = q.margins
  let setup = ''
  if (ps.paperSize !== undefined) setup += ` paperSize="${ps.paperSize}"`
  if (ps.scale !== undefined && !ps.fitToPage) setup += ` scale="${ps.scale}"`
  if (q.firstPageNumber !== undefined) setup += ` firstPageNumber="${q.firstPageNumber}"`
  if (ps.fitToPage) setup += ` fitToWidth="${ps.fitToWidth}" fitToHeight="${ps.fitToHeight}"`
  if (q.pageOrder === 'overThenDown') setup += ' pageOrder="overThenDown"'
  if (q.orientation) setup += ` orientation="${q.orientation}"`
  if (q.blackAndWhite) setup += ' blackAndWhite="1"'
  if (q.comments) setup += ` cellComments="${q.comments}"`
  if (q.firstPageNumber !== undefined) setup += ' useFirstPageNumber="1"'
  setup += ' horizontalDpi="4294967295" verticalDpi="4294967295"'
  const hf = ([['oddHeader', q.header], ['oddFooter', q.footer], ['evenHeader', q.evenHeader], ['evenFooter', q.evenFooter], ['firstHeader', q.firstHeader], ['firstFooter', q.firstFooter]] as const).filter(([, v]) => v).map(([t, v]) => `<${t}>${escapeXml(v)}</${t}>`).join('')
  const hfAttrs = `${q.differentOddEven ? ' differentOddEven="1"' : ''}${q.differentFirst ? ' differentFirst="1"' : ''}`
  return `${opts ? `<printOptions${opts}/>` : ''}${m ? `<pageMargins left="${m.left}" right="${m.right}" top="${m.top}" bottom="${m.bottom}" header="${m.header}" footer="${m.footer}"/>` : ''}<pageSetup${setup}/>${hf || hfAttrs ? `<headerFooter${hfAttrs}>${hf}</headerFooter>` : ''}`
}
