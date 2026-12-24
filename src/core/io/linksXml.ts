/** Links to other workbooks in Excel files: xl/externalLinks and <externalReferences>. */
import { pathFromTarget, splitPath, targetsFromPath, type LinkCells, type LinkName, type LinkSheet, type WorkbookLink } from '../links/model'
import { colLetters } from '../engine/tokenizer'
import { parseAddress } from '../model/address'
import type { CellValue, ErrorCode } from '../model/types'
import type { Workbook } from '../model/workbook'
import { fileError } from './fileErrors'
import { escapeXml } from './ooxml'
import { claimElement, claimPart, keptRels, keptText, relKind } from './preserve'
import { attr, elementsOf, kid, kidsNamed, local, parseEl, textOf, type El } from './preserve/xml'
import type { OutRel } from './preserve/parts'
import { decodeXString, encodeXString } from './strings'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PATH_REL = `${REL}/externalLinkPath`
const X21 = 'http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021'

const relId = (el: El | undefined): string | undefined => {
  const name = Object.keys(el?.attrs ?? {}).find((a) => local(a) === 'id' && a.includes(':'))
  return name === undefined ? undefined : attr(el, name)
}

function readValue(c: El): CellValue {
  const v = textOf(kid(c, 'v'))
  const t = attr(c, 't') ?? 'n'
  if (t === 'b') return v === '1' || v === 'true'
  if (t === 'e') return { type: 'error', code: (v || '#REF!') as ErrorCode }
  if (t === 'str' || t === 's' || t === 'inlineStr') return decodeXString(v)
  return v === '' || !Number.isFinite(Number(v)) ? null : Number(v)
}

function readCells(data: El): LinkCells {
  const out: LinkCells = { rows: [], cols: [], values: [] }
  for (const row of kidsNamed(data, 'row')) for (const c of kidsNamed(row, 'cell')) {
    const at = parseAddress(attr(c, 'r') ?? '')
    const v = at && readValue(c)
    if (at && v !== null) { out.rows.push(at.row); out.cols.push(at.col); out.values.push(v) }
  }
  return out
}

/** One externalLink part. Null when it says nothing we can read. */
export function readLink(xml: string, target: (id: string | undefined) => string | undefined): WorkbookLink | null {
  const root = parseEl(xml)
  const book = kid(root, 'externalBook')
  if (!book) return null
  const to = target(relId(book))
  if (to === undefined) return null
  let absolute: string | undefined
  for (const alt of elementsOf(kid(book, 'alternateUrls'))) if (local(alt.name) === 'absoluteUrl') absolute = target(relId(alt))
  const sheets: LinkSheet[] = kidsNamed(kid(book, 'sheetNames'), 'sheetName').map((s) => ({ name: attr(s, 'val') ?? '' }))
  for (const d of kidsNamed(kid(book, 'sheetDataSet'), 'sheetData')) {
    const s = sheets[Number(attr(d, 'sheetId'))]
    if (s) sheets[Number(attr(d, 'sheetId'))] = { ...s, cells: readCells(d), ...(attr(d, 'refreshError') === '1' ? { missing: true as const } : {}) }
  }
  const names: LinkName[] = kidsNamed(kid(book, 'definedNames'), 'definedName').map((n) => {
    const refersTo = attr(n, 'refersTo')?.replace(/^=/, ''), sheet = attr(n, 'sheetId')
    return { name: attr(n, 'name') ?? '', ...(refersTo ? { refersTo } : {}), ...(sheet !== undefined && sheets[Number(sheet)] ? { sheet: sheets[Number(sheet)].name } : {}) }
  })
  return { path: pathFromTarget(to), ...(absolute !== undefined ? { absolute: pathFromTarget(absolute) } : {}), sheets, names }
}

/** Take the links of an opened file over into the model. Those that are no workbook (DDE, OLE) stay in the file's own form. */
export async function importLinks(wb: Workbook): Promise<void> {
  const pr = wb.preserved?.book.elements.find((e) => e.tag === 'workbookPr'), update = pr && attr(parseEl(pr.xml), 'updateLinks')
  if (update === 'never' || update === 'always') wb.props.updateLinks = update
  const refs = wb.preserved?.book.elements.find((e) => e.tag === 'externalReferences')
  if (!refs || !wb.preserved) return
  const rels = new Map(wb.preserved.book.rels.map((r) => [r.id, r]))
  const links: WorkbookLink[] = []
  const claimed: string[] = []
  for (const ref of kidsNamed(parseEl(refs.xml), 'externalReference')) {
    const part = rels.get(relId(ref) ?? '')?.part
    if (!part) return // a number we cannot give a meaning: everything stays as it is
    let link: WorkbookLink | null = null
    try {
      const to = new Map(keptRels(wb, part).map((r) => [r.id, r.target]))
      const kinds = new Map(keptRels(wb, part).map((r) => [r.id, relKind(r.type)]))
      link = readLink(await keptText(wb, part) ?? '<x/>', (id) => (id === undefined || !/^(?:externalLinkPath|xlExternalLinkPath|hyperlink)/i.test(kinds.get(id) ?? '') ? undefined : to.get(id)))
    } catch { /* damaged: kept as it is */ }
    if (link) { claimed.push(part); links.push(link) }
    else links.push({ path: '', sheets: [], names: [], other: { part, label: await otherLabel(wb, part) } })
  }
  for (const part of new Set(claimed)) claimPart(wb, part)
  claimElement(wb, null, 'externalReferences')
  wb.links = links
}

async function otherLabel(wb: Workbook, part: string): Promise<string> {
  try {
    const root = elementsOf(parseEl(await keptText(wb, part) ?? ''))[0]
    const name = local(root?.name ?? '')
    if (name === 'ddeLink') return `${attr(root, 'ddeService') ?? ''} | ${attr(root, 'ddeTopic') ?? ''}`
    if (name === 'oleLink') return attr(root, 'progId') ?? 'OLE'
  } catch { /* below */ }
  return splitPath(part).file
}

const valueXml = (v: CellValue): string => {
  if (typeof v === 'number') return `><v>${Number.isFinite(v) ? v : 0}</v></cell>`
  if (typeof v === 'boolean') return ` t="b"><v>${v ? 1 : 0}</v></cell>`
  if (typeof v === 'string') return ` t="str"><v>${escapeXml(encodeXString(v))}</v></cell>`
  return ` t="e"><v>${fileError(v?.code ?? '#REF!', false)}</v></cell>`
}

function cellsXml(cells: LinkCells): string {
  const out: string[] = []
  for (let i = 0; i < cells.values.length;) {
    const r = cells.rows[i]
    out.push(`<row r="${r + 1}">`)
    for (; i < cells.values.length && cells.rows[i] === r; i++) out.push(`<cell r="${colLetters(cells.cols[i])}${r + 1}"${valueXml(cells.values[i])}`)
    out.push('</row>')
  }
  return out.join('')
}

/** The externalLink part of a link, with its relationships, for a workbook that is saved in `folder`. */
export function linkPart(link: WorkbookLink, folder: string | undefined): { xml: string; rels: OutRel[] } {
  const { target, absolute } = targetsFromPath(link.path, folder)
  const rels: OutRel[] = [{ id: 'rId1', type: PATH_REL, target, external: true }]
  if (absolute) rels.push({ id: 'rId2', type: PATH_REL, target: absolute, external: true })
  const names = link.names.filter((n) => n.name)
  const data = link.sheets.flatMap((s, i) => (s.cells ? [s.cells.values.length ? `<sheetData sheetId="${i}">${cellsXml(s.cells)}</sheetData>` : `<sheetData sheetId="${i}"${s.missing ? ' refreshError="1"' : ''}/>`] : []))
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<externalLink xmlns="${MAIN}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xxl21" xmlns:xxl21="${X21}"><externalBook xmlns:r="${REL}" r:id="rId1">` +
    (absolute ? '<xxl21:alternateUrls><xxl21:absoluteUrl r:id="rId2"/></xxl21:alternateUrls>' : '') +
    (link.sheets.length ? `<sheetNames>${link.sheets.map((s) => `<sheetName val="${escapeXml(s.name)}"/>`).join('')}</sheetNames>` : '') +
    (names.length ? `<definedNames>${names.map((n) => { const sheet = n.sheet === undefined ? -1 : link.sheets.findIndex((s) => s.name === n.sheet); return `<definedName name="${escapeXml(n.name)}"${n.refersTo ? ` refersTo="${escapeXml(`=${n.refersTo}`)}"` : ''}${sheet >= 0 ? ` sheetId="${sheet}"` : ''}/>` }).join('')}</definedNames>` : '') +
    (data.length ? `<sheetDataSet>${data.join('')}</sheetDataSet>` : '') + '</externalBook></externalLink>'
  return { xml, rels }
}
export const LINK_REL = `${REL}/externalLink`
