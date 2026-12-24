/**
 * Pictures in cells in Excel files. Such a cell is the error #VALUE! with a number (`vm`) that leads
 * through xl/metadata.xml to a rich value in xl/richData: `_webimage` for a result of IMAGE (its
 * address and the picture it had) and `_localImage` for a picture placed in the cell.
 */
import type JSZip from 'jszip'
import { errorFromText, isError, pictureValue, type CellPicture, type ErrorCode, type ErrorValue } from '../model/types'
import { cellKey, parseAddress } from '../model/address'
import type { Workbook } from '../model/workbook'
import { onlineKey, webAddress } from '../online'
import { isLocal, localAddress, pictureBytes, pictureUrl } from '../online/pictures'
import { resolvePart } from './chartsXml'
import { attributes, elements, escapeXml } from './ooxml'
import { attr, elementsOf, kid, kidsNamed, local, parseEl, textOf, walk, type El } from './preserve/xml'
import { decodeXString, encodeXString } from './strings'

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const RD = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const RICH_REL = 'http://schemas.microsoft.com/office/2017/06/relationships'
const WEB_REL = 'http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage'
const LOCAL_REL = 'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel'

/** Kinds of rich values this app reads. A file with others (stocks, places) keeps only their text. */
export const READ_VALUES = new Set(['_webimage', '_localImage', '_error'])

/** Cells with a `vm` attribute. */
export interface RichCell { address: string; vm: number }

/** Errors that are only told apart by their rich value. */
const CODES: Record<string, ErrorCode> = { 8: '#SPILL!', 9: '#CONNECT!', 10: '#BLOCKED!', 13: '#CALC!' }

interface Rel { id: string; kind: string; target: string; external: boolean }
async function relsOf(zip: JSZip, part: string): Promise<Rel[]> {
  const at = part.lastIndexOf('/') + 1
  const xml = await zip.file(`${part.slice(0, at)}_rels/${part.slice(at)}.rels`)?.async('string') ?? ''
  return elements(xml, 'Relationship').map(({ attrs: a }) => {
    const external = a.TargetMode === 'External'
    return { id: a.Id, kind: a.Type.slice(a.Type.lastIndexOf('/') + 1), target: external ? a.Target : resolvePart(part, a.Target), external }
  })
}
const relId = (el: El | undefined): string => { const k = Object.keys(el?.attrs ?? {}).find((x) => x.includes(':') && local(x) === 'id'); return (k && attr(el, k)) || '' }

/** Give the cells their pictures. Trouble with one leaves its cell as the error it looks like. */
export async function importRichValues(wb: Workbook, zip: JSZip, cells: { sheetId: string; list: RichCell[] }[]): Promise<void> {
  if (!cells.some((c) => c.list.length)) return
  const book = await relsOf(zip, 'xl/workbook.xml')
  const part = (kind: string) => book.find((r) => r.kind === kind && !r.external)?.target
  const read = async (name: string | undefined) => { const xml = name && await zip.file(name)?.async('string'); return xml ? parseEl(xml) : undefined }
  const meta = await read(part('sheetMetadata')), values = await read(part('rdRichValue')), shapes = await read(part('rdRichValueStructure'))
  if (!meta || !values || !shapes) return

  const picture = async (file: string | undefined): Promise<string | null> => { const b = file && await zip.file(file)?.async('uint8array'); return b ? pictureUrl(b) : null }
  const webPart = part('rdRichValueWebImage'), webRels = webPart ? await relsOf(zip, webPart) : [], web: { url: string; image: string | null }[] = []
  for (const s of kidsNamed(await read(webPart), 'webImageSrd')) {
    const to = (name: string) => webRels.find((r) => r.id === relId(kid(s, name)))
    const address = to('address')?.target ?? ''
    web.push({ url: webAddress(address)?.href ?? address, image: await picture(to('blip')?.target) })
  }
  const localPart = part('richValueRel'), localRels = localPart ? await relsOf(zip, localPart) : [], own: (string | null)[] = []
  for (const r of kidsNamed(await read(localPart), 'rel')) own.push(await picture(localRels.find((x) => x.id === relId(r))?.target))

  const keys = kidsNamed(shapes, 's').map((s) => ({ type: attr(s, 't') ?? '', keys: kidsNamed(s, 'k').map((k) => attr(k, 'n') ?? '') }))
  const rows = kidsNamed(values, 'rv')
  const valueAt = (i: number): ErrorValue | undefined => {
    const rv = rows[i], shape = keys[Number(attr(rv, 's'))]
    if (!rv || !shape) return undefined
    const v = kidsNamed(rv, 'v').map((x) => decodeXString(textOf(x)))
    const get = (name: string): string | undefined => { const k = shape.keys.indexOf(name); return k < 0 ? undefined : v[k] }
    const alt = get('Text')
    if (shape.type === '_webimage') {
      const w = web[Number(get('WebImageIdentifier'))], sizing = Number(get('ImageSizing') ?? 0), side = (n: string) => { const x = Number(get(n)); return x > 0 ? x : undefined }
      if (!w?.image || ![0, 1, 2, 3].includes(sizing)) return undefined
      wb.online.pictures.set(w.url, w.image)
      if (webAddress(w.url)) wb.online.answers.set(onlineKey('image', w.url), { image: w.image })
      const height = side('ImageHeight'), width = side('ImageWidth')
      return pictureValue({ src: w.url, ...(alt ? { alt } : {}), sizing: sizing as CellPicture['sizing'], ...(height ? { height } : {}), ...(width ? { width } : {}) })
    }
    if (shape.type === '_localImage') {
      const image = own[Number(get('_rvRel:LocalImageIdentifier'))]
      if (!image) return undefined
      const src = localAddress(image)
      wb.online.pictures.set(src, image)
      return pictureValue({ src, ...(alt ? { alt } : {}), sizing: 0 })
    }
    const code = shape.type === '_error' ? CODES[get('errorType') ?? ''] : undefined
    return code && { type: 'error', code }
  }

  // vm -> <valueMetadata><bk><rc t v> -> <futureMetadata name="XLRICHVALUE"><bk> … <rvb i>
  const types = kidsNamed(kid(meta, 'metadataTypes'), 'metadataType').map((t) => attr(t, 'name'))
  const rich = types.indexOf('XLRICHVALUE') + 1
  const future = elementsOf(kidsNamed(meta, 'futureMetadata').find((f) => attr(f, 'name') === 'XLRICHVALUE')).map((bk) => {
    let at = -1
    walk(bk, (el) => { if (local(el.name) === 'rvb') at = Number(attr(el, 'i')) })
    return at
  })
  const byVm = kidsNamed(kid(meta, 'valueMetadata'), 'bk').map((bk) => { const rc = kidsNamed(bk, 'rc').find((r) => Number(attr(r, 't')) === rich); return rc ? valueAt(future[Number(attr(rc, 'v'))] ?? -1) : undefined })

  for (const { sheetId, list } of cells) {
    const sheet = wb.getSheet(sheetId)
    for (const c of list) {
      const at = parseAddress(c.address), value = byVm[c.vm - 1], cell = at && sheet?.getCell(at.row, at.col)
      if (!at || !value || !cell || !isError(cell.value) || cell.value.code !== '#VALUE!') continue
      sheet!.cells.set(cellKey(at.row, at.col), { ...cell, value })
    }
  }
}

/** Cells with a `vm` in the XML of a sheet. */
export const richCells = (xml: string): RichCell[] => (xml.includes(' vm="') ? [...xml.matchAll(/<(?:[\w.-]+:)?c\b(?=[^>]*\svm=")([^>]*)>/g)].map((m) => { const a = attributes(m[1]); return { address: a.r, vm: Number(a.vm) } }) : [])

export interface RichPackage {
  /** Text of a picture value (errorText) -> `vm`. */
  vm: [string, number][]
  /** What xl/metadata.xml gets besides dynamic arrays; `t`: number of the metadata type. */
  metadata: { type: string; future: string; values(t: number): string }
  parts: { name: string; data: string | Uint8Array }[]
  rels: { id: string; type: string; target: string }[]
  types: { name: string; type: string }[]
  /** Extensions of the pictures. */
  extensions: string[]
}

/** The parts for these picture values, or null when there is nothing to write. */
export function richPackage(texts: string[], pictures: ReadonlyMap<string, string>): RichPackage | null {
  const vm: [string, number][] = [], shapes: string[] = [], rows: string[] = [], web: string[] = [], own: string[] = [], media = new Map<string, string>()
  const parts: RichPackage['parts'] = [], extensions = new Set<string>()
  const file = (src: string): string | null => {
    const known = media.get(src)
    if (known) return known
    const p = pictureBytes(pictures.get(src) ?? '')
    if (!p) return null
    const name = `cellImage${media.size + 1}.${p.ext}`
    extensions.add(p.ext)
    parts.push({ name: `xl/media/${name}`, data: p.data })
    media.set(src, name)
    return name
  }
  const indexIn = (list: string[], x: string): number => { const i = list.indexOf(x); return i < 0 ? list.push(x) - 1 : i }
  for (const text of [...new Set(texts)].sort()) {
    const p = errorFromText(text).picture
    if (!p || !file(p.src)) continue
    const here = isLocal(p.src)
    const values: [name: string, type: string, value: string | number][] = here
      ? [['_rvRel:LocalImageIdentifier', 'i', indexIn(own, p.src)], ['CalcOrigin', 'i', 5]]
      : [['WebImageIdentifier', 'i', indexIn(web, p.src)], ['CalcOrigin', 'i', 1], ['ComputedImage', 'b', 0], ...(p.height ? [['ImageHeight', 'i', p.height] as [string, string, number]] : []), ['ImageSizing', 'i', p.sizing], ...(p.width ? [['ImageWidth', 'i', p.width] as [string, string, number]] : [])]
    if (p.alt) values.push(['Text', 's', escapeXml(encodeXString(p.alt))])
    const s = indexIn(shapes, `<s t="${here ? '_localImage' : '_webimage'}">${values.map(([n, t]) => `<k n="${n}" t="${t}"/>`).join('')}</s>`)
    vm.push([text, rows.push(`<rv s="${s}">${values.map((v) => `<v>${v[2]}</v>`).join('')}</rv>`)])
  }
  if (!rows.length) return null
  const rels: RichPackage['rels'] = [], types: RichPackage['types'] = []
  const add = (name: string, data: string, type: string, rel: string) => {
    parts.push({ name: `xl/richData/${name}`, data: HEAD + data })
    rels.push({ id: `rIdCellarRich${rels.length + 1}`, type: rel, target: `richData/${name}` })
    types.push({ name: `xl/richData/${name}`, type: `application/vnd.ms-excel.${type}+xml` })
  }
  const relsPart = (name: string, list: string[]) => parts.push({ name: `xl/richData/_rels/${name}.rels`, data: `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.join('')}</Relationships>` })
  add('rdrichvalue.xml', `<rvData xmlns="${RD}" count="${rows.length}">${rows.join('')}</rvData>`, 'rdrichvalue', `${RICH_REL}/rdRichValue`)
  add('rdrichvaluestructure.xml', `<rvStructures xmlns="${RD}" count="${shapes.length}">${shapes.join('')}</rvStructures>`, 'rdrichvaluestructure', `${RICH_REL}/rdRichValueStructure`)
  const flag = (key: string, flags: string) => `<key name="${key}">${flags}</key>`, apart = '<flag name="ExcludeFromCalcComparison" value="1"/>'
  add('rdRichValueTypes.xml', `<rvTypesInfo xmlns="${RD}2" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><global><keyFlags>${flag('_Self', `<flag name="ExcludeFromFile" value="1"/>${apart}`)}${['_DisplayString', '_Flags', '_Format', '_SubLabel', '_Attribution', '_Icon', '_Display', '_CanonicalPropertyNames', '_ClassificationId'].map((k) => flag(k, apart)).join('')}</keyFlags></global>${web.length ? '<types><type name="_webimage"><keyFlags><key name="WebImageIdentifier"><flag name="ShowInCardView" value="0"/></key></keyFlags></type></types>' : ''}</rvTypesInfo>`, 'rdrichvaluetypes', `${RICH_REL}/rdRichValueTypes`)
  const image = (id: string, src: string) => `<Relationship Id="${id}" Type="${REL}/image" Target="../media/${media.get(src)}"/>`
  if (web.length) {
    add('rdRichValueWebImage.xml', `<webImagesSrd xmlns="http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage" xmlns:r="${REL}">${web.map((_, i) => `<webImageSrd><address r:id="rId${2 * i + 1}"/><blip r:id="rId${2 * i + 2}"/></webImageSrd>`).join('')}</webImagesSrd>`, 'rdrichvaluewebimage', WEB_REL)
    relsPart('rdRichValueWebImage.xml', web.flatMap((src, i) => [`<Relationship Id="rId${2 * i + 1}" Type="${REL}/hyperlink" Target="${escapeXml(src)}" TargetMode="External"/>`, image(`rId${2 * i + 2}`, src)]))
  }
  if (own.length) {
    add('richValueRel.xml', `<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="${REL}">${own.map((_, i) => `<rel r:id="rId${i + 1}"/>`).join('')}</richValueRels>`, 'richvaluerel', LOCAL_REL)
    relsPart('richValueRel.xml', own.map((src, i) => image(`rId${i + 1}`, src)))
  }
  return {
    vm, parts, rels, types, extensions: [...extensions],
    metadata: {
      type: '<metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>',
      future: `<futureMetadata name="XLRICHVALUE" count="${rows.length}">${rows.map((_, i) => `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst></bk>`).join('')}</futureMetadata>`,
      values: (t) => `<valueMetadata count="${rows.length}">${rows.map((_, i) => `<bk><rc t="${t}" v="${i}"/></bk>`).join('')}</valueMetadata>`
    }
  }
}
