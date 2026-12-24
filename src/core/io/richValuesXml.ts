/**
 * Pictures in cells in Excel files. Such a cell is the error #VALUE! with a number (`vm`) that leads
 * through xl/metadata.xml to a rich value in xl/richData: `_webimage` for a result of IMAGE (its
 * address and the picture it had) and `_localImage` for a picture placed in the cell.
 *
 * Every other kind (stocks, places and what else comes from a service) is kept: its cell shows its
 * name and knows its number (`RichData`), and the parts of the file go back as they were, with what
 * is new behind it (`mergeRich`).
 */
import type JSZip from 'jszip'
import { dataValue, errorFromText, errorText, isError, pictureValue, type CellPicture, type CellValue, type ErrorCode, type ErrorValue } from '../model/types'
import { cellKey, parseAddress } from '../model/address'
import type { Workbook } from '../model/workbook'
import { onlineKey, webAddress } from '../online'
import { isLocal, localAddress, pictureBytes, pictureUrl } from '../online/pictures'
import { resolvePart } from './chartsXml'
import { attributes, elements, escapeXml } from './ooxml'
import type { Keeper } from './preserve/save'
import type { OutRel } from './preserve/parts'
import { relKind } from './preserve/claims'
import { attr, elementsOf, kid, kidsNamed, local, parseEl, serialize, setAttr, textOf, walk, type El } from './preserve/xml'
import { decodeXString, encodeXString } from './strings'

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const RD = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const RICH_REL = 'http://schemas.microsoft.com/office/2017/06/relationships'
const WEB_REL = 'http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage'
const LOCAL_REL = 'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel'

/** Kinds of rich values this app reads. A file with others (stocks, places) keeps all its parts (`Workbook.preserved.rich`). */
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

  const keys = kidsNamed(shapes, 's').map((s) => ({ type: attr(s, 't') ?? '', keys: kidsNamed(s, 'k').map((k) => attr(k, 'n') ?? ''), types: kidsNamed(s, 'k').map((k) => attr(k, 't') ?? 'd') }))
  const rows = kidsNamed(values, 'rv')
  const kept = wb.preserved?.rich
  const raw = (i: number) => {
    const rv = rows[i], shape = keys[Number(attr(rv, 's'))]
    if (!rv || !shape) return undefined
    const v = kidsNamed(rv, 'v').map((x) => decodeXString(textOf(x))), fb = kid(rv, 'fb')
    return { shape, v, fallback: fb && scalar(attr(fb, 't') ?? 'n', decodeXString(textOf(fb))), get: (name: string): string | undefined => { const k = shape.keys.indexOf(name); return k < 0 ? undefined : v[k] } }
  }
  /** What the cell of a value of another kind shows, and its fields (`A1.Price`). */
  const shown = (i: number, depth = 0): string | undefined => {
    const r = raw(i)
    if (!r) return undefined
    const core = r.get('%cvi')
    return r.get('_DisplayString') ?? (core !== undefined && depth < 5 ? shown(Number(core), depth + 1) : undefined) ?? (r.fallback === undefined || r.fallback === null || typeof r.fallback === 'object' ? undefined : String(r.fallback)) ?? r.get('Text')
  }
  const fieldsOf = (i: number, out: Map<string, CellValue>, depth = 0): Map<string, CellValue> => {
    const r = raw(i)
    r?.shape.keys.forEach((name, k) => {
      const type = r.shape.types[k], v = r.v[k]
      if (v === undefined) return
      if (name === '%cvi' && depth < 5) fieldsOf(Number(v), out, depth + 1)
      if (/^[_%]/.test(name)) return
      const value = type === 'r' ? raw(Number(v))?.fallback : ['d', 'i', 'b', 's', 'e'].includes(type) ? scalar(type, v) : undefined
      if (value !== undefined) out.set(name.toLowerCase(), value)
    })
    return out
  }
  const valueAt = (i: number, vm: number): ErrorValue | undefined => {
    const r = raw(i)
    if (!r) return undefined
    const { shape, get } = r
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
    if (shape.type === '_error') { const code = CODES[get('errorType') ?? '']; return code && { type: 'error', code } }
    if (!kept) return undefined
    kept.fields.set(vm, fieldsOf(i, new Map()))
    return dataValue({ vm, text: shown(i) || 'Data type' })
  }

  // vm -> <valueMetadata><bk><rc t v> -> <futureMetadata name="XLRICHVALUE"><bk> … <rvb i>
  const types = kidsNamed(kid(meta, 'metadataTypes'), 'metadataType').map((t) => attr(t, 'name'))
  const rich = types.indexOf('XLRICHVALUE') + 1
  const future = elementsOf(kidsNamed(meta, 'futureMetadata').find((f) => attr(f, 'name') === 'XLRICHVALUE')).map((bk) => {
    let at = -1
    walk(bk, (el) => { if (local(el.name) === 'rvb') at = Number(attr(el, 'i')) })
    return at
  })
  const byVm = kidsNamed(kid(meta, 'valueMetadata'), 'bk').map((bk) => { const rc = kidsNamed(bk, 'rc').find((r) => Number(attr(r, 't')) === rich); return rc ? future[Number(attr(rc, 'v'))] ?? -1 : -1 })
  const seen = new Map<number, ErrorValue | undefined>()
  const byNumber = (vm: number) => { if (!seen.has(vm)) seen.set(vm, valueAt(byVm[vm - 1] ?? -1, vm)); return seen.get(vm) }

  const formats = new Map<string, number>()
  for (const { sheetId, list } of cells) {
    const sheet = wb.getSheet(sheetId)
    for (const c of list) {
      const at = parseAddress(c.address), cell = at && sheet?.getCell(at.row, at.col)
      if (!at || !cell) continue
      if (!isError(cell.value) || cell.value.code !== '#VALUE!') {
        // A number with a format of its own. That of a formula comes back when it is calculated.
        if (kept && cell.formula === undefined && cell.value !== null) formats.set(sheet!.name, (formats.get(sheet!.name) ?? 0) + 1)
        continue
      }
      const value = byNumber(c.vm)
      if (!value) continue
      if (kept && value.picture) kept.known.set(errorText(value), { vm: c.vm, image: wb.online.pictures.get(value.picture.src) })
      sheet!.cells.set(cellKey(at.row, at.col), { ...cell, value })
    }
  }
  if (formats.size) wb.preserved!.lost.push({ kind: 'data-types', message: 'Number formats that values copied from a stock or place brought along (the values stay; give the cells a number format)', count: [...formats.values()].reduce((a, b) => a + b), sheets: [...formats.keys()] })
}

/** A value of a rich value as the model has it. */
function scalar(type: string, v: string): CellValue | undefined {
  if (type === 'b') return v === '1' || v === 'true'
  if (type === 's') return v
  if (type === 'e') return { type: 'error', code: v as ErrorCode }
  return v !== '' && Number.isFinite(Number(v)) ? Number(v) : undefined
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

const FUTURE = (i: number) => `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb xmlns:xlrd="${RD}" i="${i}"/></ext></extLst></bk>`
const ARRAYS = '<bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" fDynamic="1" fCollapsed="0"/></ext></extLst></bk>'
const ARRAY_TYPE = '<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>'

/**
 * The rich values of the opened file as they were, with the pictures that came since behind them.
 * Their numbers stay, so every cell that still has one leads to its own value.
 */
export async function mergeRich(keep: Keeper, texts: string[], pictures: ReadonlyMap<string, string>, dynamic: boolean): Promise<{ vm: [string, number][]; metadata: string; rels: OutRel[] }> {
  const { rich } = keep.kept, vm = new Map<string, number>(), ctx = { sheetId: '', adj: keep.bookAdjuster(), copy: false }
  const fresh: string[] = []
  for (const text of [...new Set(texts)].sort()) {
    const v = errorFromText(text), known = rich!.known.get(text)
    if (v.data) vm.set(text, v.data.vm)
    else if (known && known.image === pictures.get(v.picture?.src ?? '')) vm.set(text, known.vm)
    else fresh.push(text)
  }
  const added = richPackage(fresh, pictures), rels: OutRel[] = []
  const media = (added?.parts ?? []).filter((p) => p.name.startsWith('xl/media/'))
  // Names of the pictures: those of the file may be the same.
  const names = new Map(media.map((p) => [p.name.slice(9), keep.out.free(p.name)]))
  for (const p of media) keep.out.add(names.get(p.name.slice(9))!, p.data as Uint8Array, `image/${p.name.slice(p.name.lastIndexOf('.') + 1)}`)
  const mine = (name: string): El | undefined => { const p = added?.parts.find((x) => x.name === `xl/richData/${name}`); return p && parseEl(p.data as string) }
  const count = { shapes: 0, web: 0, own: 0, rows: 0 }
  const left = new Set(['rdRichValue', 'rdRichValueStructure', 'rdRichValueWebImage', 'richValueRel'])
  const own: Record<string, [file: string, item: string, at: keyof typeof count]> = {
    rdRichValueStructure: ['rdrichvaluestructure.xml', 's', 'shapes'], rdRichValueWebImage: ['rdRichValueWebImage.xml', 'webImageSrd', 'web'], richValueRel: ['richValueRel.xml', 'rel', 'own'], rdRichValue: ['rdrichvalue.xml', 'rv', 'rows']
  }
  const sorted = [...rich!.rels].sort((a, b) => Object.keys(own).indexOf(relKind(a.type)) - Object.keys(own).indexOf(relKind(b.type)))
  let metadata: El | undefined
  const append = (root: El, items: El[]) => { const p = root.name.includes(':') ? root.name.slice(0, root.name.indexOf(':') + 1) : ''; root.kids.push(...items.map((k) => (p ? prefixed(k, p) : k))); if (root.attrs.count !== undefined) setAttr(root, 'count', elementsOf(root).length) }
  const put = async (kind: string, name: string, type: string, root: El, relType: string, partRels: OutRel[]) => {
    const target = keep.out.free(name)
    keep.out.add(target, HEAD + serialize(root), type)
    keep.out.addRels(target, partRels)
    rels.push({ id: `rIdCellarRich${rels.length + 1}`, type: relType, target: target.slice(3) })
    left.delete(kind)
  }
  /** Relationships of a new part of ours, under names the file's own cannot have. */
  const relsOfMine = (name: string): OutRel[] => {
    const xml = added?.parts.find((x) => x.name === `xl/richData/_rels/${name}.rels`)?.data as string | undefined
    return xml ? elements(xml, 'Relationship').map(({ attrs: a }) => ({ id: `rIdCellar${a.Id}`, type: a.Type, target: a.TargetMode ? a.Target : `../media/${names.get(a.Target.slice(9))!.slice(9)}`, ...(a.TargetMode ? { external: true } : {}) })) : []
  }
  const items = (kind: string): El[] => {
    const root = mine(own[kind][0])
    if (!root) return []
    const list = kidsNamed(root, own[kind][1])
    if (kind === 'rdRichValue') {
      const shapes = kidsNamed(mine('rdrichvaluestructure.xml'), 's')
      for (const rv of list) {
        const s = Number(rv.attrs.s), at = kidsNamed(shapes[s], 'k').findIndex((k) => /^(WebImageIdentifier|_rvRel:LocalImageIdentifier)$/.test(k.attrs.n)), id = kidsNamed(rv, 'v')[at]
        id.kids = [String(Number(textOf(id)) + (shapes[s].attrs.t === '_webimage' ? count.web : count.own))]
        rv.attrs.s = String(s + count.shapes)
      }
    } else walk(root, (e) => { for (const k of Object.keys(e.attrs)) if (k === 'r:id') e.attrs[k] = `rIdCellar${e.attrs[k]}` })
    if (kind !== 'rdRichValue' && kind !== 'rdRichValueStructure') for (const e of list) for (const x of [e, ...elementsOf(e)]) if (x.attrs['r:id']) x.attrs['xmlns:r'] = REL
    return list
  }
  for (const r of sorted) {
    const kind = relKind(r.type)
    if (kind === 'sheetMetadata') { metadata = parseEl(await keep.out.text(r.part!)); continue }
    if (!own[kind]) { const o = await keep.out.relate(r, `rIdCellarRich${rels.length + 1}`, 'xl/workbook.xml', ctx); if (o) rels.push(o); continue }
    const root = parseEl(await keep.out.text(r.part!)), p = keep.kept.parts.get(r.part!)!, partRels: OutRel[] = []
    count[own[kind][2]] = kidsNamed(root, own[kind][1]).length
    if (added) append(root, items(kind))
    for (const x of p.rels) { const o = await keep.out.relate(x, x.id, p.name, ctx); if (o) partRels.push(o) }
    await put(kind, p.name, p.contentType, root, r.type, [...partRels, ...(kind === 'rdRichValue' || kind === 'rdRichValueStructure' ? [] : relsOfMine(own[kind][0]))])
  }
  for (const kind of [...left]) {
    const rel = added?.rels.find((x) => x.target === `richData/${own[kind][0]}`), type = added?.types.find((t) => t.name === `xl/richData/${own[kind][0]}`)
    if (!rel || !type) continue
    const root = mine(own[kind][0])!
    root.kids = items(kind)
    await put(kind, type.name, type.type, root, rel.type, relsOfMine(own[kind][0]))
  }

  // Metadata: the file's list, then ours. Of the kinds of `cm` only dynamic arrays are written, always as number 1.
  const root = metadata!, p = root.name.includes(':') ? root.name.slice(0, root.name.indexOf(':') + 1) : ''
  const el = (xml: string) => (p ? prefixed(parseEl(xml), p) : parseEl(xml))
  const types = kid(root, 'metadataTypes')!, typeNo = (name: string) => elementsOf(types).findIndex((t) => attr(t, 'name') === name) + 1
  const place = (e: El) => { const order = ['metadataTypes', 'metadataStrings', 'mdxMetadata', 'futureMetadata', 'cellMetadata', 'valueMetadata', 'extLst'], at = root.kids.findIndex((k) => typeof k === 'object' && order.indexOf(local(k.name)) > order.indexOf(local(e.name))); root.kids.splice(at < 0 ? root.kids.length : at, 0, e) }
  const future = (name: string) => { let f = kidsNamed(root, 'futureMetadata').find((x) => attr(x, 'name') === name); if (!f) place((f = el(`<futureMetadata name="${name}" count="0"/>`))); return f }
  const addTo = (list: El, xml: string): number => { list.kids.push(el(xml)); setAttr(list, 'count', elementsOf(list).length); return elementsOf(list).length }
  root.kids = root.kids.filter((k) => typeof k !== 'object' || local(k.name) !== 'cellMetadata')
  if (dynamic) {
    if (!typeNo('XLDAPR')) addTo(types, ARRAY_TYPE)
    const f = future('XLDAPR')
    let at = elementsOf(f).findIndex((bk) => { let hit = false; walk(bk, (e) => { if (local(e.name) === 'dynamicArrayProperties' && attr(e, 'fDynamic') === '1' && attr(e, 'fCollapsed') !== '1') hit = true }); return hit })
    if (at < 0) at = addTo(f, ARRAYS) - 1
    place(el(`<cellMetadata count="1"><bk><rc t="${typeNo('XLDAPR')}" v="${at}"/></bk></cellMetadata>`))
  }
  if (added) {
    const f = future('XLRICHVALUE'), v = kid(root, 'valueMetadata')!, t = typeNo('XLRICHVALUE')
    for (const [text, n] of added.vm) vm.set(text, addTo(v, `<bk><rc t="${t}" v="${addTo(f, FUTURE(count.rows + n - 1)) - 1}"/></bk>`))
  }
  return { vm: [...vm], metadata: HEAD + serialize(root), rels }
}
function prefixed(e: El, p: string): El { return { name: e.name.includes(':') ? e.name : p + e.name, attrs: e.attrs, kids: e.kids.map((k) => (typeof k === 'object' ? prefixed(k, p) : k)) } }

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
      future: `<futureMetadata name="XLRICHVALUE" count="${rows.length}">${rows.map((_, i) => FUTURE(i).replace(` xmlns:xlrd="${RD}"`, '')).join('')}</futureMetadata>`,
      values: (t) => `<valueMetadata count="${rows.length}">${rows.map((_, i) => `<bk><rc t="${t}" v="${i}"/></bk>`).join('')}</valueMetadata>`
    }
  }
}
