/**
 * Writes preserved parts into the new package: names that cannot collide with generated ones, only
 * parts that something still refers to, references inside them moved along with the cells.
 */
import { inflateEntry, type ZipEntry } from '../fast/zipReader'
import { escapeXml } from '../ooxml'
import type { Adjuster } from './changes'
import { relKind } from './claims'
import type { PreservedPackage, PreservedPart, PreservedRel } from './types'
import type { El } from './xml'

export interface OutRel { id: string; type: string; target: string; external?: boolean }
export interface OutPart { name: string; data: Uint8Array; contentType: string; store?: boolean }

/** Where a part hangs: content of a sheet follows that sheet's edits. */
export interface PartContext {
  sheetId: string
  adj: Adjuster
  copy: boolean
  /** The table a queryTable part belongs to, as it is written (that part repeats its columns). */
  table?: El
}

/**
 * Changes the XML of parts of one relationship kind on the way out; undefined drops the part.
 * `unchanged` is returned as is when nothing has to change, so such parts keep their exact bytes.
 */
export type PartHandler = (xml: string, part: PreservedPart, ctx: PartContext) => string | undefined

/** Names our writer uses; parts from the file with such a name get a letter before the number. */
const GENERATED = /^(xl\/(?:worksheets\/sheet|charts\/chart(?:Ex)?|chartsheets\/sheet|drawings\/(?:drawing|vmlDrawing)|externalLinks\/externalLink|comments|tables\/table|media\/image))(\d+\.[a-z]+)$/i
const FIXED = ['xl/workbook.xml', 'xl/styles.xml', 'xl/metadata.xml', 'xl/theme/theme1.xml', 'docProps/core.xml', 'docProps/app.xml', '[Content_Types].xml', '_rels/.rels']
/** Already compressed formats: storing them is as small and faster. */
const COMPRESSED = /\.(png|jpe?g|gif|emz|wmz|docx|xlsx|pptx|docm|xlsm|pptm|xlsb|zip|mp4|mp3|m4a|data)$/i

/** Relationship kinds of parts that belong to the workbook (or do not care), even below a sheet. */
const WORKBOOK_WIDE = new Set(['pivotCacheDefinition', 'pivotCacheRecords', 'slicerCache', 'timelineCache', 'image', 'printerSettings'])

export const relsXml = (rels: OutRel[]): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.map((r) => `<Relationship Id="${escapeXml(r.id)}" Type="${escapeXml(r.type)}" Target="${escapeXml(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`

export function relativeTarget(from: string, to: string): string {
  const a = from.split('/').slice(0, -1), b = to.split('/')
  let i = 0
  while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++
  return [...a.slice(i).map(() => '..'), ...b.slice(i)].join('/')
}

export class PartWriter {
  readonly parts: OutPart[] = []
  private used = new Set(FIXED.map((n) => n.toLowerCase()))
  private done = new Map<string, string | undefined>()
  private enc = new TextEncoder()
  handlers: Record<string, PartHandler> = {}

  constructor(private from: PreservedPackage, private check = false) {}

  /** The uncompressed bytes of a kept part. */
  async bytes(name: string): Promise<Uint8Array> {
    const p = this.from.parts.get(name)!
    return inflateRaw(p)
  }
  async text(name: string): Promise<string> {
    return new TextDecoder().decode(await this.bytes(name))
  }

  /** An unused part name close to `name`. */
  free(name: string): string { return this.nameFor(name) }

  private nameFor(original: string): string {
    // Only characters every zip reader (and our own package check) accepts.
    const safe = original.split('/').map((s) => s.replace(/[^A-Za-z0-9_\-.]/g, '_').replace(/^\.+/, '_') || '_').join('/')
    const base = safe.replace(GENERATED, '$1K$2')
    let name = base
    for (let n = 2; this.used.has(name.toLowerCase()); n++) name = base.replace(/(\.[^./]*)?$/, (ext) => `c${n}${ext}`)
    this.used.add(name.toLowerCase())
    return name
  }

  /** Write a part (once per sheet it depends on) with everything below it; its new name, or undefined when dropped. */
  async part(rel: PreservedRel, ctx: PartContext): Promise<string | undefined> {
    const p = this.from.parts.get(rel.part!)
    if (!p) return undefined
    const kind = relKind(rel.type)
    const handler = this.handlers[kind] as PartHandler | undefined
    // Workbook-wide parts exist once, whoever asks first; a copied sheet gets its own of the rest.
    const key = !WORKBOOK_WIDE.has(kind) && (handler || ctx.copy) ? `${p.name}@${ctx.sheetId}` : p.name
    if (this.done.has(key)) return this.done.get(key)
    let data: Uint8Array
    if (handler) {
      const xml = await this.text(p.name)
      const next = handler(xml, p, ctx)
      if (next === undefined) { this.done.set(key, undefined); return undefined }
      data = next === xml ? await this.bytes(p.name) : this.enc.encode(next)
    } else data = this.check ? new Uint8Array(0) : await this.bytes(p.name)
    const name = this.nameFor(p.name)
    this.done.set(key, name)
    this.add(name, data, p.contentType)
    if (p.rels.length) {
      // One after the other: `done` is what keeps a part shared by two owners from being written twice.
      const rels: OutRel[] = []
      for (const r of p.rels) { const o = await this.relate(r, r.id, name, ctx); if (o) rels.push(o) }
      this.addRels(name, rels)
    }
    return name
  }

  /** The relationship `rel` seen from the new part `from`, under the id `id`. */
  async relate(rel: PreservedRel, id: string, from: string, ctx: PartContext): Promise<OutRel | undefined> {
    if (rel.part === undefined) return { id, type: rel.type, target: rel.target ?? '', external: true }
    const name = await this.part(rel, ctx)
    return name === undefined ? undefined : { id, type: rel.type, target: relativeTarget(from, name) }
  }

  add(name: string, data: string | Uint8Array, contentType: string): void {
    this.used.add(name.toLowerCase())
    this.parts.push({ name, data: typeof data === 'string' ? this.enc.encode(data) : data, contentType, ...(COMPRESSED.test(name) ? { store: true } : {}) })
  }
  addRels(owner: string, rels: OutRel[]): void {
    if (rels.length) this.parts.push({ name: owner.replace(/([^/]+)$/, '_rels/$1.rels'), data: this.enc.encode(relsXml(rels)), contentType: '' })
  }
}

/** Inflate a kept part (checked against its size and CRC, like any zip entry). */
export async function inflateRaw(p: PreservedPart): Promise<Uint8Array> {
  // The zip reader works on whole archives: give it a minimal local header.
  const head = new Uint8Array(30 + p.data.length)
  head.set([0x50, 0x4b, 3, 4])
  head.set(p.data, 30)
  const entry: ZipEntry = { name: p.name, method: p.method, compressedSize: p.data.length, size: p.size, localOffset: 0, crc: p.crc }
  return inflateEntry(head, entry)
}
