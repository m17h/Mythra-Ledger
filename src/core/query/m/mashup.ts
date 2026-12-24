/**
 * The container of Power Query in a workbook: customXml/item1.xml holds, in base64, a small zip with
 * the queries' M ("Formulas/Section1.m"), permissions, and what each query is loaded to. (MS-QDEFF)
 */
import JSZip from 'jszip'
import { parseSection } from './parse'
import { section } from './write'

export const MASHUP_NS = 'http://schemas.microsoft.com/DataMashup'
export interface MashupQuery { name: string; m: string; description?: string }
export interface Mashup {
  queries: MashupQuery[]
  /** How the file reads numbers and dates. */
  culture: string
  /** The entries of LocalPackageMetadataFile: path → its StableEntries as text. */
  entries: Map<string, string>
  /** Entries of all queries together. */
  common: string
}

const MAX = 32 * 1024 * 1024
const unxml = (s: string): string => s.replace(/&(?:#x([\da-f]+)|#(\d+)|(\w+));/gi, (all, h, d, n) => (h || d ? String.fromCodePoint(Math.min(0x10ffff, h ? parseInt(h, 16) : Number(d))) : ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" } as Record<string, string>)[n] ?? all))
export const xml = (s: string): string => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!)
/** Query names in item paths: each part percent-encoded. */
const itemPath = (name: string): string => `Section1/${encodeURIComponent(name)}`

export function decodeXml(bytes: Uint8Array): string {
  const label = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le' : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8'
  return new TextDecoder(label).decode(bytes)
}
const fromBase64 = (s: string): Uint8Array => { const b = atob(s.replace(/\s+/g, '')); const out = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) out[i] = b.charCodeAt(i); return out }
function toBase64(b: Uint8Array): string { let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000)); return btoa(s) }

/** Null when the part is something else or damaged. */
export async function readMashup(part: Uint8Array): Promise<Mashup | null> {
  if (part.length > MAX) return null
  const m = /<(?:\w+:)?DataMashup\b[^>]*xmlns(?::\w+)?="http:\/\/schemas\.microsoft\.com\/DataMashup"[^>]*>([\s\S]*?)<\//.exec(decodeXml(part))
  if (!m) return null
  try {
    const bytes = fromBase64(m[1]), view = new DataView(bytes.buffer)
    if (view.getUint32(0, true) !== 0) return null
    let at = 4
    const next = (): Uint8Array => { const n = view.getUint32(at, true); const b = bytes.subarray(at + 4, at + 4 + n); if (b.length !== n) throw new Error('short'); at += 4 + n; return b }
    const zip = await JSZip.loadAsync(next())
    next() // permissions
    const meta = next(), mv = new DataView(meta.buffer, meta.byteOffset, meta.byteLength)
    const text = meta.length > 8 ? new TextDecoder().decode(meta.subarray(8, 8 + mv.getUint32(4, true))) : ''
    const formulas = await zip.file('Formulas/Section1.m')?.async('string')
    if (formulas === undefined || formulas.length > MAX) return null
    const entries = new Map<string, string>()
    let common = ''
    for (const [, item] of text.matchAll(/<Item>([\s\S]*?)<\/Item>/g)) {
      const path = /<ItemPath>([^<]*)<\/ItemPath>/.exec(item)?.[1] ?? '', stable = /<StableEntries>([\s\S]*)<\/StableEntries>/.exec(item)?.[1] ?? ''
      if (/<ItemType>AllFormulas</.test(item)) common = stable
      else entries.set(unxml(path), stable)
    }
    const culture = /<Culture>([^<]*)<\/Culture>/.exec((await zip.file('Config/Package.xml')?.async('string')) ?? '')?.[1] ?? 'en-US'
    return { queries: parseSection(formulas.replace(/^\ufeff/, '')), culture, entries, common }
  } catch { return null }
}

/** The table a query of the file is loaded to, as its metadata says. */
export const fillTarget = (m: Mashup, name: string): string | undefined => { const e = /Type="FillTarget" Value="s([^"]*)"/.exec(m.entries.get(itemPath(name)) ?? '')?.[1]; return e === undefined ? undefined : unxml(e) }

/** The id Excel gave a query. */
export const queryId = (m: Mashup, name: string): string | undefined => /Type="QueryID" Value="s([\da-fA-F-]{36})"/.exec(m.entries.get(itemPath(name)) ?? '')?.[1]

const HEAD = '<?xml version="1.0" encoding="utf-8"?>'
const NS = 'xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"'

export interface WrittenQuery extends MashupQuery { /** The table it fills. */ table?: string; id: string }
/** The part customXml/item*.xml for these queries. `old`: what the file had, for queries that stay as they were. */
export async function writeMashup(queries: WrittenQuery[], old?: Mashup | null): Promise<Uint8Array> {
  const zip = new JSZip(), date = new Date(Date.UTC(2024, 0, 1)), bom = '\ufeff'
  zip.file('Config/Package.xml', `${bom}${HEAD}<Package ${NS}><Version>2.160.1228.0</Version><MinVersion>2.21.0.0</MinVersion><Culture>${xml(old?.culture ?? 'en-US')}</Culture></Package>`, { date, createFolders: false })
  zip.file('[Content_Types].xml', `${bom}${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="text/xml" /><Default Extension="m" ContentType="application/x-ms-m" /></Types>`, { date, createFolders: false })
  zip.file('Formulas/Section1.m', section(queries), { date, createFolders: false })
  const pack = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
  const item = (path: string, stable: string) => `<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>${xml(path)}</ItemPath></ItemLocation>${stable ? `<StableEntries>${stable}</StableEntries>` : '<StableEntries />'}</Item>`
  const entry = (type: string, value: string) => `<Entry Type="${type}" Value="${xml(value)}" />`
  const items = queries.map((q) => {
    const path = itemPath(q.name), was = old?.entries.get(path)
    const own = was !== undefined && old?.queries.some((x) => x.name === q.name && x.m === q.m) && fillTarget(old, q.name) === q.table
    const steps = [...q.m.matchAll(/^ {4}(#"(?:[^"]|"")*"|[^\s=]+) = /gm)].map((s) => (s[1][0] === '#' ? s[1].slice(2, -1).replace(/""/g, '"') : s[1]))
    return item(path, own ? was : [entry('IsPrivate', 'l0'), entry('FillEnabled', q.table ? 'l1' : 'l0'), entry('FillObjectType', q.table ? 'sTable' : 'sConnectionOnly'), entry('FillToDataModelEnabled', 'l0'), entry('QueryID', `s${q.id}`), ...(q.table ? [entry('FillTarget', `s${q.table}`), entry('FillTargetNameCustomized', 'l1')] : [])].join('')) +
      (own ? [...old!.entries].filter(([k]) => k.startsWith(`${path}/`)).map(([k, v]) => item(k, v)).join('') : steps.map((s) => item(`${path}/${encodeURIComponent(s)}`, '')).join(''))
  }).join('')
  const enc = new TextEncoder()
  const permissions = enc.encode(`${bom}${HEAD}<PermissionList ${NS}><CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>true</FirewallEnabled></PermissionList>`)
  const local = enc.encode(`${bom}${HEAD}<LocalPackageMetadataFile ${NS}><Items><Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation>${old?.common ? `<StableEntries>${old.common}</StableEntries>` : '<StableEntries />'}</Item>${items}</Items></LocalPackageMetadataFile>`)
  const empty = new Uint8Array(22)
  empty.set([0x50, 0x4b, 5, 6])
  const u32 = (n: number) => new Uint8Array(new Uint32Array([n]).buffer)
  const metaLength = 4 + 4 + local.length + 4 + empty.length
  const parts = [u32(0), u32(pack.length), pack, u32(permissions.length), permissions, u32(metaLength), u32(0), u32(local.length), local, u32(empty.length), empty, u32(0)]
  const all = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const p of parts) { all.set(p, at); at += p.length }
  return enc.encode(`<?xml version="1.0" encoding="utf-8"?><DataMashup xmlns="${MASHUP_NS}">${toBase64(all)}</DataMashup>`)
}
