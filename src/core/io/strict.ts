/**
 * Files in the "Strict Open XML" format: the same parts with other namespace names, some numbers
 * written with their unit, and dates as text. They are turned into the usual (transitional) form
 * before anything reads them, so that everything in them is read and kept like in any other file.
 */
import JSZip from 'jszip'
import { jsDateToSerial } from '../model/dates'
import { inflateText, readCentralDirectory } from './fast/zipReader'

const STRICT = 'http://purl.oclc.org/ooxml/', USUAL = 'http://schemas.openxmlformats.org/'
/** Last parts of names that are written in another way besides their place. */
const RENAMED: Record<string, string> = { extendedProperties: 'extended-properties', customProperties: 'custom-properties' }

/** `http://purl.oclc.org/ooxml/drawingml/chart` -> `http://schemas.openxmlformats.org/drawingml/2006/chart`. */
export function usualName(name: string): string {
  const [area, ...rest] = name.slice(STRICT.length).split('/')
  if (!rest.length) return name
  return `${USUAL}${[area, '2006', ...rest.slice(0, -1), RENAMED[rest[rest.length - 1]] ?? rest[rest.length - 1]].join('/')}`
}

/** Percentages of charts are whole numbers without a sign, all others count thousandths. */
const PLAIN_PERCENT = /^(?:[\w.-]+:)?(?:gapWidth|gapDepth|overlap|holeSize|hPercent|depthPercent|thickness|bubbleScale|secondPieSize|lblOffset)$/

/** A cell's date text -> serial; times without a zone are wall-clock. */
function serial(iso: string): number | null {
  const t = /[zZ]|[+-]\d\d:?\d\d$/.test(iso) || !iso.includes('T') ? iso : iso + 'Z'
  const d = new Date(/^\d\d:\d\d/.test(t) ? `1899-12-31T${t.replace(/[zZ]?$/, 'Z')}` : t)
  return Number.isNaN(d.getTime()) ? null : jsDateToSerial(d)
}

/** One part (XML, relationships or VML) in the usual form. */
export function usualXml(name: string, xml: string): string {
  let out = xml.replace(/(=["'])(http:\/\/purl\.oclc\.org\/ooxml\/[^"'<\s]*)/g, (_m, q: string, n: string) => q + usualName(n))
  if (name === 'xl/workbook.xml') out = out.replace(/(<(?:[\w.-]+:)?workbook\b[^>]*?)\s+conformance="[^"]*"/, '$1')
  if (/^xl\/worksheets\/[^/]*$/.test(name) && out.includes('t="d"')) {
    out = out.replace(/(<(?:[\w.-]+:)?c\b[^>]*?)\s+t="d"([^>]*>(?:<(?:[\w.-]+:)?f\b[^>]*(?:\/>|>[^<]*<\/(?:[\w.-]+:)?f>))?<(?:[\w.-]+:)?v>)([^<]*)(<)/g, (all, open: string, mid: string, text: string, end: string) => {
      const n = serial(text.trim())
      return n === null ? all : `${open}${mid}${n}${end}`
    })
  } else if (/^xl\/(?:charts|drawings|theme|diagrams|chartsheets)\//.test(name) && /="-?[\d.]+%"/.test(out)) {
    out = out.replace(/<([^\s/>!?]+)((?:\s+[^\s=>]+="[^"]*")+)/g, (all, tag: string, attrs: string) => (attrs.includes('%"')
      ? `<${tag}${attrs.replace(/="(-?\d+(?:\.\d+)?)%"/g, (_m, n: string) => `="${PLAIN_PERCENT.test(tag) ? Number(n) : Math.round(Number(n) * 1000)}"`)}`
      : all))
  }
  return out
}

/** The file itself, unless it is a strict one. */
export async function fromStrict(bytes: Uint8Array): Promise<Uint8Array> {
  let book: string
  try { book = await inflateText(bytes, readCentralDirectory(bytes).get('xl/workbook.xml')) } catch { return bytes } // the importers say what is wrong with it
  if (!book.includes(`${STRICT}spreadsheetml/main`)) return bytes
  const zip = await JSZip.loadAsync(bytes, { checkCRC32: true })
  for (const [name, f] of Object.entries(zip.files)) if (!f.dir && /\.(?:xml|rels|vml)$/i.test(name)) zip.file(name, usualXml(name, await f.async('string')))
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}
