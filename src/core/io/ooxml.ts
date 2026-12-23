// ExcelJS already depends on JSZip. This browser-safe adapter patches features
// its public model discards; no filesystem, Node Buffer, or DOMParser required.
import JSZip from 'jszip'
export const escapeXml = (s: unknown): string => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;')
export const unescapeXml = (s: string): string => s.replace(/&(#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (_, code: string) => code[0] === '#' ? String.fromCodePoint(parseInt(code.slice(code[1] === 'x' ? 2 : 1), code[1] === 'x' ? 16 : 10)) : ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[code] ?? ''))
export function attributes(text: string): Record<string, string> {
  return Object.fromEntries([...text.matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map(m => [m[1], unescapeXml(m[2] ?? m[3])]))
}
export function elements(xml: string, tag: string): { attrs: Record<string, string>; body: string; source: string }[] {
  const pattern = new RegExp(`<(?:(?:[\\w.-]+):)?${tag}\\b([^>]*?)(?:\\s*\\/>|>([\\s\\S]*?)<\\/(?:(?:[\\w.-]+):)?${tag}\\s*>)`, 'g')
  return [...xml.matchAll(pattern)].map(m => ({ attrs: attributes(m[1]), body: m[2] ?? '', source: m[0] }))
}
function relativePath(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const parts = base.split('/'); parts.pop()
  for (const part of target.split('/')) { if (part === '..') parts.pop(); else if (part && part !== '.') parts.push(part) }
  return parts.join('/')
}
export async function openXml(data: Uint8Array, checkCRC32 = false) {
  const zip = await JSZip.loadAsync(data, { checkCRC32 })
  const workbook = await zip.file('xl/workbook.xml')!.async('string')
  const rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string')
  const relationships = Object.fromEntries(elements(rels, 'Relationship').map(r => [r.attrs.Id, relativePath('xl/workbook.xml', r.attrs.Target)]))
  // Chart, dialog and macro sheets have a tab but no cells: no path (io/preserve keeps them).
  const foreign = new Set(elements(rels, 'Relationship').filter(r => /\/(?:chartsheet|dialogsheet|\w*[mM]acrosheet)$/.test(r.attrs.Type ?? '')).map(r => r.attrs.Id))
  const sheets = elements(workbook, 'sheet').map(s => ({ name: s.attrs.name, state: s.attrs.state, path: (foreign.has(s.attrs['r:id']) ? undefined : relationships[s.attrs['r:id']]) as string }))
  return { zip, workbook, sheets }
}
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
/**
 * ExcelJS matches element names literally, so SpreadsheetML written with a namespace prefix
 * (<x:worksheet xmlns:x="…/main">, common from .NET writers) reads as empty. Rewrite such a part to
 * the default namespace before handing it to ExcelJS.
 */
export function unprefixMain(xml: string): string {
  const m = /xmlns:([\w.-]+)="http:\/\/schemas\.openxmlformats\.org\/spreadsheetml\/2006\/main"/.exec(xml)
  if (!m) return xml
  const p = m[1].replace(/[.]/g, '\\.')
  return xml.replace(new RegExp(`<(/?)${p}:`, 'g'), '<$1').replace(m[0], `xmlns="${MAIN_NS}"`)
}

/**
 * Take notes and their legacy drawings out of a package before ExcelJS loads it. The importers read
 * notes themselves; ExcelJS only fails on what it finds there (sloppy VML such as a bare <br>,
 * drawings of form controls, comment threads). True when something was removed.
 */
export async function withoutNotes(zip: JSZip): Promise<boolean> {
  const parts = zip.file(/^xl\/(?:comments[^/]*\.xml|drawings\/[^/]*\.vml)$/i)
  if (!parts.length) return false
  for (const f of parts) zip.remove(f.name)
  for (const f of zip.file(/^xl\/worksheets\/_rels\/[^/]*\.rels$/)) {
    const xml = await f.async('string')
    zip.file(f.name, xml.replace(/<(?:[\w.-]+:)?Relationship\b[^>]*\bType="[^"]*\/(?:comments|vmlDrawing)"[^>]*?(?:\/>|>\s*<\/(?:[\w.-]+:)?Relationship>)/g, ''))
  }
  return true
}
