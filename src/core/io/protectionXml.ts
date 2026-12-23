/** Protection in OOXML: sheets, edit ranges, the workbook, the password to modify, "marked as final". */
import { formatRange, parseRange, type RangeAddress } from '../model/address'
import type { FileSharing, PasswordCheck, ProtectedRange, SheetProps, SheetProtection, WorkbookProps, WorkbookProtection } from '../model/types'
import { newId } from '../model/workbook'
import type { Permission } from '../model/protection'
import { elements, escapeXml } from './ooxml'
import type { XlsxPart } from './xlsx'

/** Attribute per permission; "1" locks it. The second value is what a missing attribute means. */
const ATTRS: readonly (readonly [string, Permission, '0' | '1'])[] = [
  ['objects', 'allowEditObjects', '0'], ['scenarios', 'allowEditScenarios', '0'], ['formatCells', 'allowFormatCells', '1'], ['formatColumns', 'allowFormatColumns', '1'],
  ['formatRows', 'allowFormatRows', '1'], ['insertColumns', 'allowInsertColumns', '1'], ['insertRows', 'allowInsertRows', '1'], ['insertHyperlinks', 'allowInsertHyperlinks', '1'],
  ['deleteColumns', 'allowDeleteColumns', '1'], ['deleteRows', 'allowDeleteRows', '1'], ['selectLockedCells', 'allowSelectLockedCells', '0'], ['sort', 'allowSort', '1'],
  ['autoFilter', 'allowAutoFilter', '1'], ['pivotTables', 'allowPivotTables', '1'], ['selectUnlockedCells', 'allowSelectUnlockedCells', '0']
]
const on = (v: string | undefined) => v === '1' || v === 'true'

function passwordFrom(a: Record<string, string>, prefix = '', legacy = 'password'): PasswordCheck | undefined {
  const name = (s: string) => (prefix ? prefix + s[0].toUpperCase() + s.slice(1) : s)
  const old = a[legacy], hash = a[name('hashValue')]
  if (hash) return { algorithm: a[name('algorithmName')] ?? '', hash, ...(a[name('saltValue')] !== undefined ? { salt: a[name('saltValue')] } : {}), ...(a[name('spinCount')] !== undefined ? { spin: Number(a[name('spinCount')]) || 0 } : {}), ...(old ? { also: old } : {}) }
  // "0000" is what some writers put when there is no password.
  return old && !/^0+$/.test(old) ? { legacy: old } : undefined
}
function passwordAttrs(p: PasswordCheck | undefined, prefix = '', legacy = 'password'): string {
  if (!p) return ''
  if ('legacy' in p) return ` ${legacy}="${escapeXml(p.legacy)}"`
  const name = (s: string) => (prefix ? prefix + s[0].toUpperCase() + s.slice(1) : s)
  return `${p.also ? ` ${legacy}="${escapeXml(p.also)}"` : ''} ${name('algorithmName')}="${escapeXml(p.algorithm)}" ${name('hashValue')}="${escapeXml(p.hash)}"${p.salt !== undefined ? ` ${name('saltValue')}="${escapeXml(p.salt)}"` : ''}${p.spin !== undefined ? ` ${name('spinCount')}="${p.spin}"` : ''}`
}

/** `xml`: a worksheet without its cells (or with them). */
export function readSheetProtection(xml: string): Pick<SheetProps, 'protection' | 'protectedRanges'> {
  const out: Pick<SheetProps, 'protection' | 'protectedRanges'> = {}
  const a = elements(xml, 'sheetProtection')[0]?.attrs
  if (a) {
    const p: SheetProtection = { enabled: on(a.sheet) }
    const password = passwordFrom(a)
    if (password) p.password = password
    for (const [attr, key, missing] of ATTRS) {
      const allowed = !on(a[attr] ?? missing)
      if (key === 'allowSelectLockedCells' || key === 'allowSelectUnlockedCells') { if (!allowed) p[key] = false } else if (allowed) p[key] = true
    }
    out.protection = p
  }
  const ranges = elements(xml, 'protectedRange').flatMap((r): ProtectedRange[] => {
    const list = (r.attrs.sqref ?? '').split(/\s+/).map((s) => parseRange(s)).filter((x): x is RangeAddress => !!x)
    if (!list.length) return []
    const password = passwordFrom(r.attrs)
    const sd = r.attrs.securityDescriptor ?? elements(r.body, 'securityDescriptor')[0]?.body
    return [{ id: newId('range'), name: r.attrs.name ?? '', ranges: list, ...(password ? { password } : {}), ...(sd ? { securityDescriptor: sd } : {}) }]
  })
  if (ranges.length) out.protectedRanges = ranges
  return out
}

/** <sheetProtection> and <protectedRanges>, which stand side by side after the cells. */
export function sheetProtectionXml(p: SheetProps): string {
  const q = p.protection
  let xml = ''
  if (q) {
    const legacy = !q.password && q.passwordHash && /^[\dA-F]{1,4}$/i.test(q.passwordHash) ? ({ legacy: q.passwordHash } as const) : undefined
    xml = `<sheetProtection${passwordAttrs(q.password ?? legacy)}${q.enabled ? ' sheet="1"' : ''}`
    for (const [attr, key, missing] of ATTRS) {
      const select = key === 'allowSelectLockedCells' || key === 'allowSelectUnlockedCells'
      const value = (select ? q[key] !== false : q[key] === true) ? '0' : '1'
      if (value !== missing) xml += ` ${attr}="${value}"`
    }
    xml += '/>'
  }
  if (p.protectedRanges?.length) {
    xml += `<protectedRanges>${p.protectedRanges.map((r) => `<protectedRange${passwordAttrs(r.password)} sqref="${r.ranges.map(formatRange).join(' ')}" name="${escapeXml(r.name)}"${r.securityDescriptor ? ` securityDescriptor="${escapeXml(r.securityDescriptor)}"` : ''}/>`).join('')}</protectedRanges>`
  }
  return xml
}

const BOOK_ATTRS = new Set(['lockStructure', 'lockWindows', 'workbookPassword', 'workbookAlgorithmName', 'workbookHashValue', 'workbookSaltValue', 'workbookSpinCount'])

export function readBookProtection(xml: string): Pick<WorkbookProps, 'protection' | 'fileSharing'> {
  const out: Pick<WorkbookProps, 'protection' | 'fileSharing'> = {}
  const w = elements(xml, 'workbookProtection')[0]?.attrs
  if (w) {
    const password = passwordFrom(w, 'workbook', 'workbookPassword')
    const extra = Object.fromEntries(Object.entries(w).filter(([k]) => !BOOK_ATTRS.has(k) && !k.includes(':')))
    const p: WorkbookProtection = { structure: on(w.lockStructure), ...(on(w.lockWindows) ? { windows: true } : {}), ...(password ? { password } : {}), ...(Object.keys(extra).length ? { extra } : {}) }
    if (p.structure || p.windows || p.password || p.extra) out.protection = p
  }
  const f = elements(xml, 'fileSharing')[0]?.attrs
  if (f) {
    const password = passwordFrom(f, '', 'reservationPassword')
    const s: FileSharing = { ...(on(f.readOnlyRecommended) ? { readOnlyRecommended: true } : {}), ...(password ? { password } : {}), ...(f.userName ? { userName: f.userName } : {}) }
    if (s.password || s.readOnlyRecommended) out.fileSharing = s
  }
  return out
}

/** workbook.xml with <fileSharing> and <workbookProtection> as the model has them. */
export function withBookProtection(xml: string, props: WorkbookProps): string {
  const s = props.fileSharing, p = props.protection
  const put = (text: string, before: RegExp) => { xml = xml.replace(before, (m) => text + m) }
  if (s) put(`<fileSharing${s.readOnlyRecommended ? ' readOnlyRecommended="1"' : ''}${s.userName ? ` userName="${escapeXml(s.userName)}"` : ''}${passwordAttrs(s.password, '', 'reservationPassword')}/>`, /<(?:workbookPr|bookViews|sheets)\b/)
  if (p) put(`<workbookProtection${passwordAttrs(p.password, 'workbook', 'workbookPassword')}${p.structure ? ' lockStructure="1"' : ''}${p.windows ? ' lockWindows="1"' : ''}${Object.entries(p.extra ?? {}).map(([k, v]) => ` ${k}="${escapeXml(v)}"`).join('')}/>`, /<(?:bookViews|sheets)\b/)
  return xml
}

// ----- marked as final: a custom document property, in a part of its own ------------------------------

const CUSTOM = 'docProps/custom.xml'
const CUSTOM_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties'
const CUSTOM_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties'
const CUSTOM_TYPE = 'application/vnd.openxmlformats-officedocument.custom-properties+xml'
const isFinalMark = (name: string | undefined) => name?.toLowerCase() === '_markasfinal'

export const readFinal = (customXml: string | undefined): boolean =>
  !!customXml && elements(customXml, 'property').some((p) => isFinalMark(p.attrs.name) && /<(?:[\w.-]+:)?bool\b[^>]*>\s*(?:true|1)\s*</.test(p.body))

/** Set or clear the mark in finished package parts; other document properties stay. */
export function applyFinal(parts: XlsxPart[], final: boolean): XlsxPart[] {
  const dec = new TextDecoder(), enc = new TextEncoder()
  const textOf = (name: string) => { const p = parts.find((x) => x.name === name); return p && !Array.isArray(p.data) ? dec.decode(p.data) : undefined }
  const set = (name: string, text: string) => {
    const p = parts.find((x) => x.name === name)
    if (p) p.data = enc.encode(text)
    else parts.push({ name, data: enc.encode(text) })
  }
  const old = textOf(CUSTOM)
  if (!final && (old === undefined || !elements(old, 'property').some((p) => isFinalMark(p.attrs.name)))) return parts
  const rest = elements(old ?? '', 'property').filter((p) => !isFinalMark(p.attrs.name))
  if (final) {
    const pid = Math.max(1, ...rest.map((p) => Number(p.attrs.pid) || 1)) + 1
    const mark = `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid}" name="_MarkAsFinal"><vt:bool xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">true</vt:bool></property>`
    if (old !== undefined) set(CUSTOM, withoutMark(old).replace(/<\/(?:[\w.-]+:)?Properties>\s*$|<((?:[\w.-]+:)?Properties)\b([^>]*)\/>\s*$/, (m, open?: string, attrs?: string) => (open ? `<${open}${attrs}>${mark}</${open}>` : prefixedMark(mark, m) + m)))
    else {
      set(CUSTOM, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="${CUSTOM_NS}">${mark}</Properties>`)
      set('[Content_Types].xml', textOf('[Content_Types].xml')!.replace('</Types>', `<Override PartName="/${CUSTOM}" ContentType="${CUSTOM_TYPE}"/></Types>`))
      set('_rels/.rels', textOf('_rels/.rels')!.replace('</Relationships>', `<Relationship Id="rIdCellarCustom" Type="${CUSTOM_REL}" Target="${CUSTOM}"/></Relationships>`))
    }
  } else set(CUSTOM, withoutMark(old!))
  // Excel also sets the status, and clears it with the mark.
  const core = textOf('docProps/core.xml')
  if (core) {
    const plain = core.replace(/<cp:contentStatus>[^<]*<\/cp:contentStatus>/, (m) => (final || /Final/.test(m) ? '' : m))
    set('docProps/core.xml', final ? plain.replace('</cp:coreProperties>', '<cp:contentStatus>Final</cp:contentStatus></cp:coreProperties>') : plain)
  }
  return parts
}
const withoutMark = (xml: string) => elements(xml, 'property').filter((p) => isFinalMark(p.attrs.name)).reduce((x, p) => x.replace(p.source, ''), xml)
/** Our element under the prefix the file uses for its own. */
const prefixedMark = (mark: string, end: string) => { const p = /^<\/([\w.-]+:)/.exec(end)?.[1]; return p ? mark.replace('<property', `<${p}property`).replace('</property', `</${p}property`) : mark }

