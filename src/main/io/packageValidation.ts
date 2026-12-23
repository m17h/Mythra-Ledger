/** Validation of OOXML package parts received over IPC (Electron-free; shared by main and io-host). */
import type { XlsxPart } from '../../core/io/xlsx'

/** Zip archives without ZIP64 end at 65,535 entries; files from Excel can have thousands of parts. */
const MAX_PARTS = 60_000
const PART_NAME = /^(?:\[Content_Types\]\.xml|[A-Za-z0-9_\-.]+(?:\/[A-Za-z0-9_\-.[\]]+)*)$/

/** Names are relative zip entry names (no traversal), data are bytes or byte chunks. */
export function validPackageParts(parts: unknown, allowHost = false): XlsxPart[] {
  if (!Array.isArray(parts) || !parts.length) throw new Error('Expected workbook package parts')
  if (parts.length > MAX_PARTS) throw new Error(`Workbook has ${parts.length} parts; the current limit is ${MAX_PARTS}`)
  const names = new Set<string>()
  return parts.map((p: unknown) => {
    const part = p as { name?: unknown; data?: unknown; store?: unknown; hostSheet?: unknown }
    if (!part || typeof part.name !== 'string' || part.name.length > 512 || !PART_NAME.test(part.name) || part.name.split('/').some(s => s === '..' || s === '.') || names.has(part.name)) throw new Error('Invalid package part name')
    names.add(part.name)
    const data = part.data
    if (!(data instanceof Uint8Array) && !(Array.isArray(data) && data.length <= 1_000_000 && data.every(c => c instanceof Uint8Array))) throw new Error('Invalid package part data')
    const out: XlsxPart = { name: part.name, data: data as Uint8Array | Uint8Array[], store: part.store === true }
    if (part.hostSheet !== undefined) {
      if (!allowHost || typeof part.hostSheet !== 'string' || part.hostSheet.length > 200) throw new Error('Invalid package part')
      out.hostSheet = part.hostSheet
    }
    return out
  })
}
