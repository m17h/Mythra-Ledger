/** What a file is by its contents. Names lie: many programs write .xlsx files (or web pages) called .xls. */
import { Cfb, isCfb } from '../cfb'
import { readCentralDirectory } from '../fast/zipReader'

export type FileKind = 'xlsx' | 'xlsb' | 'xls' | 'ods' | 'encrypted' | 'unknown'
const ZIP = [0x50, 0x4b, 3, 4]

export function fileKind(bytes: Uint8Array): FileKind {
  if (isCfb(bytes)) {
    let cfb: Cfb
    try { cfb = new Cfb(bytes) } catch { return 'xls' }
    if (cfb.has('EncryptedPackage')) return 'encrypted'
    const book = cfb.stream('Workbook') ?? cfb.stream('Book')
    return !book ? 'unknown' : hasFilePass(book) ? 'encrypted' : 'xls'
  }
  if (!ZIP.every((x, i) => bytes[i] === x)) return 'unknown'
  let names: ReadonlyMap<string, unknown>
  try { names = readCentralDirectory(bytes) } catch { return 'xlsx' }
  return names.has('xl/workbook.bin') ? 'xlsb' : names.has('content.xml') && !names.has('xl/workbook.xml') ? 'ods' : 'xlsx'
}

/** A workbook stream whose records are encrypted says so among its first ones. */
export function hasFilePass(book: Uint8Array): boolean {
  for (let at = 0, n = 0; at + 4 <= book.length && n < 32; n++) {
    const id = book[at] | (book[at + 1] << 8)
    if (id === 0x2f) return true
    if (id === 0x0a) return false
    at += 4 + (book[at + 2] | (book[at + 3] << 8))
  }
  return false
}
