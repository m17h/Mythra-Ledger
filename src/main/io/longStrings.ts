/** Compatibility save paths have no block-render warnings: inspect XML cooperatively before ZIP. */
import type { PackagePart } from './zipWriter'
import { relationships, startTags } from '../../core/io/fast/scanPackage'
import { SheetScanner, K_STR, K_SST } from '../../core/io/fast/sheetScanner'
import { parseSharedStrings } from '../../core/io/fast/xmlText'
import { inflateChunks, inflateText, readCentralDirectory, resolveTarget } from '../../core/io/fast/zipReader'
import { colToLetters } from '../../core/model/address'
import { longStringNotice, type SheetLongStrings } from '../../core/io/longStrings'

async function inspect(workbook: string, rels: string, shared: string, chunks: (path: string) => AsyncIterable<Uint8Array>): Promise<string | undefined> {
  const targets = relationships(rels), sst = parseSharedStrings(shared), warnings: SheetLongStrings[] = []
  for (const [i, sheet] of startTags(workbook, 'sheet').entries()) {
    const target = targets.get(sheet['r:id'])?.target
    if (!target) continue
    const warning: SheetLongStrings = { sheet: sheet.name, count: 0, cells: [] }
    const scanner = new SheetScanner({ sheet: i, onSlab: slab => {
      for (let n = 0; n < slab.n; n++) {
        const text = slab.kind[n] === K_STR ? slab.strings[slab.str[n]] : slab.kind[n] === K_SST ? sst[slab.num[n]] : undefined
        if (text !== undefined && text.length > 32767) {
          warning.count++
          if (warning.cells.length < 20) warning.cells.push({ address: colToLetters(slab.cols[n]) + (slab.rows[n] + 1), length: text.length })
        }
      }
    } })
    const dec = new TextDecoder()
    for await (const chunk of chunks(resolveTarget('xl/workbook.xml', target))) {
      scanner.push(dec.decode(chunk, { stream: true }))
      await new Promise<void>(resolve => setImmediate(resolve))
    }
    scanner.push(dec.decode()); scanner.end()
    if (warning.count) warnings.push(warning)
  }
  return longStringNotice(warnings)
}
export async function noticeForParts(parts: PackagePart[]): Promise<string | undefined> {
  const files = new Map(parts.map(p => [p.name, Array.isArray(p.data) ? p.data : [p.data]]))
  const text = (path: string) => { const dec = new TextDecoder(); return (files.get(path) ?? []).map(b => dec.decode(b, { stream: true })).join('') + dec.decode() }
  return inspect(text('xl/workbook.xml'), text('xl/_rels/workbook.xml.rels'), text('xl/sharedStrings.xml'), async function* (path) { yield* files.get(path) ?? [] })
}
export async function noticeForBytes(bytes: Uint8Array): Promise<string | undefined> {
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) return undefined
  const entries = readCentralDirectory(bytes)
  return inspect(await inflateText(bytes, entries.get('xl/workbook.xml')), await inflateText(bytes, entries.get('xl/_rels/workbook.xml.rels')), await inflateText(bytes, entries.get('xl/sharedStrings.xml')), async function* (path) {
    const entry = entries.get(path)
    if (entry) yield* inflateChunks(bytes, entry)
  })
}
