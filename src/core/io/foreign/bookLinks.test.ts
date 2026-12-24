/** Formulas to other workbooks in .xls, .xlsb and .ods files. The binary records are put into files Excel wrote (Excel opens the result and shows the same formulas). */
import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { createEngine } from '../../engine'
import { Workbook } from '../../model/workbook'
import { buildCfb, Cfb } from '../cfb'
import { importXlsxFast } from '../fastImport'
import { importXlsx } from '../xlsx'
import { virtualPath } from './bookLinks'
import { convertForeign } from './index'
import { exportOds } from './odsExport'
import { concat } from './package'

const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)))
const u8 = (...n: number[]) => Uint8Array.from(n), u16 = (...n: number[]) => u8(...n.flatMap((x) => [x & 255, (x >> 8) & 255])), u32 = (...n: number[]) => u16(...n.flatMap((x) => [x & 0xffff, (x >>> 16) & 0xffff])), f64 = (n: number) => new Uint8Array(new Float64Array([n]).buffer)
const chars = (s: string) => u16(...[...s].map((c) => c.charCodeAt(0)))
const join = (...p: Uint8Array[]) => concat(p)

/** Cells B7, B10, B11, B12, B13 of the sheet "Calc sheet" get these formulas (as programs, by file version). */
const ROWS = [6, 9, 10, 11, 12]
const row = (n: number, wide: boolean) => (wide ? u32(n) : u16(n))
/** '[1]Data'!B3*2, SUM('[1]My sheet'!$A$1:$B$2), '[1]'!Rate, '[1]Data'!Local, '[1]Data:My sheet'!A1 inside COUNT. */
const programs = (wide: boolean, xti: { data: number; mine: number; names: number; both: number }) => [
  join(u8(0x5a), u16(xti.data), row(2, wide), u16(0xc001), u8(0x1e), u16(2), u8(5)),
  join(u8(0x3b), u16(xti.mine), row(0, wide), row(1, wide), u16(0, 1), u8(0x19, 0x10, 0, 0)),
  join(u8(0x59), u16(xti.names), wide ? u32(1) : u16(1, 0)),
  join(u8(0x59), u16(xti.data), wide ? u32(2) : u16(2, 0)),
  join(u8(0x3a), u16(xti.both), row(0, wide), u16(0xc000), u8(0x22, 1, 0, 0))
]

function xls(o: { path?: string; sheet0?: (rows: number[]) => boolean } = {}): Uint8Array {
  const s = new Cfb(fixture('book.xls')).stream('Workbook')!, out: Uint8Array[] = [], sheets: { at: number; was: number }[] = [], begins = new Map<number, number>()
  const rec = (id: number, data: Uint8Array) => { out.push(join(u16(id, data.length), data)) }
  const long = (t: string) => join(u16(t.length), u8(1), chars(t)), short = (t: string) => join(u8(t.length, 1), chars(t)), path = o.path ?? '\x01\x01CMy files\x03it\'s.xls'
  const code = programs(false, { data: 3, mine: 4, names: 5, both: 6 })
  let sub = 0, size = 0
  for (let at = 0; at + 4 <= s.length;) {
    const id = s[at] | (s[at + 1] << 8), n = s[at + 2] | (s[at + 3] << 8), data = s.slice(at + 4, at + 4 + n), from = out.length
    if (id === 0x809) { sub++; begins.set(at, size) }
    if (id === 0x85) { sheets.push({ at: size, was: data[0] | (data[1] << 8) | (data[2] << 16) }); rec(id, data) }
    else if (id === 0x1ae) {
      rec(id, data)
      rec(id, join(u16(2, path.length), u8(1), chars(path), long('Data'), long('My sheet')))
      rec(0x23, join(u16(0, 0, 0), short('Rate'), u16(9), u8(0x3a), u16(0, 0), u16(4, 0)))
      rec(0x23, join(u16(0, 1, 0), short('Local'), u16(0)))
      rec(0x59, u16(2, 0))
      rec(0x5a, join(u8(1, 1), u16(2), u8(1), f64(21)))
      rec(0x5a, join(u8(2, 0), u16(4), u8(1), f64(0.25), u8(4, 1, 0, 0, 0, 0, 0, 0, 0), u8(2), long('né')))
      rec(0x59, u16(2, 1))
      rec(0x5a, join(u8(1, 0), u16(1), u8(16, 42, 0, 0, 0, 0, 0, 0, 0), u8(0), new Uint8Array(8)))
      rec(0x5a, join(u8(1, 0), u16(0), u8(1), f64(1), u8(1), f64(2)))
    } else if (id === 0x17) rec(id, join(u16(7), data.slice(2), u16(1, 0, 0), u16(1, 1, 1), u16(1, 0xfffe, 0xfffe), u16(1, 0, 1)))
    else if (id === 6 && sub === 3 && data[2] === 1 && ROWS.includes(data[0])) { const c = code[ROWS.indexOf(data[0])]; rec(id, join(data.slice(0, 20), u16(c.length), c)) }
    else if (id !== 0x20b && id !== 0xd7 && id !== 0xff) out.push(s.slice(at, at + 4 + n))
    for (let i = from; i < out.length; i++) size += out[i].length
    at += 4 + n
  }
  const stream = join(...out)
  for (const { at, was } of sheets) stream.set(u32(begins.get(was)!), at + 4)
  return join(...buildCfb([{ path: 'Workbook', data: stream }]))
}

async function xlsb(o: { kind?: number } = {}): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(fixture('book.xlsb'))
  const rec = (id: number, ...data: Uint8Array[]) => { const d = join(...data), size: number[] = []; let n = d.length; do { size.push((n & 127) | (n > 127 ? 128 : 0)); n >>= 7 } while (n); return join(id > 127 ? u8((id & 127) | 128, id >> 7) : u8(id), u8(...size), d) }
  const str = (t: string) => join(u32(t.length), chars(t))
  const change = async (path: string, fn: (id: number, data: Uint8Array) => Uint8Array[] | undefined) => {
    const b = await zip.file(path)!.async('uint8array'), out: Uint8Array[] = []
    for (let at = 0; at < b.length;) {
      const from = at
      let id = b[at++], n = 0
      if (id & 128) id = (id & 127) | (b[at++] << 7)
      for (let k = 0; k < 4; k++) { const x = b[at++]; n += (x & 127) << (7 * k); if (!(x & 128)) break }
      out.push(...(fn(id, b.slice(at, at + n)) ?? [b.slice(from, at + n)]))
      at += n
    }
    zip.file(path, join(...out))
  }
  await change('xl/workbook.bin', (id, d) => id === 357 ? [rec(357), rec(355, str('rId77'))] : id === 362 ? [rec(362, u32(7), d.slice(4), u32(1, 0, 0), u32(1, 1, 1), u32(1, -2, -2), u32(1, 0, 1))] : undefined)
  const code = programs(true, { data: 3, mine: 4, names: 5, both: 6 })
  let row = 0
  await change('xl/worksheets/sheet2.bin', (id, d) => {
    if (id === 0) row = d[0]
    return id === 9 && d[0] === 1 && ROWS.includes(row) ? [rec(9, d.slice(0, 18), u32(code[ROWS.indexOf(row)].length), code[ROWS.indexOf(row)], u32(0))] : undefined
  })
  zip.file('xl/externalLinks/externalLink1.bin', join(rec(360, u16(o.kind ?? 0), str('rId1'), u32(0xffffffff)), rec(359, u32(2), str('Data'), str('My sheet')),
    rec(577, str('Rate')), rec(585, u32(9), u8(0x3a), u16(0, 0), u16(4, 0)), rec(586, u16(0), u32(0), u8(0)), rec(587), rec(577, str('Local')), rec(585, u32(0)), rec(586, u16(0), u32(1), u8(0)), rec(587),
    rec(363, u32(0), u8(0)), rec(366, u32(2)), rec(368, u32(1), f64(21)), rec(366, u32(4)), rec(368, u32(0), f64(0.25)), rec(369, u32(1), u8(1)), rec(371, u32(2), str('né')), rec(364),
    rec(363, u32(1), u8(0)), rec(366, u32(0)), rec(368, u32(0), f64(1)), rec(368, u32(1), f64(2)), rec(366, u32(1)), rec(370, u32(0), u8(42)), rec(367, u32(1)), rec(364), rec(588)))
  zip.file('xl/externalLinks/_rels/externalLink1.bin.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///C:\\My%20files\\it\'s.xls" TargetMode="External"/></Relationships>')
  const put = async (path: string, before: string, text: string) => zip.file(path, (await zip.file(path)!.async('string')).replace(before, text + before))
  await put('xl/_rels/workbook.bin.rels', '</Relationships>', '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.bin"/>')
  await put('[Content_Types].xml', '</Types>', '<Override PartName="/xl/externalLinks/externalLink1.bin" ContentType="application/vnd.ms-excel.externalLink"/>')
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

const na = { type: 'error', code: '#N/A' }
const LINK = (path: string) => ({
  path, names: [{ name: 'Rate', refersTo: 'Data!$A$5' }, { name: 'Local', sheet: 'Data' }],
  sheets: [{ name: 'Data', cells: { rows: [2, 4, 4, 4], cols: [1, 0, 1, 2], values: [21, 0.25, true, 'né'] } }, { name: 'My sheet', cells: { rows: [0, 0, 1], cols: [0, 1, 0], values: [1, 2, na] } }]
})
const FORMULAS = ["'[1]Data'!B3*2", "SUM('[1]My sheet'!$A$1:$B$2)", "'[1]'!Rate", "'[1]Data'!Local", "COUNT('[1]Data:My sheet'!A1)"]
const formulas = (wb: Workbook) => ROWS.map((r) => wb.sheets[1].getCell(r, 1)?.formula)

describe('formulas to other workbooks', () => {
  it.each([['.xls', () => Promise.resolve(xls())], ['.xlsb', () => xlsb()]])('%s: formulas, names and the values last read', async (_, make) => {
    const c = (await convertForeign(await make()))!
    for (const wb of [await importXlsx(c.bytes), await importXlsxFast(c.bytes.slice())]) {
      expect(wb.links).toEqual([LINK("C:\\My files\\it's.xls")])
      expect(formulas(wb).map((f) => f?.replace(/^@/, ''))).toEqual(FORMULAS)
    }
    expect(c.lost).toEqual([])
    // They calculate from those values.
    const wb = await importXlsx(c.bytes), engine = createEngine(wb)
    engine.recalculate(true)
    expect(ROWS.map((r) => wb.sheets[1].getValue(r, 1)).filter((_, i) => i !== 3)).toEqual([42, na, 0.25, 1])
  })
  it('data of other programs stays as values', async () => {
    for (const bytes of [xls({ path: 'Server\x03Topic' }), await xlsb({ kind: 1 })]) {
      const c = (await convertForeign(bytes))!, wb = await importXlsx(c.bytes)
      expect([wb.links, formulas(wb), c.lost]).toEqual([[], [undefined, undefined, undefined, undefined, undefined], ['5 formulas with data of other programs or files that could not be read (their values are there)']])
      expect(wb.sheets[1].getValue(9, 1)).toBe(20)
    }
  })
  it('paths as .xls files write them', () => {
    const p = (s: string, old = false) => { const x = virtualPath(s, old); return x && (x.sheet === undefined ? x.path : [x.path, x.sheet]) }
    expect(['\x01\x01Cdir\x03sub\x03Book 1.xls', '\x01\x01@server\x03share\x03a.xls', '\x01a.xls', 'a.xls', '\x01sub\x03a[1].xls', '\x01\x02dir\x03a.xls', '\x01\x04\x04a.xls', '\x01\x05\x14https://x.com/d/a.xls', '\x01\x06a.xls', 'Excel\x03Topic', ' ', '\0'].map((s) => p(s)))
      .toEqual(['C:\\dir\\sub\\Book 1.xls', '\\\\server\\share\\a.xls', 'a.xls', 'a.xls', 'sub\\a[1].xls', '\\dir\\a.xls', '..\\..\\a.xls', 'https://x.com/d/a.xls', 'a.xls', undefined, undefined, undefined])
    expect([p('\x01\x01Cdir\x03[a.xls]Sheet 1', true), p('\x01[a.xls]S', true), p('\x01a.xls', true)]).toEqual([['C:\\dir\\a.xls', 'Sheet 1'], ['a.xls', 'S'], 'a.xls'])
  })
  it('Excel 5: a record for each sheet', async () => {
    const s = new Cfb(fixture('book95.xls')).stream('Book')!, out: Uint8Array[] = [], sheets: { at: number; was: number }[] = [], begins = new Map<number, number>()
    const ascii = (t: string) => u8(...[...t].map((c) => c.charCodeAt(0))), rec = (id: number, d: Uint8Array) => { out.push(join(u16(id, d.length), d)) }
    let sub = 0, size = 0, done = false, own = 0
    for (let at = 0; at + 4 <= s.length;) {
      const id = s[at] | (s[at + 1] << 8), n = s[at + 2] | (s[at + 3] << 8), data = s.slice(at + 4, at + 4 + n), from = out.length
      if (id === 0x809) { sub++; begins.set(at, size) }
      if (id === 0x85) sheets.push({ at: size, was: data[0] | (data[1] << 8) | (data[2] << 16) })
      // Ends the lists in front of the cells of the first sheet.
      if (sub === 2 && id === 0x200) {
        for (const [sheet, value] of [['Data', 21], ['My sheet', 4]] as const) {
          const to = `\x01\x01Cdir\x03[old.xls]${sheet}`
          rec(0x17, join(u8(to.length), ascii(to)))
          rec(0x59, u16(1))
          rec(0x5a, join(u8(1, 1), u16(2), u8(1), f64(value)))
        }
        rec(0x17, join(u8(14), ascii('\x01\x01Cdir\x03old.xls')))
        rec(0x23, join(u16(0, 0, 0), u8(4), ascii('Rate')))
      }
      if (sub === 2 && id === 0x17) own++
      const cell = (c: number, code: Uint8Array) => rec(6, join(u16(1, c, 15), f64(c), u16(0), u32(0), u16(code.length), code))
      if (sub === 2 && !done && id === 6 && data[0] === 1 && data[2] === 5) {
        done = true
        cell(5, join(u8(0x5a), u16(own + 2), new Uint8Array(8), u16(0, 0), u16(0xc002), u8(1)))
        cell(6, join(u8(0x59), u16(own + 3), new Uint8Array(8), u16(1), new Uint8Array(12)))
      } else out.push(s.slice(at, at + 4 + n))
      for (let i = from; i < out.length; i++) size += out[i].length
      at += 4 + n
    }
    const stream = join(...out)
    for (const { at, was } of sheets) stream.set(u32(begins.get(was)!), at + 4)
    const c = (await convertForeign(join(...buildCfb([{ path: 'Book', data: stream }]))))!, wb = await importXlsx(c.bytes)
    expect([wb.sheets[0].getCell(1, 5)?.formula, wb.sheets[0].getCell(1, 6)?.formula]).toEqual(["'[1]My sheet'!B3", "'[1]'!Rate"])
    expect(wb.links).toEqual([{ path: 'C:\\dir\\old.xls', names: [{ name: 'Rate' }], sheets: [{ name: 'Data', cells: { rows: [2], cols: [1], values: [21] } }, { name: 'My sheet', cells: { rows: [2], cols: [1], values: [4] } }] }])
  })
  it('.ods files hold them, with the values', async () => {
    const wb = new Workbook(), s = wb.sheets[0]
    createEngine(wb)
    wb.links = [{ path: 'C:\\never used.xlsx', sheets: [{ name: 'S' }], names: [] }, { ...LINK("C:\\My files\\it's.xls") } as never, { path: 'sub\\b.ods', sheets: [{ name: 'Unread' }], names: [] }]
    const typed = ["'[2]Data'!B3*2", "SUM('[2]My sheet'!$A$1:$B$2)", "'[2]'!Rate", "'[2]Data'!Local", "COUNT('[2]Data:My sheet'!A1)", "'[3]Unread'!A1", "'[2]Data'!A5:A5&\"x\""]
    wb.transact('t', () => { typed.forEach((formula, r) => wb.setCell(s.id, r, 0, { value: null, formula })); wb.setNames([{ name: 'There', formula: "'[2]Data'!$C$5" }]) })
    const out = await exportOds(wb), content = await (await JSZip.loadAsync(out.bytes)).file('content.xml')!.async('string')
    expect(content.replace(/&(?:apos|#39);/g, "'")).toContain(`"of:=['file:///C:/My%20files/it%27s.xls'#$Data.B3]*2"`)
    expect(out.lost).toEqual(['1 formula (its value is there)'])
    const c = (await convertForeign(out.bytes))!, back = await importXlsx(c.bytes)
    expect(typed.map((_, r) => back.sheets[0].getCell(r, 0)?.formula)).toEqual(["'[1]Data'!B3*2", "SUM('[1]My sheet'!$A$1:$B$2)", "'[1]Data'!$A$5", '#REF!', "COUNT('[1]Data:My sheet'!A1)", undefined, "'[1]Data'!A5:A5&\"x\""])
    expect(back.sheets.length).toBe(1)
    expect(back.names.map((n) => n.formula)).toEqual(["'[1]Data'!$C$5"])
    expect(back.links).toEqual([{ ...LINK("C:\\My files\\it's.xls"), names: [] }])
    expect(back.sheets[0].getValue(0, 0)).toBe(42)
  })
})
