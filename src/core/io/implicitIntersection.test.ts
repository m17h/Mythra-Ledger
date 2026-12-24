/**
 * "@" and dynamic arrays between files and the model. fixtures/formulas.xlsx was made by Excel (ordinary, dynamic
 * and Ctrl+Shift+Enter formulas); fixtures/formulas.json holds what Excel shows for each of its formulas after
 * calculating everything anew: [cell, formula with "@", value, kind]. Made with scripts/excel/oracle.ps1.
 */
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import JSZip from 'jszip'
import { beforeAll, describe, expect, it } from 'vitest'
import { setCellInput, setRangeInputs } from '../commands'
import { createEngine } from '../engine'
import { parseAddress } from '../model/address'
import { Workbook } from '../model/workbook'
import { importXlsxFast } from './fastImport'
import { exportOds } from './foreign/odsExport'
import { META_MARKER } from './fileFormulas'
import { exportLeanPackage } from './save/prepare'
import { concatParts } from './sheetWriter'
import { exportXlsx, importXlsx } from './xlsx'

type Answer = [at: string, formula: string, value: unknown, kind?: 'array' | 'dynamic']
const file = new Uint8Array(readFileSync(resolve(import.meta.dirname, 'fixtures/formulas.xlsx')))
const ANSWERS: Answer[] = JSON.parse(readFileSync(resolve(import.meta.dirname, 'fixtures/formulas.json'), 'utf8'))

const open = { classic: (b: Uint8Array) => importXlsx(b), fast: (b: Uint8Array) => importXlsxFast(b) }
const save = {
  classic: (wb: Workbook) => exportXlsx(wb),
  lean: async (wb: Workbook) => {
    const zip = new JSZip()
    for (const p of await exportLeanPackage(wb)) zip.file(p.name, Array.isArray(p.data) ? concatParts(new Uint8Array(0), p.data, new Uint8Array(0)) : p.data)
    return zip.generateAsync({ type: 'uint8array' })
  }
}

const plainValue = (v: unknown) => (v && typeof v === 'object' ? { e: (v as { code: string }).code } : (v ?? null))
const cellOf = (wb: Workbook, at: string) => { const [s, a] = at.split('!'), p = parseAddress(a)!; return wb.getSheetByName(s)!.getCell(p.row, p.col) }

/** What the workbook shows after a full recalculation, in the form of ANSWERS. */
function shown(wb: Workbook): Record<string, unknown> {
  const engine = createEngine(wb)
  engine.recalculate()
  const out: Record<string, unknown> = {}
  for (const [at] of ANSWERS) { const c = cellOf(wb, at); out[at] = [c?.formula, plainValue(c?.value)] }
  return out
}
// Excel leaves out the table's name inside the table, and shows a Ctrl+Shift+Enter formula in each of its cells.
const EXPECTED = Object.fromEntries(ANSWERS.map(([at, f, v]) => [at, [/^Cse!B[23]$/.test(at) ? undefined : at.startsWith('Data!') ? f.replace(/\[@?Qty\]/g, 'Sales$&') : f, v]]))

/** The formulas of a file: cell -> [cm present, attributes, text]. */
async function formulasOf(bytes: Uint8Array): Promise<Map<string, { cm: boolean; array: boolean; ref?: string; text: string }>> {
  const zip = await JSZip.loadAsync(bytes)
  const book = await zip.file('xl/workbook.xml')!.async('string'), rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string')
  const out = new Map<string, { cm: boolean; array: boolean; ref?: string; text: string }>()
  for (const [tag] of book.matchAll(/<sheet [^>]*>/g)) {
    const name = /name="([^"]*)"/.exec(tag)![1], id = /r:id="([^"]*)"/.exec(tag)![1]
    const rel = rels.match(/<Relationship [^>]*>/g)!.find((r) => r.includes(`Id="${id}"`))!
    const xml = await zip.file(`xl/${/Target="(?:\/xl\/)?([^"]*)"/.exec(rel)![1]}`)!.async('string')
    for (const m of xml.matchAll(/<c ([^>]*)><f([^>]*)>([^<]*)<\/f>/g)) out.set(`${name}!${/r="([^"]*)"/.exec(m[1])![1]}`, { cm: /\bcm="/.test(m[1]), array: /t="array"/.test(m[2]), ref: /ref="([^"]*)"/.exec(m[2])?.[1], text: m[3].replace(/&gt;/g, '>').replace(/&lt;/g, '<').replace(/&quot;/g, '"').replace(/&amp;/g, '&') })
  }
  return out
}

async function patch(bytes: Uint8Array, change: (name: string, xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes)
  for (const name of Object.keys(zip.files)) if (/\.xml$/.test(name)) zip.file(name, change(name, await zip.file(name)!.async('string')))
  return zip.generateAsync({ type: 'uint8array' })
}

/** A workbook of the app with 1..4 in A1:A4. */
function typed(formulas: Record<string, string>): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, [[1], [2], [3], [4]])
  for (const [a, f] of Object.entries(formulas)) { const p = parseAddress(a)!; setCellInput(wb, wb.sheets[0].id, p.row, p.col, f) }
  return wb
}

describe.each(['classic', 'fast'] as const)('%s importer', (how) => {
  it('shows the formulas and numbers Excel shows', async () => {
    const wb = await open[how](file)
    expect(shown(wb)).toEqual(EXPECTED)
    for (const [at, , , kind] of ANSWERS) expect([at, !!cellOf(wb, at)?.arrayRange]).toEqual([at, kind === 'array' && !/^Cse!B[23]$/.test(at)])
  })

  it('reads shared formulas the same way', async () => {
    const ids = new Map<string, number>()
    const shared = await patch(file, (name, xml) => (name !== 'xl/worksheets/sheet5.xml' ? xml : xml.replace(/<c r="([B-D])(\d+)"([^>]*)><f>([^<]*)<\/f>/g, (_, col: string, row: string, rest: string, f: string) => {
      const first = !ids.has(col)
      if (first) ids.set(col, ids.size)
      return `<c r="${col}${row}"${rest}><f t="shared"${first ? ` ref="${col}1:${col}8"` : ''} si="${ids.get(col)}"${first ? `>${f}</f>` : '/>'}`
    })))
    expect(ids.size).toBe(3)
    expect(shown(await open[how](shared))).toEqual(EXPECTED)
  })

  it('keeps the numbers of older files of this app, but not once Excel saved them', async () => {
    const wb = typed({ C2: '=SUM(A1:A4*2)', D2: '=A1:A4' })
    // as this app wrote before: no mark, ordinary formulas where the result is one cell
    const older = await patch(await save.classic(wb), (_, xml) => xml.replace(/<c r="B1" t="inlineStr"><is><t>formulas:[^<]*<\/t><\/is><\/c>/, '').replace(/<c r="C2"[^>]*><f[^>]*>/, '<c r="C2"><f>'))
    expect((await formulasOf(older)).get('Sheet1!C2')).toEqual({ cm: false, array: false, ref: undefined, text: 'SUM(A1:A4*2)' })
    const back = await open[how](older)
    createEngine(back).recalculate()
    expect(cellOf(back, 'Sheet1!C2')).toMatchObject({ formula: 'SUM(A1:A4*2)', value: 20 })
    // Excel makes shared strings of the text in the metadata sheet
    const zip = await JSZip.loadAsync(older)
    let changed = false
    for (const name of Object.keys(zip.files)) {
      if (!name.startsWith('xl/worksheets/')) continue
      const xml = await zip.file(name)?.async('string')
      if (xml?.includes(META_MARKER)) { changed = true; zip.file(name, xml.replace(/<c r="A1" t="inlineStr"><is><t>([^<]*)<\/t><\/is><\/c>/, '<c r="A1" t="s"><v>0</v></c>')) }
    }
    expect(changed).toBe(true)
    zip.file('xl/sharedStrings.xml', `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>${META_MARKER}</t></si></sst>`)
    zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml')!.async('string')).replace(/<Override[^>]*sharedStrings[^>]*>/, '').replace('</Types>', '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>'))
    const rels = 'xl/_rels/workbook.xml.rels'
    zip.file(rels, (await zip.file(rels)!.async('string')).replace(/<Relationship [^>]*sharedStrings[^>]*>/, '').replace('</Relationships>', '<Relationship Id="rId900" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>'))
    const excel = await open[how](await zip.generateAsync({ type: 'uint8array' }))
    createEngine(excel).recalculate()
    expect(cellOf(excel, 'Sheet1!C2')).toMatchObject({ formula: 'SUM(@A1:A4*2)', value: 4 })
  })

  it('opens what both exporters write unchanged', async () => {
    for (const exporter of ['classic', 'lean'] as const) expect(shown(await open[how](await save[exporter](await open[how](file))))).toEqual(EXPECTED)
  })
})

describe.each(['classic', 'lean'] as const)('%s exporter', (how) => {
  let excel: Awaited<ReturnType<typeof formulasOf>>
  beforeAll(async () => { excel = await formulasOf(file) })

  it('writes the formulas of a file as Excel wrote them', async () => {
    const ours = await formulasOf(await save[how](await importXlsx(file)))
    const unmarked: string[] = []
    for (const [at, was] of excel) {
      const now = ours.get(at)!
      expect([at, now.text]).toEqual([at, was.text])
      if (was.cm && !now.cm) unmarked.push(was.text)
      else expect([at, now.cm, now.array, now.ref]).toEqual([at, was.cm, was.array, was.ref])
    }
    // Excel marks these too, though they are the same without: it shows no "@" for them when they are not marked
    expect(unmarked).toEqual(['SUMPRODUCT(Data!A1:A8*2)'])
  })

  it('marks what needs array evaluation and leaves the rest ordinary', async () => {
    const wb = typed({
      C2: '=SUM(A1:A4*2)', D2: '=SUM(IF(A1:A4>2,A1:A4,0))', E2: '=MAX(ABS(A1:A4-3))', F2: '=SUMPRODUCT(A1:A4*2)', G2: '=SUM(@A1:A4*2)', H2: '=@A1:A4',
      I2: '=SUM(A1:A4)', J2: '=SUM(@A1:A4)', K2: '=A1:A2', L2: '=SUM(K2#)', M2: '=INDEX(A1:A4,2)'
    })
    const f = await formulasOf(await save[how](wb)), at = (a: string) => { const x = f.get(`Sheet1!${a}`)!; return [x.cm, x.ref, x.text] }
    expect(at('C2')).toEqual([true, 'C2', 'SUM(A1:A4*2)'])
    expect(at('D2')).toEqual([true, 'D2', 'SUM(IF(A1:A4>2,A1:A4,0))'])
    expect(at('E2')).toEqual([true, 'E2', 'MAX(ABS(A1:A4-3))'])
    expect(at('F2')).toEqual([false, undefined, 'SUMPRODUCT(A1:A4*2)'])
    expect(at('G2')).toEqual([false, undefined, 'SUM(A1:A4*2)'])
    expect(at('H2')).toEqual([false, undefined, 'A1:A4'])
    expect(at('I2')).toEqual([false, undefined, 'SUM(A1:A4)'])
    expect(at('J2')).toEqual([false, undefined, 'SUM(_xlfn.SINGLE(A1:A4))'])
    expect(at('K2')).toEqual([true, 'K2:K3', 'A1:A2'])
    expect(at('L2').slice(2)).toEqual(['SUM(_xlfn.ANCHORARRAY(K2))'])
    expect(at('M2')).toEqual([false, undefined, 'INDEX(A1:A4,2)'])
  })
})

it('.ods holds array formulas as matrix cells and keeps "@"', async () => {
  const { bytes } = await exportOds(typed({ C2: '=SUM(A1:A4*2)', D2: '=SUM(@A1:A4*2)', E2: '=SUM(A1:A4)' }))
  const xml = await (await JSZip.loadAsync(bytes)).file('content.xml')!.async('string')
  const cell = (f: string) => xml.match(/<table:table-cell[^>]*>/g)!.find((c) => c.includes(f))!
  expect(cell('SUM([.A1:.A4]*2)')).toBeTruthy()
  expect(xml.match(/<table:table-cell[^>]*number-matrix-rows-spanned[^>]*>/g)).toHaveLength(1)
  expect(cell('SUM([.A1:.A4])')).not.toContain('matrix')
})
