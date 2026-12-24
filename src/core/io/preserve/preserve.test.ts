import { describe, expect, it } from 'vitest'
import { exportXlsx, importXlsx } from '..'
import { importXlsxFast } from '../fastImport'
import { exportLeanPackage } from '../save/prepare'
import { THEME1_XML } from '../save/theme1'
import { createEngine } from '../../engine'
import type { Workbook } from '../../model/workbook'
import { everythingFile, Package, PRINTER_BYTES, toStrict, VBA_BYTES, zipFiles, type FixtureOptions } from './fixture'
import { saveLosses } from './index'

const concat = (d: Uint8Array | Uint8Array[]) => { const l = Array.isArray(d) ? d : [d]; const out = new Uint8Array(l.reduce((n, x) => n + x.length, 0)); let at = 0; for (const x of l) { out.set(x, at); at += x.length } return out }
export const lean = async (wb: Workbook): Promise<Uint8Array> => zipFiles(Object.fromEntries((await exportLeanPackage(wb)).map((p) => [p.name, concat(p.data)])))
const importers = { classic: importXlsx, fast: importXlsxFast }
const exporters = { classic: exportXlsx, lean }

const open = async (opts: FixtureOptions = {}, read: (b: Uint8Array) => Promise<Workbook> = importXlsxFast) => {
  const wb = await read(await everythingFile(THEME1_XML, opts))
  createEngine(wb)
  return wb
}

function expectEverything(p: Package) {
  expect(p.problems()).toEqual([])
  const data = p.sheet('Data')
  // pivots, slicers, connections
  expect(p.names(/pivotTables\/|pivotCache\/|slicers\/|slicerCaches\/|connections|queryTables\//).filter((n) => !n.includes('_rels'))).toHaveLength(7)
  expect(p.names(/threadedComments\/|persons\/|externalLinks\/|customXml\/|docProps\/custom|customUI/).filter((n) => !n.includes('_rels'))).toHaveLength(7)
  // drawing: order and content
  const drawing = p.text.get(p.related(p.sheetPart('Data'), 'drawing')[0])!
  const names = [...drawing.replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, '').matchAll(/<xdr:cNvPr\b[^>]*?name="([^"]*)"/g)].map((m) => m[1])
  expect(names).toEqual(['Back Shape', 'Logo', 'Sales Chart', 'Text Box 1', 'Diagram 1', 'Region', 'Waterfall', 'Metafile', 'Check Box 1'])
  expect(drawing).toContain('rot="900000"')
  expect(p.find(/charts\/chart(?!Ex)/)).toContain('<c:trendline>')
  // rich text, theme colours, gradients, named styles
  expect(data).toMatch(/<r><rPr><b\/><sz val="11"\/><color theme="4"\/>/)
  expect(data).toContain('<t xml:space="preserve">inline </t></r>')
  const styles = p.text.get('xl/styles.xml')!
  for (const s of ['<gradientFill degree="90">', 'theme="4" tint="-0.249977111117893"', '<scheme val="minor"/>', 'name="Good"', '<mruColors>', 'name="House"']) expect(styles).toContain(s)
  expect(p.text.get('xl/theme/theme1.xml')).toContain('AA1177')
  for (const s of ['<protectedRange ', '<scenario ', '<customSheetView ', '<cellWatch r="C5"', '<ignoredError ', '<legacyDrawingHF ', '<picture ', '<control ', '<customPr ', 'x14:slicerList', 'x14:borderColor', 'codeName="Sheet1"', 'view="pageBreakPreview"', 'theme="5" tint="0.4"', 'timePeriod="lastWeek"', '<colorFilter', 'errors="blank"', 'objects="1"', 'showErrorMessage="1"', '<f>[1]Sheet1!A1+1</f><v>43</v>']) expect(data).toContain(s)
  const book = p.text.get('xl/workbook.xml')!
  for (const s of ['lockStructure="1"', 'codeName="ThisWorkbook"', '<externalReference ', '<customWorkbookView ', '<pivotCache ', 'slicerCache', 'refMode="R1C1"', 'hidden="1"', '_xlnm.Criteria', 'tabRatio="700"', 'activeTab="1"', 'name="Chart1"']) expect(book).toContain(s)
  expect(p.bytes.get(p.related(p.sheetPart('Data'), 'printerSettings')[0])).toEqual(PRINTER_BYTES)
  expect(p.text.get('docProps/app.xml')).toContain('ACME &amp; Co')
  expect(p.text.get('docProps/core.xml')).toContain('2001-02-03T04:05:06Z')
  const vml = p.text.get(p.rels(p.sheetPart('Data')).find((r) => r.id === 'rIdCellarNotes')!.part!)!
  expect(vml).toContain('ObjectType="Checkbox"')
  expect(vml).toContain('fillcolor="#ff0000"')
  expect(p.text.get(p.related(p.sheetPart('Data'), 'comments')[0])).toContain('<b/><sz val="9"/>')
}

describe('content the model does not hold', { timeout: 60_000 }, () => {
  for (const [i, read] of Object.entries(importers)) for (const [e, write] of Object.entries(exporters)) {
    it(`survives open and save (${i} import, ${e} export)`, async () => {
      const wb = await open({}, read)
      const saved = await write(wb)
      expectEverything(await Package.open(saved))
      // And again from the saved file: nothing may wear off or pile up.
      const again = await write(await read(saved))
      const p = await Package.open(again)
      expectEverything(p)
      expect([...p.bytes.keys()].length).toBe((await Package.open(saved)).bytes.size)
      expect(p.text.get('xl/styles.xml')).toBe((await Package.open(saved)).text.get('xl/styles.xml'))
    })
  }

  for (const [i, read] of Object.entries(importers)) it(`survives in a file in the strict format as well (${i} import)`, async () => {
    const wb = await read(await toStrict(await everythingFile(THEME1_XML))), usual = await read(await everythingFile(THEME1_XML))
    expect(await saveLosses(wb)).toEqual([])
    const p = await Package.open(await lean(wb))
    expectEverything(p)
    expect([...p.text.values()].join().includes('purl.oclc.org')).toBe(false)
    // The very file the usual form of it gives.
    const other = await Package.open(await lean(usual))
    const plain = (x = '') => x.replace(/(chart|dv|table|cf)_\w{10}/g, '$1') // ids made on opening
    for (const [n, x] of p.text) if (!/^docProps/.test(n)) expect(plain(x), n).toBe(plain(other.text.get(n)))
  })

  it('keeps the VBA project byte for byte', async () => {
    const p = await Package.open(await lean(await open({ macros: true })))
    expect(p.bytes.get('xl/vbaProject.bin')).toEqual(VBA_BYTES)
    expect(p.text.get('[Content_Types].xml')).toContain('macroEnabled.main+xml')
    expect(p.problems()).toEqual([])
  })
})
