/**
 * xlsx shared formulas -> engine formula-group hints (addFormulaGroupHint), from both importers, with
 * formula groups on (as CELLAR_GROUPS=1). Values are computed (the file has no caches), then edited.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { importXlsx } from './xlsx'
import { importXlsxFast, inlineScan } from './fastImport'
import { createEngine } from '../engine'
import { engineFlags, type FormulaEngine } from '../engine/engine'
import * as cmd from '../commands'
import type { Workbook } from '../model/workbook'

const N = 300
const flags = { ...engineFlags }
// Groups on; automatic run detection out of reach, so every group comes from an importer hint.
beforeAll(() => { engineFlags.groups = process.env.CELLAR_GROUPS !== '0'; engineFlags.groupMin = 1e9 })
afterAll(() => { Object.assign(engineFlags, flags) })

/** A = row number; B = A*2 (shared B1:B300); C1 = B1, C2:C300 = C1+B2 (shared chain); F1:H1 row-wise shared. */
async function sharedFile(): Promise<Uint8Array> {
  const rows: string[] = []
  for (let r = 1; r <= N; r++) {
    const b = r === 1 ? '<f t="shared" ref="B1:B300" si="0">A1*2</f>' : '<f t="shared" si="0"/>'
    const c = r === 1 ? '<f>B1</f>' : r === 2 ? '<f t="shared" ref="C2:C300" si="1">C1+B2</f>' : '<f t="shared" si="1"/>'
    const row1 = r === 1 ? '<c r="F1"><f t="shared" ref="F1:H1" si="2">A1+1</f></c><c r="G1"><f t="shared" si="2"/></c><c r="H1"><f t="shared" si="2"/></c>' : ''
    rows.push(`<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}">${b}</c><c r="C${r}">${c}</c>${row1}</row>`)
  }
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
  zip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
  zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
  zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows.join('')}</sheetData></worksheet>`)
  return zip.generateAsync({ type: 'uint8array' })
}

const tri = (n: number) => n * (n + 1) // sum of 2k for k = 1..n

function check(wb: Workbook): void {
  const s = wb.sheets[0]
  // Text is still expanded per cell.
  expect(s.getCell(149, 1)?.formula).toBe('A150*2')
  expect(s.getCell(149, 2)?.formula).toBe('C149+B150')
  expect(s.getCell(0, 7)?.formula).toBe('C1+1')
  createEngine(wb)
  // Exactly the two column hints became groups (the row-wise one is ignored), none without groups.
  expect((wb.engine as FormulaEngine).groupCount).toBe(engineFlags.groups ? 2 : 0)
  expect(s.getValue(0, 1)).toBe(2)
  expect(s.getValue(N - 1, 1)).toBe(2 * N)
  expect(s.getValue(N - 1, 2)).toBe(tri(N))
  expect([s.getValue(0, 5), s.getValue(0, 6), s.getValue(0, 7)]).toEqual([2, 3, 3])
  // An edit above the groups propagates through both.
  cmd.setCellInput(wb, s.id, 4, 0, '1005')
  expect(s.getValue(4, 1)).toBe(2010)
  expect(s.getValue(N - 1, 2)).toBe(tri(N) + 2000)
  // Editing a member detaches it; the chain below follows.
  cmd.setCellInput(wb, s.id, 9, 1, '0')
  expect(s.getValue(N - 1, 2)).toBe(tri(N) + 2000 - 20)
}

describe('shared formulas as engine group hints', () => {
  it('classic importer', async () => { check(await importXlsx(await sharedFile())) })
  it('fast importer', async () => { check(await importXlsxFast(await sharedFile(), { scan: inlineScan })) })
  it('the same values with groups off', async () => {
    engineFlags.groups = false
    try { check(await importXlsxFast(await sharedFile(), { scan: inlineScan })) } finally { engineFlags.groups = true }
  })
})
