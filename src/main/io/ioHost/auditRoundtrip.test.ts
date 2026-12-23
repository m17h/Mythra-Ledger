/** Watches and advanced filters as native OOXML: both exports read back by both imports without our metadata sheet. */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import * as cmd from '../../../core/commands'
import { createEngine } from '../../../core/engine'
import { parseAddress, parseRange } from '../../../core/model/address'
import { Workbook } from '../../../core/model/workbook'
import { importXlsxFast } from '../../../core/io/fastImport'
import { exportXlsx, importXlsx } from '../../../core/io/xlsx'
import { SaveMirror } from '../../../core/io/save/mirror'
import { beginHostSave } from '../../../core/io/save/prepare'
import { HostState, runHostSave } from './hostCore'

const R = (a: string) => parseRange(a)!
let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-audit-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

async function lean(wb: Workbook): Promise<Uint8Array> {
  const path = join(dir, 't.xlsx')
  const job = beginHostSave(wb, new SaveMirror(wb), { yieldFn: async () => {} })
  await runHostSave({ ...(await job.request()), path }, new HostState())
  job.commit()
  return new Uint8Array(await readFile(path))
}
async function withoutSidecar(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes)
  for (const n of Object.keys(zip.files)) if (/\.xml$/.test(n)) zip.file(n, (await zip.file(n)!.async('string')).replace('Cellar metadata v1', 'not a sidecar'))
  return zip.generateAsync({ type: 'uint8array' })
}

function sample(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['Name', 'Pay', null, 'Pay'], ['a', 1, null, '>2'], ['b', 2], ['c', 3], ['c', 3]])
  cmd.addWatches(wb, s.id, [R('A2:B2')])
  cmd.ignoreErrors(wb, s.id, [R('B3')], 'formula')
  cmd.advancedFilter(wb, s.id, { range: R('A1:B5'), criteria: { range: R('D1:D2') }, unique: true })
  return wb
}

describe('watches and advanced filters in files', () => {
  for (const [out, write] of [['classic', async (wb: Workbook) => new Uint8Array(await exportXlsx(wb))], ['lean', lean]] as const) {
    it(`${out} export, both imports`, async () => {
      const bytes = await withoutSidecar(await write(sample()))
      const xml = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string')
      expect(xml.indexOf('<cellWatches><cellWatch r="A2"/><cellWatch r="B2"/></cellWatches>')).toBeGreaterThan(0)
      expect(xml.indexOf('<cellWatches>')).toBeLessThan(xml.indexOf('<ignoredErrors>'))
      for (const wb of [await importXlsx(bytes), await importXlsxFast(bytes)]) {
        const s = wb.sheets[0]
        expect(s.props.watches).toEqual([parseAddress('A2'), parseAddress('B2')])
        expect(s.props.advancedFilter).toMatchObject({ range: R('A1:B5'), criteria: R('D1:D2') })
        expect([...s.hiddenRows].sort()).toEqual([1, 2, 4])
        expect(wb.names).toEqual([])
      }
    })
  }
  for (const [out, write] of [['classic', async (wb: Workbook) => new Uint8Array(await exportXlsx(wb))], ['lean', lean]] as const) {
    it(`pasted rules, validations and widths: ${out} export, both imports`, async () => {
      const wb = sample(), id = wb.sheets[0].id
      wb.setSheetProp(id, 'conditionalFormats', [{ id: 'cf', ranges: [R('B2:B5')], rules: [{ type: 'cellIs', operator: 'greaterThan', values: ['2'], style: { fill: { color: '#00FF00' } } }], priority: 1 }])
      wb.setSheetProp(id, 'dataValidations', [{ id: 'dv', ranges: [R('A2:A5')], type: 'list', formulas: ['a,b,c'] }])
      wb.setColWidth(id, 0, 150)
      cmd.clearAdvancedFilter(wb, id)
      const clip = cmd.copyRanges(wb, id, [R('A1:B5')])
      cmd.pasteSpecial(wb, id, R('F1'), clip, { what: 'allMergingConditionalFormats' })
      cmd.pasteSpecial(wb, id, R('F1'), clip, { what: 'columnWidths' })
      cmd.pasteSpecial(wb, id, R('G2'), cmd.copyRanges(wb, id, [R('B2:B5')]), { what: 'values', operation: 'multiply' })
      const bytes = await withoutSidecar(await write(wb))
      // Excel takes the colour of a rule's solid fill from bgColor.
      expect(await (await JSZip.loadAsync(bytes)).file('xl/styles.xml')!.async('string')).toMatch(/<dxf>.*<bgColor rgb="FF00FF00"\/>/)
      for (const back of [await importXlsx(bytes), await importXlsxFast(bytes)]) {
        const s = back.sheets[0]
        expect([1, 2, 3, 4].map((r) => s.getValue(r, 6))).toEqual([1, 4, 9, 9])
        const g3 = s.props.conditionalFormats.find((c) => c.ranges.some((r) => r.start.col <= 6 && r.end.col >= 6))
        expect(g3?.rules[0]).toMatchObject({ type: 'cellIs', values: ['2'], style: { fill: { color: '#00FF00' } } })
        expect(s.props.dataValidations.some((v) => v.ranges.some((r) => r.start.col <= 5 && r.end.col >= 5))).toBe(true)
        expect(s.colWidths.get(5)).toBe(s.colWidths.get(0))
      }
    })
  }
})
