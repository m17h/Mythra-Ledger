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
})
