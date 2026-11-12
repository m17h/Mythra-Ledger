import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { Workbook } from '../model/workbook'
import { encodeXString, decodeXString, splitString } from './strings'
import { encodeBlock, blockStrings } from './save/blocks'
import { beginHostSave } from './save/prepare'
import { SaveMirror } from './save/mirror'
import { buildHostZip, HostState } from '../../main/io/ioHost/hostCore'
import { importXlsx, exportXlsx } from './xlsx'
import { importXlsxFast } from './fastImport'
import { elements } from './ooxml'
import { runText } from './fast/xmlText'

const samples = ['', '_x000A_', '_x000a_', '_x005F_x000A_', '_Xffff_', 'a\rb\r\nc', '\u0000\u0001\u000b\u001f', '\ufffe\uffff', '😀', '\ud83d', '\ude00', ' < & " \t\n ']
let seed = 27
const rand = () => ((seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0) / 2 ** 32)
for (let i = 0; i < 80; i++) samples.push(Array.from({ length: 12 }, () => samples[Math.floor(rand() * 12)]).join(''))
async function lean(wb: Workbook): Promise<Uint8Array> {
  const job = beginHostSave(wb, new SaveMirror(wb), { yieldFn: async () => {} })
  const out = await buildHostZip({ ...await job.request(), path: 'unused' }, new HostState())
  return new Uint8Array(Buffer.concat(out.chunks))
}
it('round-trips arbitrary UTF-16 strings and escaped literals through the codec and block transport', () => {
  for (const text of samples) expect(decodeXString(encodeXString(text))).toBe(text)
  expect(decodeXString('_x000a_')).toBe('\n')
  const block = encodeBlock('strings', 0, samples.map((_, i) => i), samples.map(value => ({ value })), () => 0)
  expect(blockStrings(block)).toEqual(samples)
  for (const text of samples) expect(splitString(text, 3).join('')).toBe(text)
  expect(splitString('aa😀b', 3)).toEqual(['aa', '😀b'])
})
for (const [name, save] of [['lean', lean], ['classic', exportXlsx]] as const) it(`${name} strings round-trip through both importers (seeded property corpus)`, async () => {
  const wb = new Workbook(), sheet = wb.sheets[0]
  wb.loadWithoutRollback(() => samples.forEach((value, i) => wb.setCell(sheet.id, i, 0, { value })))
  wb.setCell(sheet.id, 0, 1, { formula: '"cached"', value: samples[5] })
  const bytes = await save(wb)
  for (const load of [importXlsx, importXlsxFast]) {
    const back = await load(bytes)
    expect(samples.map((_, r) => back.sheets[0].getValue(r, 0))).toEqual(samples)
    expect(back.sheets[0].getValue(0, 1)).toBe(samples[5])
  }
})
for (const [name, save] of [['lean', lean], ['classic', exportXlsx]] as const) it(`${name} preserves an emoji exactly across a sidecar boundary`, async () => {
  const wb = new Workbook(), sheet = wb.sheets[0]
  wb.setCell(sheet.id, 0, 0, { value: 'note' })
  wb.setComment(sheet.id, 0, 0, { text: 'note', replies: [{ text: '😀tail' }] })
  const zip = await JSZip.loadAsync(await save(wb))
  const xml = await zip.file('xl/worksheets/sheet2.xml')!.async('string')
  const json = elements(xml, 'row').slice(1).map(r => decodeXString(runText(r.body))).join('')
  const reply = 'a'.repeat(29999 - json.indexOf('😀')) + '😀tail'
  wb.setComment(sheet.id, 0, 0, { text: 'note', replies: [{ text: reply }] })
  const bytes = await save(wb)
  for (const load of [importXlsx, importXlsxFast]) expect((await load(bytes)).sheets[0].comments.get(0)?.replies?.[0]?.text).toBe(reply)
})
