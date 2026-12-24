import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import type { SavedAction } from '../actions/types'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { Workbook } from '../model/workbook'
import { importXlsxFast, inlineScan } from './fastImport'
import { saveLosses } from './preserve'
import { exportLeanPackage } from './save/prepare'
import { exportXlsx, importXlsx } from './xlsx'

const readers: [string, (b: Uint8Array) => Promise<Workbook>][] = [['classic', importXlsx], ['fast', (b) => importXlsxFast(b, { scan: inlineScan })]]
const action = (over: Partial<SavedAction> = {}): SavedAction => ({ id: 'action_1', name: 'Größe & <Ende>', description: 'line\none\u0007 \uffff "q"', shortcut: 'Mod+Shift+J', steps: [{ tool: 'write_range', args: { range: 'A1', values: [['=IF(A2<3,"x&y",]]>)']] } }], ...over })
const book = () => { const wb = new Workbook(); createEngine(wb); cmd.setCellInput(wb, wb.sheets[0].id, 0, 0, 'x'); return wb }
const edit = async (bytes: Uint8Array, file: string, change: (xml: string) => string) => {
  const z = await JSZip.loadAsync(bytes)
  z.file(file, change(await z.file(file)!.async('string')))
  return z.generateAsync({ type: 'uint8array' })
}
const items = async (b: Uint8Array) => Object.keys((await JSZip.loadAsync(b)).files).filter((f) => f.startsWith('customXml/') && !f.endsWith('/'))

describe('saved actions in files', () => {
  it.each(readers)('come back as they were, also after a second save (%s import)', async (_n, read) => {
    const wb = book()
    cmd.saveAction(wb, action())
    const once = await exportXlsx(wb), back = await read(once)
    expect(back.props.actions).toEqual([action()])
    expect(await items(once)).toHaveLength(3)
    const twice = await exportXlsx(back)
    expect(await items(twice)).toHaveLength(3)
    expect((await read(twice)).props.actions).toEqual([action()])
    expect(await saveLosses(back)).toEqual([])
    cmd.deleteAction(back, 'action_1')
    const none = await exportXlsx(back)
    expect(await items(none)).toEqual([])
    expect((await read(none)).props.actions).toBeUndefined()
  })
  it('are written by the block writer, next to queries', async () => {
    const wb = book()
    cmd.saveAction(wb, action())
    cmd.saveQuery(wb, { name: 'Q', source: { kind: 'file', path: 'C:\\a.csv', content: { as: 'csv', csv: { delimiter: ',' } } }, steps: [] })
    const z = new JSZip()
    for (const p of await exportLeanPackage(wb)) z.file(p.name, Array.isArray(p.data) ? Buffer.concat(p.data) : p.data)
    const back = await importXlsx(await z.generateAsync({ type: 'uint8array' }))
    expect(back.props.actions).toEqual([action()])
    expect(back.props.queries!.map((q) => q.name)).toEqual(['Q'])
  })
  it('are never in the metadata sheet, and not taken from there', async () => {
    const wb = book()
    wb.props.actions = [action()]
    const z = await JSZip.loadAsync(await exportXlsx(wb))
    for (const f of Object.keys(z.files).filter((n) => n.startsWith('xl/'))) expect(await z.file(f)?.async('string') ?? '').not.toContain('Ende')
  })
  it('that are not valid are left out, and the save says so', async () => {
    const wb = book()
    cmd.saveAction(wb, action())
    const bytes = await exportXlsx(wb)
    const evil = JSON.stringify([action(), { id: 'x', name: 'Read files', steps: [{ tool: 'data_source', args: { action: 'create', source: { kind: 'file', path: 'C:\\secret.txt' } } }] }, { id: 'y', name: 'z', steps: Array(5000).fill({ tool: 'undo', args: {} }) }, 7, null]).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    const back = await importXlsx(await edit(bytes, 'customXml/item1.xml', (x) => x.replace(/>[^<]*<\/actions>/, () => `>${evil}</actions>`)))
    expect(back.props.actions).toEqual([action()])
    expect((await saveLosses(back))[0]).toMatchObject({ kind: 'actions', count: 4 })
  })
  it('that cannot be read do not keep the file from opening, and stay in it', async () => {
    const wb = book()
    cmd.saveAction(wb, action())
    const bytes = await exportXlsx(wb)
    for (const change of [(x: string) => x.replace('version="1"', 'version="2"'), (x: string) => x.replace(/>[^<]*<\/actions>/, '>{not json</actions>'), (x: string) => x.replace('</actions>', '')]) {
      const odd = await edit(bytes, 'customXml/item1.xml', change), back = await importXlsx(odd)
      expect(back.props.actions).toBeUndefined()
      const kept = await JSZip.loadAsync(await exportXlsx(back))
      expect(await kept.file('customXml/item1.xml')!.async('string')).toBe(await (await JSZip.loadAsync(odd)).file('customXml/item1.xml')!.async('string'))
    }
  })
})

describe('commands for saved actions', () => {
  it('add, replace and delete, each one undo step', () => {
    const wb = book()
    cmd.saveAction(wb, action())
    cmd.saveAction(wb, action({ name: 'Other' }))
    expect(wb.props.actions!.map((a) => a.name)).toEqual(['Other'])
    expect(() => cmd.saveAction(wb, action({ id: 'b', name: 'OTHER' }))).toThrow('already has')
    expect(() => cmd.saveAction(wb, { ...action(), steps: [] })).toThrow('not valid')
    cmd.deleteAction(wb, 'action_1')
    expect(wb.props.actions).toBeUndefined()
    expect(() => cmd.deleteAction(wb, 'action_1')).toThrow('no longer')
    wb.undo(); wb.undo()
    expect(wb.props.actions!.map((a) => a.name)).toEqual(['Größe & <Ende>'])
    wb.undo()
    expect(wb.props.actions).toBeUndefined()
    expect(wb.getSheet(wb.sheets[0].id)!.cells.size).toBe(1)
  })
})
