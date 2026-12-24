import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { pictureOf, pictureValue } from '../model/types'
import { Workbook } from '../model/workbook'
import { onlineKey } from '../online'
import { localAddress, pictureType, pictureUrl } from '../online/pictures'
import { importXlsxFast } from './fastImport'
import { exportXlsx, importXlsx } from './xlsx'

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const PNG2 = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
const A = 'https://x.test/a.png', B = 'https://x.test/b.png?x=1&y=2'

function book(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const id = wb.sheets[0].id, set = (row: number, col: number, v: string) => cmd.setCellInput(wb, id, row, col, v)
  set(0, 0, `=IMAGE("${A}","Logo & co")`)
  set(1, 0, `=IMAGE("${B}",,3,40)`)
  set(2, 0, '=A1')
  set(3, 0, '=IMAGE("https://x.test/gone.png")')
  set(0, 1, '=SORT({3;1;2})')
  cmd.onlineAnswers(wb, [[onlineKey('image', A), { image: PNG }], [onlineKey('image', B), { image: PNG2 }], [onlineKey('image', 'https://x.test/gone.png'), { error: '#CONNECT!' }]])
  const src = localAddress(PNG)
  wb.online.pictures.set(src, PNG)
  wb.transact('picture', () => wb.setCell(id, 0, 3, { value: pictureValue({ src, alt: 'Own', sizing: 0 }) }))
  return wb
}
const parts = async (bytes: Uint8Array) => { const zip = await JSZip.loadAsync(bytes); return { zip, text: (n: string) => zip.file(n)!.async('string') } }

describe('pictures in cells in files', () => {
  it('are rich values as Excel writes them', async () => {
    const { text, zip } = await parts(await exportXlsx(book()))
    const sheet = await text('xl/worksheets/sheet1.xml')
    expect(sheet).toMatch(/<c r="A1" t="e" vm="\d"><f>_xlfn\.IMAGE\(&quot;https:\/\/x\.test\/a\.png&quot;,&quot;Logo &amp; co&quot;\)<\/f><v>#VALUE!<\/v><\/c>/)
    expect(sheet).toMatch(/<c r="D1" t="e" vm="\d"><v>#VALUE!<\/v><\/c>/)
    expect(sheet).toMatch(/<c r="A4"><f>[^<]*<\/f><\/c>/) // #CONNECT! is no error of the file format
    // =A1 has the very value of A1.
    expect(/r="A3" t="e" vm="(\d)"/.exec(sheet)![1]).toBe(/r="A1" t="e" vm="(\d)"/.exec(sheet)![1])
    expect(await text('xl/metadata.xml')).toContain('<valueMetadata count="3"><bk><rc t="2" v="0"/></bk>')
    expect(await text('xl/richData/_rels/rdRichValueWebImage.xml.rels')).toContain('Target="https://x.test/b.png?x=1&amp;y=2" TargetMode="External"')
    expect(Object.keys(zip.files).filter((n) => /^xl\/media\/./.test(n)).length).toBe(3)
  })

  for (const [name, read] of [['the classic importer', importXlsx], ['the fast importer', importXlsxFast]] as const) it(`come back through ${name}, without asking the web`, async () => {
    const wb = await read(await exportXlsx(book()))
    const v = (row: number, col: number) => wb.sheets[0].getCell(row, col)!.value
    const check = () => {
      expect(pictureOf(v(0, 0))).toEqual({ src: A, alt: 'Logo & co', sizing: 0 })
      expect(pictureOf(v(1, 0))).toEqual({ src: B, sizing: 3, height: 40 })
      expect(pictureOf(v(2, 0))?.alt).toBe('Logo & co')
      expect(pictureOf(v(3, 0))).toBeUndefined()
      expect(pictureOf(v(0, 3))).toEqual({ src: localAddress(PNG), alt: 'Own', sizing: 0 })
      expect([v(0, 1), v(1, 1), v(2, 1)]).toEqual([1, 2, 3])
    }
    check()
    expect(wb.online.pictures.get(B)).toBe(PNG2)
    expect(wb.preserved?.lost ?? []).toEqual([])
    const asked: string[] = []
    wb.online.listen((k) => asked.push(...k))
    if (!wb.engine) createEngine(wb)
    wb.engine!.recalculate(true)
    await new Promise((r) => setTimeout(r, 0))
    check()
    expect(asked).toEqual([onlineKey('image', 'https://x.test/gone.png')])
    // And once more, unchanged.
    const again = await parts(await exportXlsx(wb)), first = await parts(await exportXlsx(book()))
    expect(await again.text('xl/richData/rdrichvalue.xml')).toBe(await first.text('xl/richData/rdrichvalue.xml'))
  })

  it('leave no parts behind when the last one is gone', async () => {
    const wb = book()
    cmd.clearRange(wb, wb.sheets[0].id, { start: { row: 0, col: 0 }, end: { row: 10, col: 5 } })
    const { zip } = await parts(await exportXlsx(wb))
    expect(Object.keys(zip.files).filter((n) => /media|richData|metadata\.xml/.test(n))).toEqual([])
  })

  it('takes only pictures for pictures', () => {
    const enc = (s: string) => new TextEncoder().encode(s)
    expect(pictureType(enc('<svg xmlns="http://www.w3.org/2000/svg"><script/></svg>'))).toBeNull()
    expect(pictureUrl(enc('<html></html>'))).toBeNull()
    const png = Uint8Array.from(atob(PNG.slice(PNG.indexOf(',') + 1)), (c) => c.charCodeAt(0))
    expect(pictureUrl(png)).toBe(PNG)
    // A picture whose header promises more than fits into memory.
    const huge = png.slice(); huge.set([0, 1, 0, 0, 0, 1, 0, 0], 16)
    expect(pictureUrl(huge)).toBeNull()
  })
})
