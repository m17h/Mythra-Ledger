import { describe, expect, it } from 'vitest'
import { exportXlsx, importXlsx } from '.'
import { importXlsxFast } from './fastImport'
import { openXml } from './ooxml'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { cellKey, parseAddress } from '../model/address'
import { Workbook } from '../model/workbook'
import type { Comment } from '../model/types'

const at = (a: string) => parseAddress(a)!
const get = (wb: Workbook, a: string, sheet = 0): Comment | undefined => wb.sheets[sheet].comments.get(cellKey(at(a).row, at(a).col))
const parts = async (bytes: Uint8Array) => { const { zip } = await openXml(bytes); return { zip, names: Object.keys(zip.files), text: async (re: RegExp) => { const n = Object.keys(zip.files).find((x) => re.test(x)); return n ? zip.file(n)!.async('string') : '' } } }
const open = async (bytes: Uint8Array, load: typeof importXlsx = importXlsx) => { const wb = await load(bytes); createEngine(wb); return wb }
const LOADERS = [['classic', importXlsx], ['fast', importXlsxFast as typeof importXlsx]] as const
const id = (n: number) => `{0000000${n}-0000-4000-8000-000000000000}`

const PERSONS = '<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Ann Lee" id="{AAAAAAAA-0000-4000-8000-000000000000}" userId="S::ann@example.com::1" providerId="AD"/><person displayName="Bo" id="{BBBBBBBB-0000-4000-8000-000000000000}" userId="Bo" providerId="None"/></personList>'
const MENTIONS = '<mentions><mention mentionpersonId="{BBBBBBBB-0000-4000-8000-000000000000}" mentionId="{CCCCCCCC-0000-4000-8000-000000000000}" startIndex="0" length="3"/></mentions>'
const THREADS = `<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="B2" dT="2025-05-01T08:09:10.11" personId="{AAAAAAAA-0000-4000-8000-000000000000}" id="${id(1)}" done="1"><text>@Bo please check &lt;this&gt;
twice</text>${MENTIONS}</threadedComment><threadedComment ref="B2" dT="2025-05-02T08:09:10.11" personId="{AAAAAAAA-0000-4000-8000-000000000000}" id="${id(2)}" parentId="${id(1)}"><text>Done</text></threadedComment></ThreadedComments>`
const NOTE = '<comment ref="D5" authorId="0" shapeId="0"><text><r><rPr><b/><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t>Ann:</t></r><r><rPr><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t xml:space="preserve">\nlook</t></r></text></comment>'
const SHAPE = `<v:shape id="_x0000_s1026" type="#_x0000_t202" style='position:absolute;margin-left:400pt;margin-top:120pt;width:150pt;height:75pt;z-index:2;visibility:visible' fillcolor="#c8e6ff" strokecolor="#ff0000" o:insetmode="auto"><v:fill color2="infoBackground [80]"/><v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>5, 10, 4, 5, 7, 42, 9, 5</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>4</x:Row><x:Column>3</x:Column><x:Visible/></x:ClientData></v:shape>`

/** A file as Excel writes it: a resolved thread with a reply and a mention, and a formatted note in view. */
async function excelFile(threads = THREADS): Promise<Uint8Array> {
  const wb = new Workbook(); createEngine(wb)
  cmd.addComment(wb, wb.sheets[0].id, at('B2'), { id: id(1), author: 'Ann Lee', text: 'x', date: '2025-05-01T08:09:10.11Z' })
  cmd.setNote(wb, wb.sheets[0].id, at('D5'), 'Ann:\nlook', 'Ann')
  const { zip, names } = await parts(await exportXlsx(wb))
  const put = async (re: RegExp, edit: (xml: string) => string) => { const n = names.find((x) => re.test(x))!; zip.file(n, edit(await zip.file(n)!.async('string'))) }
  await put(/persons\/person/, () => PERSONS)
  await put(/threadedComment\d/, () => threads)
  await put(/xl\/comments\d/, (x) => x.replace(/<authors>.*<\/authors>/, `<authors><author>Ann</author><author>tc=${id(1)}</author></authors>`).replace('authorId="0"', 'authorId="1"').replace(/<comment ref="D5".*?<\/comment>/s, NOTE))
  await put(/vmlDrawing\d/, (x) => x.replace(/<v:shape id="[^"]*"(?:(?!<v:shape ).)*<x:Row>4<\/x:Row>.*?<\/v:shape>/s, SHAPE))
  for (const n of names) if (/sheet2\.xml$/.test(n)) zip.file(n, (await zip.file(n)!.async('string')).replace(/<sheetData>.*<\/sheetData>/s, '<sheetData/>'))
  return zip.generateAsync({ type: 'uint8array' })
}

describe('comments of an Excel file', () => {
  it.each(LOADERS)('are read (%s importer)', async (_n, load) => {
    const wb = await open(await excelFile(), load)
    expect(get(wb, 'B2')).toEqual({ id: id(1), author: 'Ann Lee', person: '{AAAAAAAA-0000-4000-8000-000000000000}', text: '@Bo please check <this>\ntwice', date: '2025-05-01T08:09:10.11Z', extra: MENTIONS, done: true, replies: [{ id: id(2), author: 'Ann Lee', person: '{AAAAAAAA-0000-4000-8000-000000000000}', text: 'Done', date: '2025-05-02T08:09:10.11Z' }] })
    const note = get(wb, 'D5')!
    expect(note).toMatchObject({ author: 'Ann', text: 'Ann:\nlook', visible: true, fill: '#c8e6ff', box: { dy: 5 } })
    expect(note.box!.w).toBeCloseTo(2 * wb.sheets[0].props.defaultColWidth + 32, 0)
    expect(note.rich!.runs).toMatchObject([{ at: 0, font: { bold: true, name: 'Tahoma', size: 9 } }, { at: 4, font: { name: 'Tahoma', size: 9 } }])
  })

  it('are written back as they were', async () => {
    const p = await parts(await exportXlsx(await open(await excelFile())))
    const flat = (x: string) => x.replace(/<\?xml[^>]*>\n?/, '').replace(/ xmlns:x="[^"]*"/, '')
    expect(flat(await p.text(/persons\/person/))).toBe(PERSONS)
    expect(flat(await p.text(/threadedComment\d/))).toBe(THREADS)
    const legacy = await p.text(/xl\/comments\d/), vml = await p.text(/vmlDrawing\d/)
    expect(legacy).toContain(`<author>tc=${id(1)}</author>`)
    expect(legacy).toContain('Comment:\n    @Bo please check &lt;this&gt;\ntwice\nReply:\n    Done</t>')
    expect(legacy).toContain('<color indexed="81"/>')
    expect(vml).toContain('strokecolor="#ff0000"')
    expect(vml).toContain('<x:Anchor>5, 10, 4, 5, 7, 42, 9, 5</x:Anchor>')
  })

  it('have the line ends of XML', async () => {
    expect(get(await open(await excelFile(THREADS.replace('\n', '\r\n'))), 'B2')!.text).toBe('@Bo please check <this>\ntwice')
  })

  it('keep what the edit leaves alone', async () => {
    const wb = await open(await excelFile()), s = wb.sheets[0].id
    cmd.insertRows(wb, s, 0, 2)
    cmd.resolveComment(wb, s, at('B4'), false)
    cmd.replyToComment(wb, s, at('B4'), { id: id(3), author: 'Cy', text: 'Thanks', date: '2025-05-03T00:00:00.123Z' })
    cmd.setNote(wb, s, at('D7'), 'Ann:\nlook here')
    cmd.showNotes(wb, s, [at('D7')], false)
    const bytes = await exportXlsx(wb), p = await parts(bytes)
    const threads = await p.text(/threadedComment\d/), people = await p.text(/persons\/person/), vml = await p.text(/vmlDrawing\d/)
    expect(threads.match(/ref="B4"/g)).toHaveLength(3)
    expect(threads).toContain(MENTIONS)
    expect(threads).not.toContain('done=')
    expect(people).toContain('providerId="AD"')
    const cy = /displayName="Cy" id="([^"]+)" userId="Cy" providerId="None"/.exec(people)![1]
    expect(threads).toContain(`dT="2025-05-03T00:00:00.12" personId="${cy}" id="${id(3)}" parentId="${id(1)}"`)
    expect(vml).toContain('<x:Anchor>5, 10, 6, 5, 7, 42, 11, 5</x:Anchor>')
    expect(vml).toContain('visibility:hidden')
    expect(vml).not.toContain('<x:Visible')
    const back = await open(bytes)
    expect(get(back, 'D7')).toMatchObject({ text: 'Ann:\nlook here', fill: '#c8e6ff', box: { dy: 5 }, rich: { runs: [{ at: 0, font: { bold: true } }, { at: 4 }] } })
    expect(get(back, 'B4')!.replies!.map((r) => r.text)).toEqual(['Done', 'Thanks'])
  })

  it('go when the text they mention someone in is changed, or the comment', async () => {
    const wb = await open(await excelFile()), s = wb.sheets[0].id
    cmd.editComment(wb, s, at('B2'), id(1), 'Nobody')
    expect(await (await parts(await exportXlsx(wb))).text(/threadedComment\d/)).not.toContain('mention ')
    cmd.deleteComment(wb, s, at('B2'))
    expect((await parts(await exportXlsx(wb))).names.filter((n) => /threaded/.test(n) && n.endsWith('.xml'))).toEqual([])
  })
})

describe('comments made here', () => {
  it.each(LOADERS)('come back from the file (%s importer)', async (_n, load) => {
    const wb = new Workbook(); createEngine(wb)
    const s = wb.sheets[0].id, two = cmd.addSheet(wb)
    cmd.addComment(wb, s, at('A1'), { id: id(1), author: 'Ada', text: ' two\n lines ', date: '2026-01-01T10:00:00.12Z' })
    cmd.replyToComment(wb, s, at('A1'), { id: id(2), text: 'by nobody', date: '2026-01-02T10:00:00.12Z' })
    cmd.addComment(wb, typeof two === 'string' ? two : wb.sheets[1].id, at('C3'), { id: id(3), author: 'Ada', text: 'there', date: '2026-01-03T10:00:00.12Z' })
    cmd.setNote(wb, s, at('B9'), 'A note', 'Ada')
    cmd.setNoteBox(wb, s, at('B9'), { dx: 30, dy: 12, w: 220, h: 90 })
    cmd.showNotes(wb, s, [at('B9')], true)
    const bytes = await exportXlsx(wb), back = await open(bytes, load)
    expect(back.preserved).toBeUndefined()
    expect(get(back, 'A1')).toMatchObject({ id: id(1), author: 'Ada', text: ' two\n lines', replies: [{ id: id(2), author: 'Author', text: 'by nobody' }] })
    expect(get(back, 'C3', 1)).toMatchObject({ id: id(3), author: 'Ada', text: 'there' })
    expect(get(back, 'C3', 1)!.person).toBe(get(back, 'A1')!.person)
    expect(get(back, 'B9')).toEqual({ text: 'A note', author: 'Ada', box: { dx: 30, dy: 12, w: 220, h: 90 }, visible: true })
    expect((await parts(bytes)).names.filter((n) => /threadedComment\d/.test(n))).toHaveLength(2)
  })
})
