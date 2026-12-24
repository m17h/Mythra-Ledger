import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import * as cmd from '../commands'
import { setPrintSettings } from '../commands/print'
import { createEngine } from '../engine'
import { importXlsxFast } from '../io/fastImport'
import { exportXlsx, importXlsx } from '../io/xlsx'
import { cellKey, parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import { NOTE_FONT, withNoteLook } from './index'
import { findMentions, mentionsOf, peopleOf, personId, suggestPeople } from './mentions'

const at = (a: string) => parseRange(a)!.start
const get = (wb: Workbook, a: string) => { const p = at(a); return wb.sheets[0].comments.get(cellKey(p.row, p.col)) }
const id = (n: number) => `{00000000-0000-4000-8000-00000000000${n}}`
const date = '2026-01-01T10:00:00.00Z'
function book(): Workbook {
  const wb = new Workbook(); createEngine(wb)
  const s = wb.sheets[0].id
  cmd.addComment(wb, s, at('A1'), { id: id(1), author: 'Ann Lee', text: 'First', date })
  cmd.setNote(wb, s, at('C9'), 'A note', 'Bo')
  return wb
}
const part = async (bytes: Uint8Array | ArrayBuffer, name: RegExp) => { const zip = await JSZip.loadAsync(bytes); return zip.file(Object.keys(zip.files).find((f) => name.test(f)) ?? '')?.async('string') }

describe('mentions', () => {
  it('are found behind an "@": known names only, the longer one first, no mail addresses', () => {
    const people = new Map([['Ann', 'a'], ['Ann Lee', 'l'], ['Bo', 'b']])
    expect(findMentions('@Ann Lee, @Ann and @Bob: bo@Bo, (@Bo)', people)).toEqual([{ at: 0, length: 8, person: 'l' }, { at: 10, length: 4, person: 'a' }, { at: 33, length: 3, person: 'b' }])
    expect(suggestPeople(['Zoe Ann', 'Ann Lee', 'Bo'], 'an')).toEqual(['Ann Lee', 'Zoe Ann'])
    expect(suggestPeople(['Bo', 'Ann'], '')).toEqual(['Ann', 'Bo'])
  })

  it('of people who wrote here go to the file as Excel writes them, and come back by both importers', async () => {
    const wb = book(), s = wb.sheets[0].id
    expect([...peopleOf(wb).keys()]).toEqual(['Ann Lee', 'Bo'])
    cmd.replyToComment(wb, s, at('A1'), { id: id(2), author: 'Cy', text: 'Please look, @Bo and @Cy & @Nobody', date: '2026-01-02T10:00:00.00Z' })
    const reply = get(wb, 'A1')!.replies![0]
    expect(mentionsOf(reply)).toEqual([{ at: 13, length: 3, person: personId('Bo') }, { at: 21, length: 3, person: personId('Cy') }])
    const bytes = await exportXlsx(wb)
    expect(await part(bytes, /threadedComment\d/)).toContain(`<mention mentionpersonId="${personId('Bo')}" mentionId="{`)
    // Bo wrote a note only: the file names the person all the same.
    expect(await part(bytes, /persons\/person/)).toContain(`displayName="Bo" id="${personId('Bo')}"`)
    for (const load of [importXlsx, importXlsxFast]) {
      const back = await load(bytes)
      expect(mentionsOf(get(back, 'A1')!.replies![0])).toEqual(mentionsOf(reply))
      expect(peopleOf(back).get('Bo')).toBe(personId('Bo'))
    }
  })

  it('follow the text when it is changed, in one undo step', () => {
    const wb = book(), s = wb.sheets[0].id
    cmd.editComment(wb, s, at('A1'), id(1), 'Hello @Bo')
    expect(mentionsOf(get(wb, 'A1')!)).toEqual([{ at: 6, length: 3, person: personId('Bo') }])
    cmd.editComment(wb, s, at('A1'), id(1), '@Bo, hello')
    expect(mentionsOf(get(wb, 'A1')!)[0].at).toBe(0)
    cmd.editComment(wb, s, at('A1'), id(1), 'Hello')
    expect(get(wb, 'A1')!.extra).toBeUndefined()
    wb.undo()
    expect(mentionsOf(get(wb, 'A1')!)).toHaveLength(1)
  })
})

describe('look of a note', () => {
  it('font, size and colour are set for all of it and stored', async () => {
    const wb = book(), s = wb.sheets[0].id
    cmd.setNoteLook(wb, s, at('C9'), { font: { name: 'Arial', size: 14, bold: true, color: '#C00000' }, fill: '#C8E6FF' })
    expect(get(wb, 'C9')).toMatchObject({ text: 'A note', fill: '#C8E6FF', rich: { runs: [{ at: 0, font: { name: 'Arial', size: 14, bold: true, color: '#C00000' } }] } })
    const back = await importXlsxFast(await exportXlsx(wb))
    expect(get(back, 'C9')).toMatchObject({ fill: '#c8e6ff', rich: { runs: [{ font: { name: 'Arial', size: 14, bold: true } }] } })
    cmd.setNoteLook(wb, s, at('C9'), { font: { ...NOTE_FONT, bold: false, color: undefined }, fill: null })
    expect(get(wb, 'C9')).toEqual({ author: 'Bo', text: 'A note' })
    wb.undo(); wb.undo()
    expect(get(wb, 'C9')).toEqual({ author: 'Bo', text: 'A note' })
    expect(() => cmd.setNoteLook(wb, s, at('A1'), { fill: null })).toThrow('no note')
    expect(() => cmd.setNoteLook(wb, s, at('C9'), { font: { size: 0 } })).toThrow('font size')
  })
  it('what differs inside the text stays different', () => {
    const c = withNoteLook({ text: 'Ann:\nyes', rich: { of: '', runs: [{ at: 0, font: { bold: true } }, { at: 4, font: {} }] } }, { font: { size: 12 } })
    expect(c.rich!.runs.map((r) => [r.at, r.font])).toEqual([[0, { name: 'Tahoma', size: 12, bold: true }], [4, { name: 'Tahoma', size: 12 }]])
  })
})

describe('where comments print', () => {
  it('is stored in the file by both writers and read by both importers', async () => {
    for (const lean of [false, true]) for (const comments of ['atEnd', 'asDisplayed'] as const) {
      const wb = lean ? book() : new Workbook()
      if (!lean) { createEngine(wb); cmd.setCellInput(wb, wb.sheets[0].id, 0, 0, '1') }
      setPrintSettings(wb, wb.sheets[0].id, { comments })
      const bytes = await exportXlsx(wb)
      expect(await part(bytes, /worksheets\/sheet1\.xml$/)).toMatch(new RegExp(`<pageSetup[^>]* cellComments="${comments}"`))
      for (const load of [importXlsx, importXlsxFast]) expect((await load(bytes)).sheets[0].props.print?.comments).toBe(comments)
    }
  })
})
