/**
 * Property test: random command sequences, journaled as they commit (with snapshot + journal
 * restart whenever a change cannot be journaled), replayed onto the base, equal the live workbook.
 */
import { describe, expect, it } from 'vitest'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import * as cmd from '../commands'
import { exportXlsx, importXlsx } from './xlsx'
import { applyJournal, decodeJournal, encodeRecords, journalRecords, JournalStyles, JOURNAL_MAX_CELLS } from './journal'
import { firstDifference, workbookSnapshot } from './fast/snapshot'

function rng(seed: number) {
  let s = seed >>> 0
  return () => ((s = (s * 1664525 + 1013904223) >>> 0) / 2 ** 32)
}

const cellsOnly = (wb: Workbook) => {
  const snap = workbookSnapshot(wb)
  // The journal replays user data; compare that plus notes/links (props come from the base).
  return snap.sheets.map((s: any) => ({ name: s.name, cells: s.cells, comments: s.comments, hyperlinks: s.hyperlinks }))
}

describe('AutoRecover journal', () => {
  it('replays formatted text, gradients, cell styles and theme colours', async () => {
    const wb = new Workbook(), s = wb.sheets[0], styles = new JournalStyles()
    const base = await exportXlsx(wb)
    let journal = ''
    wb.on(cs => { journal += encodeRecords(journalRecords(wb, cs, styles)!) })
    cmd.setCellRich(wb, s.id, 0, 0, 'ab', [{ at: 0 }, { at: 1, font: { bold: true, color: 'theme:accent1:0.4' } }])
    cmd.formatRange(wb, s.id, { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }, { fill: { gradient: { type: 'linear', stops: [{ position: 0, color: '#FFFFFF' }, { position: 1, color: 'theme:accent2' }] } } })
    cmd.applyCellStyle(wb, s.id, [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }], 'Good')
    const back = await importXlsx(base)
    applyJournal(back, decodeJournal(journal))
    expect(cmd.cellRuns(back, back.sheets[0].id, 0, 0)).toEqual(cmd.cellRuns(wb, s.id, 0, 0))
    for (const r of [0, 1, 2]) expect(back.styles.get(back.sheets[0].styleIdAt(r, 0))).toEqual(wb.styles.get(s.styleIdAt(r, 0)))
    // The theme is a property of the workbook: a new snapshot instead of a record.
    cmd.setThemeFonts(new Workbook(), 'x', 'Arial', 'Arial')
    let record: unknown = 1
    const other = new Workbook()
    other.on(cs => { record = journalRecords(other, cs, new JournalStyles()) })
    cmd.setThemeFonts(other, 'x', 'Arial', 'Arial')
    expect(record).toBeNull()
  })
  for (const seed of [1, 2, 3, 4, 5, 6, 7, 8]) {
    it(`replay equals the live workbook (seed ${seed})`, async () => {
      const rand = rng(seed)
      const pick = <T>(xs: T[]) => xs[Math.floor(rand() * xs.length)]
      const wb = new Workbook()
      createEngine(wb)
      cmd.addSheet(wb, 'Second')
      let base = await exportXlsx(wb)
      let journal = ''
      let needSnapshot = false
      let styles = new JournalStyles()
      wb.on(cs => {
        if (needSnapshot) return
        const records = journalRecords(wb, cs, styles)
        if (records === null) needSnapshot = true
        else journal += encodeRecords(records)
      })
      const styleChoices = [{ font: { bold: true } }, { fill: { color: '#FFFF00', pattern: 'solid' as const } }, { numberFormat: '0.00%' }]
      for (let step = 0; step < 60; step++) {
        const s = pick(wb.sheets)
        const r = Math.floor(rand() * 30), c = Math.floor(rand() * 6)
        const op = rand()
        if (op < 0.35) cmd.setCellInput(wb, s.id, r, c, String(Math.floor(rand() * 1000)))
        else if (op < 0.5) cmd.setCellInput(wb, s.id, r, c, `=A${1 + Math.floor(rand() * 30)}*2+${Math.floor(rand() * 9)}`)
        else if (op < 0.58) cmd.setCellInput(wb, s.id, r, c, pick(['hello', 'TRUE', '', '#N/A', '1/5/2024']))
        else if (op < 0.66) wb.transact('style', () => wb.setCellStyleId(s.id, r, c, wb.styles.intern(pick(styleChoices))))
        else if (op < 0.72) wb.transact('note', () => wb.setComment(s.id, r, c, rand() < 0.7 ? { text: `note ${step}` } : undefined))
        else if (op < 0.76) wb.transact('link', () => wb.setHyperlink(s.id, r, c, { target: `https://example.com/${step}` }))
        else if (op < 0.84) wb.undo()
        else if (op < 0.88) wb.redo()
        else if (op < 0.93) cmd.setRangeInputs(wb, s.id, { row: r, col: c }, [['1', '2'], ['=A1', 'x']])
        else if (op < 0.96) wb.transact('clear', () => { for (let i = 0; i < 4; i++) wb.setCell(s.id, r + i, c, undefined) })
        else cmd.insertRows?.(wb, s.id, r, 1)
        if (needSnapshot) {
          // Compaction / restart: a fresh recovery snapshot becomes the new base.
          base = await exportXlsx(wb)
          journal = ''
          styles = new JournalStyles()
          needSnapshot = false
        }
      }
      const replayed = await importXlsx(base)
      applyJournal(replayed, decodeJournal(journal))
      createEngine(replayed)
      wb.engine!.recalculate(true)
      // Recovered == live, as files: both through the same save + load (style normalisation etc.).
      const a = await importXlsx(await exportXlsx(replayed)), b = await importXlsx(await exportXlsx(wb))
      expect(firstDifference(cellsOnly(a), cellsOnly(b))).toBeNull()
    })
  }

  it('keeps the explicit-default style (Normal inside a formatted column)', async () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    const base = await exportXlsx(wb)
    let text = ''
    const styles = new JournalStyles()
    wb.on(cs => { text += encodeRecords(journalRecords(wb, cs, styles) ?? []) })
    const boldId = wb.styles.intern({ font: { bold: true } })
    wb.transact('fmt', () => { for (let r = 0; r < 10; r++) wb.setCell(s.id, r, 1, { value: r, styleId: boldId }) })
    wb.transact('normal', () => wb.setCell(s.id, 4, 1, { value: 4, styleId: wb.styles.explicitDefault() }))
    const back = await importXlsx(base)
    applyJournal(back, decodeJournal(text))
    const id = back.sheets[0].getCell(4, 1)?.styleId
    expect(back.styles.isExplicitDefault(id)).toBe(true)
    expect(back.styles.get(back.sheets[0].getCell(3, 1)?.styleId).font?.bold).toBe(true)
  })

  it('sends change sets over JOURNAL_MAX_CELLS cells (sort of a big table, its undo) to a snapshot', () => {
    const wb = new Workbook()
    createEngine(wb)
    const s = wb.sheets[0]
    const rows = JOURNAL_MAX_CELLS + 10
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, Array.from({ length: rows }, (_, r) => [String(r % 97), 'x' + r]))
    const styles = new JournalStyles()
    const seen: (number | null)[] = []
    const off = wb.on(cs => { const r = journalRecords(wb, cs, styles); seen.push(r && r.length) })
    cmd.sortRange(wb, s.id, { start: { row: 0, col: 0 }, end: { row: rows - 1, col: 1 } }, [{ col: 0, descending: true }] as never)
    wb.undo()
    cmd.setCellInput(wb, s.id, 0, 3, 'small')
    off()
    // Sort and undo: snapshot (null); a small edit after it journals normally.
    expect(seen).toEqual([null, null, 1])
  })

  it('ignores a torn final record', () => {
    const text = encodeRecords([{ t: 'c', s: 'Sheet1', k: 1, v: 1 }]) + '{"t":"c","s":"She'
    expect(decodeJournal(text)).toHaveLength(1)
  })
})
