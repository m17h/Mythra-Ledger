/**
 * The same workbook, saved by Excel as .xlsx, .xls, .xlsb and .ods (scripts/excel/make-formats.ps1),
 * reads the same from each; damaged files give what is left of them, or a message.
 */
import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { formatRange } from '../../model/address'
import { resolveColor } from '../../model/theme'
import type { Workbook } from '../../model/workbook'
import { Cfb } from '../cfb'
import { importXlsxFast } from '../fastImport'
import { importXlsx } from '../xlsx'
import { fileKind } from './detect'
import { convertForeign } from './index'

const file = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)))
const read = async (name: string) => { const c = (await convertForeign(file(name)))!; return { wb: await importXlsx(c.bytes), lost: c.lost, bytes: c.bytes } }

/** What a user would see of a workbook, as text to compare. */
function picture(wb: Workbook, o: { looks?: boolean } = {}): string[] {
  const out: string[] = [], color = (c?: string) => (c === undefined ? undefined : resolveColor(c, wb.props.theme?.colors)?.toUpperCase())
  for (const s of wb.sheets) {
    const at = (k: string, v: unknown) => out.push(`${s.name.replace('_', ' ')} ${k}: ${JSON.stringify(v)}`), p = s.props
    for (let r = 0; r < 45; r++) for (let c = 0; c < 8; c++) {
      const cell = s.getCell(r, c), look = wb.styles.get(s.styleIdAt(r, c)), v = cell?.value ?? null
      if (cell && (cell.value !== null || cell.formula !== undefined)) at(formatRange({ start: { row: r, col: c }, end: { row: r, col: c } }), [cell.formula?.replace(/Calc_sheet/g, "'Calc sheet'").replace(/STDEV\.S/, 'STDEV') === undefined ? null : cell.formula!.replace(/Calc_sheet/g, "'Calc sheet'").replace(/STDEV\.S/, 'STDEV'), cell.formula !== undefined && !v ? 0 : v, cell.arrayRange && formatRange(cell.arrayRange)])
      if (o.looks !== false && (r < 21 || cell)) at(`${r},${c} looks`, [look.numberFormat?.replace(/_\)|\\|"(?=[ -])|(?<=[ -])"/g, '').replace(/ ?;| $/g, ';') ?? 'General', !!look.font?.bold, !!look.font?.italic, !!look.font?.strike, look.font?.underline ?? null, look.font?.size ?? wb.props.defaultFont.size, look.font?.name ?? wb.props.defaultFont.name, color(look.font?.color) ?? '#000000', look.fill && (look.fill.pattern ?? 'solid') === 'solid' ? color(look.fill.color) : null, look.alignment?.horizontal, look.alignment?.vertical, look.alignment?.wrapText, look.alignment?.indent, look.alignment?.textRotation, look.border?.bottom?.style === 'dashDotDot' ? 'dashed' : look.border?.bottom?.style, look.protection?.locked, look.protection?.hidden])
    }
    at('sheet', [p.hidden, p.tabColor && color(p.tabColor), p.merges.map(formatRange).sort(), [...s.hiddenRows], [...s.hiddenCols], p.autoFilter && formatRange(p.autoFilter.range), p.autoFilter?.columns])
    at('notes', [...s.comments.values()].map((c) => c.text))
    at('links', [...s.hyperlinks.values()].map((l) => l.target))
    at('checks', p.dataValidations.map((v) => ({ ...v, id: undefined })))
    at('page', [p.print?.orientation, p.print?.margins?.left, p.print?.header, p.print?.printArea && formatRange(p.print.printArea), p.print?.printTitlesRows])
  }
  out.push(...wb.names.map((n) => `${n.name} ${n.formula.replace(/Calc_sheet/g, "'Calc sheet'")} ${!!n.scopeSheetId}`).sort())
  return out
}
const difference = (a: string[], b: string[]): string[] => { const x = new Set(a), y = new Set(b); return [...b.filter((l) => !x.has(l)).map((l) => '+ ' + l), ...a.filter((l) => !y.has(l)).map((l) => '- ' + l)] }

describe('workbooks saved by Excel in other formats', { timeout: 60_000 }, () => {
  it('knows them by their contents', () => {
    expect(['book.xlsx', 'book.xls', 'book.xlsb', 'book.ods', 'book95.xls', 'protected.xls', 'rc4-capi.xls'].map((n) => fileKind(file(n)))).toEqual(['xlsx', 'xls', 'xlsb', 'ods', 'xls', 'encrypted', 'encrypted'])
    expect([fileKind(new TextEncoder().encode('<html><table>')), fileKind(new Uint8Array(0)), fileKind(Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1))]).toEqual(['unknown', 'unknown', 'unknown'])
  })
  it.each(['book.xls', 'book.xlsb'])('%s is the same as the .xlsx', async (name) => {
    const [{ wb, lost }, same] = [await read(name), await importXlsx(file('book.xlsx'))]
    expect([lost, difference(picture(same), picture(wb))]).toEqual([[], []])
    expect(wb.sheets[0].props.conditionalFormats.length).toBe(4)
    expect([wb.sheets[0].props.freeze, wb.props.theme?.name]).toEqual([{ rows: 1, cols: 1 }, same.props.theme?.name])
  })
  it('book.ods is the same but for what the format does not hold', async () => {
    const [{ wb, lost }, same] = [await read('book.ods'), await importXlsx(file('book.xlsx'))]
    expect([lost, difference(picture(same, { looks: false }), picture(wb, { looks: false }))]).toEqual([[], []])
    expect(difference(picture(same), picture(wb)).filter((l) => !l.includes('looks'))).toEqual([])
    expect(difference(picture(same), picture(wb))).toHaveLength(0)
  })
  it('the two ways of importing agree on converted files', async () => {
    for (const name of ['book.xls', 'book.xlsb', 'book.ods']) {
      const { wb, bytes } = await read(name), fast = await importXlsxFast(bytes.slice())
      expect(difference(picture(wb), picture(fast))).toEqual([])
    }
  })
  it('Excel 95: its older records, one byte a character', async () => {
    const { wb } = await read('book95.xls'), s = wb.sheets[0]
    expect([s.getValue(1, 2), s.getCell(1, 5)?.formula, wb.sheets.map((x) => [x.name, !!x.props.hidden])]).toEqual(['Apple', 'D2*E2', [['Data', false], ['Calc sheet', false], ['Hidden', true], ['Very', true]]])
    expect(s.props.autoFilter && formatRange(s.props.autoFilter.range)).toBe('A1:F7')
    expect(wb.names.map((n) => [n.name, n.formula, n.scopeSheetId === wb.sheets[1].id])).toEqual([['Local', "'Calc sheet'!$B$2", true], ['Next', 'Data!$D2', false], ['Quantities', 'Data!$D$2:$D$7', false], ['Rate', '0.19', false]])
    expect(wb.sheets[1].getCell(0, 1)?.formula).toBe('SUM(Quantities)')
  })
  it('dates of the 1904 system', async () => {
    for (const name of ['mac.xls', 'mac.xlsb', 'mac.ods']) { const { wb } = await read(name); expect([name, wb.sheets[0].getValue(0, 0)]).toEqual([name, 45351]) }
  })
  it('protected sheets, ranges and structure keep their passwords', async () => {
    for (const name of ['protected.xlsb']) {
      const { wb } = await read(name), [a, b, c] = wb.sheets.map((s) => s.props)
      expect([!!a.protection?.password, a.protection?.allowSort, !!b.protection, b.protection?.password, c.protection]).toEqual([true, true, true, undefined, undefined])
      expect([a.protectedRanges?.map((r) => [r.name, r.ranges.map(formatRange).join(), !!r.password]), !!wb.props.protection?.password]).toEqual([[['Open', 'B1:B3', false], ['Secret', 'C2:C3', true]], true])
    }
  })
})

describe('damaged files', () => {
  /** A repeatable stream of numbers. */
  const random = (seed: number) => () => { seed = (Math.imul(seed, 1103515245) + 12345) >>> 0; return seed / 2 ** 32 }
  it.each(['book.xls', 'book.xlsb', 'book.ods', 'book95.xls'])('%s cut short or with wrong bytes: something, or a message', async (name) => {
    const whole = file(name), next = random(name.length)
    let opened = 0
    for (let i = 0; i < 30; i++) {
      const b = i % 3 === 0 ? whole.slice(0, Math.floor(next() * whole.length)) : whole.slice()
      if (i % 3) for (let k = 0; k < (i % 3 === 1 ? 3 : 200); k++) b[Math.floor(next() * b.length)] = Math.floor(next() * 256)
      const from = performance.now()
      try { const c = await convertForeign(b); if (c) { await importXlsxFast(c.bytes); opened++ } } catch (e) {
        expect((e as Error).constructor.name).toMatch(/^(Error|ZipError|XlsEncrypted)$/)
        expect((e as Error).message).toMatch(/[.!]$/)
      }
      expect(performance.now() - from).toBeLessThan(5000)
    }
    // Compressed parts have checksums; the plain records of .xls do not.
    if (name.endsWith('.xls')) expect(opened).toBeGreaterThan(5)
  }, 120_000)
  it('wrong bytes inside the records of a binary workbook', async () => {
    // In a stream of its own there is no checksum in the way.
    const whole = file('book.xls'), at = Buffer.from(whole).indexOf(Buffer.from([0x09, 0x08, 0x10, 0x00, 0x00, 0x06])), size = new Cfb(whole).stream('Workbook')!.length, next = random(5)
    let opened = 0
    for (let i = 0; i < 40; i++) {
      const b = whole.slice()
      for (let k = 0; k < 40; k++) b[at + 600 + Math.floor(next() * (size - 600))] = [0, 0xff, 0x7f, Math.floor(next() * 256)][k & 3]
      try { const c = await convertForeign(b); if (c) { await importXlsxFast(c.bytes); opened++ } } catch (e) { expect((e as Error).constructor.name).toMatch(/^(Error|XlsEncrypted)$/) }
    }
    expect(opened).toBeGreaterThan(35)
  }, 120_000)
})

it('rules of an .xlsx: what is explicitly off stays off, texts are kept', async () => {
  const wb = await importXlsx(file('book.xlsx')), zip = await JSZip.loadAsync(file('book.xlsx')), path = 'xl/worksheets/sheet1.xml'
  expect(wb.sheets[0].props.conditionalFormats[0].rules[0]).toMatchObject({ type: 'cellIs', style: { font: { bold: true } } })
  expect((wb.sheets[0].props.conditionalFormats[0].rules[0] as { style: { font: { italic?: boolean } } }).style.font.italic).toBeFalsy()
  zip.file(path, (await zip.file(path)!.async('string')).replace(/<cfRule type="cellIs"[\s\S]*?<\/cfRule>/, '<cfRule type="beginsWith" priority="1" operator="beginsWith" text="x&quot;y"><formula>LEFT(D2,LEN("x""y"))="x""y"</formula></cfRule><cfRule type="containsText" priority="2" operator="containsText" text="z"><formula>NOT(ISERROR(SEARCH($A$1,D2)))</formula></cfRule>'))
  const rules = (await importXlsx(await zip.generateAsync({ type: 'uint8array' }))).sheets[0].props.conditionalFormats[0].rules
  expect(rules).toMatchObject([{ type: 'containsText', operator: 'beginsWith', text: 'x"y' }, { type: 'expression', formula: 'NOT(ISERROR(SEARCH($A$1,D2)))' }])
})
