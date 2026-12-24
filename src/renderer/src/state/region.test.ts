/** Typing and showing by the user's region, through the window's own routes. Also runs with the document host on. */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import { parseRange } from '@core/model/address'
import * as core from '@core/commands'
import { boxNumber, shownList, shownValue, storedList, storedValue, typedNumber } from '@core/commands/boxText'
import { foreignSigns, localCode, referenceParts, shownReferences, typedCode } from '@core/locale/formulaText'
import { region, regionOf, setUserRegion, US } from '@core/locale/region'
import { executeTool } from '@core/api'
import { cmd } from '../host/cmd'
import { useDoc } from './doc'
import { useUi } from './ui'
import { useSettings } from './settings'
import { loadRegion, regionFor, validSeparator } from './region'
import { beginEdit, canPoint, commitEdit, pointAt } from '../editing/session'
import { registerActions } from '../commands/actions'
import { run } from '../commands/registry'
import { selectCell } from '../commands/nav'
import { callAtCaret } from '../analysis/logic'
import { canInsertRef, cycleAbsolute, functionAtCaret, tokenize } from '../formula/tokens'
import { formatPresets, presetFor, regionalFormats } from '../format/numfmt'
import { formatted, viewportFormatted } from '../grid/render'
import { structuredRefs } from '../tables/structuredEdit'

registerActions()
const at = (s: string) => parseRange(s)!.start
const doc = () => useDoc.getState()
const sheet = () => doc().workbook.sheets[0]
const cell = (s: string) => sheet().getCell(at(s).row, at(s).col)
const message = () => { const d = useUi.getState().dialog; return d?.type === 'message' ? d.message : null }
const answer = () => { const d = useUi.getState().dialog; if (d?.type === 'message') { useUi.setState({ dialog: null }); d.onResult?.('OK') } }
const german = () => useSettings.getState().update({ region: { tag: 'de-DE' } })
async function type(where: string, text: string): Promise<boolean> {
  selectCell(at(where))
  beginEdit({ text })
  return commitEdit(null)
}
const editing = (where: string) => { selectCell(at(where)); beginEdit(); const t = useUi.getState().editing!.text; useUi.setState({ editing: null }); return t }

beforeEach(() => {
  useUi.setState({ editing: null, dialog: null, clip: null })
  doc().setWorkbook(new Workbook())
  german()
})
afterEach(() => { useUi.setState({ editing: null, dialog: null }); useSettings.getState().update({ region: { tag: '' } }) })

describe('typing into cells', () => {
  it('takes numbers, dates and formulas the way they are written in Germany, and keeps the invariant form', async () => {
    await type('A1', '1.234,5')
    await type('A2', '3.4.2024')
    await type('A3', '=RUNDEN(1;2)')
    await type('A4', '=ROUND(A1*1,5;1)')
    await type('A5', '12,50 €')
    expect(cell('A1')?.value).toBe(1234.5)
    expect(cell('A2')?.value).toBe(45385)
    expect(cell('A4')).toMatchObject({ formula: 'ROUND(A1*1.5,1)', value: 1851.8 })
    expect(cell('A5')?.value).toBe(12.5)
    expect(editing('A1')).toBe('1234,5')
    expect(editing('A2')).toBe('03.04.2024')
    expect(editing('A4')).toBe('=ROUND(A1*1,5;1)')
    expect(viewportFormatted(sheet(), 1, 0, cell('A2')!, doc().workbook.styles.get(sheet().styleIdAt(1, 0)).numberFormat).text).toMatch(/^0?3\.0?4\.2024$/)
  })

  it('leaves a formula alone that was only looked at, and refuses the signs of another region with a reason', async () => {
    await type('A1', '=ROUND(1,25;1)')
    const token = doc().workbook.historyToken
    selectCell(at('A1'))
    beginEdit()
    expect(await commitEdit(null)).toBe(true)
    expect(doc().workbook.historyToken).toBe(token)
    selectCell(at('B1'))
    beginEdit({ text: '=ROUND(1.25,1)' })
    const done = commitEdit(null)
    await Promise.resolve()
    expect(message()).toContain('=ROUND(1,25;1)')
    answer()
    expect(await done).toBe(false)
    expect(useUi.getState().editing?.text).toBe('=ROUND(1.25,1)')
    expect(cell('B1')).toBeUndefined()
  })

  it('inserts today and the time so that they are read back', async () => {
    selectCell(at('A1'))
    run('edit.insertDate')
    const text = useUi.getState().editing!.text
    expect(text).toMatch(/^\d\d\.\d\d\.\d{4}$/)
    await commitEdit(null)
    expect(typeof cell('A1')?.value).toBe('number')
    selectCell(at('A2'))
    run('edit.insertTime')
    expect(useUi.getState().editing!.text).toMatch(/^\d\d:\d\d$/)
    await commitEdit(null)
    expect(cell('A2')?.value).toBeLessThan(1)
  })
})

describe('the formula editor', () => {
  it('knows arguments, references and where to point', () => {
    const f = '=IF(A1>1,5;$B$2;{1.2;3.4})'
    expect(tokenize(f).filter((t) => t.type === 'sep').length).toBe(5)
    expect(tokenize(f).filter((t) => t.type === 'number').map((t) => t.text)).toEqual(['1,5', '1', '2', '3', '4'])
    expect(functionAtCaret('=ROUND(1,5;', 11)).toEqual({ name: 'ROUND', argIndex: 1 })
    expect(callAtCaret('=ROUND(1,5;2)', 3)?.args).toEqual(['1,5', '2'])
    expect(cycleAbsolute('=ROUND(1,5;A1)', 13)?.text).toBe('=ROUND(1,5;$A$1)')
    expect(canInsertRef('=SUM(1,', 7)).toBe(false)
    expect(canInsertRef('=SUM(1;', 7)).toBe(true)
    beginEdit({ text: '=SUM(1,5;' })
    expect(canPoint()).toBe(true)
    pointAt(at('C3'), false)
    expect(useUi.getState().editing?.text).toBe('=SUM(1,5;C3')
  })

  it('finds table references with the separators of the region', () => {
    const wb = new Workbook()
    core.setRangeInputs(wb, wb.sheets[0].id, { row: 0, col: 0 }, [['A', 'B'], [1, 2], [3, 4]])
    core.createTable(wb, wb.sheets[0].id, parseRange('A1:B3')!, { name: 'T' })
    const at = { sheetId: wb.sheets[0].id, row: 9, col: 9 }
    expect(structuredRefs(wb, '=SUM(1,5;T[[#All];[B]];T[A])', at).map((r) => [r.text, r.range.start.row])).toEqual([['T[[#All],[B]]', 0], ['T[A]', 1]])
  })
})

describe('changing the region', () => {
  it('shows everything the new way at once, recalculates texts, and leaves the document unchanged', async () => {
    await type('A1', '1234,5')
    cmd.formatRange(doc().workbook, sheet().id, parseRange('A1')!, { numberFormat: '#,##0.00' })
    await type('A2', '=A1&""')
    await type('A3', '=VALUE("1,5")')
    const token = doc().workbook.historyToken
    const shown = () => formatted(cell('A1')!, '#,##0.00').text
    expect([shown(), cell('A2')?.value, cell('A3')?.value]).toEqual(['1.234,50', '1234,5', 1.5])
    useSettings.getState().update({ region: { tag: '' } })
    expect(region()).toBe(US)
    await new Promise((r) => setTimeout(r, 0)) // the document host sends new values on the next turn
    expect([shown(), cell('A2')?.value, cell('A3')?.value]).toEqual(['1,234.50', '1234.5', { type: 'error', code: '#VALUE!' }])
    expect(editing('A3')).toBe('=VALUE("1,5")')
    expect(doc().workbook.historyToken).toBe(token)
  })

  it('keeps Claude in the invariant form', async () => {
    await type('A1', '1,5')
    const wb = doc().workbook, ctx = { wb, activeSheetId: wb.sheets[0].id }
    if (!wb.engine) return
    const read = JSON.stringify(await executeTool(ctx as never, 'read_range', { range: 'A1' }))
    expect(read).toContain('1.5')
    expect(region().tag).toBe('de-DE')
  })
})

describe('boxes of dialogs', () => {
  it('keep numbers, dates, lists and formulas in the invariant form', () => {
    expect([storedValue('1,5'), storedValue('3.4.2024'), storedValue('=A1*1,5'), storedValue('SUM(A1;2)'), storedValue('12,5%'), storedValue('')]).toEqual(['1.5', '45385', '=A1*1.5', 'SUM(A1,2)', '0.125', ''])
    expect([shownValue('1.5'), shownValue('45385', 'date'), shownValue('1/2/2024'), shownValue('=SUM(A1,1.5)'), shownValue('0.5', 'time'), shownValue('"a,b"')]).toEqual(['1,5', '03.04.2024', '02.01.2024', '=SUM(A1;1,5)', '12:00:00', '"a,b"'])
    expect(storedList('Ja; Nein;1,5')).toEqual({ list: 'Ja,Nein,1.5' })
    expect(storedList('a,b;c')).toHaveProperty('problem')
    expect(storedList('=A1:A3')).toEqual({ list: '=A1:A3' })
    expect(shownList('Yes,No,1.5')).toBe('Yes;No;1,5')
    expect([typedNumber('1,5'), typedNumber('1.234,5'), typedNumber('0.05'), typedNumber(''), typedNumber('x')]).toEqual([1.5, 1234.5, 0.05, NaN, NaN])
    expect(boxNumber(1234.5)).toBe('1234,5')
    expect(referenceParts("A1:A2;'x;y'!B1,C1")).toEqual(['A1:A2', "'x;y'!B1", 'C1'])
    expect(shownReferences("A1:A2,'x,y'!B1")).toBe("A1:A2;'x,y'!B1")
  })

  it('are as they were in the US', () => {
    setUserRegion(US)
    expect([storedValue('1.5'), storedValue('=SUM(1,2)'), storedValue('A1*2'), shownValue('=SUM(1,2)'), shownValue('0.10')]).toEqual(['1.5', '=SUM(1,2)', 'A1*2', '=SUM(1,2)', '0.10'])
    expect(storedList('a;b,c')).toEqual({ list: 'a;b,c' })
    expect(foreignSigns('=SUM(1;2)')).toBeUndefined()
    expect([localCode('#,##0.00'), typedCode('#.##0,00')]).toEqual(['#,##0.00', '#.##0,00'])
    expect([formatPresets()[2].format, presetFor('"$"#,##0.00')?.id, presetFor('[$-F800]dddd, mmmm dd, yyyy')?.id]).toEqual(['"$"#,##0.00', 'currency', 'longDate'])
  })

  it('show and take format codes the local way, without changing an untouched one', () => {
    expect([localCode('#,##0.00 "a.b"'), localCode('0.000'), localCode('dd.mm.yyyy'), localCode('mm:ss.0')]).toEqual(['#.##0,00 "a.b"', '0,000', 'dd.mm.yyyy', 'mm:ss,0'])
    expect([typedCode('#.##0,00'), typedCode('0,000'), typedCode('#,##0.00'), typedCode('TT.MM.JJJJ'), typedCode('#,##0', '#.##0')]).toEqual(['#,##0.00', '0.000', '#,##0.00', 'dd.MM.yyyy', '#.##0'])
    expect(presetFor(formatPresets().find((p) => p.id === 'accounting')!.format)?.id).toBe('accounting')
    expect(presetFor('#,##0.00 "€"')?.id).toBe('currency')
    expect(regionalFormats([['$#,##0', 'Currency ($1,234)'], ['', 'General']])).toEqual([['#,##0 "€"', 'Currency (1.235 €)'], ['', 'General']])
  })

  it('give the Currency style the currency of the region, kept in the workbook', () => {
    const wb = doc().workbook
    cmd.applyCellStyle(wb, sheet().id, [parseRange('A1')!], 'Currency')
    expect(wb.styles.get(sheet().styleIdAt(0, 0)).numberFormat).toContain('€')
    expect(wb.props.cellStyles?.find((s) => s.name === 'Currency')?.style.numberFormat).toContain('€')
  })
})

describe('the setting', () => {
  it('is what the system says, with own separators', () => {
    const windows = { LocaleName: 'de-DE', sDecimal: ',', sThousand: ' ', sList: ';', sShortDate: 'dd.MM.yy', sCurrency: '€', iCurrency: '3', iFirstDayOfWeek: '0' }
    expect(regionFor({ tag: '' }, { tag: 'en-US', windows })).toMatchObject({ tag: 'de-DE', thousands: ' ', list: ';', shortDate: expect.stringMatching(/yy$/) })
    expect(regionFor({ tag: '', decimal: '.', thousands: "'" }, { tag: 'en-US', windows })).toMatchObject({ decimal: '.', thousands: "'" })
    expect(regionFor({ tag: 'fr-FR' }, { tag: 'en-US', windows })).toEqual(regionOf('fr-FR'))
    expect(regionFor({ tag: '' }, null)).toBe(US)
    expect(regionFor({ tag: '', decimal: ',', thousands: '.' }, null)).toMatchObject({ decimal: ',', thousands: '.', list: ';' })
    expect(regionFor({ tag: '' }, { tag: 'en-US', windows: { LocaleName: 'en-US', sDecimal: '.', sThousand: ',', sList: ',', sShortDate: 'M/d/yyyy' } })).toBe(US)
  })
  it('is read back only when it makes sense', () => {
    expect(loadRegion(undefined)).toEqual({ tag: '' })
    expect(loadRegion({ tag: 'de-DE', decimal: ',', thousands: ',' })).toEqual({ tag: 'de-DE', decimal: ',' })
    expect(loadRegion({ tag: 'not a tag!', decimal: '5' })).toEqual({ tag: '' })
    expect([validSeparator(' '), validSeparator('\u00a0'), validSeparator('1'), validSeparator('-'), validSeparator(';')]).toEqual([true, true, false, false, false])
  })
})
