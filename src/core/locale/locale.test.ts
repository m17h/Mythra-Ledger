import { afterEach, describe, expect, it } from 'vitest'
import { editText, parseInput, setCellInput } from '../commands'
import { applyAutoFilter, computeFilteredRows, filterChoices } from '../commands/filter'
import { findAll, replaceAll } from '../commands/findReplace'
import { executeTool } from '../api'
import { createEngine } from '../engine'
import { clockText, countText, formatCellValue, momentText } from '../format'
import { exportCsv, importCsv } from '../io/csv'
import { dateToSerial } from '../model/dates'
import { Workbook } from '../model/workbook'
import { invariantCode, invariantFormula, localFormula, STRAY } from './formulaText'
import { accountingCode, codeOfPicture, currencyCode, dateNames, codeOfIcu, inInvariant, region, regionOf, regionOfMac, regionOfWindows, setUserRegion, US, userRegion } from './region'

const DE = regionOf('de-DE')
const FR = regionOf('fr-FR')
const GB = regionOf('en-GB')
const JP = regionOf('ja-JP')
const FI = regionOf('fi-FI')
const show = (v: number, f?: string) => formatCellValue(v, f).text
const day = dateToSerial(2024, 3, 5)
const inRegion = <T>(r: typeof US, fn: () => T): T => { setUserRegion(r); return fn() }
afterEach(() => void setUserRegion(US))

const book = () => { const wb = new Workbook(); wb.engine = createEngine(wb); const s = wb.sheets[0]; return { wb, s, put: (a: [number, number], t: string) => setCellInput(wb, s.id, a[0], a[1], t), at: (r: number, c = 0) => s.getValue(r, c) } }

describe('regions', () => {
  it('are derived from a language tag; the US and unknown tags give the US form itself', () => {
    expect(regionOf('en-US')).toBe(US)
    expect(regionOf('??')).toBe(US)
    expect(DE).toMatchObject({ decimal: ',', thousands: '.', list: ';', order: 'dmy', dateSep: '.', shortDate: 'dd\\.mm\\.yyyy', firstDay: 1 })
    expect(GB).toMatchObject({ tag: 'en-GB', decimal: '.', list: ',', order: 'dmy', firstDay: 1 })
    expect(JP).toMatchObject({ order: 'ymd', firstDay: 0, currency: { digits: 0 } })
    for (const t of ['fr-CA', 'pl-PL', 'sv-SE', 'bg-BG', 'ar-SA', 'th-TH', 'zh-TW', 'hr-HR', 'ko-KR', 'lt-LT', 'pt-BR', 'de-CH', 'es-MX', 'el-GR', 'hi-IN', 'en-IN', 'hu-HU', 'vi-VN']) {
      const r = regionOf(t)
      expect(r.decimal === r.thousands || r.list === r.decimal, t).toBe(false)
      // What the short date shows reads as the same day.
      setUserRegion(r)
      expect(parseInput(show(day, 'm/d/yyyy')).value, t).toBe(day)
      expect(parseInput(editText({ value: day + 0.55 }, 'm/d/yyyy')).value, t).toBeCloseTo(day + 0.55, 4)
    }
  })

  it('take what is set in Windows', () => {
    const us = { LocaleName: 'en-US', sDecimal: '.', sThousand: ',', sList: ',', sShortDate: 'M/d/yyyy', sLongDate: 'dddd, MMMM d, yyyy', sTimeFormat: 'h:mm:ss tt', sTime: ':', sCurrency: '$', iCurrency: '0', iCurrDigits: '2', iFirstDayOfWeek: '6' }
    expect(regionOfWindows(us, 'en-US')).toBe(US)
    expect(regionOfWindows({ ...us, sShortDate: 'yyyy-MM-dd' }, 'en-US')).toMatchObject({ order: 'ymd', dateSep: '-', shortDate: 'yyyy-mm-dd', decimal: '.' })
    // A decimal comma without another list separator: Excel takes the semicolon.
    expect(regionOfWindows({ ...us, sDecimal: ',', sThousand: '.' }, 'en-US').list).toBe(';')
    expect(regionOfWindows({ LocaleName: 'de-DE', sShortDate: 'dd.MM.yy', iCurrency: '3', sCurrency: '€', iFirstDayOfWeek: '0' }, 'en-US')).toMatchObject({ shortDate: 'dd\\.mm\\.yy', currency: { before: false, space: true }, firstDay: 1 })
    expect(codeOfPicture("dddd, d 'de' MMMM 'de' yyyy")).toBe('dddd, d "de" mmmm "de" yyyy')
    expect(codeOfPicture('HH.mm.ss', true)).toBe('hh:mm:ss')
    expect(regionOfWindows({}, 'fr-FR').tag).toBe('fr-FR')
  })

  it('take what was changed in macOS, and leave out what cannot be read', () => {
    expect(regionOfMac('en-US', {})).toBe(US)
    expect(regionOfMac('en-US', { decimal: ',', thousands: '.', shortDate: 'dd.MM.y', hours: 24, firstDay: 2 })).toMatchObject({ decimal: ',', thousands: '.', list: ';', order: 'dmy', dateSep: '.', shortDate: 'dd\\.mm\\.yyyy', longTime: 'hh:mm:ss', firstDay: 1 })
    expect(regionOfMac('de-DE', { decimal: '.', thousands: "'" }, { thousands: ' ' })).toMatchObject({ decimal: '.', thousands: ' ' })
    expect(regionOfMac('en-US', { shortDate: 'M/d/y' })).toBe(US)
    expect(regionOfMac('de-DE', { shortDate: 'w Q', longDate: 'y' })).toEqual(DE)
    expect(codeOfIcu("EEEE, d 'de' MMMM 'de' y")).toBe('dddd, d "de" mmmm "de" yyyy')
  })

  it('is US inside inInvariant, also after an error, and stays the user\'s for the calculation', () => {
    setUserRegion(DE)
    inInvariant(() => { expect(region()).toBe(US); expect(userRegion().tag).toBe('de-DE'); inInvariant(() => {}); expect(region()).toBe(US) })
    expect(() => inInvariant(() => { throw new Error('x') })).toThrow('x')
    expect(region().tag).toBe('de-DE')
  })
})

describe('groups of digits and halves of the day', () => {
  it('India groups by lakh and crore, in every code with a comma', () => {
    setUserRegion(regionOf('en-IN'))
    expect([show(123456789.5, '#,##0.00'), show(-100000, '#,##0'), show(999, '#,##0'), show(12345, '#,##0'), show(123456, '#,##0,')]).toEqual(['12,34,56,789.50', '-1,00,000', '999', '12,345', '123'])
    expect(show(12345, '0,000,000')).toBe('00,12,345')
    expect(parseInput('12,34,567')).toMatchObject({ value: 1234567, impliedFormat: '#,##0' })
    expect(parseInput('12,345')).toMatchObject({ value: 12345 })
    expect(parseInput('1,2,345').value).toBe('1,2,345')
    expect(countText(1234567)).toBe('12,34,567')
    setUserRegion(US)
    expect(parseInput('12,34,567').value).toBe('12,34,567')
    expect(show(1234567, '#,##0')).toBe('1,234,567')
    // The way it is written where the system groups by thousands.
    const lakh = '[>=10000000]##\\,##\\,##\\,##0;[>=100000]##\\,##\\,##0;##,##0'
    expect([show(123456789, lakh), show(1234567, lakh), show(12345, lakh), show(12, lakh)]).toEqual(['12,34,56,789', '12,34,567', '12,345', '12'])
    expect(regionOfWindows({ LocaleName: 'en-US', sGrouping: '3;2;0' }, 'en-US').indian).toBe(true)
    expect(regionOfWindows({ LocaleName: 'hi-IN', sGrouping: '3;0' }, 'en-US').indian).toBe(false)
  })
  it('AM and PM have the words of the region or of the language in the code, and read back', () => {
    for (const [tag, am, pm] of [['ja-JP', '午前', '午後'], ['ko-KR', '오전', '오후'], ['sv-SE', 'fm', 'em'], ['en-GB', 'AM', 'PM']]) {
      setUserRegion(regionOf(tag))
      expect([show(0.25, 'h:mm AM/PM'), show(0.75, 'h:mm:ss AM/PM')], tag).toEqual([`6:00 ${am}`, `6:00:00 ${pm}`])
      expect(parseInput(`6:30 ${pm}`), tag).toMatchObject({ value: 0.7708333333333334, impliedFormat: 'h:mm AM/PM' })
      expect(parseInput('6:30 PM').value, tag).toBeCloseTo(0.7708333, 6)
    }
    setUserRegion(JP)
    expect(parseInput('午後 6:30').value).toBeCloseTo(0.7708333, 6)
    expect(parseInput('午後').value).toBe('午後')
    setUserRegion(US)
    expect([show(0.75, '[$-411]h:mm AM/PM'), show(0.75, '[$-409]h:mm AM/PM'), show(0.75, 'h:mm A/P')]).toEqual(['6:00 午後', '6:00 PM', '6:00 P'])
    // Where Windows has no words for them Excel shows the English ones.
    expect(regionOfWindows({ LocaleName: 'sv-SE', s1159: '', s2359: '' }, 'en-US')).toMatchObject({ am: 'AM', pm: 'PM' })
  })
  it('messages have counts and moments of the region', () => {
    const d = new Date(2024, 2, 5, 14, 7, 9)
    expect([countText(1234.5), momentText(d), momentText(d, false), clockText(d)]).toEqual(['1,234.5', '3/5/2024 2:07:09 PM', '3/5/2024', '2:07 PM'])
    setUserRegion(DE)
    expect([countText(1234567), momentText(d), clockText(d)]).toEqual(['1.234.567', '05.03.2024 14:07:09', '14:07'])
    setUserRegion(GB)
    expect(show(day, 'd-mmm')).toBe('05-Mar')
  })
})

describe('number formats', () => {
  it('show separators, system dates and names of the region', () => {
    setUserRegion(DE)
    expect(show(1234567.891, '#,##0.00')).toBe('1.234.567,89')
    expect(show(0.5)).toBe('0,5')
    expect(show(12345, '0.00E+00')).toBe('1,23E+04')
    expect(show(day, 'm/d/yyyy')).toBe('05.03.2024')
    expect(show(day + 0.55, 'm/d/yyyy h:mm')).toBe('05.03.2024 13:12')
    expect(show(day, '[$-F800]dddd, mmmm dd, yyyy')).toBe('Dienstag, 5. März 2024')
    expect(show(0.55, '[$-F400]h:mm:ss AM/PM')).toBe('13:12:00')
    expect(['d-mmm-yy', 'd-mmm', 'mmm-yy'].map((f) => show(day, f))).toEqual(['05. Mrz 24', '05. Mrz', 'Mrz 24'])
    expect(show(day, 'dd/mm/yyyy')).toBe('05.03.2024')
    expect(show(day, 'yyyy-mm-dd')).toBe('2024-03-05')
    expect(show(1.5 / 86400, 'ss.00')).toBe('01,50')
    setUserRegion(FI)
    expect(show(0.55, 'h:mm')).toBe('13.12')
  })

  it('follow a language named in the code, in every region', () => {
    expect(show(day, '[$-407]dddd, d. mmmm yyyy')).toBe('Dienstag, 5. März 2024')
    expect(show(day, '[$-de-DE]mmm')).toBe('Mrz')
    expect(show(day, '[$-40C]dddd d mmmm yyyy')).toBe('mardi 5 mars 2024')
    expect(show(day, '[$-C0A]ddd d mmm yyyy')).toBe('ma. 5 mar. 2024')
    expect(show(day, '[$-419]dddd d mmmm')).toBe('вторник 5 Март')
    expect(show(day, '[$-408]dddd d mmmm')).toBe('Τρίτη 5 Μάρτιος')
    expect(show(day, '[$-410]mmmm mmm mmmmm')).toBe('marzo mar m')
    expect(show(day, '[$-1010409]mmmm')).toBe('March')
    expect(show(day, '[$-FFFF]mmmm')).toBe('March')
    setUserRegion(DE)
    expect(show(day, '[$-409]d-mmm-yy')).toBe('5-Mar-24')
    expect(show(1234.5, '#,##0.00 [$€-407]')).toBe('1.234,50 €')
  })

  it('offer the currency of the region', () => {
    expect(currencyCode()).toBe('"$"#,##0.00')
    expect(accountingCode()).toContain('_("$"* #,##0.00_)')
    expect(currencyCode(undefined, DE)).toBe('#,##0.00 "€"')
    expect(currencyCode(undefined, JP)).toBe('"￥"#,##0')
    setUserRegion(DE)
    expect(show(-1234.5, accountingCode())).toContain('1.234,50 €')
  })
})

describe('typing', () => {
  const read = (t: string) => { const p = parseInput(t); return [p.value, p.impliedFormat] }
  it('reads numbers and dates of the region', () => {
    setUserRegion(DE)
    expect(read('1,5')).toEqual([1.5, undefined])
    expect(read('1.234,5')).toEqual([1234.5, '#,##0.00'])
    expect(read('1.234')).toEqual([1234, '#,##0'])
    expect(read('12,5%')).toEqual([0.125, '0.00%'])
    expect(read('5 €')).toEqual([5, '#,##0 "€"'])
    expect(read('-5,25 €')).toEqual([-5.25, '#,##0.00 "€"'])
    expect(read('3.4.2024')).toEqual([dateToSerial(2024, 4, 3), 'm/d/yyyy'])
    expect(read('3/4/24')).toEqual([dateToSerial(2024, 4, 3), 'm/d/yyyy'])
    expect(read('5. März 2024')).toEqual([day, 'd-mmm-yy'])
    expect(read('5. Mrz 2024')).toEqual([day, 'd-mmm-yy'])
    expect(read('5-Mar-2024')).toEqual([day, 'd-mmm-yy'])
    expect(read('2024-03-05')).toEqual([day, 'yyyy-mm-dd'])
    expect(read('5.3.2024 13:12:30,5')[0]).toBeCloseTo(day + (13 * 3600 + 750.5) / 86400, 9)
    // As in Excel: a dot between two small numbers is a date there.
    expect(read('1.5')).toEqual([dateToSerial(new Date().getFullYear(), 5, 1), 'd-mmm'])
    for (const t of ['31.2.2024', '1,234.5', '1.2.3.4', '13.13.2024', '1,2,3', '$5']) expect(read(t), t).toEqual([t, undefined])
    expect(parseInput('+A1*1,5').formula).toBe('+A1*1.5')
  })
  it('reads groups between spaces, other orders and other currencies', () => {
    setUserRegion(FR)
    for (const t of ['1 234,5', '1\u202f234,5', '1\u00a0234,5']) expect(parseInput(t).value, JSON.stringify(t)).toBe(1234.5)
    expect(parseInput('3 1/2').value).toBe(3.5)
    expect(parseInput('12 345 678').value).toBe(12345678)
    expect(parseInput('12 34').value).toBe('12 34')
    expect(read('05/03/2024')).toEqual([day, 'm/d/yyyy'])
    setUserRegion(GB)
    expect(read('£5.50')).toEqual([5.5, '"£"#,##0.00'])
    expect(read('3/4')).toEqual([dateToSerial(new Date().getFullYear(), 4, 3), 'd-mmm'])
    expect(read('1,234.5')[0]).toBe(1234.5)
    setUserRegion(JP)
    expect(read('2024/3/5')).toEqual([day, 'm/d/yyyy'])
    expect(read('24/3/5')).toEqual([day, 'm/d/yyyy'])
    expect(read('2024年3月5日')[0]).toBe(day)
    setUserRegion(regionOf('da-DK'))
    expect(read('5 kr.')[0]).toBe(5)
    setUserRegion(regionOf('es-ES'))
    expect(read('5 de marzo de 2024')[0]).toBe(day)
  })
  it('gives back in the formula bar what reads as the same value', () => {
    for (const r of [US, DE, FR, GB, JP, FI, regionOf('ko-KR'), regionOf('sv-SE')]) {
      setUserRegion(r)
      for (const [v, f] of [[1.5, undefined], [-1234.5678, '#,##0'], [0.125, '0.0%'], [day, 'd-mmm'], [day + 0.5503125, 'm/d/yyyy h:mm'], [0.25, 'h:mm']] as [number, string | undefined][])
        expect(parseInput(editText({ value: v }, f)).value, `${r.tag} ${v} ${editText({ value: v }, f)}`).toBeCloseTo(v, 9)
      expect(editText({ value: '1,5' })).toBe(r.decimal === ',' ? "'1,5" : '1,5')
    }
  })
})

describe('formulas', () => {
  const both = (inv: string, local: string, r = DE) => { expect(localFormula(inv, r)).toBe(local); expect(invariantFormula(local, r)).toBe(inv); expect(local).toHaveLength(inv.length) }
  it('are written with the signs of the region, position by position', () => {
    both('=SUM(1.5,A2,.25)', '=SUM(1,5;A2;,25)')
    both('=IF(A1="1,5;x",{1.5,2;3,4},"a""b,c")', '=IF(A1="1,5;x";{1,5.2;3.4};"a""b,c")')
    both("='Q1, 2024.x'!A1+[1]Sheet1!B2*1.5E-3", "='Q1, 2024.x'!A1+[1]Sheet1!B2*1,5E-3")
    both('=Table1[[#All],[Sales, net]]+Table1[a.b]', '=Table1[[#All];[Sales, net]]+Table1[a.b]')
    both('=NORM.DIST(1,0.5,1,TRUE)+my.name', '=NORM.DIST(1;0,5;1;TRUE)+my.name')
    both('=SUM((A1:A2,C1:C2),A1:.A10,1.:.5)', '=SUM((A1:A2;C1:C2);A1:.A10;1.:.5)')
    both('={"a","b"}', '={"a"\\"b"}', regionOf('es-ES'))
    both('=SUM(1.5,2)', '=SUM(1.5;2)', regionOf('de-CH'))
    expect(localFormula('=SUM(1.5,2)', US)).toBe('=SUM(1.5,2)')
    expect(invariantFormula('=SUM(1.5;2)', US)).toBe('=SUM(1.5;2)')
  })
  it('refuse signs that would mean something else', () => {
    for (const t of ['=SUM(A1,B1)', '=1.5+2', '=ROUND(A1,2)']) expect(invariantFormula(t, DE), t).toContain(STRAY)
    // "1,2" is a number there, as in Excel.
    expect(invariantFormula('=SUM(1,2)', DE)).toBe('=SUM(1.2)')
    const { wb } = book()
    expect(wb.engine!.validate(invariantFormula('SUM(A1,B1)', DE))).toBeTruthy()
    expect(invariantFormula('="unfinished; 1,5', DE)).toBe('="unfinished; 1,5')
    expect(invariantFormula("=Table1[it's", DE)).toBe("=Table1[it's")
  })
  it('read format codes of TEXT as Excel does there, and those from elsewhere', () => {
    const code = (c: string, r = DE) => invariantCode(c, r)
    expect(['#.##0,00', '0,00', '#,##0.00', '0.0', '0.00%', '0,000', '#,##0'].map((c) => code(c))).toEqual(['#,##0.00', '0.00', '#,##0.00', '0.0', '0.00%', '0.000', '#,##0'])
    expect(code('TT.MM.JJJJ')).toBe('dd.MM.yyyy')
    expect(code('dd.mm.yyyy')).toBe('dd.mm.yyyy')
    expect(code('jj/mm/aaaa', FR)).toBe('dd/mm/yyyy')
    expect(code('hh:mm:ss')).toBe('hh:mm:ss')
    expect(code('"Tag" T')).toBe('"Tag" d')
    expect(code('#,##0.00', US)).toBe('#,##0.00')
  })
})

describe('calculation', () => {
  it('converts between text and numbers in the user\'s region, stored values stay', () => {
    setUserRegion(DE)
    const { wb, put, at } = book()
    put([0, 0], '1,5')
    put([1, 0], '="x"&A1')
    put([2, 0], '=VALUE("2,5")+"1.000"')
    put([3, 0], '=DATEVALUE("5.3.2024")')
    put([4, 0], '=TEXT(1234.5,"#.##0,00")')
    put([5, 0], '=TEXT(1234.5,"#,##0.00")')
    put([6, 0], '=FIXED(1234.567,2)&DOLLAR(5)')
    put([7, 0], '=NUMBERVALUE("1.234,5")')
    put([8, 0], '=FORMULATEXT(A5)')
    put([9, 0], '=SUMIF(A1:A1,">1,4")')
    put([10, 0], '=IMSUM("1,5+2i","1")')
    put([11, 0], '=VALUE("$5")')
    put([12, 0], `=TEXT(${day},"TT.MM.JJJJ")`)
    expect([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12].map((r) => at(r))).toEqual([1.5, 'x1,5', 1002.5, day, '1.234,50', '1.234,50', '1.234,575,00 €', 1234.5, '=TEXT(1234,5;"#.##0,00")', 1.5, '2,5+2i', '05.03.2024'])
    expect(at(11)).toMatchObject({ code: '#VALUE!' })
    // The same workbook elsewhere.
    setUserRegion(US)
    wb.engine!.rebuild()
    expect(at(0)).toBe(1.5)
    expect(at(1)).toBe('x1.5')
    expect(at(3)).toMatchObject({ code: '#VALUE!' })
    expect(at(9)).toBe(0)
  })
})

describe('the rest of the app', () => {
  it('filters by invariant values and shows them as the region does', () => {
    setUserRegion(DE)
    const { wb, s, put } = book()
    ;['n', '1,5', '2,25', '10'].forEach((t, r) => put([r, 0], t))
    const range = { start: { row: 0, col: 0 }, end: { row: 3, col: 0 } }
    expect(filterChoices(wb, s, range, 0).values.map((v) => [v.text, v.shown])).toEqual([['1.5', '1,5'], ['2.25', '2,25'], ['10', '10']])
    applyAutoFilter(wb, s.id, { range, columns: { 0: { values: ['1.5'] } } })
    expect([...s.hiddenRows]).toEqual([2, 3])
    expect([...computeFilteredRows(wb, s, { range, columns: { 0: { custom: [{ operator: 'greaterThan', value: '1.5' }] } } })]).toEqual([1])
    expect([...computeFilteredRows(wb, s, { range, columns: { 0: { custom: [{ operator: 'contains', value: ',' }] } } })]).toEqual([3])
  })

  it('finds and replaces in what is shown', () => {
    setUserRegion(DE)
    const { wb, s, put, at } = book()
    put([0, 0], '1,5')
    put([1, 0], '=SUM(1.5,A1)')
    const o = { within: 'sheet' as const, sheetId: s.id }
    expect(findAll(wb, '1,5', o).map((m) => m.text)).toEqual(['1,5', '=SUM(1,5;A1)'])
    expect(replaceAll(wb, '1,5', '2,5', o)).toBe(2)
    expect([at(0), at(1), s.getCell(1, 0)!.formula]).toEqual([2.5, 5, 'SUM(2.5,A1)'])
  })

  it('opens and saves CSV files of the region, and reads those with commas between fields', () => {
    setUserRegion(DE)
    const wb = importCsv('a;b\r\n1,5;05.03.2024\r\n"=SUM(1,5;2)";x\r\n')
    const s = wb.sheets[0]
    expect([s.getValue(1, 0), s.getValue(1, 1), s.getCell(2, 0)!.formula]).toEqual([1.5, day, 'SUM(1.5,2)'])
    wb.engine = createEngine(wb)
    wb.engine.rebuild()
    expect(exportCsv(wb)).toBe('a;b\r\n1,5;05.03.2024\r\n3,5;x\r\n')
    const other = importCsv('a,b\n1.5,"1,234.5"\n').sheets[0]
    expect([other.getValue(1, 0), other.getValue(1, 1)]).toEqual([1.5, 1234.5])
    setUserRegion(US)
    expect(exportCsv(wb)).toBe('a,b\r\n1.5,3/5/2024\r\n3.5,x\r\n')
  })

  it('Claude\'s tools keep the invariant form while formulas follow the user', () => {
    setUserRegion(DE)
    const { wb, s, at } = book()
    const ctx = { wb, activeSheetId: s.id, selection: { active: { row: 0, col: 0 }, ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }] } } as unknown as Parameters<typeof executeTool>[0]
    executeTool(ctx, 'write_range', { range: 'A1:A4', values: [['1.5'], ['3/5/2024'], ['=SUM(1.5,A1)'], ['="x"&A1']] })
    expect([at(0), at(1), at(2), at(3)]).toEqual([1.5, day, 3, 'x1,5'])
    expect(JSON.stringify(executeTool(ctx, 'read_range', { range: 'A3', mode: 'both' }))).toContain('=SUM(1.5,A1)')
    expect(region().tag).toBe('de-DE')
  })

  it('names months and days the way Excel does', () => {
    expect(dateNames('de-AT').monthsShort[2]).toBe('Mrz')
    expect(dateNames('fr-FR').monthsShort[0]).toBe('janv.')
    expect(dateNames('ru-RU').months[0]).toBe('Январь')
    expect(inRegion(DE, () => region().days[0])).toBe('Sonntag')
  })
})
