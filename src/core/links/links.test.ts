import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import * as cmd from '../commands'
import { fillDown } from '../commands/fill'
import { createEngine } from '../engine'
import { fromFileFormula, toFileFormula } from '../engine/fileformat'
import { exportXlsx, importXlsx } from '../io'
import { importXlsxFast } from '../io/fastImport'
import { Workbook } from '../model/workbook'
import { collectLink, linkUses, pathFromTarget, readLinks, resolvePath, setFolder, showLinks, targetsFromPath, type WorkbookLink } from '.'

const none = () => false
const at = (row: number, col = 0) => ({ row, col })

/** The other workbook: prices, a second sheet, names. */
function source(): Workbook {
  const b = new Workbook()
  createEngine(b)
  const s = b.sheets[0]
  cmd.renameSheet(b, s.id, 'Prices')
  cmd.setRangeInputs(b, s.id, at(0), [['Item', 'Price', 'Stock'], ['Apple', 1.5, 10], ['Pear', 2.25, 0], ['Fig', 4, 7]])
  const t = cmd.addSheet(b, "It's more")
  cmd.setRangeInputs(b, t.id, at(0), [[42, '=1/0'], [true, 'x']])
  cmd.defineName(b, { name: 'Rate', formula: 'Prices!$B$2' })
  cmd.defineName(b, { name: 'All', formula: 'Prices!$B$2:$B$4' })
  cmd.defineName(b, { name: 'Tax', formula: '0.2' })
  cmd.defineName(b, { name: 'Local', formula: "'It''s more'!$A$1", scopeSheetId: t.id })
  return b
}
const PATH = 'C:\\data\\source.xlsx'
/** A workbook with formulas in column A, their link read. */
function linked(formulas: string[], path = PATH): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  wb.folder = 'C:\\data\\'
  cmd.setRangeInputs(wb, wb.sheets[0].id, at(0), formulas.map((f) => [f]))
  const book = source()
  cmd.applyLinks(wb, wb.links.map((_, i) => cmd.linkFrom(wb, i, book, path)), true)
  return wb
}
const values = (wb: Workbook, n: number, col = 0) => Array.from({ length: n }, (_, r) => { const v = wb.sheets[0].getValue(r, col); return v && typeof v === 'object' ? v.code : v })

describe('paths of linked workbooks', () => {
  it('reads and writes what Excel puts in relationships', () => {
    expect(pathFromTarget('file:///C:\\Users\\a%20b\\x.xlsx')).toBe('C:\\Users\\a b\\x.xlsx')
    expect(pathFromTarget('file:///\\\\server\\share\\x.xlsx')).toBe('\\\\server\\share\\x.xlsx')
    expect(pathFromTarget('file:///Users/ann/x.xlsx')).toBe('/Users/ann/x.xlsx')
    expect(pathFromTarget('sub/a%23b.xlsx')).toBe('sub/a#b.xlsx')
    expect(pathFromTarget('https://example.com/a%20b.xlsx')).toBe('https://example.com/a%20b.xlsx')
    expect(targetsFromPath('C:\\data\\sub\\a b.xlsx', 'c:\\Data')).toEqual({ target: 'sub/a%20b.xlsx', absolute: 'file:///C:\\data\\sub\\a%20b.xlsx' })
    expect(targetsFromPath('D:\\x.xlsx', 'C:\\data')).toEqual({ target: 'file:///D:\\x.xlsx' })
    expect(targetsFromPath('/Users/ann/x.xlsx', '/Users/ann')).toEqual({ target: 'x.xlsx', absolute: 'file:///Users/ann/x.xlsx' })
    for (const p of ['C:\\a b\\ü#1.xlsx', '\\\\srv\\share\\x.xlsx', '/Users/ann/x y.xlsx']) expect(pathFromTarget(targetsFromPath(p).target)).toBe(p)
  })
  it('resolves relative paths against the folder of the workbook', () => {
    expect(resolvePath('sub/x.xlsx', 'C:\\data')).toBe('C:\\data\\sub\\x.xlsx')
    expect(resolvePath('../x.xlsx', '/Users/ann/docs/')).toBe('/Users/ann/x.xlsx')
    expect(resolvePath('/Other/x.xlsx', 'C:\\data')).toBe('C:\\Other\\x.xlsx')
    expect(resolvePath('\\\\srv\\share\\x.xlsx', 'C:\\data')).toBe('\\\\srv\\share\\x.xlsx')
    expect(resolvePath('x.xlsx')).toBe('x.xlsx')
  })
  it('makes relative paths absolute once the folder is known, and keeps them when the workbook moves', () => {
    const wb = new Workbook()
    wb.links = [{ path: 'sub/x.xlsx', absolute: 'D:\\old\\sub\\x.xlsx', sheets: [], names: [] }]
    setFolder(wb, undefined)
    expect(wb.links[0]).toEqual({ path: 'D:\\old\\sub\\x.xlsx', sheets: [], names: [] })
    wb.links = [{ path: 'sub/x.xlsx', absolute: 'D:\\old\\sub\\x.xlsx', sheets: [], names: [] }]
    setFolder(wb, 'C:\\data')
    expect(wb.links[0].path).toBe('C:\\data\\sub\\x.xlsx')
    setFolder(wb, 'E:\\elsewhere')
    expect(wb.links[0].path).toBe('C:\\data\\sub\\x.xlsx')
  })
})

describe('references to other workbooks as text', () => {
  it('numbers typed references and shows them with their path', () => {
    const typed = "'C:\\data\\[Book 1.xlsx]My Sheet'!A1+SUM('C:\\data\\[Book 1.xlsx]My Sheet'!$B:$B)+'C:\\data\\Book 1.xlsx'!Rate+[other.xlsx]Data!A1&\"[x.xlsx]S!A1\"+Table1[Col]"
    const r = readLinks([], typed, none, 'C:\\data')
    expect(r.formula).toBe("'[1]My Sheet'!A1+SUM('[1]My Sheet'!$B:$B)+'[1]'!Rate+'[2]Data'!A1&\"[x.xlsx]S!A1\"+Table1[Col]")
    expect(r.links.map((l) => [l.path, l.sheets.map((s) => s.name)])).toEqual([['C:\\data\\Book 1.xlsx', ['My Sheet']], ['C:\\data\\other.xlsx', ['Data']]])
    expect(showLinks(r.links, r.formula)).toBe("'C:\\data\\[Book 1.xlsx]My Sheet'!A1+SUM('C:\\data\\[Book 1.xlsx]My Sheet'!$B:$B)+'C:\\data\\Book 1.xlsx'!Rate+'C:\\data\\[other.xlsx]Data'!A1&\"[x.xlsx]S!A1\"+Table1[Col]")
    // typed again: nothing new
    const again = readLinks(r.links, showLinks(r.links, r.formula), none, 'C:\\data')
    expect(again.formula).toBe(r.formula)
    expect(again.links).toBe(r.links)
  })
  it('knows short names, web addresses, apostrophes and spans of sheets', () => {
    const r = readLinks([], "SUM('/Users/o''neil/[a.xlsx]Jan:Mar'!B2)+'https://example.com/x/[b.xlsx]S'!A1+a.xlsx!Name", none)
    expect(r.formula).toBe("SUM('[1]Jan:Mar'!B2)+'[2]S'!A1+'[1]'!Name")
    expect(r.links[0]).toMatchObject({ path: "/Users/o'neil/a.xlsx", sheets: [{ name: 'Jan' }, { name: 'Mar' }] })
    expect(showLinks(r.links, r.formula)).toContain("'/Users/o''neil/[a.xlsx]Jan:Mar'!B2")
  })
  it('leaves tables, sheets that look like files, and model text alone', () => {
    for (const f of ['Table1[[#This Row],[a]]', 'SUM(Table1[Col])', "'Data.csv'!A1", 'Sheet1!A1']) expect(readLinks([], f, (n) => n === 'Data.csv').formula).toBe(f)
    const links: WorkbookLink[] = [{ path: 'x.xlsx', sheets: [{ name: 'S' }], names: [] }]
    expect(readLinks(links, "'[1]S'!A1", none)).toEqual({ formula: "'[1]S'!A1", links })
  })
  it('has the file form Excel writes', () => {
    for (const [model, file] of [["'[1]Sheet1'!A1", '[1]Sheet1!A1'], ["'[1]'!Rate*2", '[1]!Rate*2'], ["'[2]My Data'!Local", "'[2]My Data'!Local"], ["SUM('[1]Jan:Mar'!A1)", "SUM('[1]Jan:Mar'!A1)"]]) {
      expect(toFileFormula(model)).toBe(file)
      expect(fromFileFormula(file)).toBe(model)
    }
  })
})

describe('calculating with linked workbooks', () => {
  const F = ["='C:\\data\\[source.xlsx]Prices'!B2", "=SUM('C:\\data\\[source.xlsx]Prices'!$B$2:$B$4)", '=VLOOKUP("Pear",[source.xlsx]Prices!A:C,2,FALSE)', "='C:\\data\\source.xlsx'!Rate*2", '=SUM(source.xlsx!All)', "='[source.xlsx]It''s more'!Local", "='[source.xlsx]It''s more'!B1", '=[source.xlsx]Prices!E9', '=source.xlsx!Tax', '=SUMPRODUCT([source.xlsx]Prices!B2:B4,[source.xlsx]Prices!C2:C4)', '=INDEX([source.xlsx]Prices!A2:C4,3,1)', '=SUMIF([source.xlsx]Prices!A:A,"Fig",[source.xlsx]Prices!B:B)', '=XLOOKUP("Apple",[source.xlsx]Prices!A:A,[source.xlsx]Prices!C:C)', "=SUM('[source.xlsx]Prices:It''s more'!A1)", '=INDIRECT("[source.xlsx]Prices!B2")', '=source.xlsx!Nothing', '=[source.xlsx]Gone!A1', '=COUNTA([source.xlsx]Prices!A:A)']
  it('uses the values last read', () => {
    const wb = linked(F)
    expect(wb.links).toHaveLength(1)
    expect(values(wb, F.length)).toEqual([1.5, 7.75, 2.25, 3, 7.75, 42, '#DIV/0!', 0, 0.2, 43, 'Fig', 4, 10, 42, '#REF!', '#NAME?', '#REF!', 4])
    // only what the formulas ask for is kept
    expect(wb.links[0].sheets.map((s) => s.cells?.values.length)).toEqual([12, 2, 0])
    expect(cmd.linkList(wb)[0]).toMatchObject({ path: PATH, missing: ['Gone'], unread: false, used: true })
  })
  it('shows #REF! before anything was read, keeps values it cannot check, and undoes in one step', () => {
    const wb = new Workbook()
    createEngine(wb)
    const id = wb.sheets[0].id
    cmd.setCellInput(wb, id, 0, 0, '=[source.xlsx]Prices!B2+1')
    expect(values(wb, 1)).toEqual(['#REF!'])
    cmd.applyLinks(wb, [cmd.linkFrom(wb, 0, source(), PATH)], true)
    expect(values(wb, 1)).toEqual([2.5])
    wb.undo()
    expect(wb.links).toEqual([])
    expect(wb.canUndo).toBe(false)
    wb.redo()
    expect(values(wb, 1)).toEqual([2.5])
  })
  it('spills, follows names and stays put when rows are inserted', () => {
    const wb = linked(['=[source.xlsx]Prices!A1:C4'])
    const id = wb.sheets[0].id
    expect(wb.sheets[0].getValue(3, 2)).toBe(7)
    cmd.defineName(wb, { name: 'Far', formula: "'C:\\data\\[source.xlsx]Prices'!$B$3" })
    cmd.setCellInput(wb, id, 0, 5, '=Far')
    expect(wb.sheets[0].getValue(0, 5)).toBe(2.25)
    cmd.insertRows(wb, id, 0, 2)
    expect(wb.sheets[0].getCell(2, 0)?.formula).toBe("'[1]Prices'!A1:C4")
    expect(wb.sheets[0].getValue(5, 2)).toBe(7)
    expect(cmd.editText(wb.sheets[0].getCell(2, 0), undefined, wb.links)).toBe("='C:\\data\\[source.xlsx]Prices'!A1:C4")
    // copied down, relative references move over there as well
    cmd.setCellInput(wb, id, 10, 0, '=[source.xlsx]Prices!B2')
    cmd.setRangeInputs(wb, id, at(11), [[{ formula: wb.engine!.translateFormula("'[1]Prices'!B2", at(10), at(11)) }]])
    expect(wb.sheets[0].getValue(11, 0)).toBe(2.25)
  })
  it('does not take cells nobody read for blank ones', () => {
    const wb = linked(['=[source.xlsx]Prices!B2', '=SUM([source.xlsx]Prices!E1:E9)'])
    const id = wb.sheets[0].id
    cmd.setCellInput(wb, id, 0, 1, '=[source.xlsx]Prices!C2')
    cmd.setCellInput(wb, id, 1, 1, '=[source.xlsx]Prices!E3') // blank there, as the range showed
    expect(values(wb, 2, 1)).toEqual(['#REF!', 0])
    expect(cmd.linkList(wb)[0].unread).toBe(true)
    fillDown(wb, id, { start: at(0), end: at(2) })
    expect(values(wb, 3)).toEqual([1.5, '#REF!', '#REF!'])
    cmd.applyLinks(wb, [cmd.linkFrom(wb, 0, source(), PATH)], true)
    expect(values(wb, 3)).toEqual([1.5, 2.25, 4])
    expect(values(wb, 2, 1)).toEqual([10, 0])
    expect(cmd.linkList(wb)[0].unread).toBe(false)
  })
  it('takes new values and tells other formulas', () => {
    const wb = linked(['=[source.xlsx]Prices!B2', '=A1*10'])
    const b = source()
    cmd.setCellInput(b, b.sheets[0].id, 1, 1, '3')
    cmd.applyLinks(wb, [cmd.linkFrom(wb, 0, b, PATH)])
    expect(values(wb, 2)).toEqual([3, 30])
    wb.undo()
    expect(values(wb, 2)).toEqual([1.5, 15])
  })
})

describe('Edit Links', () => {
  it('breaks a link into values, with the formulas that use names of it, and renumbers the others', () => {
    const wb = linked(['=[source.xlsx]Prices!B2', '=[source.xlsx]Prices!A1:C2', '', '=Far*2'])
    const id = wb.sheets[0].id
    cmd.setCellInput(wb, id, 6, 0, "='D:\\[second.xlsx]S'!A1")
    cmd.defineName(wb, { name: 'Far', formula: '[source.xlsx]Prices!$B$3' })
    cmd.applyLinks(wb, [cmd.linkFrom(wb, 0, source(), PATH)])
    expect(values(wb, 4)).toEqual([1.5, 'Item', 'Apple', 4.5])
    cmd.breakLinks(wb, [0])
    expect([...wb.sheets[0].cells.values()].filter((c) => c.formula).map((c) => c.formula)).toEqual(["'[1]S'!A1"])
    expect(wb.sheets[0].getValue(2, 2)).toBe(10)
    expect(wb.names).toEqual([])
    expect(wb.links.map((l) => l.path)).toEqual(['D:\\second.xlsx'])
    wb.undo()
    expect(wb.links).toHaveLength(2)
    expect(wb.sheets[0].getCell(6, 0)?.formula).toBe("'[2]S'!A1")
    expect(values(wb, 4)).toEqual([1.5, 'Item', 'Apple', 4.5])
  })
  it('changes the source, and joins two links to one file', () => {
    const wb = linked(['=[source.xlsx]Prices!B2', "='D:\\[second.xlsx]Prices'!B2"])
    cmd.changeLinkSource(wb, 1, 'D:\\third.xlsx')
    expect(showLinks(wb.links, wb.sheets[0].getCell(1, 0)!.formula!)).toBe("'D:\\[third.xlsx]Prices'!B2")
    cmd.changeLinkSource(wb, 1, PATH)
    expect(wb.links).toHaveLength(1)
    expect(wb.sheets[0].getCell(1, 0)?.formula).toBe("'[1]Prices'!B2")
    expect(values(wb, 2)).toEqual([1.5, 1.5])
  })
})

describe('links in Excel files', () => {
  for (const [name, read] of Object.entries({ classic: importXlsx, fast: importXlsxFast })) it(`come back from a saved file (${name})`, async () => {
    const wb = linked(['=[source.xlsx]Prices!B2', '=SUM(source.xlsx!All)', "='[source.xlsx]It''s more'!B1", "='[source.xlsx]It''s more'!A2", '=[source.xlsx]Prices!A2'])
    const bytes = await exportXlsx(wb)
    const zip = await JSZip.loadAsync(bytes)
    expect(await zip.file('xl/externalLinks/_rels/externalLink1.xml.rels')!.async('string')).toContain('Target="source.xlsx" TargetMode="External"')
    expect(await zip.file('xl/externalLinks/externalLink1.xml')!.async('string')).toContain('<cell r="A2" t="str"><v>Apple</v></cell><cell r="B2"><v>1.5</v></cell>')
    expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('<f>[1]Prices!B2</f><v>1.5</v>')
    const back = await read(bytes)
    setFolder(back, 'C:\\data')
    expect(back.links).toEqual(wb.links.map((l) => ({ ...l, names: l.names.map(({ sheet, ...n }) => (sheet ? { ...n, sheet } : n)) })))
    createEngine(back)
    back.engine!.rebuild()
    expect(values(back, 5)).toEqual([1.5, 7.75, '#DIV/0!', true, 'Apple'])
    // saved again elsewhere: still the same file
    setFolder(back, 'E:\\x')
    expect(await (await JSZip.loadAsync(await exportXlsx(back))).file('xl/externalLinks/_rels/externalLink1.xml.rels')!.async('string')).toContain('Target="file:///C:\\data\\source.xlsx"')
  })
  it('tell one value ("@") from the whole range, typed and in files', async () => {
    const wb = linked(['=SUM([source.xlsx]Prices!B2:B4*2)', '=SUM(@[source.xlsx]Prices!B2:B4*2)', '=@[source.xlsx]Prices!B2:B4', '=SUM(source.xlsx!All*2)', '=ABS(@source.xlsx!All)'])
    const expected = [15.5, 3, 2.25, 15.5, '#VALUE!']
    expect(values(wb, 5)).toEqual(expected)
    const bytes = await exportXlsx(wb)
    const xml = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string')
    expect(xml).toContain('<c r="A1" cm="1"><f t="array" ref="A1">SUM([1]Prices!B2:B4*2)</f>')
    expect(xml).toContain('<c r="A2"><f>SUM([1]Prices!B2:B4*2)</f>')
    for (const read of [importXlsx, importXlsxFast]) {
      const back = await read(bytes.slice())
      createEngine(back)
      back.engine!.rebuild()
      expect(back.sheets[0].getCell(1, 0)?.formula).toBe("SUM(@'[1]Prices'!B2:B4*2)")
      expect(values(back, 5)).toEqual(expected)
    }
  })
  it('keeps the last value of a formula whose link has no values', async () => {
    const wb = linked(['=[source.xlsx]Prices!B2'])
    wb.links = wb.links.map((l) => ({ ...l, sheets: l.sheets.map((s) => ({ name: s.name })), names: [] }))
    const back = await importXlsx(await exportXlsx(wb))
    createEngine(back)
    back.engine!.rebuild()
    expect(values(back, 1)).toEqual([1.5])
  })
  it('collects no more than what is asked for', () => {
    const wb = linked(['=[source.xlsx]Prices!C2'])
    expect(collectLink(source(), linkUses(wb)[0], PATH).sheets).toEqual([{ name: 'Prices', cells: { rows: [1], cols: [2], values: [10] } }, { name: "It's more" }])
  })
})
