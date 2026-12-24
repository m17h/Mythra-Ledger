import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import type { CellValue } from '../model/types'
import { Workbook } from '../model/workbook'
import { fromM, readMashup, writeMashup } from '../query/m'
import type { QueryDef, QueryTable, QueryType } from '../query'
import { importXlsxFast, inlineScan } from './fastImport'
import { exportLeanPackage } from './save/prepare'
import { importXlsx, exportXlsx } from './xlsx'
import { fileConnections, notInExcel } from './queriesXml'

const T = (heads: string[], rows: CellValue[][], types: QueryType[] = []): QueryTable => ({ columns: heads.map((name, i) => ({ name, type: types[i] ?? 'any' })), rows })
const csv: QueryDef['source'] = { kind: 'file', path: 'C:\\in\\a.csv', content: { as: 'csv', csv: { delimiter: ',' } } }
const steps: QueryDef['steps'] = [{ op: 'headers' }, { op: 'types', types: [['Item', 'text'], ['Price', 'number']] }]
const text = async (z: JSZip, name: string) => (await z.file(name)?.async('string')) ?? ''
const zipOf = (b: Uint8Array) => JSZip.loadAsync(b)

function book() {
  const wb = new Workbook(); createEngine(wb)
  const id = cmd.saveQuery(wb, { name: 'Sales', description: 'From a file', source: csv, steps, refreshOnOpen: true, every: 5 })
  const conn = cmd.saveQuery(wb, { name: 'Only a connection', source: { kind: 'query', id }, steps: [{ op: 'group', by: ['Item'], values: [{ name: 'n', how: 'count' }] }] })
  const db = cmd.saveQuery(wb, { name: 'Db', source: { kind: 'sqlite', path: 'C:\\in\\a.db', table: 't' }, steps: [] })
  cmd.loadQuery(wb, id, T(['Item', 'Price'], [['a', 1], ['b', 2]], ['text', 'number']), { sheetId: wb.sheets[0].id, row: 1, col: 1 }, { at: 5 })
  cmd.loadQuery(wb, db, T(['k'], [[1]]), {})
  return { wb, id, conn, db }
}
const readers: [string, (b: Uint8Array) => Promise<Workbook>][] = [['classic', importXlsx], ['fast', (b) => importXlsxFast(b, { scan: inlineScan })]]

describe('queries in files', () => {
  it.each(readers)('go into the file as Excel has them and come back (%s import)', async (_n, read) => {
    const { wb } = book(), bytes = await exportXlsx(wb), z = await zipOf(bytes)
    const m = (await readMashup(await z.file('customXml/item1.xml')!.async('uint8array')))!
    expect(m.queries.map((q) => [q.name, q.description])).toEqual([['Sales', 'From a file'], ['Only a connection', undefined]])
    expect(await text(z, 'xl/connections.xml')).toMatch(/refreshOnLoad="1" interval="5"[\s\S]*Location=Sales;/)
    expect(await text(z, 'xl/tables/table1.xml')).toMatch(/tableType="queryTable"/)
    expect(await text(z, 'xl/tables/table2.xml')).not.toMatch(/queryTable/)
    expect(await text(z, 'xl/workbook.xml')).toMatch(/<definedName name="ExternalData_1" localSheetId="0" hidden="1">Sheet1!\$B\$2:\$C\$4</)
    const back = await read(bytes), q = back.props.queries!
    expect(q.map((x) => x.name)).toEqual(['Sales', 'Only a connection', 'Db'])
    expect(q[0]).toMatchObject({ source: csv, steps, refreshOnOpen: true, every: 5, description: 'From a file', last: { at: 5, rows: 2 } })
    expect(q[0].excel).toBeUndefined()
    expect(q[1].source).toEqual({ kind: 'query', id: q[0].id })
    expect(cmd.queryTable(back, q[0])!.table.columns.map((c) => c.query)).toEqual(['Item', 'Price'])
    expect(cmd.queryTable(back, q[2])!.table.name).toBe('Db')
    // refresh, save again: still one of everything
    createEngine(back)
    cmd.loadQuery(back, q[0].id, T(['Item', 'Price', 'New'], [['a', 1, 1], ['b', 2, 2], ['c', 3, 3]]))
    const z2 = await zipOf((await exportLeanPackage(back) && await exportXlsx(back)))
    expect(Object.keys(z2.files).filter((n) => /customXml\/item\d|queryTables\/q|connections/.test(n)).length).toBe(3)
    expect(await text(z2, 'xl/workbook.xml')).toMatch(/ExternalData_1" localSheetId="0" hidden="1">Sheet1!\$B\$2:\$D\$5</)
    expect((await text(z2, 'xl/workbook.xml')).match(/ExternalData_/g)).toHaveLength(1)
  })
  it('deleting and renaming queries changes the file; no traces of the last one are left', async () => {
    const { wb } = book(), back = await importXlsx(await exportXlsx(wb)); createEngine(back)
    const [a, b] = back.props.queries!
    cmd.saveQuery(back, { ...a, name: 'Verkauf "x"'.replace(/"/g, '') })
    const z = await zipOf(await exportXlsx(back)), item = Object.keys(z.files).find((n) => /customXml\/item\d*\w*\.xml$/.test(n))!
    expect((await readMashup(await z.file(item)!.async('uint8array')))!.queries.map((q) => q.name)).toEqual(['Verkauf x', 'Only a connection'])
    expect((await readMashup(await z.file(item)!.async('uint8array')))!.queries[1].m).toContain('Source = #"Verkauf x"')
    expect((await text(z, 'xl/connections.xml')).match(/<connection /g)).toHaveLength(1)
    expect(await text(z, 'xl/connections.xml')).toContain('Location=&quot;Verkauf x&quot;')
    cmd.deleteQuery(back, b.id); cmd.deleteQuery(back, a.id)
    const names = Object.keys((await zipOf(await exportXlsx(back))).files)
    expect(names.filter((n) => /customXml|queryTable|connections/.test(n))).toEqual([])
    expect(await text(await zipOf(await exportXlsx(back)), 'xl/tables/table1.xml')).not.toMatch(/queryTable/)
  })
  it('queries made in Excel: known steps can be refreshed, others are read-only and stay as they are', async () => {
    const known = 'let\r\n    Source = Csv.Document(File.Contents("C:\\a.csv"),[Delimiter=";", Columns=2, Encoding=1252, QuoteStyle=QuoteStyle.None]),\r\n    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])\r\nin\r\n    #"Promoted Headers"'
    const odd = 'let Source = Sql.Database("srv", "db"), t = Source{[Schema="dbo",Item="x"]}[Data] in t'
    const wb = new Workbook(); createEngine(wb)
    cmd.saveQuery(wb, { name: 'x', source: csv, steps })
    const z = await zipOf(await exportXlsx(wb))
    z.file('customXml/item1.xml', await writeMashup([{ name: 'Known', m: known, id: 'a' }, { name: 'Odd one', m: odd, id: 'b' }]))
    const back = await importXlsx(await z.generateAsync({ type: 'uint8array' })), [k, o] = back.props.queries!
    expect(back.props.queries!.map((q) => [q.name, q.excel?.why])).toEqual([['Known', undefined], ['Odd one', 'It uses Sql.Database.']])
    expect([k.source, k.steps]).toEqual([{ kind: 'file', path: 'C:\\a.csv', content: { as: 'csv', csv: { delimiter: ';', encoding: 'windows-1252' } } }, [{ op: 'headers', label: 'Promoted Headers' }]])
    // An edit turns the first into one of ours; the other keeps its text.
    cmd.saveQuery(back, { ...k, steps: [...k.steps, { op: 'reverse' }] })
    expect(cmd.findQuery(back, k.id).excel).toBeUndefined()
    const again = await importXlsx(await exportXlsx(back))
    expect(again.props.queries!.map((q) => q.excel?.m)).toEqual([undefined, odd])
    expect(o.excel!.m).toBe(odd)
    expect('why' in fromM(odd, () => undefined)).toBe(true)
  })
  it('says why Excel cannot have a query, and ignores damaged definitions', async () => {
    const { wb, db, id } = book()
    expect([notInExcel(wb.props.queries!, cmd.findQuery(wb, db)), notInExcel(wb.props.queries!, cmd.findQuery(wb, id))]).toEqual(['Excel has no reader for SQLite databases.', null])
    wb.props.queries!.push({ id: 'bad', name: 'Bad', source: { kind: 'sqlite', path: 'x', table: 't' }, steps: [{ op: 'nope' } as never], load: {} })
    expect((await importXlsx(await exportXlsx(wb))).props.queries!.map((q) => q.name)).toEqual(['Sales', 'Only a connection', 'Db'])
    expect(await fileConnections(await importXlsx(await exportXlsx(wb)))).toEqual([])
  })
})
