import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Workbook } from '../model/workbook'
import { createEngine } from '../engine'
import * as cmd from '../commands'
import { addSparklines, updateSparklineGroups } from '../commands/sparklines'
import { addChart, addImage, reorderObject, sheetObjects } from '../commands/objects'
import { chartFromRange } from '../charts/fromRange'
import { exportXlsx, importXlsx } from './xlsx'
import { SPARKLINE_EXT_URI, sparklinesFromXml, sparklinesToXml, writeSparklinesXml } from './sparklinesXml'
import { child, children, findAll, local, parseXml } from './xmlTree'

function seed(): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  const rows = [['', 'Q1', 'Q2', 'Q3', 'Q4'], ['North', 5, 7, 3, 9], ['South', 2, -1, 4, 6]]
  wb.transact('seed', () => rows.forEach((r, i) => r.forEach((v, j) => cmd.setCellInput(wb, s.id, i, j, String(v)))))
  return wb
}

describe('sparklines in xlsx (x14 extension)', () => {
  it('writes Excel-shaped XML and parses it back', () => {
    const xml = sparklinesToXml([{ id: 'g', type: 'winLoss', sparklines: [{ location: { row: 1, col: 5 }, source: "'My Sheet'!B2:E2" }], highPoint: true, minAxis: 'group', maxAxis: 10, color: '#112233' }])
    expect(xml).toContain('uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"')
    expect(xml).toContain('type="stacked"')
    expect(xml).toContain('<xm:f>&apos;My Sheet&apos;!B2:E2</xm:f><xm:sqref>F2</xm:sqref>')
    const sheet = writeSparklinesXml('<worksheet><sheetData/></worksheet>', [{ id: 'g', type: 'line', sparklines: [{ location: { row: 0, col: 0 }, source: 'Sheet1!B1:C1' }] }])
    expect(sheet).toMatch(/<extLst><ext uri=.*<\/ext><\/extLst><\/worksheet>$/)
    const back = sparklinesFromXml(`<worksheet><extLst>${xml}</extLst></worksheet>`, (a) => (a.rgb ? '#' + a.rgb.slice(-6) : undefined))
    expect(back).toHaveLength(1)
    expect(back[0]).toMatchObject({ type: 'winLoss', highPoint: true, minAxis: 'group', maxAxis: 10, color: '#112233', sparklines: [{ location: { row: 1, col: 5 }, source: "'My Sheet'!B2:E2" }] })
  })
  it('round-trips sparklines, charts and pictures through a saved workbook', async () => {
    const wb = seed()
    const s = wb.sheets[0]
    const gid = addSparklines(wb, s.id, 'column', 'B2:E3', { start: { row: 1, col: 5 }, end: { row: 2, col: 5 } })
    updateSparklineGroups(wb, s.id, [gid], { negativePoints: true, highPoint: true })
    addChart(wb, s.id, { ...chartFromRange(wb, s, { start: { row: 0, col: 0 }, end: { row: 2, col: 4 } }, 'line'), title: 'Trend', anchor: { from: { row: 4, col: 1, dx: 3, dy: 2 }, to: { row: 18, col: 8 } } })
    const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
    addImage(wb, s.id, { src: png, anchor: { from: { row: 20, col: 1 }, to: { row: 24, col: 4 } } })
    const bytes = await exportXlsx(wb)
    const zip = await JSZip.loadAsync(bytes)
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    expect(sheetXml).toContain('x14:sparklineGroup')
    const back = await importXlsx(bytes)
    const t = back.sheets[0]
    expect(t.props.sparklines).toHaveLength(1)
    expect(t.props.sparklines![0]).toMatchObject({ type: 'column', negativePoints: true, highPoint: true })
    expect(t.props.sparklines![0].sparklines.map((x) => x.source)).toEqual(['Sheet1!B2:E2', 'Sheet1!B3:E3'])
    expect(t.props.charts).toHaveLength(1)
    expect(t.props.charts[0]).toMatchObject({ type: 'line', title: 'Trend' })
    expect(t.props.charts[0].anchor.from).toMatchObject({ row: 4, col: 1 })
    expect(t.props.images).toHaveLength(1)
    expect(t.props.images[0].anchor.from).toMatchObject({ row: 20, col: 1 })
  })
})

describe('sparkline extLst placement (structure)', () => {
  it('goes into the worksheet extLst, never a cfRule extLst', () => {
    const cfExt = '<conditionalFormatting sqref="A1:A3"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{1}</x14:id></ext></extLst></cfRule></conditionalFormatting>'
    const sheet = `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/>${cfExt}<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/></ext></extLst></worksheet>`
    const groups = [{ id: 'g', type: 'line' as const, sparklines: [{ location: { row: 0, col: 3 }, source: 'Sheet1!A1:C1' }] }]
    const out = writeSparklinesXml(sheet, groups)
    const root = parseXml(out)
    const rule = findAll(root, 'cfRule')[0]
    expect(findAll(rule, 'sparklineGroups')).toHaveLength(0)
    expect(children(child(rule, 'extLst'), 'ext')).toHaveLength(1)
    const last = root.children[root.children.length - 1]
    expect(local(last.name)).toBe('extLst')
    const exts = children(last, 'ext').map((e) => e.attrs.uri)
    expect(exts).toEqual(['{78C0D931-6437-407d-A8EE-F0AAD7539E65}', SPARKLINE_EXT_URI])
    expect(root.children.filter((c) => local(c.name) === 'extLst')).toHaveLength(1)
    // idempotent: writing again replaces, does not duplicate
    const again = parseXml(writeSparklinesXml(out, groups))
    expect(children(again.children.at(-1), 'ext')).toHaveLength(2)
    // removing all sparklines keeps the other extension
    const none = parseXml(writeSparklinesXml(out, []))
    expect(children(none.children.at(-1), 'ext').map((e) => e.attrs.uri)).toEqual(['{78C0D931-6437-407d-A8EE-F0AAD7539E65}'])
    // no worksheet extLst yet: one is created as the last child
    const fresh = parseXml(writeSparklinesXml(`<worksheet><sheetData/>${cfExt}<pageMargins left="1"/></worksheet>`, groups))
    expect(local(fresh.children.at(-1)!.name)).toBe('extLst')
    expect(findAll(findAll(fresh, 'cfRule')[0], 'sparklineGroups')).toHaveLength(0)
  })

  it('a saved workbook with data bars and sparklines has a valid sheet structure', async () => {
    const wb = seed()
    const s = wb.sheets[0]
    wb.transact('cf', () => wb.setSheetProp(s.id, 'conditionalFormats', [{ id: 'cf1', ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 4 } }], rules: [{ type: 'dataBar', color: '#638EC6' }], priority: 1 }]))
    addSparklines(wb, s.id, 'line', 'B2:E3', { start: { row: 1, col: 5 }, end: { row: 2, col: 5 } })
    const zip = await JSZip.loadAsync(await exportXlsx(wb))
    const root = parseXml(await zip.file('xl/worksheets/sheet1.xml')!.async('string'))
    for (const rule of findAll(root, 'cfRule')) expect(findAll(rule, 'sparklineGroups')).toHaveLength(0)
    const order = root.children.map((c) => local(c.name))
    expect(order.at(-1)).toBe('extLst')
    expect(order.filter((n) => n === 'extLst')).toHaveLength(1)
    expect(findAll(root.children.at(-1)!, 'sparkline')).toHaveLength(2)
    const back = await importXlsx(await zip.generateAsync({ type: 'uint8array' }))
    expect(back.sheets[0].props.sparklines![0].sparklines).toHaveLength(2)
    expect(back.sheets[0].props.conditionalFormats[0].rules[0].type).toBe('dataBar')
  })
})

describe('picture metadata round-trip', () => {
  const png1 = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
  const png2 = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
  it('keeps z-order, name and alt text of pictures (and charts) after save + reopen', async () => {
    const wb = seed()
    const s = wb.sheets[0]
    const a = { from: { row: 5, col: 1 }, to: { row: 10, col: 4 } }
    addImage(wb, s.id, { src: png1, anchor: a, name: 'Logo', alt: 'Company logo' })
    addChart(wb, s.id, { type: 'column', series: [{ values: 'Sheet1!B2:E2' }], anchor: a })
    addImage(wb, s.id, { src: png2, anchor: a, name: 'Stamp', alt: 'Approved stamp' })
    reorderObject(wb, s.id, s.props.images[1].id, 'back')
    const before = sheetObjects(wb, s.id).map((o) => (o.kind === 'image' ? o.obj.name : 'chart'))
    expect(before).toEqual(['Stamp', 'Logo', 'chart'])
    const back = await importXlsx(await exportXlsx(wb))
    const t = back.sheets[0]
    expect(sheetObjects(back, t.id).map((o) => (o.kind === 'image' ? o.obj.name : 'chart'))).toEqual(before)
    expect(t.props.images.find((i) => i.name === 'Logo')!.alt).toBe('Company logo')
  })
})
