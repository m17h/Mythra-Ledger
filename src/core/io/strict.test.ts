import { describe, expect, it } from 'vitest'
import { usualName, usualXml } from './strict'

describe('files in the strict format', () => {
  it('get the usual names', () => {
    expect(usualName('http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties')).toBe('http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties')
    expect(usualName('http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing')).toBe('http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing')
    // Not in what people wrote.
    expect(usualXml('xl/sharedStrings.xml', '<t>http://purl.oclc.org/ooxml/spreadsheetml/main</t>')).toBe('<t>http://purl.oclc.org/ooxml/spreadsheetml/main</t>')
  })
  it('get numbers for dates and percentages', () => {
    const cells = '<c r="A1" s="1" t="d"><v>2024-02-29T12:00:00</v></c><c r="B1" t="d"><f>TODAY()</f><v>2024-03-01</v></c><c r="C1" t="d"><v>06:00:00</v></c><c r="D1" t="d"><v>soon</v></c>'
    expect(usualXml('xl/worksheets/sheet1.xml', cells)).toBe('<c r="A1" s="1"><v>45351.5</v></c><c r="B1"><f>TODAY()</f><v>45352</v></c><c r="C1"><v>0.25</v></c><c r="D1" t="d"><v>soon</v></c>')
    expect(usualXml('xl/charts/chart1.xml', '<c:gapWidth val="150%"/><a:gs pos="50%"><a:lumMod val="37.5%"/></a:gs><a:t x="a%">5%</a:t>')).toBe('<c:gapWidth val="150"/><a:gs pos="50000"><a:lumMod val="37500"/></a:gs><a:t x="a%">5%</a:t>')
  })
})
