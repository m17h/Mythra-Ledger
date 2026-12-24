/**
 * Workbooks that exercise every feature the xlsx writers support (test corpus for lean-vs-classic
 * equivalence). Deterministic per seed.
 */
import { Workbook } from '../../model/workbook'
import { createEngine } from '../../engine'
import * as cmd from '../../commands'
import { addSparklines } from '../../commands/sparklines'
import { addChart, addImage } from '../../commands/objects'
import { chartFromRange } from '../../charts/fromRange'
import { createPivot } from '../../commands/pivot'
import { parseRange, type RangeAddress } from '../../model/address'
import type { ConditionalFormatRule } from '../../model/types'

const R = (s: string): RangeAddress => parseRange(s)!
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aN1sAAAAASUVORK5CYII='
const PNG2 = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

function rng(seed: number) { let s = seed >>> 0; return () => ((s = (s * 1664525 + 1013904223) >>> 0) / 2 ** 32) }

const CF_RULES: ConditionalFormatRule[] = [
  { type: 'cellIs', operator: 'greaterThan', values: ['10'], style: { font: { bold: true, color: '#C00000' }, fill: { color: '#FFEEEE', pattern: 'solid' } } },
  { type: 'cellIs', operator: 'between', values: ['1', '5'], style: { border: { top: { style: 'thin', color: '#000000' } }, numberFormat: '0.0' } },
  { type: 'expression', formula: 'MOD(ROW(),2)=0', style: { fill: { color: '#EEEEFF', pattern: 'solid' } } },
  { type: 'containsText', operator: 'contains', text: 'ab"c', style: { font: { italic: true } } },
  { type: 'containsText', operator: 'beginsWith', text: 'x', style: { font: { underline: 'single' } } },
  { type: 'containsText', operator: 'endsWith', text: 'z', style: { font: { strike: true } } },
  { type: 'containsText', operator: 'notContains', text: 'q', style: { font: { bold: true } } },
  { type: 'top10', rank: 3, percent: true, bottom: true, style: { font: { color: '#0000FF' } } },
  { type: 'aboveAverage', below: true, style: { font: { bold: true } } },
  { type: 'duplicateValues', unique: false, style: { fill: { color: '#FFFF00', pattern: 'solid' } } },
  { type: 'duplicateValues', unique: true, style: { fill: { color: '#00FF00', pattern: 'solid' } } },
  { type: 'blanks', not: false, style: { fill: { color: '#CCCCCC', pattern: 'solid' } } },
  { type: 'blanks', not: true, style: { font: { bold: true } } },
  { type: 'colorScale', colors: ['#F8696B', '#FFEB84', '#63BE7B'], stops: ['min', 'percentile:50', 'max'] },
  { type: 'colorScale', colors: ['#FFFFFF', '#5A8AC6'], stops: ['num:0', 'num:100'] },
  { type: 'dataBar', color: '#638EC6', gradient: true },
  { type: 'iconSet', iconSet: '3TrafficLights1', reverse: true, showValue: false },
  { type: 'iconSet', iconSet: '5Arrows' }
]

export function featureWorkbook(seed: number, opts: { charts?: boolean; pivots?: boolean } = {}): Workbook {
  const rand = rng(seed)
  const pick = <T>(xs: T[]) => xs[Math.floor(rand() * xs.length)]
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  cmd.addSheet(wb, "Other's Sheet")
  const o = wb.sheets[1]
  const rows: (string | number)[][] = [['Region', 'Q1', 'Q2', 'Q3', 'Label']]
  for (let r = 0; r < 24; r++) rows.push([pick(['North', 'South', 'East']), Math.round(rand() * 100), Math.round(rand() * 100), Math.round(rand() * 100), pick(['abc', 'xyz', 'ab"c', 'q', ''])])
  cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, rows.map(r => r.map(String)))
  cmd.setRangeInputs(wb, o.id, { row: 0, col: 0 }, [['1', '2', '3'], ['=A1+B1', '=SUM(A1:C1)', 'text']])
  const start = Math.floor(rand() * CF_RULES.length)
  const rules = Array.from({ length: 4 + Math.floor(rand() * 6) }, (_, i) => CF_RULES[(start + i) % CF_RULES.length])
  wb.transact('features', () => {
    wb.setComment(s.id, 1, 0, { text: 'First note', author: 'Ada' })
    wb.setComment(s.id, 3, 2, { text: 'Second\nnote & <stuff>', author: 'Grace', replies: [{ text: 'reply', author: 'Lin' }] })
    wb.setComment(o.id, 0, 0, { text: 'On other sheet' })
    wb.setHyperlink(s.id, 2, 0, { target: 'https://example.com/a?b=1&c=2', tooltip: 'Example' })
    wb.setHyperlink(s.id, 4, 1, { target: "#'Other''s Sheet'!B2" })
    wb.setHyperlink(o.id, 1, 2, { target: 'mailto:someone@example.com' })
    wb.setSheetProp(s.id, 'conditionalFormats', rules.map((r, i) => ({ id: `cf${i}`, ranges: [R(i % 2 ? 'B2:D25' : 'E2:E25'), ...(i === 1 ? [R('G1:G3')] : [])], priority: i + 1, stopIfTrue: i === 0, rules: [r] })))
    wb.setSheetProp(s.id, 'dataValidations', [
      { id: 'dv1', ranges: [R('F2:F10')], type: 'list', formulas: ['Yes,No,Maybe'], allowBlank: true, showDropdown: seed % 2 === 0, prompt: 'Choose', promptTitle: 'Pick', errorMessage: 'Bad', errorTitle: 'Oops', errorStyle: 'warning' },
      { id: 'dv2', ranges: [R('G2:G10'), R('I2')], type: 'whole', operator: 'between', formulas: ['1', '10'] },
      { id: 'dv3', ranges: [R('H2:H10')], type: 'list', formulas: ['=$A$2:$A$5'] },
      { id: 'dv4', ranges: [R('J2')], type: 'custom', formulas: ['LEN(J2)<5'], errorMessage: 'Too long' },
      { id: 'dv5', ranges: [R('K2')], type: 'decimal', operator: 'greaterThan', formulas: ['0.5'] }
    ])
    wb.setSheetProp(s.id, 'tables', [{ id: 't1', name: 'Sales', range: R('A1:E25'), columns: ['Region', 'Q1', 'Q2', 'Q3', 'Label'].map(name => ({ name, ...(name === 'Q1' ? { totalsFunction: 'sum' } : {}) })), headerRow: true, totalsRow: seed % 3 === 0, styleName: pick(['TableStyleMedium2', 'TableStyleLight9']), showBandedRows: true, showBandedColumns: seed % 2 === 1, showFirstColumn: false, showLastColumn: seed % 2 === 0 }])
    wb.setSheetProp(o.id, 'autoFilter', { range: R('A1:C2'), columns: { 0: { values: ['1'] }, 1: { custom: [{ operator: 'greaterThan', value: '0' }] }, 2: { top10: { top: true, percent: false, value: 5 } } }, sort: [{ col: 1, descending: true }] })
    wb.setSheetProp(s.id, 'print', { orientation: 'landscape', paperSize: '9', printArea: R('A1:E25'), extraPrintAreas: seed % 2 ? [R('G1:H4')] : undefined, printTitlesRows: [0, 0], printTitlesCols: seed % 2 ? [0, 1] : undefined, header: '&CReport &D', footer: '&RPage &P of &N', fitToWidth: 1, fitToHeight: 0, gridlines: true, headings: seed % 2 === 0, centerHorizontally: true, margins: { top: 1, bottom: 1, left: 0.5, right: 0.5, header: 0.4, footer: 0.4 }, rowBreaks: [10], colBreaks: seed % 2 ? [3] : undefined, firstPageNumber: 3, blackAndWhite: seed % 2 === 0, hfAlignWithMargins: false, differentFirst: seed % 2 === 1, firstHeader: '&LFirst' })
    wb.setSheetProp(o.id, 'print', { orientation: 'portrait', scale: 80, pageOrder: 'overThenDown' })
    wb.setSheetProp(s.id, 'rowGroups', [{ start: 2, end: 5, level: 1, collapsed: false }, { start: 3, end: 4, level: 2, collapsed: seed % 2 === 1 }])
    wb.setSheetProp(s.id, 'colGroups', [{ start: 2, end: 3, level: 1, collapsed: false }])
    if (seed % 2) wb.setRowHidden(s.id, 4, true)
  })
  addSparklines(wb, s.id, pick(['line', 'column', 'winLoss'] as const), 'B2:D4', R('L2:L4'))
  addImage(wb, s.id, { src: PNG, anchor: { from: { row: 27, col: 1, dx: 3, dy: 2 }, to: { row: 31, col: 3, dx: 4, dy: 5 } }, name: 'Logo', alt: 'A logo' })
  if (seed % 2) addImage(wb, o.id, { src: PNG2, anchor: { from: { row: 5, col: 0 }, to: { row: 8, col: 2 } } })
  if (opts.charts !== false) addChart(wb, s.id, { ...chartFromRange(wb, s, R('A1:C6'), pick(['line', 'column', 'bar', 'pie'] as const)), title: 'Trend', anchor: { from: { row: 30, col: 5 }, to: { row: 44, col: 11 } } })
  if (opts.pivots !== false) createPivot(wb, { source: { sheetId: s.id, range: R('A1:E25') }, sheetId: o.id, location: { row: 10, col: 0 }, rows: [{ field: 'Region' }], values: [{ field: 'Q1', agg: 'sum' }], force: true } as never)
  // Last: from here on the sheet takes no changes.
  wb.setSheetProp(o.id, 'protection', { enabled: true, allowSort: true, allowFormatCells: seed % 2 === 0, allowSelectLockedCells: false, allowInsertRows: true })
  wb.engine!.recalculate(true)
  return wb
}
