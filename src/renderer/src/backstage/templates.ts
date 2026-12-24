/** Starter workbooks for File › New. Each builds a fresh Workbook with no undo history. */
import { currencyCode, region, US } from '@core/locale/region'
import { Workbook } from '@core/model/workbook'
import { createEngine } from '@core/engine'
import { parseRange } from '@core/model/address'
import * as cmd from '@core/commands'
import type { CellStyle } from '@core/model/types'

export interface Template { id: string; name: string; description: string; build(): Workbook }

const HEADER: CellStyle = { font: { bold: true, color: '#FFFFFF' }, fill: { color: '#1E7145' } }
const TITLE: CellStyle = { font: { bold: true, size: 18, color: '#185C37' } }
const TOTAL: CellStyle = { font: { bold: true }, fill: { color: '#E3EFE8' } }

function make(name: string, fill: (wb: Workbook, sheetId: string) => void): Workbook {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  cmd.renameSheet(wb, s.id, name)
  fill(wb, s.id)
  wb.clearHistory()
  return wb
}
const r = (a1: string) => parseRange(a1)!

export const TEMPLATES: Template[] = [
  {
    id: 'budget',
    name: 'Monthly budget',
    description: 'Income and expenses with totals and remaining balance.',
    build: () => make('Budget', (wb, id) => {
      cmd.setRangeInputs(wb, id, { row: 0, col: 0 }, [
        ['Monthly Budget'], [],
        ['Category', 'Planned', 'Actual', 'Difference'],
        ['Income', 5000, 5000, '=C4-B4'],
        ['Rent', 1500, 1500, '=B5-C5'],
        ['Groceries', 600, 0, '=B6-C6'],
        ['Utilities', 250, 0, '=B7-C7'],
        ['Transport', 200, 0, '=B8-C8'],
        ['Savings', 800, 0, '=B9-C9'],
        ['Other', 300, 0, '=B10-C10'],
        ['Total expenses', '=SUM(B5:B10)', '=SUM(C5:C10)', '=B11-C11'],
        ['Remaining', '=B4-B11', '=C4-C11', '']
      ])
      cmd.formatRange(wb, id, r('A1'), TITLE)
      cmd.formatRange(wb, id, r('A3:D3'), HEADER)
      cmd.formatRange(wb, id, r('B4:D12'), { numberFormat: region() === US ? '$#,##0.00' : currencyCode() })
      cmd.formatRange(wb, id, r('A11:D12'), TOTAL)
      cmd.setColWidths(wb, id, 0, 0, 150)
      cmd.setColWidths(wb, id, 1, 3, 100)
      cmd.setSheetProps(wb, id, { freeze: { rows: 3, cols: 0 } })
    })
  },
  {
    id: 'invoice',
    name: 'Invoice',
    description: 'Line items with quantities, prices, tax and a total.',
    build: () => make('Invoice', (wb, id) => {
      cmd.setRangeInputs(wb, id, { row: 0, col: 0 }, [
        ['Invoice'], ['Invoice #', 1001], ['Date', '=TODAY()'], ['Bill to', ''], [],
        ['Description', 'Qty', 'Unit price', 'Amount'],
        ['', '', '', '=B7*C7'], ['', '', '', '=B8*C8'], ['', '', '', '=B9*C9'], ['', '', '', '=B10*C10'], ['', '', '', '=B11*C11'],
        ['', '', 'Subtotal', '=SUM(D7:D11)'],
        ['', 'Tax rate', 0.08, '=D12*C13'],
        ['', '', 'Total', '=D12+D13']
      ])
      cmd.formatRange(wb, id, r('A1'), TITLE)
      cmd.formatRange(wb, id, r('B3'), { numberFormat: 'm/d/yyyy' })
      cmd.formatRange(wb, id, r('A6:D6'), HEADER)
      cmd.formatRange(wb, id, r('C7:D14'), { numberFormat: region() === US ? '$#,##0.00' : currencyCode() })
      cmd.formatRange(wb, id, r('C13'), { numberFormat: '0%' })
      cmd.formatRange(wb, id, r('C14:D14'), TOTAL)
      cmd.setColWidths(wb, id, 0, 0, 220)
      cmd.setColWidths(wb, id, 1, 3, 90)
    })
  },
  {
    id: 'todo',
    name: 'To-do list',
    description: 'Tasks with owners, due dates and status.',
    build: () => make('Tasks', (wb, id) => {
      cmd.setRangeInputs(wb, id, { row: 0, col: 0 }, [['To-do List'], [], ['Task', 'Owner', 'Due', 'Status', 'Notes']])
      cmd.formatRange(wb, id, r('A1'), TITLE)
      cmd.formatRange(wb, id, r('A3:E3'), HEADER)
      cmd.formatRange(wb, id, r('C4:C200'), { numberFormat: 'm/d/yyyy' })
      cmd.setColWidths(wb, id, 0, 0, 240)
      cmd.setColWidths(wb, id, 1, 3, 100)
      cmd.setColWidths(wb, id, 4, 4, 240)
      cmd.setSheetProps(wb, id, {
        freeze: { rows: 3, cols: 0 },
        dataValidations: [{ id: 'status', ranges: [r('D4:D200')], type: 'list', formulas: ['Not started,In progress,Done'], allowBlank: true }]
      })
    })
  }
]
