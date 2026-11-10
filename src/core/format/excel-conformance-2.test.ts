import { describe, expect, it } from 'vitest'
import { formatCellValue } from '.'

const cases: [unknown, string | undefined, string][] = [
  [1234.5, '#,##0.00_);(#,##0.00)', '1,234.50 '],
  [-1234.5, '#,##0.00_);(#,##0.00)', '(1,234.50)'],
  [-1234.5, '#,##0.00_);[Red](#,##0.00)', '(1,234.50)'],
  [1500, '0.0,"K"', '1.5K'],
  [0.75, 'h:mm am/pm', '6:00 pm'],
  [0.75, 'h:mm a/p', '6:00 p'],
  [1.75, '[h]:mm:ss', '42:00:00'],
  [0.5104166666666666, 'h:mm', '12:15'],
  [0.5104166666666666, 'mm:ss', '15:00'],
  [45296, 'yyyy"年"m"月"d"日"', '2024年1月5日'],
  [45296, '[$-409]mmmm d, yyyy;@', 'January 5, 2024'],
  [1234.5, '[$€-407] #,##0.00', '€ 1,234.50'],
  [1234.5, '[$$-409]#,##0.00', '$1,234.50'],
  ['hello', '"Name: "@', 'Name: hello'],
  ['hello', '0.00', 'hello'],
  ['hello', '0;0;0;"txt"', 'txt'],
  ['hello', '0;0;0;[Red]@" !"', 'hello !'],
  [-0, 'General', '0'],
  [1e-300, 'General', '1E-300'],
  [123456.789, 'General', '123456.789'],
  [1234567.891, 'General', '1234567.891'],
  [12345678.91, 'General', '12345678.91'],
  [123456789.1234, 'General', '123456789.1'],
  [0.1234567891234, 'General', '0.123456789'],
  [100000000000, 'General', '1E+11'],
  [-12345678901, 'General', '-12345678901'],
  [1.5e-5, 'General', '1.5E-05'],
  [1.23456e-5, 'General', '1.23456E-05'],
  [5, '0.00%', '500.00%'],
  [0.000012, '0.0E+0', '1.2E-5'],
  [12345, '##0.0E+0', '12.3E+3'],
  [1, '0.00E+00', '1.00E+00'],
  [0, '0.00E+00', '0.00E+00'],
  [3.14159, '# ??/??', '3 14/99'],
  [0.5, '# ?/?', ' 1/2'],
  [-0.5, '# ?/?', '- 1/2'],
  [1.0, '0.00;-0.00;0', '1.00'],
  [1234.5, '#,###', '1,235'],
  [0, '#,###', ''],
  [0, '0.0;-0.0;-', '-'],
  [12.5, '"$"#,##0.00', '$12.50'],
  [12.5, '\\$0.00', '$12.50'],
  [45296.999999, 'm/d/yyyy h:mm:ss', '1/6/2024 0:00:00'],
  [45296.5, 'dd/mm/yyyy hh:mm', '05/01/2024 12:00'],
  [45296, 'mmm d', 'Jan 5'],
  [45296, 'ddd mmm dd yyyy', 'Fri Jan 05 2024'],
  [45296.25, 'yyyy-mm-ddThh:mm:ss', '2024-01-05T06:00:00'],
  [true, '0.00', 'TRUE'],
  [{ type: 'error', code: '#N/A' }, '0.00', '#N/A'],
  [1e16, '0', '10000000000000000'],
  [123.456, '0.0000000000000000000', '123.4560000000000000000'],
  [2958466, 'm/d/yyyy', '###########'],
  [1.23, '0.?', '1.2'],
  [1.5, '0.??', '1.5 '],
  [10, '?0.0?', '10.0 '],
]

describe('Excel conformance: number formats (sections, locales, General)', () => {
  for (const [v, fmt, exp] of cases) {
    it(`${JSON.stringify(v)} | ${fmt}`, () => {
      expect(formatCellValue(v as never, fmt).text).toBe(exp)
    })
  }
  it('colors and alignment', () => {
    expect(formatCellValue(-5, '0;[Red]0').color).toBe('#FF0000')
    expect(formatCellValue(-5, '0;[Red]-0').text).toBe('-5')
    expect(formatCellValue(5, 'General').align).toBe('right')
    expect(formatCellValue('x', 'General').align).toBe('left')
    expect(formatCellValue(true, 'General').align).toBe('center')
    expect(formatCellValue({ type: 'error', code: '#N/A' }, 'General').align).toBe('center')
    expect(formatCellValue(null, '0.00').text).toBe('')
    expect(formatCellValue('', '0.00').text).toBe('')
  })
})
