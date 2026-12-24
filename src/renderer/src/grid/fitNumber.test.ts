import { afterEach, describe, expect, it } from 'vitest'
import { regionOf, setUserRegion, US } from '@core/locale/region'
import * as cmd from '@core/commands'
import { Workbook } from '@core/model/workbook'
import { BESIDE_NUMBER, measureColumnWidthsWith, textWidth } from './measure'
import { fitNumber } from './render'

const ctx = { font: '', measureText: (t: string) => ({ width: t.length * 7 }) }
const fit = (value: number, text: string, room: number, general = true) => fitNumber(ctx, 'x', value, text, room, general)

describe('numbers in narrow columns', () => {
  afterEach(() => void setUserRegion(US))
  it('eight digits stand in an ordinary column of 64 pixels, as in Excel', () => {
    expect(fit(12345678, '12345678', 64 - 2)).toBe('12345678')
    expect(fit(123456789, '123456789', 64 - 2)).toBe('1.23E+08')
  })
  it('drops decimals that have no room, with the sign of the region', () => {
    expect(fit(1.23456789, '1.23456789', 43)).toBe('1.2346')
    setUserRegion(regionOf('de-DE'))
    expect(fit(1.23456789, '1,23456789', 43)).toBe('1,2346')
    expect(fit(1234567890123, '1234567890123', 50)).toBe('1,2E+12')
  })
  it('hides what a number format does not let it shorten', () => {
    expect(fit(45296, '2024-01-05', 71)).toBe('2024-01-05')
    expect(fit(45296, '2024-01-05', 69, false)).toBe('#########')
  })
  it('AutoFit leaves less beside numbers than beside texts', () => {
    const wb = new Workbook(), s = wb.sheets[0]
    cmd.setCellInput(wb, s.id, 0, 0, '12345')
    cmd.setCellInput(wb, s.id, 0, 1, 'abcde')
    expect([...measureColumnWidthsWith(ctx, wb, s, 0, 1)]).toEqual([[0, 40], [1, 43]])
    expect(textWidth(ctx, wb, {}, '12', BESIDE_NUMBER)).toBe(19)
  })
})
