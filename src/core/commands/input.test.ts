import { describe, expect, it } from 'vitest'
import { parseInput } from './input'
import { book, err } from '../engine/testutil'
import * as cmd from './index'

describe('parseInput: leading + / - (Excel formula entry)', () => {
  it('turns +/- expressions into formulas', () => {
    expect(parseInput('+3+3')).toEqual({ formula: '+3+3', value: null })
    expect(parseInput('-3+3')).toEqual({ formula: '-3+3', value: null })
    expect(parseInput('+A1')).toEqual({ formula: '+A1', value: null })
    expect(parseInput('-A1*2')).toEqual({ formula: '-A1*2', value: null })
    expect(parseInput('-SUM(A1:A3)')).toEqual({ formula: '-SUM(A1:A3)', value: null })
    expect(parseInput('+Sheet2!B2')).toEqual({ formula: '+Sheet2!B2', value: null })
    expect(parseInput('--5').formula).toBe('--5')
    expect(parseInput('-1/2').formula).toBe('-1/2')
    expect(parseInput('+LET(x,2,x*3)').formula).toBe('+LET(x,2,x*3)')
    expect(parseInput('+TRUE').formula).toBe('+TRUE')
  })

  it('keeps plain signed numbers as numbers', () => {
    expect(parseInput('-5')).toEqual({ value: -5, impliedFormat: undefined })
    expect(parseInput('+5')).toEqual({ value: 5, impliedFormat: undefined })
    expect(parseInput('-5%')).toEqual({ value: -0.05, impliedFormat: '0%' })
    expect(parseInput('-$1,000')).toEqual({ value: -1000, impliedFormat: '"$"#,##0' })
    expect(parseInput('+1.5e3').value).toBe(1500)
    expect(parseInput('-.5').value).toBe(-0.5)
  })

  it('keeps text that is not a valid formula as text', () => {
    for (const t of ['- note', '-abc', '+', '-', '--', '-)', '+1 (555) 123-4567', '+44 20 7946 0958', '- item one\n- item two', '-[@Col]', '+"unclosed', '-x y']) {
      expect(parseInput(t), t).toEqual({ value: t })
    }
  })

  it('resolves bare names through the isName option', () => {
    expect(parseInput('-Total').formula).toBeUndefined()
    expect(parseInput('-Total', { isName: (n) => n === 'Total' }).formula).toBe('-Total')
    expect(parseInput('+Sales[Amount]', { isName: (n) => n === 'Sales' }).formula).toBe('+Sales[Amount]')
  })

  it('leaves dates, times and = formulas alone', () => {
    expect(parseInput('3/14/2025').impliedFormat).toBe('m/d/yyyy')
    expect(parseInput('13:45').impliedFormat).toBe('h:mm')
    expect(parseInput('=1+2')).toEqual({ formula: '1+2', value: null })
  })

  it('recognises the connected-service error literals', () => {
    expect(parseInput('#CONNECT!').value).toEqual({ type: 'error', code: '#CONNECT!' })
    expect(parseInput('#blocked!').value).toEqual({ type: 'error', code: '#BLOCKED!' })
  })

  it('typing into a cell evaluates the formula and shows =+3+3 in the editor', () => {
    const t = book({ A1: 4 })
    t.set('B1', '+3+3')
    t.set('B2', '-3+3')
    t.set('B3', '+A1')
    t.set('B4', '- note')
    t.set('B5', '-abc')
    expect(t.get('B1')).toBe(6)
    expect(t.get('B2')).toBe(0)
    expect(t.get('B3')).toBe(4)
    expect(t.get('B4')).toBe('- note')
    expect(t.get('B5')).toBe('-abc')
    expect(cmd.editText(t.wb.sheets[0].getCell(0, 1))).toBe('=+3+3')
    expect(cmd.editText(t.wb.sheets[0].getCell(4, 1))).toBe('-abc')
  })

  it('treats -Name as a formula when the defined name exists', () => {
    const t = book({ A1: 10 })
    t.wb.transact('n', () => t.wb.setNames([{ name: 'Rate', formula: 'Sheet1!$A$1' }]))
    t.set('B1', '-Rate')
    expect(t.get('B1')).toBe(-10)
    t.set('B2', '-Nope')
    expect(t.get('B2')).toBe('-Nope')
    t.set('B3', '-NOPE(1)')
    expect(t.get('B3')).toEqual(err('#NAME?'))
  })
})
