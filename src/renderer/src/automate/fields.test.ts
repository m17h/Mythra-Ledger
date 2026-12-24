import { describe, expect, it } from 'vitest'
import { actionTools } from '@core/actions'
import { fieldsOf, newStep, shownValue, toolNames, typedValue, type FieldInfo } from './fields'

const field = (kind: FieldInfo['kind'], key = 'values'): FieldInfo => ({ key, kind, required: true })

describe('fields of a step', () => {
  it('exist for every tool, without the choices that only read', () => {
    for (const [tool] of toolNames()) {
      const fields = fieldsOf(tool), choice = fields.find((f) => f.key === 'action')
      expect(JSON.parse(JSON.stringify(newStep(tool)))).toEqual(newStep(tool))
      if (choice) expect(choice.options!.length).toBeGreaterThan(0)
      expect(choice?.options ?? []).not.toContain('list')
    }
    expect(toolNames()).toHaveLength(actionTools.length)
    expect(fieldsOf('constructor')).toEqual([])
  })
  it('show cells as text with tabs and read them back the same', () => {
    const rows = [['a', 'b'], ['', '{City}']]
    expect(shownValue(field('cells'), rows)).toBe('a\tb\n\t{City}')
    expect(typedValue(field('cells'), shownValue(field('cells'), rows))).toEqual(rows)
    for (const v of [[[null, true, 'true']], [['a\tb']], [['x\ny', { formula: '=1' }]]]) expect(typedValue(field('cells'), shownValue(field('cells'), v))).toEqual(v)
  })
  it('say what is wrong with a value', () => {
    expect(typedValue(field('number'), '{Rows}')).toBe('{Rows}')
    expect(typedValue(field('number'), '2.5')).toBe(2.5)
    expect(() => typedValue(field('number', 'maxRows'), 'many')).toThrow('Max rows: “many” is not a number.')
    expect(() => typedValue(field('data', 'style'), '{bold')).toThrow('Style is not written correctly.')
  })
})
