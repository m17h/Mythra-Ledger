import { describe, expect, it } from 'vitest'
import { argAt, functionArgs, listFunctions } from '.'

describe('function argument help', () => {
  it('parses signatures with optional and repeating arguments', () => {
    const sum = functionArgs('SUM')
    expect(sum.map((a) => [a.name, a.optional, a.repeating])).toEqual([['number1', false, false], ['number2', true, true]])
    expect(sum[0].description).toMatch(/number/)
    expect(argAt(sum, 0)?.displayName).toBe('number1')
    expect(argAt(sum, 4)?.displayName).toBe('number5')
    const ifs = functionArgs('SUMIFS')
    expect(argAt(ifs, 3)?.displayName).toBe('criteria_range2')
    expect(argAt(ifs, 5)?.displayName).toBe('criteria_range3')
    expect(argAt(ifs, 6)?.displayName).toBe('criteria3')
    const vl = functionArgs('vlookup')
    expect(vl.map((a) => a.name)).toEqual(['lookup_value', 'table_array', 'col_index_num', 'range_lookup'])
    expect(vl[3].optional).toBe(true)
    expect(vl[2].description).toMatch(/column number/)
    expect(argAt(vl, 7)).toBeNull()
    expect(functionArgs('NOPE')).toEqual([])
    const gp = functionArgs('GETPIVOTDATA')
    expect(gp.map((a) => a.optional)).toEqual([false, false, true, true])
  })

  it('has a description for every argument of every function', () => {
    for (const f of listFunctions()) {
      for (const a of functionArgs(f.name)) {
        expect(a.description.length, `${f.name}.${a.name}`).toBeGreaterThan(8)
      }
    }
  })
})
