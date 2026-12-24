import { describe, expect, it } from 'vitest'
import { cssFamily } from './theme'

describe('font names as CSS', () => {
  it('Excel\'s default fonts have a stand-in as wide as they are', () => {
    expect(['Aptos Narrow', 'aptos', 'Aptos Display', 'Calibri Light', 'Calibri'].map((f) => cssFamily(f))).toEqual(['"Aptos Narrow",Calibri,Carlito', '"aptos",Calibri,Carlito', '"Aptos Display",Calibri,Carlito', '"Calibri Light",Calibri,Carlito', '"Calibri",Calibri,Carlito'])
    expect(['Arial', 'Aptos Mono', 'Aptos Serif', 'My Aptos'].map((f) => cssFamily(f))).toEqual(['"Arial"', '"Aptos Mono"', '"Aptos Serif"', '"My Aptos"'])
  })
  it('a name cannot end its quotes', () => {
    expect(cssFamily(`x';color:red`, "'")).toBe(`'xcolor:red'`)
    expect(cssFamily('a"b\\')).toBe('"ab"')
  })
})
