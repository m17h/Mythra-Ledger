import { describe, expect, it } from 'vitest'
import * as cmd from '.'
import type { AnalysisRequest } from '.'
import { book, type TestBook } from '../engine/testutil'
import { formatAddress, parseAddress } from '../model/address'
import excel from './fixtures/toolpak.excel.json'

const A = (a: string) => parseAddress(a)!

/** Sheet 'Sample' of scripts/excel/make-whatif.ps1 and an empty 'ToolPak'. */
function sample(): TestBook & { run(r: AnalysisRequest): void; at(a: string): unknown } {
  const b = book(excel.sample as Record<string, string | number>)
  cmd.renameSheet(b.wb, b.sheetId, 'Sample')
  const out = cmd.addSheet(b.wb, 'ToolPak').id
  return { ...b, run: (r) => { cmd.runAnalysis(b.wb, b.sheetId, { ...r, ...(r.output ? { output: `ToolPak!${r.output}` } : {}) }) }, at: (a) => { const v = b.wb.getSheet(out)!.getValue(A(a).row, A(a).col); return v && typeof v === 'object' ? v.code : v } }
}
const two = { input: 'A1:A9', input2: 'B1:B9', labels: true, difference: 10 }

describe('analysis tools', () => {
  it('gives the numbers and the layout of Excel', () => {
    const b = sample()
    b.run({ tool: 'descriptive', input: 'A1:C9', labels: true, summary: true, largest: 1, smallest: 1, confidence: 95, output: 'A1' })
    b.run({ tool: 'correlation', input: 'A1:C9', labels: true, output: 'J1' })
    b.run({ tool: 'covariance', input: 'A1:C9', labels: true, output: 'J8' })
    b.run({ tool: 'regression', input: 'A1:A9', input2: 'B1:C9', labels: true, confidence: 90, residuals: true, standardized: true, normalPlot: true, output: 'A25' })
    b.run({ tool: 'tPaired', ...two, output: 'P1' })
    b.run({ tool: 'tUnequal', ...two, output: 'P18' })
    b.run({ tool: 'tEqual', ...two, output: 'P35' })
    b.run({ tool: 'zTest', ...two, variance1: 48, variance2: 6, output: 'P52' })
    b.run({ tool: 'fTest', ...two, output: 'P68' })
    b.run({ tool: 'anova1', input: 'A1:C9', labels: true, output: 'U1' })
    b.run({ tool: 'anova2rep', input: 'E1:G7', rowsPerSample: 2, output: 'U20' })
    b.run({ tool: 'anova2', input: 'E1:G7', labels: true, output: 'U60' })
    b.run({ tool: 'histogram', input: 'A1:A9', input2: 'I1:I4', labels: true, pareto: true, cumulative: true, chart: true, output: 'AD1' })
    const s = b.wb.getSheetByName('ToolPak')!, want = excel.toolpak as Record<string, string | number>, wrong: string[] = []
    const seen = new Set<string>()
    for (const [at, w] of Object.entries(want)) {
      seen.add(at)
      const { row, col } = A(at), got = b.at(at)
      const ok = typeof w === 'number' ? typeof got === 'number' && Math.abs(got - w) <= 1e-9 * Math.max(Math.abs(w), 1e-4) : w.startsWith('=') ? `=${s.getCell(row, col)?.formula?.replace(/\$/g, '')}` === w.replace(/\$/g, '') : got === w
      if (!ok) wrong.push(`${at}: ${String(got)} instead of ${w}`)
    }
    for (let r = 0; r < 90; r++) for (let c = 0; c < 40; c++) if (s.getValue(r, c) !== null && !seen.has(formatAddress({ row: r, col: c }))) wrong.push(`${formatAddress({ row: r, col: c })}: ${String(b.at(formatAddress({ row: r, col: c })))} instead of nothing`)
    expect(wrong).toEqual([])
    expect(s.props.charts.map((c) => c.type)).toEqual(['scatter', 'column'])
    expect(b.wb.styles.get(s.styleIdAt(3, 20))).toMatchObject({ font: { italic: true }, alignment: { horizontal: 'center' }, border: { top: { style: 'medium' }, bottom: { style: 'thin' } } })
  })

  it('moving average and exponential smoothing are formulas', () => {
    const b = sample()
    b.run({ tool: 'movingAverage', input: 'A2:A9', interval: 3, standardErrors: true, chart: true, output: 'A1' })
    b.run({ tool: 'exponential', input: 'A1:A9', labels: true, damping: 0.3, standardErrors: true, output: 'D1' })
    const f = (a: string) => b.wb.getSheetByName('ToolPak')!.getCell(A(a).row, A(a).col)?.formula
    expect([b.at('A1'), b.at('A2')]).toEqual(['#N/A', '#N/A'])
    expect(f('A3')).toBe('AVERAGE(Sample!A2:A4)')
    expect(b.at('A3')).toBeCloseTo((12.1 + 14.9 + 18.2) / 3, 12)
    expect(b.at('B4')).toBe('#N/A')
    expect(f('B5')).toBe('SQRT(SUMXMY2(Sample!A4:A6,A3:A5)/3)')
    expect(b.at('D2')).toBe(12.1)
    expect(f('D3')).toBe('0.7*Sample!A3+0.3*D2')
    expect(b.at('E5')).toBeCloseTo(Math.sqrt([14.9 - 12.1, 18.2 - (b.at('D3') as number), 19.5 - (b.at('D4') as number)].reduce((t, v) => t + v * v, 0) / 3), 10)
    b.set('Sample!A2', 13)
    expect(b.at('D2')).toBe(13)
  })

  it('rank, Fourier, sampling, random numbers', () => {
    const b = sample()
    b.set('K1', 1); b.set('K2', 5); b.set('K3', 5); b.set('K4', 9)
    b.run({ tool: 'rank', input: 'K1:K4', output: 'A1' })
    const row = (r: number, c = 1, k = 4) => Array.from({ length: k }, (_, i) => b.at(formatAddress({ row: r - 1, col: c - 1 + i })))
    expect([1, 2, 3, 4, 5].map((r) => row(r))).toEqual([['Point', 'Column1', 'Rank', 'Percent'], [4, 9, 1, 1], [2, 5, 2, 0.333], [3, 5, 2, 0.333], [1, 1, 4, 0]])
    expect(b.wb.engine!.evaluate('PERCENTRANK(K1:K4,5)', b.sheetId, A('A1'))).toBe(0.333)
    cmd.setRangeInputs(b.wb, b.sheetId, A('L1'), [[1], [2], [3], [4], [0], [0], [0], [0]])
    b.run({ tool: 'fourier', input: 'L1:L4', output: 'F1' })
    expect([1, 2, 3, 4].map((r) => row(r, 6, 1)[0])).toEqual([10, '-2+2i', -2, '-2-2i'])
    b.run({ tool: 'fourier', input: 'ToolPak!F1:F4', inverse: true, output: 'G1' })
    expect([1, 2, 3, 4].map((r) => row(r, 7, 1)[0])).toEqual([1, 2, 3, 4])
    expect(() => b.run({ tool: 'fourier', input: 'L1:L3', output: 'H1' })).toThrow(/power of 2/)
    b.run({ tool: 'sampling', input: 'A2:A9', period: 3, output: 'H1' })
    expect([1, 2, 3].map((r) => row(r, 8, 1)[0])).toEqual([18.2, 25.1, null])
    b.run({ tool: 'sampling', input: 'A2:A9', samples: 20, output: 'I1' })
    expect((excel.sample as Record<string, unknown>)[`A${2 + [12.1, 14.9, 18.2, 19.5, 24.4, 25.1, 30.3, 31.2].indexOf(b.at('I20') as number)}`]).toBe(b.at('I20'))

    cmd.setRangeInputs(b.wb, b.sheetId, A('N1'), [[1, 0.2], [2, 0.8]])
    const draw = (r: Partial<AnalysisRequest>) => { const o = cmd.runAnalysis(b.wb, b.sheetId, { tool: 'random', count: 4000, seed: 7, ...r }); return Array.from({ length: o.range.end.row + 1 }, (_, i) => b.wb.getSheet(o.sheetId)!.getValue(i, 0) as number) }
    const avg = (x: number[]) => x.reduce((p, q) => p + q, 0) / x.length, sd = (x: number[]) => Math.sqrt(avg(x.map((v) => (v - avg(x)) ** 2)))
    const u = draw({ distribution: 'uniform', parameters: [2, 4] })
    expect(Math.min(...u)).toBeGreaterThanOrEqual(2); expect(Math.max(...u)).toBeLessThanOrEqual(4); expect(avg(u)).toBeCloseTo(3, 1)
    const g = draw({ distribution: 'normal', parameters: [10, 2] })
    expect(avg(g)).toBeCloseTo(10, 0); expect(sd(g)).toBeCloseTo(2, 0)
    expect(draw({ distribution: 'normal', parameters: [10, 2] })).toEqual(g)
    expect(avg(draw({ distribution: 'bernoulli', parameters: [0.25] }))).toBeCloseTo(0.25, 1)
    expect(avg(draw({ distribution: 'binomial', parameters: [0.5, 10] }))).toBeCloseTo(5, 0)
    expect(avg(draw({ distribution: 'poisson', parameters: [4] }))).toBeCloseTo(4, 0)
    expect(avg(draw({ distribution: 'discrete', input2: 'N1:O2' }))).toBeCloseTo(1.8, 1)
    expect(draw({ distribution: 'patterned', parameters: [1, 3, 1, 2, 2], count: undefined })).toEqual([1, 1, 2, 2, 3, 3, 1, 1, 2, 2, 3, 3])
  })

  it('makes a sheet, asks before replacing, is one undo step', () => {
    const b = sample()
    const r = cmd.runAnalysis(b.wb, b.sheetId, { tool: 'histogram', input: 'A2:A9', sheetName: 'Bins' })
    expect(b.wb.sheets.map((s) => s.name)).toEqual(['Bins', 'Sample', 'ToolPak'])
    expect(r.range).toEqual({ start: A('A1'), end: A('B4') })
    b.wb.undo()
    expect(b.wb.sheets).toHaveLength(2)
    expect(() => cmd.runAnalysis(b.wb, b.sheetId, { tool: 'histogram', input: 'A2:A9', output: 'B1' })).toThrow(cmd.OutputInUse)
    cmd.runAnalysis(b.wb, b.sheetId, { tool: 'histogram', input: 'A2:A9', output: 'B1', overwrite: true })
    expect(b.get('C1')).toBe('Frequency')
    b.wb.undo()
    expect(b.get('C1')).toBe('X2')
  })

  it('regression without a constant, with dependent variables, by rows', () => {
    const b = book({ A1: 1, B1: 2, C1: 3, D1: 4, A2: 2.1, B2: 3.9, C2: 6.2, D2: 7.8, A3: 2, B3: 4, C3: 6, D3: 8 })
    const v = (r: AnalysisRequest) => { const o = cmd.runAnalysis(b.wb, b.sheetId, r); return (a: string) => b.wb.getSheet(o.sheetId)!.getValue(A(a).row, A(a).col) }
    const z = v({ tool: 'regression', input: 'A2:D2', input2: 'A1:D1', constantZero: true })
    expect(z('B18')).toBeCloseTo((2.1 + 7.8 + 18.6 + 31.2) / 30, 12)
    expect(z('B17')).toBe(0)
    expect([z('B13'), z('B14')]).toEqual([3, 4])
    // Excel's own numbers for the sample without a constant, and for an F-test with the smaller variance first.
    const s = sample(), w = (r: AnalysisRequest) => { const o = cmd.runAnalysis(s.wb, s.sheetId, r); return (a: string) => s.wb.getSheet(o.sheetId)!.getValue(A(a).row, A(a).col) }
    const e = w({ tool: 'regression', input: 'A1:A9', input2: 'B1:C9', labels: true, constantZero: true })
    for (const [a, x] of [['B5', 0.985179113704878], ['B6', 0.816042299322357], ['B7', 3.21974232437507], ['E12', 199.417044450795], ['F12', 1.70575860194749e-5], ['C18', 0.38783191076946], ['E19', 0.0280523575026856], ['G19', 2.06600330098995]] as const) expect((e(a) as number) / x).toBeCloseTo(1, 9)
    const f = w({ tool: 'fTest', input: 'B1:B9', input2: 'A1:A9', labels: true })
    for (const [a, x] of [['B8', 0.124260814574018], ['B9', 0.00668388680857679], ['B10', 0.264058226280386]] as const) expect((f(a) as number) / x).toBeCloseTo(1, 9)
    const d = v({ tool: 'regression', input: 'A2:D2', input2: 'A1:D1' })
    expect(d('B18')).toBeCloseTo(b.wb.engine!.evaluate('SLOPE(A2:D2,A1:D1)', b.sheetId, A('A1')) as number, 12)
    expect(d('C18')).toBeCloseTo(b.wb.engine!.evaluate('INDEX(LINEST(A2:D2,A1:D1,TRUE,TRUE),2,1)', b.sheetId, A('A1')) as number, 12)
  })

  it('says what is wrong with the input', () => {
    const b = sample(), t = (r: AnalysisRequest) => () => b.run(r)
    expect(t({ tool: 'descriptive', input: 'A1:A9', summary: true })).toThrow(/A1 is not a number. If the first cells are names, turn on Labels/)
    expect(t({ tool: 'descriptive', input: 'A2:A9' })).toThrow(/at least one kind/)
    expect(t({ tool: 'descriptive', input: '' })).toThrow(/type a reference/)
    expect(t({ tool: 'correlation', input: 'A2:I9' })).toThrow(/is empty/)
    expect(t({ tool: 'tPaired', input: 'A2:A9', input2: 'B2:B8' })).toThrow(/same number/)
    expect(t({ tool: 'zTest', input: 'A2:A9', input2: 'B2:B8' })).toThrow(/known variance/)
    expect(t({ tool: 'anova1', input: 'A2:A9' })).toThrow(/two groups/)
    expect(t({ tool: 'anova2rep', input: 'E1:G7', rowsPerSample: 4 })).toThrow(/two samples|same number/)
    expect(t({ tool: 'regression', input: 'A2:A4', input2: 'B2:C4' })).toThrow(/too few/)
    expect(t({ tool: 'fTest', ...two, alpha: 1 })).toThrow(/Alpha/)
    expect(t({ tool: 'random', distribution: 'uniform', parameters: [3, 1], count: 2 })).toThrow(/not valid/)
    expect(t({ tool: 'histogram', input: 'A2:A9', sheetName: 'Sample' })).toThrow()
    expect(b.wb.sheets).toHaveLength(2)
  })
})
