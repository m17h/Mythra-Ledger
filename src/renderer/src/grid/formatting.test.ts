import { describe, expect, it } from 'vitest'
import { Workbook } from '@core/model/workbook'
import type { GradientFill } from '@core/model/types'
import { colorLabel, STANDARD_COLORS, tintRow } from '@core/model/themes'
import { parseRange } from '@core/model/address'
import * as cmd from '@core/commands'
import { gradientAreas, isDark, mainColor, paintOf, paintSvg, PATTERN_NAMES } from './fills'
import { layoutRuns, type FontOf } from './richLayout'
import { LIGHT_THEME, shownInk } from './render'
import { gradientVariants, GRADIENT_SHADINGS, readGradient } from '../dialogs/gradients'
import { readHex } from '../toolbar/ColorPalette'
import { fontLabel, fontOptions, fontPatch } from '../toolbar/fonts'
import { buildJob, pagesInRange, renderPage } from '../print/printRender'

// A letter is as wide as half the size of its font.
const fontOf: FontOf = (f, _wb, zoom, scale) => { const px = (f.size ?? 10) * zoom * scale * (f.vertAlign ? 0.75 : 1); return { font: String(px), px } }
const measure = (font: string, text: string) => (text.length * Number(font)) / 2
const lay = (text: string, runs: Parameters<typeof layoutRuns>[1], maxW: number | null, single = false) => layoutRuns(text, runs, undefined, new Workbook(), 1, 1, fontOf, measure, maxW, single)

describe('layout of formatted text', () => {
  const runs = [{ at: 0 }, { at: 3, font: { size: 20 } }, { at: 6 }]
  it('puts the runs side by side; the tallest one makes the line', () => {
    const b = lay('aaabbbccc', runs, null)
    expect(b.lines).toHaveLength(1)
    expect(b.lines[0].pieces.map((p) => [p.text, p.x, p.w])).toEqual([['aaa', 0, 15], ['bbb', 15, 30], ['ccc', 45, 15]])
    expect([b.w, b.lines[0].px]).toEqual([60, 20])
  })
  it('wraps between and within words, and at line breaks', () => {
    const words = (b: ReturnType<typeof lay>) => b.lines.map((l) => l.pieces.map((p) => p.text).join('|'))
    expect(words(lay('aa bb cc', [{ at: 0 }, { at: 4, font: { size: 20 } }], 35))).toEqual(['aa b|b', 'cc'])
    expect(words(lay('aaaaaa', [{ at: 0 }], 15))).toEqual(['aaa', 'aaa'])
    expect(words(lay('a\n\nb', [{ at: 0 }], 100))).toEqual(['a', '', 'b'])
    expect(words(lay('a\nb', [{ at: 0 }], null, true))).toEqual(['a b'])
  })
  it('a superscript is smaller but does not shrink its line', () => {
    const b = lay('a2', [{ at: 0 }, { at: 1, font: { vertAlign: 'superscript' } }], null)
    expect(b.lines[0].pieces[1]).toMatchObject({ px: 7.5, full: 10 })
    expect(b.lines[0].px).toBe(10)
  })
})

describe('fills', () => {
  it('has every pattern of Excel, with its two colours', () => {
    expect(PATTERN_NAMES.map(([p]) => p)).toHaveLength(18)
    for (const [pattern] of PATTERN_NAMES.filter(([p]) => p !== 'solid')) {
      const paint = paintOf({ pattern, color: '#FF0000', patternColor: '#00FF00' }, '#000000')
      expect(paint, pattern).toEqual({ pattern, lines: '#FF0000', back: '#00FF00' })
      const svg = paintSvg(paint as Exclude<typeof paint, string | null>, 20, 20)
      expect(svg).toContain('#FF0000'); expect(svg).toContain('#00FF00')
    }
    expect(paintOf(undefined, '#000000')).toBeNull()
    expect(paintOf({ color: '#ABCDEF' }, '#000000')).toBe('#ABCDEF')
    expect(mainColor({ pattern: 'darkGrid', color: '#FF0000', patternColor: '#00FF00' })).toBe('#00FF00')
  })
  it('gradients cover the cell: one area for linear ones, four sides around the inner rectangle', () => {
    const stops = [{ position: 0, color: '#FFFFFF' }, { position: 1, color: '#000000' }]
    expect(gradientAreas({ type: 'linear', degree: 90, stops }, 100, 20)).toHaveLength(1)
    const [area] = gradientAreas({ type: 'linear', degree: 90, stops }, 100, 20)
    expect(Math.abs(area.line[3] - area.line[1])).toBeCloseTo(20)
    expect(gradientAreas({ type: 'path', left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, stops }, 100, 20)).toHaveLength(4)
  })
  it('a colour from a file cannot leave the drawing it is put in', () => {
    const svg = paintSvg({ type: 'linear', stops: [{ position: 0, color: '"/><script>x</script>' }, { position: 1, color: '#000000' }] } as GradientFill, 10, 10)
    expect(svg).not.toContain('<script')
  })
  it('the Fill Effects dialog recognises its own gradients', () => {
    for (const [shading] of GRADIENT_SHADINGS) for (const g of gradientVariants(shading, '#FFFFFF', 'theme:accent1')) expect(readGradient(g), shading).toMatchObject({ shading, known: true })
    expect(readGradient({ type: 'linear', degree: 30, stops: [{ position: 0, color: '#000000' }, { position: 0.3, color: '#FFFFFF' }] }).known).toBe(false)
  })
})

describe('colours and fonts to choose from', () => {
  it('reads what people type for a colour', () => {
    expect([' #abc ', '4472c4', '#4472C4', 'red', '#12'].map(readHex)).toEqual(['#AABBCC', '#4472C4', '#4472C4', null, null])
  })
  it('offers the tints Excel offers, by how light the colour is', () => {
    expect(tintRow('#FFFFFF').every((t) => t < 0)).toBe(true)
    expect(tintRow('#000000').every((t) => t > 0)).toBe(true)
    expect(tintRow('#4472C4').map((t) => Math.round(t * 100) / 100)).toEqual([0.8, 0.6, 0.4, -0.25, -0.5])
    expect(colorLabel('theme:accent1:0.4')).toContain('Accent 1')
    expect(STANDARD_COLORS).toHaveLength(10)
  })
  it('theme fonts are chosen by role and shown by name', () => {
    const { theme } = new Workbook()
    const [headings, body] = fontOptions(theme)
    expect([fontPatch(headings).scheme, fontPatch(body).scheme]).toEqual(['major', 'minor'])
    expect(fontPatch('Arial')).toMatchObject({ name: 'Arial' })
    expect(fontLabel({ scheme: 'major' }, theme, 'x')).toBe(theme.major)
  })
  it('theme heading text stays readable on the dark grid, everything else keeps its colour', () => {
    const wb = new Workbook(), dark = { ...LIGHT_THEME, text: '#ffffff' }, { dk1, dk2 } = wb.theme.colors
    expect(shownInk(dk2, {}, wb, LIGHT_THEME)).toBe(dk2)
    expect(isDark(shownInk(dk2, {}, wb, dark))).toBe(false)
    expect(shownInk(dk1, {}, wb, dark)).toBe('#ffffff')
    expect(shownInk('#C00000', {}, wb, dark)).toBe('#C00000')
    expect(shownInk(dk2, { fill: { color: '#FFFFFF' } }, wb, dark)).toBe(dk2)
    expect(shownInk(dk2, {}, wb, dark, '#FFFFFF')).toBe(dk2)
  })
})

describe('printing', () => {
  it('shows runs, gradients, patterns, diagonals and theme colours', () => {
    const wb = new Workbook(), s = wb.sheets[0], R = (a: string) => parseRange(a)!
    cmd.setCellRich(wb, s.id, 0, 0, 'x < y2', [{ at: 0 }, { at: 5, font: { vertAlign: 'superscript', bold: true, color: 'theme:accent2' } }])
    cmd.formatRange(wb, s.id, R('B1'), { fill: { gradient: gradientVariants('horizontal', '#FFFFFF', 'theme:accent1')[0] } })
    cmd.formatRange(wb, s.id, R('C1'), { fill: { pattern: 'darkGrid', color: '#123456', patternColor: '#ABCDEF' }, border: { diagonal: { style: 'thin', color: '#FF00FF' }, diagonalUp: true } })
    cmd.setCellInput(wb, s.id, 0, 3, 'end')
    const job = buildJob(wb, s.id, [], { what: 'active' })
    const html = renderPage(pagesInRange(job)[0], { wb, fileName: 'a', filePath: null, total: job.total }).replace(/%23/g, '#')
    const { accent1, accent2 } = wb.theme.colors
    for (const part of ['x &lt; y', accent1, accent2, '#123456', '#ABCDEF', '#FF00FF']) expect(html.toUpperCase()).toContain(part.toUpperCase())
    expect(html).not.toContain('theme:')
  })
})
