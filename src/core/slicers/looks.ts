/** The styles of slicers and timelines: the built-in light, dark and other ones, and those of the file. Pure TS. */
import { chartColor } from '../charts/colors'
import type { ThemeColors } from '../model/theme'
import type { SlicerLook, SlicerPart, SlicerStyle } from './types'

export type SlicerLooks = Partial<Record<SlicerPart, SlicerLook>>
export const DEFAULT_SLICER_STYLE = 'SlicerStyleLight1'
export const DEFAULT_TIMELINE_STYLE = 'TimeSlicerStyleLight1'

const range = (n: number) => Array.from({ length: n }, (_, i) => i + 1)
export const SLICER_STYLES: { group: string; names: string[] }[] = [
  { group: 'Light', names: range(6).map((i) => `SlicerStyleLight${i}`) },
  { group: 'Other', names: range(2).map((i) => `SlicerStyleOther${i}`) },
  { group: 'Dark', names: range(6).map((i) => `SlicerStyleDark${i}`) }
]
export const TIMELINE_STYLES: { group: string; names: string[] }[] = [
  { group: 'Light', names: range(6).map((i) => `TimeSlicerStyleLight${i}`) },
  { group: 'Dark', names: range(6).map((i) => `TimeSlicerStyleDark${i}`) }
]
export const styleLabel = (name: string): string => name.replace(/^(Time)?SlicerStyle/, '').replace(/(\D)(\d+)$/, '$1 $2')

const tint = (c: string, t: number) => `${c} lumMod:${Math.round((1 - t) * 100000)} lumOff:${Math.round(t * 100000)}`
/** 'paper' and 'ink' are those of the sheet; the rest are colours of the theme. */
const PAPER = 'paper', INK = 'ink', DIM = '#828282', DIMMER = '#959595'

function builtIn(name: string): SlicerLooks | null {
  const m = /^(Time)?SlicerStyle(Light|Dark|Other)([1-6])$/i.exec(name)
  if (!m || (/other/i.test(m[2]) && (m[1] || Number(m[3]) > 2))) return null
  const a = `accent${m[3]}`, dark = /dark/i.test(m[2]), other = /other/i.test(m[2])
  if (m[1]) return {
    whole: { fill: PAPER, border: dark ? a : tint(a, 0.4), color: INK },
    header: dark ? { fill: a, color: '#FFFFFF', bold: true } : { color: INK, bold: true },
    selection: { color: dark ? a : tint(a, 0) }, level: { color: DIM }, period1: { color: DIM }, period2: { color: DIM },
    blockOn: { fill: a }, blockOff: { fill: dark ? tint(a, 0.8) : '#D9D9D9' }, blockSpace: { fill: dark ? tint(a, 0.4) : tint(a, 0.4) }
  }
  if (other) {
    const strong = m[3] === '1'
    return {
      whole: { fill: PAPER, border: strong ? '#7F7F7F' : '#BFBFBF', color: INK },
      header: strong ? { color: INK, bold: true } : { fill: '#D9D9D9', color: '#000000', bold: true },
      onData: { fill: strong ? '#BFBFBF' : '#D9D9D9', border: '#999999', color: '#000000' }, offData: { border: '#CCCCCC', color: INK },
      onNone: { fill: '#E6E6E6', border: '#CCCCCC', color: DIM }, offNone: { border: '#E0E0E0', color: DIMMER }
    }
  }
  return dark ? {
    whole: { fill: PAPER, border: a, color: INK }, header: { fill: a, color: '#FFFFFF', bold: true },
    onData: { fill: a, border: a, color: '#FFFFFF' }, offData: { fill: tint(a, 0.8), border: tint(a, 0.8), color: '#000000' },
    onNone: { fill: tint(a, 0.4), border: tint(a, 0.4), color: '#FFFFFF' }, offNone: { fill: '#F2F2F2', border: '#E0E0E0', color: DIMMER }
  } : {
    whole: { fill: PAPER, border: tint(a, 0.4), color: INK }, header: { color: INK, bold: true },
    onData: { fill: tint(a, 0.6), border: tint(a, 0.4), color: '#000000' }, offData: { border: '#CCCCCC', color: INK },
    onNone: { fill: tint(a, 0.8), border: tint(a, 0.6), color: DIM }, offNone: { border: '#E0E0E0', color: DIMMER }
  }
}

/** The looks of a style, in colours of the model. */
export function slicerLooks(kind: 'slicer' | 'timeline', name: string | undefined, custom?: readonly SlicerStyle[]): SlicerLooks {
  const base = builtIn(kind === 'timeline' ? DEFAULT_TIMELINE_STYLE : DEFAULT_SLICER_STYLE)!
  if (!name) return base
  const own = custom?.find((s) => s.kind === kind && s.name.toLowerCase() === name.toLowerCase())
  // What a custom style leaves out has no colour of its own.
  if (own) return kind === 'slicer' ? { whole: { fill: PAPER, color: INK }, ...own.parts } : { whole: { fill: PAPER, color: INK }, selection: { color: DIM }, level: { color: DIM }, period1: { color: DIM }, period2: { color: DIM }, blockOn: { fill: 'accent1' }, blockOff: { fill: '#D9D9D9' }, ...own.parts }
  return builtIn(name) ?? base
}

/** A colour to paint. On the sheet, paper and ink are those of the sheet, which can be dark. */
export function lookColor(c: string | undefined, theme: ThemeColors, onSheet?: boolean): string | undefined {
  if (!c) return undefined
  if (c === PAPER) return onSheet ? `var(--shape-paper,${theme.lt1})` : theme.lt1
  if (c === INK) return onSheet ? `var(--shape-ink,${theme.dk1})` : theme.dk1
  return chartColor(c, theme)
}
