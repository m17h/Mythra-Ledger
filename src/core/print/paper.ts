/**
 * Paper sizes and margin presets for Page Setup / printing. Sizes are in inches; Excel stores the
 * paper as an OOXML `paperSize` code (1 = Letter, 9 = A4, …). Cellar keeps that code as a string in
 * PrintSettings.paperSize but also accepts the older lower-case names ("a4", "letter").
 */
import type { PrintSettings } from '../model/types'

export interface Paper { code: number; name: string; width: number; height: number; detail: string }

const mm = (n: number) => n / 25.4
export const PAPERS: Paper[] = [
  { code: 1, name: 'Letter', width: 8.5, height: 11, detail: '8.5" × 11"' },
  { code: 5, name: 'Legal', width: 8.5, height: 14, detail: '8.5" × 14"' },
  { code: 7, name: 'Executive', width: 7.25, height: 10.5, detail: '7.25" × 10.5"' },
  { code: 3, name: 'Tabloid', width: 11, height: 17, detail: '11" × 17"' },
  { code: 8, name: 'A3', width: mm(297), height: mm(420), detail: '29.7 cm × 42 cm' },
  { code: 9, name: 'A4', width: mm(210), height: mm(297), detail: '21 cm × 29.7 cm' },
  { code: 11, name: 'A5', width: mm(148), height: mm(210), detail: '14.8 cm × 21 cm' },
  { code: 12, name: 'B4 (JIS)', width: mm(257), height: mm(364), detail: '25.7 cm × 36.4 cm' },
  { code: 13, name: 'B5 (JIS)', width: mm(182), height: mm(257), detail: '18.2 cm × 25.7 cm' },
  { code: 20, name: 'Envelope #10', width: 4.125, height: 9.5, detail: '4.13" × 9.5"' },
  { code: 27, name: 'Envelope DL', width: mm(110), height: mm(220), detail: '11 cm × 22 cm' }
]
const BY_NAME: Record<string, number> = { letter: 1, tabloid: 3, legal: 5, executive: 7, a3: 8, a4: 9, a5: 11, b4: 12, b5: 13 }

/** Default paper for a new sheet: A4 outside the US/Canada locales, like Excel. */
export function defaultPaperCode(locale = typeof navigator !== 'undefined' ? navigator.language : 'en-US'): number {
  return /^(en-US|en-CA|es-MX|fr-CA|en-PH)$/i.test(locale) || /-(US|CA|MX|PH)$/i.test(locale) ? 1 : 9
}

export function paperCode(paperSize: string | undefined, fallback = defaultPaperCode()): number {
  if (!paperSize) return fallback
  const n = Number(paperSize)
  if (Number.isFinite(n) && n > 0) return n
  return BY_NAME[paperSize.trim().toLowerCase()] ?? fallback
}

export function paperOf(print: PrintSettings | undefined, fallback?: number): Paper {
  const code = paperCode(print?.paperSize, fallback)
  return PAPERS.find(p => p.code === code) ?? PAPERS.find(p => p.code === (fallback ?? defaultPaperCode()))!
}

export interface Margins { top: number; bottom: number; left: number; right: number; header: number; footer: number }
export const MARGIN_PRESETS: { id: 'normal' | 'wide' | 'narrow'; label: string; margins: Margins }[] = [
  { id: 'normal', label: 'Normal', margins: { top: 0.75, bottom: 0.75, left: 0.7, right: 0.7, header: 0.3, footer: 0.3 } },
  { id: 'wide', label: 'Wide', margins: { top: 1, bottom: 1, left: 1, right: 1, header: 0.5, footer: 0.5 } },
  { id: 'narrow', label: 'Narrow', margins: { top: 0.75, bottom: 0.75, left: 0.25, right: 0.25, header: 0.3, footer: 0.3 } }
]
export const DEFAULT_MARGINS: Margins = MARGIN_PRESETS[0].margins

export function marginsOf(print: PrintSettings | undefined): Margins {
  const m = print?.margins
  if (!m) return { ...DEFAULT_MARGINS }
  const pick = (k: keyof Margins) => Number.isFinite(m[k]) && m[k] >= 0 ? m[k] : DEFAULT_MARGINS[k]
  return { top: pick('top'), bottom: pick('bottom'), left: pick('left'), right: pick('right'), header: pick('header'), footer: pick('footer') }
}

export function marginPresetOf(print: PrintSettings | undefined): 'normal' | 'wide' | 'narrow' | 'custom' {
  const m = marginsOf(print)
  const hit = MARGIN_PRESETS.find(p => (Object.keys(p.margins) as (keyof Margins)[]).every(k => Math.abs(p.margins[k] - m[k]) < 1e-6))
  return hit?.id ?? 'custom'
}

/** Oriented page size in inches. */
export function pageSizeInches(print: PrintSettings | undefined, fallback?: number): { width: number; height: number } {
  const p = paperOf(print, fallback)
  return print?.orientation === 'landscape' ? { width: p.height, height: p.width } : { width: p.width, height: p.height }
}
