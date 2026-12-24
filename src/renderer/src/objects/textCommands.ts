/** The formatting commands of the Home tab act on the text of selected shapes, as they do on cells. */
import { useShallow } from 'zustand/react/shallow'
import { chartColor } from '@core/charts/colors'
import type { FontStyle } from '@core/model/types'
import { fontPatch } from '../toolbar/fonts'
import { useDoc } from '../state/doc'
import { changeShapes, formatParas, formatText, formatTextBox, hasText, selectedParts, textLook, textParas } from './objectEdit'
import { useObjects } from './state'
import { useTextEditing } from './TextEditor'

const STEPS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72]
const step = (cur: number, dir: 1 | -1) => (dir > 0 ? STEPS.find((s) => s > cur) ?? cur + 4 : [...STEPS].reverse().find((s) => s < cur) ?? Math.max(1, cur - 1))
/** Size of text that says none itself. */
const SIZE = 11

/** What the look of a font means for text of a shape. */
export function fontOfOption(option: string): { font: string | undefined } {
  const p = fontPatch(option), theme = useDoc.getState().workbook.theme
  return { font: p.name ?? (p.scheme === 'major' ? theme.major : undefined) }
}

export function wrapTextCommands(wrap: (id: string, handle: (arg: unknown) => boolean, active: () => boolean) => void): void {
  const on = () => !!useTextEditing.getState().now || selectedParts().some(hasText)
  const w = (id: string, fn: (arg: unknown) => boolean) => wrap(id, fn, on)
  w('format.bold', () => formatText('Bold', (l) => ({ bold: !l.bold })))
  w('format.italic', () => formatText('Italic', (l) => ({ italic: !l.italic })))
  w('format.underline', (arg) => { const to = (arg as 'single' | 'double' | undefined) ?? 'single'; return formatText('Underline', (l) => ({ underline: l.underline === to ? undefined : to })) })
  w('format.strike', () => formatText('Strikethrough', (l) => ({ strike: l.strike ? undefined : true })))
  w('format.fontName', (name) => formatText('Font', fontOfOption(String(name))))
  w('format.fontSize', (v) => { const n = Number(v); return n > 0 && n <= 409 ? formatText('Font size', { size: n }) : true })
  w('format.fontGrow', () => formatText('Font size', (l) => ({ size: step(l.size ?? SIZE, 1) })))
  w('format.fontShrink', () => formatText('Font size', (l) => ({ size: step(l.size ?? SIZE, -1) })))
  w('format.fontColor', (c) => formatText('Font color', { color: (c as string) || undefined }))
  w('format.align', (h) => formatParas('Align', { align: ['center', 'right', 'justify'].includes(String(h)) && textParas()?.para.align !== h ? (h as 'center') : undefined }))
  w('format.valign', (v) => formatTextBox('Align', { anchor: v === 'middle' || v === 'bottom' ? v : undefined }))
  w('format.wrap', () => formatTextBox('Wrap text', { wrap: textParas()?.text.wrap === false ? undefined : false }))
  w('format.fillColor', (c) => { changeShapes('Fill color', (s) => (s.kind === 'shape' || s.kind === 'control' ? { fill: c ? { color: String(c) } : undefined } : null)); return true })
}

/** For the Home tab: how the selected text of shapes looks, null when cells are meant. */
export function useShapeFormat(): { font: FontStyle; horizontal?: 'left' | 'center' | 'right' | 'justify'; vertical: 'top' | 'middle' | 'bottom'; wrap: boolean } | null {
  useObjects((s) => s.ids)
  useTextEditing((s) => s.now)
  const theme = useDoc(useShallow((s) => ({ version: s.version, colors: s.workbook.theme.colors, minor: s.workbook.theme.minor }))), look = textLook(), at = textParas()
  if (!look || !at) return null
  return {
    font: { name: look.font ?? theme.minor, size: look.size ?? SIZE, bold: look.bold, italic: look.italic, underline: look.underline, strike: look.strike, color: look.color && chartColor(look.color, theme.colors) },
    horizontal: at.para.align ?? 'left', vertical: at.text.anchor ?? 'top', wrap: at.text.wrap !== false
  }
}
