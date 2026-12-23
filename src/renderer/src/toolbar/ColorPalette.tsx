/**
 * The colour picker of the ribbon and the dialogs: Theme Colors with their tints, Standard Colors,
 * Recent Colors and More Colors. Theme colours are picked as references ("theme:accent1:0.4"), so
 * what they format follows the workbook's theme.
 */
import { useRef, useState } from 'react'
import { create } from 'zustand'
import { ChevronDown } from 'lucide-react'
import { resolveColor, themeRef, THEME_SLOTS } from '@core/model/theme'
import { colorLabel, STANDARD_COLORS, tintRow } from '@core/model/themes'
import { useDoc } from '../state/doc'
import { usePresence } from '../motion/presence'
import { FloatingLayer } from './FloatingLayer'

const KEY = 'cellar.recentColors'
const loadRecent = (): string[] => {
  try {
    const v: unknown = JSON.parse(localStorage.getItem(KEY) ?? '[]')
    return Array.isArray(v) ? v.filter((c): c is string => typeof c === 'string' && /^#[0-9A-F]{6}$/.test(c)).slice(0, 10) : []
  } catch { return [] }
}
/** Colours chosen under More Colors, newest first; kept for all workbooks. */
export const useRecentColors = create<{ colors: string[] }>(() => ({ colors: loadRecent() }))
export function addRecentColor(color: string): void {
  const colors = [color, ...useRecentColors.getState().colors.filter((c) => c !== color)].slice(0, 10)
  useRecentColors.setState({ colors })
  try { localStorage.setItem(KEY, JSON.stringify(colors)) } catch { /* storage unavailable */ }
}

/** "#abc", "abcdef" and "#ABCDEF" as "#AABBCC"; null for anything else. */
export function readHex(text: string): string | null {
  const t = text.trim().replace(/^#/, '').toUpperCase()
  if (/^[0-9A-F]{6}$/.test(t)) return '#' + t
  return /^[0-9A-F]{3}$/.test(t) ? '#' + [...t].map((c) => c + c).join('') : null
}

const TEN = THEME_SLOTS.slice(0, 10)

export function ColorPalette(props: { value?: string; onPick: (c: string | undefined) => void; noneLabel?: string; /** Offers "Automatic" next to "none". */ onAuto?: () => void }): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme.colors)
  const recent = useRecentColors((s) => s.colors)
  const [more, setMore] = useState(false)
  const now = resolveColor(props.value, theme)
  const [hex, setHex] = useState(now ?? '#4472C4')
  const valid = readHex(hex)
  const current = props.value && (props.value[0] === '#' ? props.value.toUpperCase() : props.value)
  const swatch = (color: string, label = colorLabel(color)) => (
    <button key={color} type="button" className={`cp-swatch ${current === color ? 'active' : ''}`} aria-pressed={current === color} style={{ background: resolveColor(color, theme) }} title={label} aria-label={label} onMouseDown={(e) => e.preventDefault()} onClick={() => props.onPick(color)} />
  )
  const pickMore = () => {
    if (!valid) return
    addRecentColor(valid)
    props.onPick(valid)
  }
  const onKey = (e: React.KeyboardEvent<HTMLDivElement>) => {
    const step = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: 10, ArrowUp: -10 }[e.key]
    const all = [...e.currentTarget.querySelectorAll<HTMLButtonElement>('.cp-swatch')]
    const at = all.indexOf(document.activeElement as HTMLButtonElement)
    if (!step || at < 0) return
    e.preventDefault()
    all[Math.max(0, Math.min(all.length - 1, at + step))].focus()
  }
  const columns = TEN.map((slot) => [themeRef(slot), ...tintRow(theme[slot]).map((t) => themeRef(slot, t))])
  return (
    <div className="color-palette" role="group" aria-label="Colors" onKeyDown={onKey}>
      {props.onAuto && <button type="button" className="cp-none" onMouseDown={(e) => e.preventDefault()} onClick={props.onAuto}>Automatic</button>}
      {props.noneLabel && (
        <button type="button" className={`cp-none ${props.value || props.onAuto ? '' : 'active'}`} onMouseDown={(e) => e.preventDefault()} onClick={() => props.onPick(undefined)}>{props.noneLabel}</button>
      )}
      <div className="cp-title">Theme Colors</div>
      <div className="cp-grid cp-theme">{[0, 1, 2, 3, 4, 5].map((row) => columns.map((c) => swatch(c[row])))}</div>
      <div className="cp-title">Standard Colors</div>
      <div className="cp-grid">{STANDARD_COLORS.map(([c]) => swatch(c))}</div>
      {recent.length > 0 && (
        <>
          <div className="cp-title">Recent Colors</div>
          <div className="cp-grid">{recent.map((c) => swatch(c, `Recent color ${c}`))}</div>
        </>
      )}
      <button type="button" className="cp-more" aria-expanded={more} onMouseDown={(e) => e.preventDefault()} onClick={() => setMore((m) => !m)}>More Colors…</button>
      {more && (
        <div className="cp-custom">
          <input type="color" aria-label="Pick a color" value={valid ?? '#000000'} onChange={(e) => setHex(e.target.value.toUpperCase())} />
          <input
            autoFocus aria-label="Hex color code" aria-invalid={!valid} spellCheck={false} maxLength={7} value={hex}
            onChange={(e) => setHex(e.target.value)} onFocus={(e) => e.currentTarget.select()}
            onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); pickMore() } }}
          />
          <button type="button" className="btn" disabled={!valid} onClick={pickMore}>OK</button>
        </div>
      )}
    </div>
  )
}

/** A colour field in a dialog: a button with the colour that opens the palette. */
export function ColorField(props: { label: string; value?: string; onChange: (c: string | undefined) => void; noneLabel?: string; disabled?: boolean }): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme.colors)
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const ref = useRef<HTMLButtonElement>(null)
  const text = props.value ? colorLabel(props.value) : props.noneLabel ?? 'Automatic'
  // Keys pressed in the palette belong to it, not to the dialog around it.
  const keys = (e: React.KeyboardEvent) => {
    if (!open) return
    if (e.key === 'Escape') { e.preventDefault(); setOpen(false); ref.current?.focus() }
    e.stopPropagation()
  }
  return (
    <span className="color-field" onKeyDown={keys}>
      <button ref={ref} type="button" className="btn cf-btn" aria-label={`${props.label}: ${text}`} aria-haspopup="dialog" aria-expanded={open} title={text} disabled={props.disabled} onClick={() => setOpen((o) => !o)}>
        <span className={`cf-chip ${props.value ? '' : 'none'}`} style={{ background: resolveColor(props.value, theme) }} />
        <span className="cf-name">{text}</span>
        <ChevronDown size={11} />
      </button>
      {presence.mounted && (
        <FloatingLayer anchor={ref} onClose={() => setOpen(false)} maxHeight={560} closing={presence.closing}>
          <ColorPalette value={props.value} noneLabel={props.noneLabel} onPick={(c) => { props.onChange(c); setOpen(false); ref.current?.focus() }} />
        </FloatingLayer>
      )}
    </span>
  )
}
