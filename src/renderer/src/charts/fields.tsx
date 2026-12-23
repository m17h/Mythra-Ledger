/** Small controls of the Format pane. Each hands over a finished value: one change, one undo step. */
import { useEffect, useId, useRef, useState } from 'react'
import { ChevronDown, ChevronRight } from 'lucide-react'
import { chartColor, chartTheme } from '@core/charts/colors'
import type { ChartColor } from '@core/charts/types'
import { useDoc } from '../state/doc'
import { usePresence } from '../motion/presence'
import { FloatingLayer, STANDARD_COLORS } from '../toolbar/controls'

const closed = new Set<string>()
export function Section({ title, children }: { title: string; children: React.ReactNode }): React.JSX.Element {
  const [open, setOpen] = useState(!closed.has(title))
  return (
    <section className="cf-section">
      <button className="cf-head" aria-expanded={open} onClick={() => { if (open) closed.add(title); else closed.delete(title); setOpen(!open) }}>{open ? <ChevronDown size={13} /> : <ChevronRight size={13} />} {title}</button>
      {open && <div className="cf-body">{children}</div>}
    </section>
  )
}
export function Row({ label, children }: { label: string; children: (id: string) => React.ReactNode }): React.JSX.Element {
  const id = useId()
  return <div className="cf-row"><label htmlFor={id}>{label}</label>{children(id)}</div>
}

/** Text or number that is taken over with Enter or on leaving the field; Escape puts the old one back. */
export function TextField(p: { label: string; value: string; onCommit: (v: string) => string | void; placeholder?: string; disabled?: boolean; mono?: boolean; wide?: boolean }): React.JSX.Element {
  const [text, setText] = useState(p.value), [error, setError] = useState<string | null>(null), live = useRef(p.value)
  useEffect(() => { setText(p.value); live.current = p.value; setError(null) }, [p.value])
  const commit = () => {
    if (text === live.current) { setError(null); return }
    const bad = p.onCommit(text)
    if (bad) setError(bad)
    else { live.current = text; setError(null) }
  }
  return (
    <Row label={p.label}>{(id) => (
      <span className="cf-field">
        <input id={id} className={`${p.mono ? 'mono' : ''} ${p.wide ? 'wide' : ''}`} value={text} placeholder={p.placeholder} disabled={p.disabled} spellCheck={false} aria-invalid={!!error} onChange={(e) => setText(e.target.value)} onBlur={commit}
          onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); commit() } else if (e.key === 'Escape' && text !== live.current) { e.stopPropagation(); setText(live.current); setError(null) } }} />
        {error && <span className="cf-error" role="alert">{error}</span>}
      </span>
    )}</Row>
  )
}
export function NumberField(p: { label: string; value: number | undefined; onCommit: (v: number | undefined) => void; min?: number; max?: number; auto?: string; disabled?: boolean; unit?: string }): React.JSX.Element {
  return (
    <TextField label={p.label} disabled={p.disabled} value={p.value === undefined ? '' : String(p.value)} placeholder={p.auto} onCommit={(t) => {
      const s = t.trim().replace(p.unit ?? '\0', '').replace(',', '.').trim()
      if (!s) { if (p.auto === undefined) return 'Type a number.'; p.onCommit(undefined); return }
      const n = Number(s)
      if (!Number.isFinite(n)) return 'Type a number.'
      if ((p.min !== undefined && n < p.min) || (p.max !== undefined && n > p.max)) return p.max === undefined ? `At least ${p.min}.` : p.min === undefined ? `At most ${p.max}.` : `From ${p.min} to ${p.max}.`
      p.onCommit(n)
    }} />
  )
}
export function Choice<T extends string>(p: { label: string; value: T; options: readonly (readonly [T, string])[]; onPick: (v: T) => void; disabled?: boolean }): React.JSX.Element {
  return <Row label={p.label}>{(id) => <select id={id} value={p.value} disabled={p.disabled} onChange={(e) => p.onPick(e.target.value as T)}>{p.options.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select>}</Row>
}
export function Check(p: { label: string; checked: boolean; onChange: (v: boolean) => void; disabled?: boolean }): React.JSX.Element {
  return <label className="cf-check"><input type="checkbox" checked={p.checked} disabled={p.disabled} onChange={(e) => p.onChange(e.target.checked)} /> {p.label}</label>
}
/** A slider that counts as one change however far it is dragged. */
export function Slider(p: { label: string; value: number; min: number; max: number; unit?: string; onCommit: (v: number) => void }): React.JSX.Element {
  const [v, setV] = useState(p.value)
  useEffect(() => setV(p.value), [p.value])
  const done = () => { if (v !== p.value) p.onCommit(v) }
  return <Row label={p.label}>{(id) => <span className="cf-slider"><input id={id} type="range" min={p.min} max={p.max} value={v} onChange={(e) => setV(Number(e.target.value))} onPointerUp={done} onKeyUp={done} onBlur={done} /><output>{v}{p.unit ?? '%'}</output></span>}</Row>
}

const COLUMNS: [ChartColor, string][] = [['bg1', 'White, Background 1'], ['tx1', 'Black, Text 1'], ['bg2', 'Background 2'], ['tx2', 'Text 2'], ['accent1', 'Accent 1'], ['accent2', 'Accent 2'], ['accent3', 'Accent 3'], ['accent4', 'Accent 4'], ['accent5', 'Accent 5'], ['accent6', 'Accent 6']]
const LIGHTER = ['', ' lumMod:20000 lumOff:80000', ' lumMod:40000 lumOff:60000', ' lumMod:60000 lumOff:40000', ' lumMod:75000', ' lumMod:50000']
const SHADES: Record<string, string[]> = {
  bg1: ['', ' lumMod:95000', ' lumMod:85000', ' lumMod:75000', ' lumMod:65000', ' lumMod:50000'], tx1: ['', ' lumMod:50000 lumOff:50000', ' lumMod:65000 lumOff:35000', ' lumMod:75000 lumOff:25000', ' lumMod:85000 lumOff:15000', ' lumMod:95000 lumOff:5000'],
  bg2: ['', ' lumMod:90000', ' lumMod:75000', ' lumMod:50000', ' lumMod:25000', ' lumMod:10000']
}
/** Colours for charts: theme colours are stored as such, so they follow the workbook's theme. */
export function ChartPalette({ onPick, auto, none, noneLabel = 'No Fill' }: { onPick: (c: ChartColor | null | undefined) => void; auto?: boolean; none?: boolean; noneLabel?: string }): React.JSX.Element {
  const theme = chartTheme(useDoc((s) => s.workbook)), picker = useRef<HTMLInputElement>(null)
  return (
    <div className="color-palette" role="dialog" aria-label="Colors">
      {auto && <button className="cp-none" onClick={() => onPick(undefined)}>Automatic</button>}
      {none && <button className="cp-none" onClick={() => onPick(null)}>{noneLabel}</button>}
      <div className="cp-title">Theme Colors</div>
      <div className="cp-grid">
        {[0, 1, 2, 3, 4, 5].map((row) => COLUMNS.map(([base, label]) => { const c = base + (SHADES[base] ?? LIGHTER)[row], hex = chartColor(c, theme); return <button key={c} className="cp-swatch" style={{ background: hex }} title={row ? `${label}, ${hex}` : label} aria-label={row ? `${label}, ${hex}` : label} onClick={() => onPick(c)} /> }))}
      </div>
      <div className="cp-title">Standard Colors</div>
      <div className="cp-grid">{STANDARD_COLORS.map((c) => <button key={c} className="cp-swatch" style={{ background: c }} title={c} aria-label={c} onClick={() => onPick(c)} />)}</div>
      <button className="cp-more" onClick={() => picker.current?.click()}>More Colors…</button>
      <input ref={picker} type="color" className="cp-native" aria-label="Custom color" onChange={(e) => onPick(e.target.value.toUpperCase())} />
    </div>
  )
}
export function ColorField({ label, value, onPick, auto = true }: { label: string; value: ChartColor | undefined; onPick: (c: ChartColor | undefined) => void; auto?: boolean }): React.JSX.Element {
  const [open, setOpen] = useState(false), shown = usePresence(open), ref = useRef<HTMLButtonElement>(null), theme = chartTheme(useDoc((s) => s.workbook))
  return (
    <Row label={label}>{(id) => (
      <>
        <button id={id} ref={ref} className="cf-color" aria-haspopup="dialog" aria-expanded={open} onClick={() => setOpen(!open)}><span className={value ? '' : 'auto'} style={value ? { background: chartColor(value, theme) } : undefined} />{value ? (value.startsWith('#') ? value : 'Theme') : 'Automatic'}<ChevronDown size={11} /></button>
        {shown.mounted && <FloatingLayer anchor={ref} onClose={() => setOpen(false)} maxHeight={560} closing={shown.closing}><ChartPalette auto={auto} onPick={(c) => { setOpen(false); onPick(c ?? undefined) }} /></FloatingLayer>}
      </>
    )}</Row>
  )
}
