/** Small controls of the Format pane. Each hands over a finished value: one change, one undo step. */
import { boxNumber } from '@core/commands/boxText'
import { useEffect, useId, useRef, useState } from 'react'
import { ChevronDown, ChevronRight } from 'lucide-react'
import { chartColor, chartForm, chartTheme } from '@core/charts/colors'
import type { ChartColor } from '@core/charts/types'
import { useDoc } from '../state/doc'
import { usePresence } from '../motion/presence'
import { ColorPalette } from '../toolbar/ColorPalette'
import { FloatingLayer } from '../toolbar/controls'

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
export function Row({ label, long, children }: { label: string; /** The box takes a line of its own. */ long?: boolean; children: (id: string) => React.ReactNode }): React.JSX.Element {
  const id = useId()
  return <div className={long ? 'cf-row long' : 'cf-row'}><label htmlFor={id}>{label}</label>{children(id)}</div>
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
    <TextField label={p.label} disabled={p.disabled} value={p.value === undefined ? '' : boxNumber(p.value)} placeholder={p.auto} onCommit={(t) => {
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
  return <Row label={p.label} long={p.options.some(([, l]) => l.length > 18)}>{(id) => <select id={id} value={p.value} disabled={p.disabled} onChange={(e) => p.onPick(e.target.value as T)}>{p.options.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select>}</Row>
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

/** Colours for charts: the palette of the ribbon, with "Automatic" and "no fill" kept apart (undefined and null). */
export function ChartPalette({ onPick, auto, none, noneLabel = 'No Fill' }: { onPick: (c: ChartColor | null | undefined) => void; auto?: boolean; none?: boolean; noneLabel?: string }): React.JSX.Element {
  return <ColorPalette noneLabel={none ? noneLabel : undefined} onAuto={auto ? () => onPick(undefined) : undefined} onPick={(c) => onPick(c === undefined ? null : chartForm(c))} />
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
