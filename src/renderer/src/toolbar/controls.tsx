/**
 * Ribbon building blocks: buttons, split buttons, dropdowns, colour pickers, comboboxes.
 */
import { useCommandEnabled } from './commandState'
import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { ChevronDown } from 'lucide-react'
import { getCommand, run } from '../commands/registry'
import { openMenu } from '../menus/menus'
import { shortcutLabel, type MenuItem } from '../state/ui'
import { focusGrid } from '../grid/controller'
import { motionState, usePresence } from '../motion/presence'

type Icon = React.ComponentType<{ size?: number; strokeWidth?: number; color?: string }>

/**
 * Popover rendered into document.body with fixed positioning, anchored below `anchor`.
 * The ribbon body scrolls horizontally (overflow hidden), so in-place absolute popovers get clipped.
 * Flips above the anchor when there is no room below, clamps to the window, and closes on outside
 * mousedown, Escape, window resize, or when any ancestor scrolls (the anchor would move away).
 *
 * Motion: pass `closing` (from usePresence) to have the layer itself pop in/out; it then exposes
 * `data-placement="top"` when flipped so it rises from the anchor. While closing it stops
 * listening for dismissal, keeps its position, and is inert. Omit `closing` to animate a child instead.
 */
export function FloatingLayer(props: { anchor: React.RefObject<HTMLElement | null>; onClose: () => void; className?: string; matchWidth?: boolean; maxHeight?: number; closing?: boolean; /** Called once positioned and visible (hidden layers cannot take focus). */ onPlaced?: () => void; children: React.ReactNode }): React.JSX.Element {
  const layer = useRef<HTMLDivElement>(null)
  const [pos, setPos] = useState<{ left: number; top: number; minWidth?: number; maxHeight: number; flip: boolean } | null>(null)
  const closing = !!props.closing
  const close = useRef(props.onClose)
  close.current = props.onClose
  useLayoutEffect(() => {
    const a = props.anchor.current?.getBoundingClientRect()
    const el = layer.current
    if (!a || !el) return
    const gap = 2, margin = 4
    const wanted = props.maxHeight ?? 420
    const below = window.innerHeight - a.bottom - gap - margin
    const above = a.top - gap - margin
    const h = Math.min(el.scrollHeight, wanted)
    const flip = h > below && above > below
    const maxHeight = Math.max(80, Math.min(wanted, flip ? above : below))
    const width = Math.max(el.offsetWidth, props.matchWidth ? a.width : 0)
    const left = Math.max(margin, Math.min(a.left, window.innerWidth - width - margin))
    const top = flip ? Math.max(margin, a.top - gap - Math.min(h, maxHeight)) : a.bottom + gap
    setPos({ left, top, minWidth: props.matchWidth ? a.width : undefined, maxHeight, flip })
  }, [props.anchor, props.matchWidth, props.maxHeight])
  const placed = useRef(props.onPlaced)
  placed.current = props.onPlaced
  const isPlaced = pos !== null
  useLayoutEffect(() => { if (isPlaced && !closing) placed.current?.() }, [isPlaced])
  useEffect(() => {
    if (closing) return
    const down = (e: MouseEvent) => {
      const t = e.target as Node
      if (layer.current?.contains(t) || props.anchor.current?.contains(t)) return
      close.current()
    }
    const scroll = (e: Event) => { if (!layer.current?.contains(e.target as Node)) close.current() }
    const dismiss = () => close.current()
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') close.current() }
    window.addEventListener('mousedown', down, true)
    window.addEventListener('scroll', scroll, true)
    window.addEventListener('resize', dismiss)
    window.addEventListener('keydown', key, true)
    return () => {
      window.removeEventListener('mousedown', down, true)
      window.removeEventListener('scroll', scroll, true)
      window.removeEventListener('resize', dismiss)
      window.removeEventListener('keydown', key, true)
    }
  }, [props.anchor, closing])
  return createPortal(
    <div
      ref={layer}
      className={`floating-layer ${props.className ?? ''}`}
      data-placement={pos?.flip ? 'top' : undefined}
      data-motion={props.closing !== undefined && pos ? 'pop' : undefined}
      data-state={props.closing !== undefined ? motionState(closing) : undefined}
      inert={closing}
      style={pos ? { left: pos.left, top: pos.top, minWidth: pos.minWidth, maxHeight: pos.maxHeight } : { left: -9999, top: -9999, visibility: 'hidden' }}
    >
      {props.children}
    </div>,
    document.body
  )
}

function tip(label: string, command?: string): string {
  const sc = command ? getCommand(command)?.shortcut : undefined
  return sc ? `${label} (${shortcutLabel(sc)})` : label
}

export function RButton(props: {
  icon?: Icon
  label: string
  command?: string
  arg?: unknown
  onClick?: () => void
  active?: boolean
  large?: boolean
  showLabel?: boolean
  disabled?: boolean
  title?: string
  children?: React.ReactNode
}): React.JSX.Element {
  const { icon: I, label, command, arg, onClick, active, large, showLabel, title } = props
  const enabled = useCommandEnabled(command)
  const disabled = props.disabled ?? !enabled
  return (
    <button
      className={`rb-btn ${large ? 'rb-large' : ''} ${active ? 'active' : ''}`}
      aria-label={label}
      aria-pressed={active}
      title={title ?? tip(label, command)}
      disabled={disabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={() => {
        if (onClick) onClick()
        else if (command) run(command, arg)
        focusGrid()
      }}
    >
      {I && <I size={large ? 22 : 16} strokeWidth={1.75} />}
      {props.children}
      {(showLabel || large) && <span className="rb-label">{label}</span>}
    </button>
  )
}

/** Button with a dropdown arrow opening a menu. */
export function RDropdown(props: { icon?: Icon; label: string; items: () => MenuItem[]; large?: boolean; showLabel?: boolean; title?: string; children?: React.ReactNode }): React.JSX.Element {
  const ref = useRef<HTMLButtonElement>(null)
  return (
    <button
      ref={ref}
      className={`rb-btn rb-dropdown ${props.large ? 'rb-large' : ''}`}
      aria-label={props.label}
      aria-haspopup="menu"
      title={props.title ?? props.label}
      onMouseDown={(e) => e.preventDefault()}
      onClick={() => {
        const r = ref.current!.getBoundingClientRect()
        openMenu(r.left, r.bottom + 2, props.items(), ref.current!)
      }}
    >
      {props.icon && <props.icon size={props.large ? 22 : 16} strokeWidth={1.75} />}
      {props.children}
      {(props.showLabel || props.large) && <span className="rb-label">{props.label}</span>}
      <ChevronDown size={10} className="rb-caret" />
    </button>
  )
}

/** Split button: main part runs the default action, arrow opens a menu. */
export function RSplit(props: { icon: Icon; label: string; command?: string; arg?: unknown; onClick?: () => void; items: () => MenuItem[]; large?: boolean; showLabel?: boolean; indicator?: string; active?: boolean }): React.JSX.Element {
  const ref = useRef<HTMLDivElement>(null)
  const I = props.icon
  const enabled = useCommandEnabled(props.command)
  return (
    <div className={`rb-split ${props.large ? 'rb-large' : ''} ${props.active ? 'active' : ''}`} ref={ref}>
      <button
        className="rb-split-main"
        disabled={!enabled}
        aria-label={props.label}
        title={tip(props.label, props.command)}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (props.onClick) props.onClick()
          else if (props.command) run(props.command, props.arg)
          focusGrid()
        }}
      >
        <span className="rb-icon-wrap">
          <I size={props.large ? 22 : 16} strokeWidth={1.75} />
          {props.indicator !== undefined && <span className="rb-color-bar" style={{ background: props.indicator || 'transparent' }} />}
        </span>
        {(props.showLabel || props.large) && <span className="rb-label">{props.label}</span>}
      </button>
      <button
        className="rb-split-arrow"
        aria-label={`${props.label} options`}
        aria-haspopup="menu"
        onMouseDown={(e) => e.preventDefault()}
        onClick={(e) => {
          const r = ref.current!.getBoundingClientRect()
          openMenu(r.left, r.bottom + 2, props.items(), e.currentTarget)
        }}
      >
        <ChevronDown size={10} />
      </button>
    </div>
  )
}

export function RGroup(props: { label: string; children: React.ReactNode; className?: string }): React.JSX.Element {
  return (
    <div className={`rb-group ${props.className ?? ''}`} role="group" aria-label={props.label}>
      <div className="rb-group-body">{props.children}</div>
      <div className="rb-group-label">{props.label}</div>
    </div>
  )
}

export function RStack(props: { children: React.ReactNode }): React.JSX.Element {
  return <div className="rb-stack">{props.children}</div>
}

export function RRow(props: { children: React.ReactNode }): React.JSX.Element {
  return <div className="rb-row">{props.children}</div>
}

/** Editable combobox (font name / size). */
export function RCombo(props: { value: string; options: string[]; width: number; label: string; onCommit: (v: string) => void; fontPreview?: boolean }): React.JSX.Element {
  const [text, setText] = useState(props.value)
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const [focused, setFocused] = useState(false)
  const ref = useRef<HTMLDivElement>(null)
  const list = useRef<HTMLUListElement>(null)
  useEffect(() => {
    if (!focused) setText(props.value)
  }, [props.value, focused])
  // Bring the current value into view when the list opens.
  useEffect(() => {
    if (open) list.current?.querySelector<HTMLElement>('li.active')?.scrollIntoView({ block: 'nearest' })
  }, [open])
  const commit = (v: string) => {
    setOpen(false)
    if (v.trim()) props.onCommit(v.trim())
    focusGrid()
  }
  return (
    <div className="rb-combo" style={{ width: props.width }} ref={ref}>
      <input
        aria-label={props.label}
        title={props.label}
        value={focused ? text : props.value}
        onFocus={(e) => {
          setFocused(true)
          setText(props.value)
          e.currentTarget.select()
        }}
        onBlur={() => setFocused(false)}
        onChange={(e) => setText(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault()
            commit(text)
            e.currentTarget.blur()
          } else if (e.key === 'Escape') {
            e.currentTarget.blur()
            focusGrid()
          }
        }}
      />
      <button className="rb-combo-arrow" tabIndex={-1} aria-label={`${props.label} list`} onMouseDown={(e) => e.preventDefault()} onClick={() => setOpen((o) => !o)}>
        <ChevronDown size={10} />
      </button>
      {presence.mounted && (
        <FloatingLayer anchor={ref} onClose={() => setOpen(false)} matchWidth maxHeight={320} closing={presence.closing}>
        <ul className="rb-combo-list" role="listbox" ref={list}>
          {props.options.map((o) => (
            <li key={o} role="option" aria-selected={o === props.value} className={o === props.value ? 'active' : ''} style={props.fontPreview ? { fontFamily: `"${o}"` } : undefined} onMouseDown={(e) => { e.preventDefault(); commit(o) }}>
              {o}
            </li>
          ))}
        </ul>
        </FloatingLayer>
      )}
    </div>
  )
}

// ---------------------------------------------------------------------------
// colours
// ---------------------------------------------------------------------------

export const THEME_COLORS = ['#FFFFFF', '#000000', '#E7E6E6', '#44546A', '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47']
export const STANDARD_COLORS = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0']

export function tint(hex: string, t: number): string {
  const n = parseInt(hex.slice(1), 16)
  const ch = (v: number) => Math.round(t >= 0 ? v + (255 - v) * t : v * (1 + t))
  const r = ch((n >> 16) & 255), g = ch((n >> 8) & 255), b = ch(n & 255)
  return '#' + [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase()
}

const TINTS = [0, 0.8, 0.6, 0.4, -0.25, -0.5]

export function ColorPalette(props: { onPick: (c: string | undefined) => void; noneLabel: string }): React.JSX.Element {
  const picker = useRef<HTMLInputElement>(null)
  return (
    <div className="color-palette" role="dialog" aria-label="Colors">
      <button className="cp-none" onClick={() => props.onPick(undefined)}>
        {props.noneLabel}
      </button>
      <div className="cp-title">Theme Colors</div>
      <div className="cp-grid">
        {TINTS.map((t, row) =>
          THEME_COLORS.map((c) => {
            const color = row === 0 ? c : tint(c, t)
            return <button key={`${row}-${c}`} className="cp-swatch" style={{ background: color }} title={color} aria-label={color} onClick={() => props.onPick(color)} />
          })
        )}
      </div>
      <div className="cp-title">Standard Colors</div>
      <div className="cp-grid">
        {STANDARD_COLORS.map((c) => (
          <button key={c} className="cp-swatch" style={{ background: c }} title={c} aria-label={c} onClick={() => props.onPick(c)} />
        ))}
      </div>
      <button className="cp-more" onClick={() => picker.current?.click()}>
        More Colors…
      </button>
      <input ref={picker} type="color" className="cp-native" onChange={(e) => props.onPick(e.target.value.toUpperCase())} />
    </div>
  )
}

/** Split colour button: click applies the last colour; arrow shows the palette. */
export function RColor(props: { icon: Icon; label: string; command: string; initial: string; noneLabel: string }): React.JSX.Element {
  const [color, setColor] = useState<string | undefined>(props.initial)
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const ref = useRef<HTMLDivElement>(null)
  const I = props.icon
  return (
    <div className="rb-split rb-color" ref={ref}>
      <button className="rb-split-main" aria-label={props.label} title={props.label} onMouseDown={(e) => e.preventDefault()} onClick={() => { run(props.command, color); focusGrid() }}>
        <span className="rb-icon-wrap">
          <I size={16} strokeWidth={1.75} />
          <span className="rb-color-bar" style={{ background: color ?? 'transparent', border: color ? 'none' : '1px solid #bbb' }} />
        </span>
      </button>
      <button className="rb-split-arrow" aria-label={`${props.label} palette`} onMouseDown={(e) => e.preventDefault()} onClick={() => setOpen((o) => !o)}>
        <ChevronDown size={10} />
      </button>
      {presence.mounted && (
        <FloatingLayer anchor={ref} onClose={() => setOpen(false)} maxHeight={560} closing={presence.closing}>
          <ColorPalette
            noneLabel={props.noneLabel}
            onPick={(c) => {
              setColor(c)
              setOpen(false)
              run(props.command, c)
              focusGrid()
            }}
          />
        </FloatingLayer>
      )}
    </div>
  )
}
