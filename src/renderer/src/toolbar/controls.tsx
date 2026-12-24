/**
 * Ribbon building blocks: buttons, split buttons, dropdowns, colour pickers, comboboxes.
 */
import { useCommandEnabled } from './commandState'
import { useEffect, useRef, useState } from 'react'
import { ChevronDown } from 'lucide-react'
import { getCommand, run } from '../commands/registry'
import { openMenu } from '../menus/menus'
import { shortcutLabel, type MenuItem } from '../state/ui'
import { focusGrid } from '../grid/controller'
import { usePresence } from '../motion/presence'
import { cssFamily, resolveColor } from '@core/model/theme'
import { useDoc } from '../state/doc'
import { ColorPalette } from './ColorPalette'
import { FloatingLayer } from './FloatingLayer'

export { FloatingLayer }

type Icon = React.ComponentType<{ size?: number; strokeWidth?: number; color?: string }>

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
        title={`${props.label} options`}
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
export function RCombo(props: { value: string; options: string[]; width: number; label: string; onCommit: (v: string) => void; /** Show each entry in this font family. */ family?: (option: string) => string }): React.JSX.Element {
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
      <button className="rb-combo-arrow" tabIndex={-1} aria-label={`${props.label} list`} title={`${props.label} list`} onMouseDown={(e) => e.preventDefault()} onClick={() => setOpen((o) => !o)}>
        <ChevronDown size={10} />
      </button>
      {presence.mounted && (
        <FloatingLayer anchor={ref} onClose={() => setOpen(false)} matchWidth maxHeight={320} closing={presence.closing}>
        <ul className="rb-combo-list" role="listbox" ref={list}>
          {props.options.map((o) => (
            <li key={o} role="option" aria-selected={o === props.value} className={o === props.value ? 'active' : ''} style={props.family ? { fontFamily: cssFamily(props.family(o)) } : undefined} onMouseDown={(e) => { e.preventDefault(); commit(o) }}>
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

/** Split colour button: click applies the last colour; arrow shows the palette. */
export function RColor(props: { icon: Icon; label: string; command?: string; /** In place of a command. */ onPick?: (color: string | undefined) => void; initial: string; noneLabel: string; /** The colour the selection has now, marked in the palette. */ value?: string }): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme.colors)
  const [color, setColor] = useState<string | undefined>(props.initial)
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  const ref = useRef<HTMLDivElement>(null)
  const I = props.icon, pick = (c: string | undefined) => { if (props.onPick) props.onPick(c); else run(props.command!, c); focusGrid() }
  return (
    <div className="rb-split rb-color" ref={ref}>
      <button className="rb-split-main" aria-label={props.label} title={props.label} onMouseDown={(e) => e.preventDefault()} onClick={() => pick(color)}>
        <span className="rb-icon-wrap">
          <I size={16} strokeWidth={1.75} />
          <span className="rb-color-bar" style={{ background: resolveColor(color, theme) ?? 'transparent', border: color ? 'none' : '1px solid #bbb' }} />
        </span>
      </button>
      <button className="rb-split-arrow" aria-label={`${props.label} palette`} title={`${props.label} palette`} onMouseDown={(e) => e.preventDefault()} onClick={() => setOpen((o) => !o)}>
        <ChevronDown size={10} />
      </button>
      {presence.mounted && (
        <FloatingLayer anchor={ref} onClose={() => setOpen(false)} maxHeight={560} closing={presence.closing}>
          <ColorPalette
            value={props.value}
            noneLabel={props.noneLabel}
            onPick={(c) => {
              setColor(c)
              setOpen(false)
              pick(c)
            }}
          />
        </FloatingLayer>
      )}
    </div>
  )
}
