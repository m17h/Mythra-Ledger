/**
 * Renders the open menu (context menus and ribbon dropdowns) from ui.menu.
 */
import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { ChevronRight, Check } from 'lucide-react'
import { useUi, shortcutLabel, type MenuItem } from '../state/ui'
import { isEnabled, run, getCommand } from '../commands/registry'
import { focusGrid } from '../grid/controller'
import { MOTION, motionState, usePresentValue } from '../motion/presence'

interface SubAt { x: number; y: number; flipX: number }

/**
 * A submenu slot under its parent item; keeps the submenu mounted while it animates out.
 * Portalled to <body>: the parent menu's open/close animation uses `transform`, which would
 * otherwise make it the containing block of the fixed-position submenu and shift it.
 * React events still bubble through the parent item as before. An open submenu also animates out
 * with its parent (portalled, it is not inside the parent's fading element).
 */
function Submenu({ items, at, onDone, onBack, depth, parentClosing }: { items: MenuItem[]; at: SubAt | null; onDone: () => void; onBack: () => void; depth: number; parentClosing: boolean }): React.JSX.Element | null {
  const { value, closing } = usePresentValue(at, MOTION.fast)
  if (!value) return null
  return createPortal(<MenuList items={items} x={value.x} y={value.y} flipX={value.flipX} onDone={onDone} onBack={onBack} depth={depth} closing={closing || parentClosing} />, document.body)
}

function MenuList({ items, x, y, flipX, onDone, onBack, depth, closing = false }: { items: MenuItem[]; x: number; y: number; /** Right edge to use when a submenu flips to the left of its item. */ flipX?: number; onDone: () => void; onBack?: () => void; depth: number; closing?: boolean }): React.JSX.Element {
  const ref = useRef<HTMLUListElement>(null)
  const [pos, setPos] = useState<{ x: number; y: number; side?: 'left' | 'right' }>({ x, y })
  const [open, setOpen] = useState<number | null>(null)
  const [sub, setSub] = useState<SubAt | null>(null)
  const [focus, setFocus] = useState(-1)

  useLayoutEffect(() => {
    const el = ref.current
    if (!el || closing) return
    // Its size without the opening animation, which starts smaller.
    const r = { width: el.offsetWidth, height: el.offsetHeight }
    let nx = x
    let ny = y
    let side: 'left' | 'right' | undefined = depth ? 'right' : undefined
    if (nx + r.width > window.innerWidth - 4) {
      nx = Math.max(4, depth && flipX !== undefined ? flipX - r.width : window.innerWidth - r.width - 4)
      if (depth) side = 'left'
    }
    if (ny + r.height > window.innerHeight - 4) ny = Math.max(4, window.innerHeight - r.height - 4)
    setPos({ x: nx, y: ny, side })
    el.focus()
  }, [x, y, flipX, depth, closing])

  const activate = (it: MenuItem, i: number, el?: HTMLElement) => {
    if (it.separator) return
    const disabled = it.disabled || (it.command ? !isEnabled(it.command) : false)
    if (disabled) return
    if (it.submenu) {
      const r = (el ?? ref.current?.children[i] as HTMLElement)?.getBoundingClientRect()
      if (r) {
        setOpen(i)
        setSub({ x: r.right - 2, y: r.top - 4, flipX: r.left + 2 })
      }
      return
    }
    onDone()
    if (it.action) it.action()
    else if (it.command) run(it.command, it.arg)
    if (!useUi.getState().dialog && !useUi.getState().editing) focusGrid()
  }

  const selectable = items.map((it, i) => (it.separator || it.disabled || (it.command && !isEnabled(it.command)) ? -1 : i)).filter((i) => i >= 0)

  return (
    <ul
      ref={ref}
      className="menu"
      role="menu"
      tabIndex={-1}
      data-motion="pop"
      data-state={motionState(closing)}
      data-placement={pos.side}
      inert={closing}
      style={{ left: pos.x, top: pos.y }}
      onKeyDown={(e) => {
        // A submenu's keys must not also move/activate its parent list.
        e.stopPropagation()
        if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
          e.preventDefault()
          const cur = selectable.indexOf(focus)
          const n = cur < 0 ? (e.key === 'ArrowDown' ? selectable[0] : selectable[selectable.length - 1]) : selectable[(cur + (e.key === 'ArrowDown' ? 1 : -1) + selectable.length) % selectable.length]
          if (n === undefined) return
          setFocus(n)
        } else if (e.key === 'Enter' || e.key === 'ArrowRight') {
          e.preventDefault()
          if (focus >= 0 && (e.key === 'Enter' || items[focus].submenu)) activate(items[focus], focus)
        } else if (e.key === 'ArrowLeft' && onBack) {
          e.preventDefault()
          onBack()
        } else if (e.key === 'Escape') {
          e.preventDefault()
          onDone()
          focusGrid()
        }
      }}
    >
      {items.map((it, i) => {
        if (it.separator) return <li key={i} className="menu-sep" role="separator" />
        const disabled = it.disabled || (it.command ? !isEnabled(it.command) : false)
        const sc = it.shortcut ?? (it.command && !it.arg ? getCommand(it.command)?.shortcut : undefined)
        const isColor = /^#[0-9A-F]{6}$/i.test(it.label ?? '')
        return (
          <li
            key={i}
            role="menuitem"
            aria-disabled={disabled}
            aria-haspopup={it.submenu ? 'menu' : undefined}
            className={`menu-item ${disabled ? 'disabled' : ''} ${focus === i ? 'focus' : ''}`}
            onMouseEnter={(e) => {
              ref.current?.focus({ preventScroll: true })
              setFocus(i)
              if (it.submenu) activate(it, i, e.currentTarget)
              else setOpen(null)
            }}
            onMouseDown={(e) => e.preventDefault()}
            onClick={(e) => { e.stopPropagation(); activate(it, i, e.currentTarget) }}
          >
            <span className="menu-check">{it.checked ? <Check size={13} /> : null}</span>
            {isColor ? <span className="menu-swatch" style={{ background: it.label }} /> : <span className="menu-label">{it.label}</span>}
            {sc && <span className="menu-shortcut">{shortcutLabel(sc)}</span>}
            {it.submenu && <ChevronRight size={13} className="menu-arrow" />}
            {it.submenu && <Submenu items={it.submenu} at={open === i ? sub : null} onDone={onDone} onBack={() => { setOpen(null); ref.current?.focus() }} depth={depth + 1} parentClosing={closing} />}
          </li>
        )
      })}
    </ul>
  )
}

const menuIds = new WeakMap<object, number>()
let menuSeq = 0

export function ContextMenu(): React.JSX.Element | null {
  const menu = useUi((s) => s.menu)
  // Keep the last menu on screen while it animates out (item click, Escape, outside click).
  const shown = usePresentValue(menu, MOTION.fast)
  useEffect(() => {
    if (!menu) return
    const close = (e: MouseEvent) => {
      if ((e.target as HTMLElement).closest?.('.menu')) return
      // a press on the button that opened the menu: its click toggles the menu closed (closing it
      // here would make that click reopen it)
      if (menu.anchor && menu.anchor.contains(e.target as Node)) return
      useUi.getState().set({ menu: null })
    }
    const blur = () => useUi.getState().set({ menu: null })
    window.addEventListener('mousedown', close, true)
    window.addEventListener('blur', blur)
    window.addEventListener('resize', blur)
    return () => {
      window.removeEventListener('mousedown', close, true)
      window.removeEventListener('blur', blur)
      window.removeEventListener('resize', blur)
    }
  }, [menu])
  const m = shown.value
  if (!m) return null
  // Each opened menu gets a fresh list (even one reopened at the same spot mid-exit).
  let id = menuIds.get(m)
  if (id === undefined) menuIds.set(m, (id = ++menuSeq))
  return <MenuList key={id} items={m.items} x={m.x} y={m.y} depth={0} closing={shown.closing} onDone={() => useUi.getState().set({ menu: null })} />
}
