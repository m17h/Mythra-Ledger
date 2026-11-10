/**
 * Renders the open menu (context menus and ribbon dropdowns) from ui.menu.
 */
import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { ChevronRight, Check } from 'lucide-react'
import { useUi, shortcutLabel, type MenuItem } from '../state/ui'
import { isEnabled, run, getCommand } from '../commands/registry'
import { focusGrid } from '../grid/controller'

function MenuList({ items, x, y, onDone, onBack, depth }: { items: MenuItem[]; x: number; y: number; onDone: () => void; onBack?: () => void; depth: number }): React.JSX.Element {
  const ref = useRef<HTMLUListElement>(null)
  const [pos, setPos] = useState({ x, y })
  const [open, setOpen] = useState<number | null>(null)
  const [sub, setSub] = useState<{ x: number; y: number } | null>(null)
  const [focus, setFocus] = useState(-1)

  useLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    const r = el.getBoundingClientRect()
    let nx = x
    let ny = y
    if (nx + r.width > window.innerWidth - 4) nx = Math.max(4, depth ? x - r.width - (ref.current?.parentElement?.offsetWidth ?? 0) : window.innerWidth - r.width - 4)
    if (ny + r.height > window.innerHeight - 4) ny = Math.max(4, window.innerHeight - r.height - 4)
    setPos({ x: nx, y: ny })
    el.focus()
  }, [x, y, depth])

  const activate = (it: MenuItem, i: number, el?: HTMLElement) => {
    if (it.separator) return
    const disabled = it.disabled || (it.command ? !isEnabled(it.command) : false)
    if (disabled) return
    if (it.submenu) {
      const r = (el ?? ref.current?.children[i] as HTMLElement)?.getBoundingClientRect()
      if (r) {
        setOpen(i)
        setSub({ x: r.right - 2, y: r.top - 4 })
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
            {it.submenu && open === i && sub && <MenuList items={it.submenu} x={sub.x} y={sub.y} onDone={onDone} onBack={() => { setOpen(null); ref.current?.focus() }} depth={depth + 1} />}
          </li>
        )
      })}
    </ul>
  )
}

export function ContextMenu(): React.JSX.Element | null {
  const menu = useUi((s) => s.menu)
  useEffect(() => {
    if (!menu) return
    const close = (e: MouseEvent) => {
      if ((e.target as HTMLElement).closest?.('.menu')) return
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
  if (!menu) return null
  return <MenuList key={`${menu.x},${menu.y}`} items={menu.items} x={menu.x} y={menu.y} depth={0} onDone={() => useUi.getState().set({ menu: null })} />
}
