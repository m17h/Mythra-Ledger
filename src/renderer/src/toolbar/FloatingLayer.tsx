import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { motionState } from '../motion/presence'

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
