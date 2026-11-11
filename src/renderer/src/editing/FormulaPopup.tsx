/** Formula help must escape the grid's clipping and stay within the window. */
import { useLayoutEffect, useRef, useState, useSyncExternalStore } from 'react'
import { createPortal } from 'react-dom'
import { subscribeViewport, viewportTick } from '../grid/controller'
import { MOTION, motionState, usePresence } from '../motion/presence'

/**
 * Autocomplete / argument-help popup. Pass `open` rather than mounting conditionally so it can
 * animate out: while closing it keeps showing the last open content at its last position.
 */
export function FormulaPopup({ anchor, open = true, children }: {
  anchor: React.RefObject<HTMLTextAreaElement | null>
  open?: boolean
  children: React.ReactNode
}): React.JSX.Element | null {
  const last = useRef<React.ReactNode>(children)
  if (open) last.current = children
  const { mounted, closing } = usePresence(open, MOTION.fast)
  if (!mounted) return null
  return <FormulaPopupLayer anchor={anchor} closing={closing}>{closing ? last.current : children}</FormulaPopupLayer>
}

function FormulaPopupLayer({ anchor, closing, children }: {
  anchor: React.RefObject<HTMLTextAreaElement | null>
  closing: boolean
  children: React.ReactNode
}): React.JSX.Element {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const ref = useRef<HTMLDivElement>(null)
  const [pos, setPos] = useState<{ left: number; top: number; maxHeight: number; flip: boolean } | null>(null)
  // Re-measure when the editor, suggestions or viewport change. Equality avoids
  // a render loop, including viewport notifications during grid drawing.
  useLayoutEffect(() => {
    // A closing popup stays where it was (its editor may already be gone).
    if (closing) return
    const update = () => {
      if (!anchor.current || !ref.current) return
      const a = anchor.current.getBoundingClientRect()
      const r = ref.current.getBoundingClientRect()
      const below = window.innerHeight - a.bottom - 6
      const above = a.top - 6
      const flip = r.height > below && above > below
      const maxHeight = Math.max(24, Math.min(260, flip ? above : below))
      const left = Math.max(4, Math.min(a.left, window.innerWidth - r.width - 4))
      const top = Math.max(4, Math.min(flip ? a.top - Math.min(r.height, maxHeight) - 2 : a.bottom + 2, window.innerHeight - Math.min(r.height, maxHeight) - 4))
      setPos((p) => p?.left === left && p.top === top && p.maxHeight === maxHeight && p.flip === flip ? p : { left, top, maxHeight, flip })
    }
    update()
    window.addEventListener('resize', update)
    return () => window.removeEventListener('resize', update)
  })
  return createPortal(
    <div
      ref={ref}
      className="fx-popup"
      style={pos ? { left: pos.left, top: pos.top, maxHeight: pos.maxHeight } : { left: -9999, top: -9999, visibility: 'hidden' }}
      data-motion={pos ? 'pop' : undefined}
      data-state={motionState(closing)}
      data-placement={pos?.flip ? 'top' : undefined}
      inert={closing}
    >
      {children}
    </div>, document.body
  )
}
