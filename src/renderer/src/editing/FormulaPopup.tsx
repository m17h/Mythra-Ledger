/** Formula help must escape the grid's clipping and stay within the window. */
import { useLayoutEffect, useRef, useState, useSyncExternalStore } from 'react'
import { createPortal } from 'react-dom'
import { subscribeViewport, viewportTick } from '../grid/controller'

export function FormulaPopup({ anchor, children }: {
  anchor: React.RefObject<HTMLTextAreaElement | null>
  children: React.ReactNode
}): React.JSX.Element {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const ref = useRef<HTMLDivElement>(null)
  const [pos, setPos] = useState<{ left: number; top: number; maxHeight: number } | null>(null)
  // Re-measure when the editor, suggestions or viewport change. Equality avoids
  // a render loop, including viewport notifications during grid drawing.
  useLayoutEffect(() => {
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
      setPos((p) => p?.left === left && p.top === top && p.maxHeight === maxHeight ? p : { left, top, maxHeight })
    }
    update()
    window.addEventListener('resize', update)
    return () => window.removeEventListener('resize', update)
  })
  return createPortal(
    <div ref={ref} className="fx-popup" style={pos ?? { left: -9999, top: -9999, visibility: 'hidden' }}>
      {children}
    </div>, document.body
  )
}
