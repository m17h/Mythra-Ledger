/**
 * Shared open/close animation primitives. Every transient surface (menus, dropdowns, popovers,
 * dialogs, the File backstage, the Claude dock) uses these so the whole app moves the same way.
 *
 * Pattern: keep the element mounted while it animates out, and describe its phase with
 * `data-state="open" | "closing"` plus a `data-motion` kind; the CSS in styles/motion.css does the rest.
 *
 *   const { mounted, closing } = usePresence(open)
 *   if (!mounted) return null
 *   return <div data-motion="pop" data-state={closing ? 'closing' : 'open'}>…</div>
 *
 * For surfaces driven by a nullable value (e.g. `menu: Menu | null` in a store) use
 * `usePresentValue(value)`, which keeps rendering the last value during the exit animation.
 */
import { useEffect, useRef, useState } from 'react'

/** Durations in ms; keep in sync with the CSS custom properties in styles/motion.css. */
export const MOTION = { fast: 120, base: 180, slow: 260 } as const

export function prefersReducedMotion(): boolean {
  if (typeof window === 'undefined') return false
  // File › Options › Reduce animations sets this attribute (see state/settings.ts).
  if (document.documentElement.hasAttribute('data-reduce-motion')) return true
  return !!window.matchMedia?.('(prefers-reduced-motion: reduce)').matches
}

/** Mount/unmount `open` with a delayed unmount so a closing animation can play. */
export function usePresence(open: boolean, exitMs: number = MOTION.fast): { mounted: boolean; closing: boolean } {
  const [mounted, setMounted] = useState(open)
  const timer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  useEffect(() => {
    clearTimeout(timer.current)
    if (open) { setMounted(true); return }
    const ms = prefersReducedMotion() ? 0 : exitMs
    if (ms === 0) { setMounted(false); return }
    timer.current = setTimeout(() => setMounted(false), ms)
    return () => clearTimeout(timer.current)
  }, [open, exitMs])
  return { mounted: open || mounted, closing: !open && mounted }
}

/** Like usePresence, but for a nullable value: keeps returning the last non-null value while closing. */
export function usePresentValue<T>(value: T | null | undefined, exitMs: number = MOTION.fast): { value: T | null; closing: boolean } {
  const last = useRef<T | null>(value ?? null)
  if (value != null) last.current = value
  const { mounted, closing } = usePresence(value != null, exitMs)
  if (!mounted) last.current = null
  return { value: mounted ? last.current : null, closing }
}

/** Convenience for the data-state attribute. */
export const motionState = (closing: boolean): 'open' | 'closing' => (closing ? 'closing' : 'open')
