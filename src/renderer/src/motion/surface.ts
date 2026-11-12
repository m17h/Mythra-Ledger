import { useLayoutEffect, useRef } from 'react'

/** Restore only focus owned by the departing surface, never focus already moved elsewhere. */
export function restoreSurfaceFocus(surface: HTMLElement | null, target: HTMLElement | null, fallback: () => void): void {
  const active = document.activeElement
  if (active && active !== document.body && !surface?.contains(active)) return
  if (target?.isConnected && !target.closest('[inert], [hidden]')) target.focus({ preventScroll: true })
  else fallback()
}

/** Pair the returned ref/inert props with presence's delayed unmount on every closing surface. */
export function useClosingSurface<T extends HTMLElement>(open: boolean, closing: boolean, fallback: () => void) {
  const ref = useRef<T>(null)
  const previous = useRef<HTMLElement | null>(null)
  const wasOpen = useRef(false)
  useLayoutEffect(() => {
    if (open && !wasOpen.current) previous.current = document.activeElement instanceof HTMLElement ? document.activeElement : null
    if (!open && wasOpen.current) restoreSurfaceFocus(ref.current, previous.current, fallback)
    wasOpen.current = open
  }, [open, fallback])
  return { ref, inert: closing }
}
