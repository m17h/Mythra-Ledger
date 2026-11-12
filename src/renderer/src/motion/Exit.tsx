/**
 * Small adapters over usePresence for surfaces that are rendered conditionally inline
 * (`{open && <ul …/>}`) rather than from a store value.
 */
import { cloneElement, useEffect, useRef, useState, type ReactElement } from 'react'
import { MOTION, prefersReducedMotion, usePresence } from './presence'

/**
 * Keeps the last rendered element on screen while it plays its closing animation.
 *
 *   <Exit>{open && <ul data-motion="pop" data-state="open" …/>}</Exit>
 *
 * The child must be a single host element carrying `data-motion` and `data-state="open"`. While
 * closing, the snapshot taken when it was last open is re-rendered with `data-state="closing"` and
 * `inert`, so it keeps its old position/content, cannot take focus and passes clicks through.
 */
export function Exit({ children, exitMs = MOTION.fast }: { children: ReactElement | null | false | undefined | ''; exitMs?: number }): ReactElement | null {
  const last = useRef<ReactElement | null>(null)
  if (children) last.current = children
  const { mounted } = usePresence(!!children, exitMs)
  if (!mounted) { last.current = null; return null }
  if (!last.current) return null
  if (children) return children
  return cloneElement(last.current as ReactElement<Record<string, unknown>>, { 'data-state': 'closing', inert: true })
}

/**
 * Keyed list presence: items removed from `items` stay in the returned list (flagged `closing`)
 * for `exitMs` so each can animate out individually.
 */
export function usePresentList<T>(items: readonly T[], key: (item: T) => string, exitMs: number = MOTION.fast): { item: T; closing: boolean }[] {
  const [leaving, setLeaving] = useState<Map<string, { item: T; index: number }>>(() => new Map())
  const prev = useRef<readonly T[]>(items)
  const timers = useRef(new Set<ReturnType<typeof setTimeout>>())
  useEffect(() => {
    const before = prev.current
    prev.current = items
    const now = new Set(items.map(key))
    const gone = before.map((item, index) => ({ item, index })).filter(({ item }) => !now.has(key(item)))
    if (prefersReducedMotion()) {
      for (const timer of timers.current) clearTimeout(timer)
      timers.current.clear()
      setLeaving(m => m.size ? new Map() : m)
      return
    }
    if (!gone.length) {
      // Anything that came back while leaving is live again.
      setLeaving((m) => ([...m.keys()].some((k) => now.has(k)) ? new Map([...m].filter(([k]) => !now.has(k))) : m))
      return
    }
    setLeaving((m) => {
      const next = new Map([...m].filter(([k]) => !now.has(k)))
      for (const g of gone) next.set(key(g.item), g)
      return next
    })
    // Not cleared when `items` changes again: each removal finishes on its own schedule.
    const timer = setTimeout(() => {
      timers.current.delete(timer)
      // An older removal must not retire the same key after it reappeared and left again.
      setLeaving(m => new Map([...m].filter(([, entry]) => !gone.includes(entry))))
    }, exitMs)
    timers.current.add(timer)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [items])
  useEffect(() => () => { for (const t of timers.current) clearTimeout(t); timers.current.clear() }, [])
  if (!leaving.size) return items.map((item) => ({ item, closing: false }))
  const out = items.map((item) => ({ item, closing: false }))
  for (const { item, index } of [...leaving.values()].sort((a, b) => a.index - b.index)) {
    if (!out.some((o) => key(o.item) === key(item))) out.splice(Math.min(index, out.length), 0, { item, closing: true })
  }
  return out
}
