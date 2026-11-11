import { createContext, useContext, useEffect, useLayoutEffect, useRef, useState } from 'react'
import { ChevronDown, type LucideIcon } from 'lucide-react'
import { FloatingLayer } from './controls'
import { onCommand } from '../commands/registry'
import { useUi } from '../state/ui'
import { usePresence } from '../motion/presence'
import { fitRibbon, type GroupWidths, type Reduction } from './ribbonFit'

const FitContext = createContext<Record<string, Reduction>>({})

/** Clone DOM, not React trees: measuring never mounts duplicate stores, effects or popovers. */
export function AdaptiveRibbon({ children }: { children: React.ReactNode }): React.JSX.Element {
  const body = useRef<HTMLDivElement>(null)
  const [modes, setModes] = useState<Record<string, Reduction>>({})
  useLayoutEffect(() => {
    const el = body.current!
    const measure = () => {
      const probe = el.cloneNode(true) as HTMLDivElement
      probe.removeAttribute('role')
      probe.className = 'ribbon-measure'
      probe.inert = true
      probe.setAttribute('aria-hidden', 'true')
      document.body.appendChild(probe)
      const nodes = Array.from(probe.children) as HTMLElement[]
      const groups: GroupWidths[] = nodes.map((group) => ({
        id: group.dataset.group!, full: 0, compact: 0, icons: 0, collapsed: 0,
        canCompact: group.dataset.compact === 'true', priority: Number(group.dataset.priority)
      }))
      // Batch writes then reads: four offscreen layout passes, not four per group.
      for (const mode of ['full', 'compact', 'icons', 'collapsed'] as const) {
        nodes.forEach((group) => { group.dataset.reduction = mode })
        nodes.forEach((group, i) => { groups[i][mode] = group.getBoundingClientRect().width })
      }
      probe.remove()
      const style = getComputedStyle(el)
      // Two spare pixels absorb fractional font metrics / device scale rounding.
      const available = el.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight) - 2
      const fit = fitRibbon(groups, available)
      const next = Object.fromEntries(groups.map((g, i) => [g.id, fit[i]]))
      setModes((old) => JSON.stringify(old) === JSON.stringify(next) ? old : next)
    }
    measure()
    const observer = new ResizeObserver(measure)
    observer.observe(el)
    // Observe natural-content changes (number format, locale, protection labels), not our own modes.
    const mutations = new MutationObserver(measure)
    mutations.observe(el, { childList: true, subtree: true, characterData: true })
    let disposed = false
    void document.fonts.ready.then(() => { if (!disposed) measure() })
    return () => { disposed = true; observer.disconnect(); mutations.disconnect() }
  }, [])
  return <FitContext value={modes}><div className="ribbon-body" ref={body} role="tabpanel">{children}</div></FitContext>
}

export function AdaptiveGroup(props: { label: string; icon: LucideIcon; compact?: boolean; priority?: number; children: React.ReactNode }): React.JSX.Element {
  const reduction = useContext(FitContext)[props.label] ?? 'full'
  const [open, setOpen] = useState(false)
  const isOpen = useRef(open)
  isOpen.current = open
  const anchor = useRef<HTMLButtonElement>(null)
  const content = useRef<HTMLDivElement>(null)
  const popup = useRef<HTMLDivElement>(null)
  const dismissalEvent = useRef<Event | null>(null)
  const { mounted, closing } = usePresence(open)
  // FloatingLayer's outside/scroll handlers use DOM containment. Child palettes and comboboxes
  // are portals, so keep their parent group alive until they execute a command or dismiss.
  // Register at group mount, before any of those transient layers register their own listeners.
  useEffect(() => {
    const record = (event: Event) => {
      dismissalEvent.current = event
    }
    const key = (event: KeyboardEvent) => {
      if (event.key !== 'Escape' || !isOpen.current) return
      // Consume before global grid/combobox Escape handlers can steal the restored focus.
      event.preventDefault()
      event.stopImmediatePropagation()
      setOpen(false)
      if (useUi.getState().menu) useUi.getState().set({ menu: null })
      anchor.current?.focus()
    }
    window.addEventListener('mousedown', record, true)
    window.addEventListener('scroll', record, true)
    window.addEventListener('keydown', key, true)
    return () => {
      window.removeEventListener('mousedown', record, true)
      window.removeEventListener('scroll', record, true)
      window.removeEventListener('keydown', key, true)
    }
  }, [])
  const close = () => {
    // eventPhase becomes NONE after dispatch; stale pointer events must not suppress Escape/resize.
    const event = dismissalEvent.current
    const target = event?.eventPhase ? event.target : null
    if (target instanceof Element && target.closest('.floating-layer:not(.rb-group-layer), .menu')) return
    setOpen(false)
    if (popup.current?.contains(document.activeElement) || document.activeElement?.closest('.floating-layer:not(.rb-group-layer)')) anchor.current?.focus()
  }
  useEffect(() => { if (open) return onCommand(() => setOpen(false)) }, [open])
  useLayoutEffect(() => {
    const active = document.activeElement
    if (reduction === 'collapsed' && content.current?.contains(active)) anchor.current?.focus()
    else if (reduction !== 'collapsed' && (popup.current?.contains(active) || active === anchor.current)) {
      content.current?.querySelector<HTMLElement>('button:not(:disabled), input')?.focus()
    }
    setOpen(false)
  }, [reduction])
  // Focus the first control once FloatingLayer has positioned (and so un-hidden) the popup; hidden
  // elements cannot take focus. One-frame fallback for transitions that delay visibility.
  const focusPopup = () => {
    const first = () => popup.current?.querySelector<HTMLElement>('button:not(:disabled), input')?.focus()
    first()
    if (!popup.current?.contains(document.activeElement) && typeof requestAnimationFrame !== 'undefined') requestAnimationFrame(first)
  }
  const I = props.icon
  return (
    <div className="rb-group rb-adaptive-group" role="group" aria-label={props.label} data-group={props.label} data-reduction={reduction} data-compact={!!props.compact} data-priority={props.priority ?? 0}>
      <div className="rb-group-body" ref={content}>{props.children}</div>
      <div className="rb-group-label">{props.label}</div>
      <button ref={anchor} className="rb-btn rb-large rb-group-trigger" title={props.label} aria-label={props.label} aria-haspopup="dialog" aria-expanded={open} onClick={() => setOpen((v) => !v)} onKeyDown={(e) => { if (e.key === 'ArrowDown') { e.preventDefault(); setOpen(true) } }}>
        <I size={22} strokeWidth={1.75} /><span className="rb-label">{props.label}</span><ChevronDown size={10} />
      </button>
      {mounted && <FloatingLayer anchor={anchor} onClose={close} className="rb-group-layer" maxHeight={360} closing={closing} onPlaced={focusPopup}>
        <div ref={popup} className="rb-group-popup" role="dialog" aria-label={props.label}>
          <div className="rb-group-body">{props.children}</div><div className="rb-group-label">{props.label}</div>
        </div>
      </FloatingLayer>}
    </div>
  )
}
