/** Ribbon button that opens a panel of choices. Arrow keys move through the choices, `columns` in a row. */
import { useEffect, useRef, useState } from 'react'
import { ChevronDown } from 'lucide-react'
import { usePresence } from '../motion/presence'
import { focusGrid } from '../grid/controller'
import { useUi } from '../state/ui'
import { FloatingLayer } from './FloatingLayer'

type Icon = React.ComponentType<{ size?: number; strokeWidth?: number }>

export function GalleryButton(props: { icon: Icon; label: string; large?: boolean; columns?: number; children: (pick: (run: () => void) => void) => React.ReactNode }): React.JSX.Element {
  const anchor = useRef<HTMLButtonElement>(null)
  const panel = useRef<HTMLDivElement>(null)
  const [open, setOpen] = useState(false)
  // Styles and themes are not for a text being edited; as in Excel the buttons wait.
  const editing = useUi((s) => s.editing !== null)
  const presence = usePresence(open)
  const I = props.icon
  const items = () => [...(panel.current?.querySelectorAll<HTMLElement>('[data-choice]') ?? [])]
  useEffect(() => { if (!open) return; const t = setTimeout(() => (items().find((x) => x.getAttribute('aria-pressed') === 'true') ?? items()[0])?.focus({ preventScroll: false }), 30); return () => clearTimeout(t) }, [open])
  const key = (e: React.KeyboardEvent) => {
    const n = props.columns ?? 1
    const step = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: n, ArrowUp: -n }[e.key]
    if (!step) return
    const all = items(), at = all.indexOf(document.activeElement as HTMLElement)
    e.preventDefault()
    all[Math.max(0, Math.min(all.length - 1, at + step))]?.focus()
  }
  return (
    <>
      <button ref={anchor} className={`rb-btn rb-dropdown ${props.large ? 'rb-large' : ''}`} aria-label={props.label} aria-haspopup="dialog" aria-expanded={open} title={props.label} disabled={editing} onMouseDown={(e) => e.preventDefault()} onClick={() => setOpen((o) => !o)}>
        <I size={props.large ? 22 : 16} strokeWidth={1.75} />
        <span className="rb-label">{props.label}</span>
        <ChevronDown size={10} className="rb-caret" />
      </button>
      {presence.mounted && (
        <FloatingLayer anchor={anchor} onClose={() => setOpen(false)} maxHeight={520} closing={presence.closing}>
          <div className="gallery" role="dialog" aria-label={props.label} ref={panel} onKeyDown={key}>
            {props.children((run) => { setOpen(false); run(); focusGrid() })}
          </div>
        </FloatingLayer>
      )}
    </>
  )
}
