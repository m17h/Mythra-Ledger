/**
 * Modal dialog shell (draggable title bar, Esc to close, Enter to submit).
 */
import { useEffect, useRef, useState } from 'react'
import { X } from 'lucide-react'
import { useUi } from '../state/ui'
import { focusGrid } from '../grid/controller'

export function closeDialog(): void {
  useUi.getState().closeDialog()
  setTimeout(focusGrid, 0)
}

export function Modal(props: {
  title: string
  children: React.ReactNode
  onOk?: () => void | boolean
  okLabel?: string
  onCancel?: () => void
  cancelLabel?: string
  width?: number
  footer?: React.ReactNode
  modeless?: boolean
}): React.JSX.Element {
  const ref = useRef<HTMLDivElement>(null)
  const [offset, setOffset] = useState({ x: 0, y: 0 })
  const drag = useRef<{ x: number; y: number; ox: number; oy: number } | null>(null)
  const cancel = () => {
    props.onCancel?.()
    closeDialog()
  }
  const ok = () => {
    if (!props.onOk) return closeDialog()
    const r = props.onOk()
    if (r !== false) closeDialog()
  }
  useEffect(() => {
    const el = ref.current
    const first = el?.querySelector<HTMLElement>('[autofocus], input, select, textarea, button.primary')
    first?.focus()
  }, [])
  return (
    <div className={`modal-backdrop ${props.modeless ? 'modeless' : ''}`} onMouseDown={(e) => e.target === e.currentTarget && !props.modeless && cancel()}>
      <div
        ref={ref}
        className="modal"
        role="dialog"
        aria-modal={!props.modeless}
        aria-label={props.title}
        style={{ width: props.width ?? 420, transform: `translate(${offset.x}px, ${offset.y}px)` }}
        onKeyDown={(e) => {
          if (e.key === 'Escape') {
            e.preventDefault()
            e.stopPropagation()
            cancel()
          } else if (e.key === 'Enter' && !(e.target instanceof HTMLTextAreaElement) && !(e.target instanceof HTMLButtonElement) && !(e.target instanceof HTMLSelectElement)) {
            e.preventDefault()
            ok()
          }
          e.stopPropagation()
        }}
      >
        <div
          className="modal-title"
          onPointerDown={(e) => {
            drag.current = { x: e.clientX, y: e.clientY, ox: offset.x, oy: offset.y }
            ;(e.target as HTMLElement).setPointerCapture(e.pointerId)
          }}
          onPointerMove={(e) => {
            const d = drag.current
            if (d) setOffset({ x: d.ox + e.clientX - d.x, y: d.oy + e.clientY - d.y })
          }}
          onPointerUp={() => (drag.current = null)}
        >
          <span>{props.title}</span>
          <button className="icon-btn" aria-label="Close" onClick={cancel} onPointerDown={(e) => e.stopPropagation()}>
            <X size={14} />
          </button>
        </div>
        <div className="modal-body">{props.children}</div>
        <div className="modal-footer">
          {props.footer}
          {props.onOk !== undefined && (
            <button className="btn primary" onClick={ok}>
              {props.okLabel ?? 'OK'}
            </button>
          )}
          <button className="btn" onClick={cancel}>
            {props.cancelLabel ?? (props.onOk ? 'Cancel' : 'Close')}
          </button>
        </div>
      </div>
    </div>
  )
}

export function Field(props: { label: string; children: React.ReactNode; inline?: boolean }): React.JSX.Element {
  return (
    <label className={`field ${props.inline ? 'inline' : ''}`}>
      <span className="field-label">{props.label}</span>
      {props.children}
    </label>
  )
}
