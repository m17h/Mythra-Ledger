/**
 * Modal dialog shell (draggable title bar, Esc to close, Enter to submit).
 */
import { createContext, useContext, useEffect, useRef, useState } from 'react'
import { X } from 'lucide-react'
import { useUi } from '../state/ui'
import { focusGrid } from '../grid/controller'
import { trapTabKey } from './focus'
import { motionState } from '../motion/presence'

/**
 * True while the rendered dialog is playing its closing animation (set by <Dialogs/>). The store
 * has already closed it: a closing dialog is inert, so it neither takes focus nor handles keys.
 */
export const DialogClosingContext = createContext(false)
export const useDialogClosing = (): boolean => useContext(DialogClosingContext)

export function closeDialog(): void {
  useUi.getState().closeDialog()
  setTimeout(() => {
    // Another dialog opened in the same step keeps its focus.
    if (useUi.getState().dialog) return
    const edit = useUi.getState().editing
    if (edit) {
      // Validation/formula error dialogs leave the edit open. focusGrid cannot
      // focus in that state, so restore the input rather than stranding focus
      // on document.body after the alert's button unmounts.
      const label = edit.source === 'bar' ? 'Formula bar' : 'Cell editor'
      document.querySelector<HTMLTextAreaElement>(`textarea[aria-label="${label}"]`)?.focus({ preventScroll: true })
    } else focusGrid()
  }, 0)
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
  const closing = useDialogClosing()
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
    // A disabled control cannot take the focus, and without it Esc would not reach the dialog.
    const on = (s: string) => el?.querySelector<HTMLElement>(s.split(', ').map((x) => `${x}:not(:disabled)`).join(', '))
    ;(on('[autofocus], input, select, textarea, button.primary') ?? on('.modal-body button, .modal-footer button'))?.focus()
  }, [])
  return (
    <div className={`modal-backdrop ${props.modeless ? 'modeless' : ''}`} data-motion="fade" data-state={motionState(closing)} inert={closing} onMouseDown={(e) => e.target === e.currentTarget && !props.modeless && !closing && cancel()}>
      <div
        ref={ref}
        className="modal"
        role="dialog"
        data-motion="dialog"
        data-state={motionState(closing)}
        aria-modal={!props.modeless}
        aria-label={props.title}
        // Drag offset via the independent `translate` property so it composes with the open/close
        // animation (which drives `transform`).
        style={{ width: props.width ?? 420, translate: `${offset.x}px ${offset.y}px` }}
        onKeyDown={(e) => {
          if (!props.modeless) trapTabKey(e, e.currentTarget)
          if (e.key === 'Escape') {
            e.preventDefault()
            e.stopPropagation()
            cancel()
          } else if (e.key === 'Enter' && !(e.target instanceof HTMLTextAreaElement) && !(e.target instanceof HTMLButtonElement) && !(e.target instanceof HTMLSelectElement)) {
            e.preventDefault()
            if (props.onOk) ok()
            else ref.current?.querySelector<HTMLButtonElement>('button.primary:not(:disabled)')?.click()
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
