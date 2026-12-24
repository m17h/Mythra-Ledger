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
    // The Get Data window stays open under messages: the keys go back to it.
    const under = document.querySelector<HTMLElement>('[data-under-dialogs] .modal')
    if (under) return void under.querySelector<HTMLElement>('button.primary:not(:disabled), button:not(:disabled)')?.focus()
    // Dialogs over an open edit leave it open: focusGrid returns to it.
    focusGrid()
  }, 0)
}

export function Modal(props: {
  title: string
  children: React.ReactNode
  onOk?: () => void | boolean
  okLabel?: string
  okDisabled?: boolean
  /** Return false to keep the dialog open. */
  onCancel?: () => void | boolean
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
    if (props.onCancel?.() !== false) closeDialog()
  }
  const ok = () => {
    if (!props.onOk) return closeDialog()
    if (props.okDisabled) return
    const r = props.onOk()
    if (r !== false) closeDialog()
  }
  useEffect(() => {
    const el = ref.current
    if (el?.contains(document.activeElement)) return // a control with autoFocus has it already
    // A disabled control cannot take the focus, and without it Esc would not reach the dialog.
    const on = (s: string) => el?.querySelector<HTMLElement>(s.split(', ').map((x) => `${x}:not(:disabled)`).join(', '))
    const first = on('[data-autofocus]') ?? on('input, select, textarea, button.primary') ?? on('.modal-body button, .modal-footer button')
    // Tab stops at the chosen button of a group, so that one takes the focus.
    const chosen = first instanceof HTMLInputElement && first.type === 'radio' && first.name ? [...el!.querySelectorAll<HTMLInputElement>('input[type=radio]:checked:not(:disabled)')].find((x) => x.name === first.name) : undefined
    ;(chosen ?? first)?.focus()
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
          <button className="icon-btn" aria-label="Close" title="Close" onClick={cancel} onPointerDown={(e) => e.stopPropagation()}>
            <X size={14} />
          </button>
        </div>
        <div className="modal-body">{props.children}</div>
        <div className="modal-footer">
          {props.footer}
          {props.onOk !== undefined && (
            <button className="btn primary" disabled={props.okDisabled} onClick={ok}>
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
