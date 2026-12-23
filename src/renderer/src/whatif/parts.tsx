/** Pieces the What-If, forecast and analysis dialogs share. */
import { useEffect, useRef, useState } from 'react'
import { absoluteRef } from '@core/commands'
import type { RangeAddress } from '@core/model/address'
import { closeDialog, useDialogClosing } from '../dialogs/Modal'
import { docCall } from '../host/route'
import { revealCell } from '../grid/controller'
import { errorText } from '../audit/parts'
import { useDoc } from '../state/doc'
import './whatif.css'

/** Call a command (or, with `read`, a function that only reads) where the document lives. Always a promise. */
export async function call<A extends unknown[], T>(name: string, _fn: (wb: never, ...a: A) => T, args: A, read = false): Promise<T> {
  return await docCall<T>(useDoc.getState().workbook, 'cmd', name, _fn as never, args, read)
}

/** `$A$1:$B$9`, with the sheet's name when it is not the dialog's own sheet. */
export function refText(range: RangeAddress, sheetId: string, home: string): string {
  const full = absoluteRef(useDoc.getState().workbook, sheetId, range)
  return sheetId === home ? full.slice(full.lastIndexOf('!') + 1) : full
}

/**
 * Range boxes: what is selected on the grid goes into the box used last. `home` is the sheet the
 * dialog was opened on; `many` takes several areas (Ctrl+click), separated by commas.
 */
export function usePicker(home: string): (value: string, set: (v: string) => void, many?: boolean) => React.InputHTMLAttributes<HTMLInputElement> {
  const target = useRef<{ set: (v: string) => void; many?: boolean } | null>(null)
  useEffect(() => useDoc.subscribe((s, prev) => {
    if (s.selection === prev.selection || s.activeSheetId !== prev.activeSheetId || !target.current) return
    const { set, many } = target.current, r = s.selection.ranges
    set((many ? r : r.slice(-1)).map((x) => refText(x, s.activeSheetId, home)).join(','))
  }), [home])
  return (value, set, many) => ({
    value, spellCheck: false, className: 'mono',
    onFocus: () => { target.current = { set, many } },
    onChange: (e) => set((e.target as HTMLInputElement).value)
  })
}

export interface Task {
  busy: boolean
  error: string
  setError: (text: string) => void
  /** Run something that may fail; returns false, so it can be a dialog's onOk. */
  go: (work: () => Promise<void> | void) => false
  /** Close the dialog, if it is still the one on screen. */
  close: () => void
}
export function useTask(): Task {
  const [busy, setBusy] = useState(false), [error, setError] = useState('')
  const live = useRef(true), running = useRef(false), closing = useDialogClosing(), gone = useRef(closing)
  gone.current = closing
  useEffect(() => { live.current = true; return () => { live.current = false } }, [])
  return {
    busy, error, setError,
    go: (work) => {
      if (running.current) return false
      running.current = true
      setError('')
      setBusy(true)
      void Promise.resolve().then(work).catch((e: unknown) => { if (live.current) setError(errorText(e)) }).finally(() => { running.current = false; if (live.current) setBusy(false) })
      return false
    },
    close: () => { if (live.current && !gone.current) closeDialog() }
  }
}

export const Problem = ({ text }: { text: string }): React.JSX.Element | null => (text ? <div className="error-text" role="alert">{text}</div> : null)

/** Show a sheet or a place in it. */
export function showSheet(sheetId: string, range?: RangeAddress): void {
  useDoc.getState().setActiveSheet(sheetId)
  if (!range) return
  useDoc.getState().setSelection({ active: range.start, ranges: [range] })
  revealCell(range.start)
}

export function Check({ label, checked, onChange, disabled, title }: { label: string; checked: boolean; onChange: (v: boolean) => void; disabled?: boolean; title?: string }): React.JSX.Element {
  return <label className="check" title={title}><input type="checkbox" checked={checked} disabled={disabled} onChange={(e) => onChange(e.target.checked)} /> {label}</label>
}
export function Radio<T extends string>({ name, value, options, onChange, disabled }: { name: string; value: T; options: [T, string][]; onChange: (v: T) => void; disabled?: boolean }): React.JSX.Element {
  return <div className="row gap wrap" role="radiogroup">{options.map(([id, text]) => <label key={id} className="check"><input type="radio" name={name} checked={value === id} disabled={disabled} onChange={() => onChange(id)} /> {text}</label>)}</div>
}

/** A list to choose one line from, with the arrow keys too. */
export function Choices({ items, at, onPick, onOpen, label, height = 130, autoFocus }: { autoFocus?: boolean; items: string[]; at: number; onPick: (i: number) => void; onOpen?: () => void; label: string; height?: number }): React.JSX.Element {
  const box = useRef<HTMLDivElement>(null)
  useEffect(() => { if (autoFocus) box.current?.focus() }, [])
  useEffect(() => { box.current?.children[at]?.scrollIntoView({ block: 'nearest' }) }, [at])
  return (
    <div ref={box} className="list-box wi-list" role="listbox" aria-label={label} tabIndex={0} style={{ height }}
      onKeyDown={(e) => {
        const to = e.key === 'ArrowDown' ? at + 1 : e.key === 'ArrowUp' ? at - 1 : e.key === 'Home' ? 0 : e.key === 'End' ? items.length - 1 : null
        if (to === null || !items.length) return
        e.preventDefault()
        onPick(Math.max(0, Math.min(items.length - 1, to)))
      }}>
      {items.map((text, i) => <div key={i} role="option" aria-selected={i === at} className={`list-item ${i === at ? 'active' : ''}`} onClick={() => onPick(i)} onDoubleClick={onOpen}>{text}</div>)}
    </div>
  )
}
