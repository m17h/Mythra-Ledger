/**
 * React hook for values computed from the whole document (host/route.ts). With the flag off the
 * value is computed synchronously during render, exactly as before; on the DocumentHost it
 * resolves asynchronously and the previous value is kept meanwhile (no flicker).
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import type { RangeAddress } from '@core/model/address'
import type { Workbook } from '@core/model/workbook'
import { hostFor } from './current'
import { isPromise, resolveNow, type Maybe } from './route'

export function useDocValue<T>(compute: () => Maybe<T>, deps: unknown[], initial: T): { value: T; pending: boolean } {
  const r = useMemo(() => resolveNow(compute()), deps) // eslint-disable-line react-hooks/exhaustive-deps
  const last = useRef<T>(initial)
  const [, setTick] = useState(0)
  const settled = useRef<{ r: unknown; v: T } | null>(null)
  useEffect(() => {
    if (!isPromise(r)) return
    let live = true
    r.then((v) => {
      if (!live) return
      settled.current = { r, v }
      last.current = v
      setTick((t) => t + 1)
    }, () => {})
    return () => { live = false }
  }, [r])
  if (!isPromise(r)) {
    last.current = r
    return { value: r, pending: false }
  }
  if (settled.current?.r === r) return { value: settled.current.v, pending: false }
  return { value: last.current, pending: true }
}

/**
 * Keep `ranges` of a sheet hydrated in the replica while mounted (dialogs and previews that read
 * cells synchronously during render). Returns true once the cells are there (always, flag off).
 */
/**
 * Key for useHydrated: the document's revision (host commits), epoch, sheet and ranges — NOT the
 * UI's repaint version, which also moves when hydrated tiles arrive (keying by it re-hydrates
 * forever). Flag off: the document version.
 */
export function hydrationKey(wb: Workbook, sheetId: string | undefined, ranges: RangeAddress[], version: number): string {
  const host = hostFor(wb)
  const rev = host ? `${host.epoch}.${host.revision}` : String(version)
  return `${sheetId ?? ''}|${ranges.map((r) => `${r.start.row},${r.start.col},${r.end.row},${r.end.col}`).join(';')}|${rev}`
}

export function useHydrated(wb: Workbook, sheetId: string | undefined, ranges: RangeAddress[], key: string): boolean {
  const host = hostFor(wb)
  const need = !!host && !host.fullMirror && !!sheetId && ranges.length > 0
  const [readyKey, setReadyKey] = useState<string | null>(null)
  useEffect(() => {
    if (!need || !host || !sheetId) return
    let live = true
    const pending = ranges.map((r) => host.hydrate(sheetId, r))
    void Promise.all(pending).then(() => { if (live) setReadyKey(key) }, () => { if (live) setReadyKey(key) })
    return () => {
      live = false
      for (const p of pending) void p.then((release) => release(), () => {})
    }
  }, [need, key]) // eslint-disable-line react-hooks/exhaustive-deps
  return !need || readyKey === key
}
