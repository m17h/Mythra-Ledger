/** What the objects of the active sheet show of cells, kept while it does not change. */
import { useMemo, useRef } from 'react'
import { hasLive, liveData, NO_LIVE, type LiveData } from '@core/shapes/live'
import type { CellsPicture } from '@core/shapes/render'
import type { Sheet } from '@core/model/sheet'
import type { Workbook } from '@core/model/workbook'
import { hostFor } from '../host/current'
import { docQuery, isPromise, type Maybe } from '../host/route'
import { hydrationKey, useDocValue } from '../host/useDocValue'
import { cellsPicture } from '../print/cellsPicture'

const parsed = <T,>(v: T, kept: React.MutableRefObject<{ text: string; v: T } | null>): T => {
  const text = JSON.stringify(v)
  if (kept.current?.text !== text) kept.current = { text, v }
  return kept.current.v
}
export function useLive(wb: Workbook, sheet: Sheet | undefined, version: number): LiveData {
  const on = !!sheet && hasLive(sheet), kept = useRef<{ text: string; v: LiveData } | null>(null)
  const { value } = useDocValue<LiveData>(() => (!on ? NO_LIVE : hostFor(wb) ? docQuery<LiveData>('objectData', { sheetId: sheet.id }) : liveData(wb, sheet)), [wb, sheet, on, on ? hydrationKey(wb, sheet.id, [], version) : 0, on ? sheet.props.shapes : null], NO_LIVE)
  return on ? parsed(value, kept) : NO_LIVE
}

type Pictures = Record<string, CellsPicture>
const NONE: Pictures = {}
/** The cells linked pictures show, by reference. */
export function usePictures(wb: Workbook, sheet: Sheet | undefined, version: number): Pictures {
  const images = sheet?.props.images, refs = useMemo(() => [...new Set((images ?? []).flatMap((i) => (i.source ? [i.source] : [])))], [images]), key = refs.join('|'), kept = useRef(new Map<string, CellsPicture>())
  const { value } = useDocValue<Pictures>((): Maybe<Pictures> => {
    if (!sheet || !refs.length) return NONE
    const all = refs.map((r) => cellsPicture(wb, sheet, r, version)), make = (list: (CellsPicture | null)[]) => Object.fromEntries(refs.flatMap((r, i) => (list[i] ? [[r, list[i]!]] : [])))
    return all.some(isPromise) ? Promise.all(all).then(make) : make(all as (CellsPicture | null)[])
  }, [wb, sheet, key, key ? hydrationKey(wb, sheet!.id, [], version) : 0], NONE)
  // The same picture stays the same object.
  for (const [r, c] of Object.entries(value)) { const was = kept.current.get(r); if (!was || was.html !== c.html || was.w !== c.w || was.h !== c.h) kept.current.set(r, c) }
  return useMemo(() => (value === NONE ? NONE : Object.fromEntries(Object.keys(value).map((r) => [r, kept.current.get(r)!]))), [value])
}
