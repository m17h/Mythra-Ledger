/** The grid of the window: one, or up to four when it is split, with the bars between them. */
import { useEffect, useMemo, useRef, useState } from 'react'
import type { SplitPanes } from '@core/model/types'
import { shownSplit } from '@core/commands/view'
import { useDoc } from '../state/doc'
import { Grid } from './Grid'
import { moveSplit, paneIds, removeSplit, toggleSplit, type PanePlace } from './panes'

/** Room the other pane keeps, whatever the file or a small window says. */
const REST = 60

export function GridPanes(): React.JSX.Element {
  const split = useDoc((s) => shownSplit((s.workbook.getSheet(s.activeSheetId) ?? s.workbook.sheets[0]).props))
  const chart = useDoc((s) => !!s.workbook.getSheet(s.activeSheetId)?.props.chartSheet)
  const box = useRef<HTMLDivElement>(null)
  const [size, setSize] = useState({ w: 0, h: 0 })
  useEffect(() => {
    const el = box.current
    if (!el || !split) return
    const measure = () => setSize({ w: el.clientWidth, h: el.clientHeight })
    measure()
    const ro = new ResizeObserver(measure)
    ro.observe(el)
    return () => ro.disconnect()
  }, [split])
  const x = split?.x && (size.w ? Math.max(20, Math.min(split.x, size.w - REST)) : split.x), y = split?.y && (size.h ? Math.max(20, Math.min(split.y, size.h - REST)) : split.y)
  const to = split?.to, places = useMemo<PanePlace[]>(() => {
    if (!split) return []
    const shown: SplitPanes = { ...(x ? { x } : {}), ...(y ? { y } : {}), to: split.to }
    return paneIds(split).map((id) => ({ id, right: id[1] === 'r', bottom: id[0] === 'b', split: shown }))
    // eslint-disable-next-line react-hooks/exhaustive-deps -- `split` is new with every change of the sheet's settings
  }, [x, y, to?.row, to?.col])
  if (!split || chart) return <Grid />
  const shape = `${x ? 'x' : ''}${y ? 'y' : ''}`
  return (
    <div className="grid-panes" ref={box} data-split={shape}>
      {places.map((p) => <Grid key={p.id + shape} place={p} />)}
      {!!x && <SplitBar axis="x" />}
      {!!y && <SplitBar axis="y" />}
    </div>
  )
}

/** Drag to move, double-click to take the split away. */
function SplitBar({ axis }: { axis: 'x' | 'y' }): React.JSX.Element {
  return <div className={`split-bar split-bar-${axis}`} role="separator" aria-label={axis === 'x' ? 'Vertical split' : 'Horizontal split'} aria-orientation={axis === 'x' ? 'vertical' : 'horizontal'} onPointerDown={(e) => dragSplit(e, axis)} onDoubleClick={() => removeSplit(axis)} />
}
/** The small handle at the end of a scrollbar: drag it into the sheet, or double-click it. */
export function SplitBox({ axis }: { axis: 'x' | 'y' }): React.JSX.Element {
  return <div className={`split-box split-box-${axis}`} title="Split" aria-hidden="true" onPointerDown={(e) => dragSplit(e, axis)} onDoubleClick={() => toggleSplit()} />
}

function dragSplit(e: React.PointerEvent<HTMLElement>, axis: 'x' | 'y'): void {
  if (e.button !== 0) return
  e.preventDefault()
  e.stopPropagation()
  const frame = e.currentTarget.closest<HTMLElement>('.grid-panes') ?? e.currentTarget.closest<HTMLElement>('.grid-wrap')!
  // Measured from the upper left grid, which starts beside the outline symbols.
  const first = (frame.querySelector<HTMLElement>('[data-pane=tl] .grid-host') ?? frame.querySelector<HTMLElement>('.grid-host'))!.getBoundingClientRect(), all = frame.getBoundingClientRect()
  const from = axis === 'x' ? e.clientX : e.clientY, start = axis === 'x' ? first.left : first.top, size = axis === 'x' ? all.right - 14 - first.left : all.bottom - 14 - first.top
  const guide = document.createElement('div')
  guide.className = `split-guide split-guide-${axis}`
  let moved = false, at = 0
  const move = (m: PointerEvent) => {
    const now = axis === 'x' ? m.clientX : m.clientY
    if (!moved && Math.abs(now - from) < 3) return
    if (!moved) { moved = true; Object.assign(guide.style, axis === 'x' ? { top: `${all.top}px`, height: `${all.height}px` } : { left: `${all.left}px`, width: `${all.width}px` }); document.body.append(guide) }
    at = Math.max(0, Math.min(size, now - start))
    guide.style[axis === 'x' ? 'left' : 'top'] = `${start + at}px`
  }
  const end = (u: Event) => {
    window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', end); window.removeEventListener('pointercancel', end); window.removeEventListener('keydown', key, true)
    guide.remove()
    if (moved && u.type === 'pointerup') moveSplit(axis, at, size)
  }
  const key = (k: KeyboardEvent) => { if (k.key === 'Escape') { k.preventDefault(); k.stopPropagation(); end(k) } }
  window.addEventListener('pointermove', move); window.addEventListener('pointerup', end); window.addEventListener('pointercancel', end); window.addEventListener('keydown', key, true)
}
