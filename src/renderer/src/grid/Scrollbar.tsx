/**
 * Custom scrollbar (the grid's virtual scroll range exceeds browser limits).
 */
import { useRef } from 'react'

interface Props {
  orientation: 'vertical' | 'horizontal'
  /** Visible size in content px. */
  size: number
  /** Total scrollable content size in px (>= size). */
  extent: number
  pos: number
  onScroll: (pos: number) => void
  /** What stands at its end: the split box. */
  box?: React.ReactNode
}

export function Scrollbar({ orientation, size, extent, pos, onScroll, box }: Props): React.JSX.Element {
  const track = useRef<HTMLDivElement>(null)
  const dragging = useRef<{ start: number; startPos: number; trackLen: number; extent: number } | null>(null)
  const vertical = orientation === 'vertical'
  const total = Math.max(extent, size + 1)
  const ratio = size / total
  const thumbFrac = Math.max(0.04, Math.min(1, ratio))
  const posFrac = Math.max(0, Math.min(1 - thumbFrac, (pos / total)))

  const onThumbDown = (e: React.PointerEvent) => {
    e.stopPropagation()
    e.preventDefault()
    const t = track.current!.getBoundingClientRect()
    dragging.current = { start: vertical ? e.clientY : e.clientX, startPos: pos, trackLen: vertical ? t.height : t.width, extent: total }
    ;(e.target as HTMLElement).setPointerCapture(e.pointerId)
  }
  const onThumbMove = (e: React.PointerEvent) => {
    const d = dragging.current
    if (!d) return
    const delta = (vertical ? e.clientY : e.clientX) - d.start
    onScroll(Math.max(0, d.startPos + (delta / d.trackLen) * d.extent))
  }
  const onThumbUp = (e: React.PointerEvent) => {
    dragging.current = null
    try {
      ;(e.target as HTMLElement).releasePointerCapture(e.pointerId)
    } catch {
      /* ignore */
    }
  }
  const onTrackDown = (e: React.PointerEvent) => {
    const t = track.current!.getBoundingClientRect()
    const click = vertical ? (e.clientY - t.top) / t.height : (e.clientX - t.left) / t.width
    onScroll(Math.max(0, click < posFrac ? pos - size : pos + size))
  }
  const step = (dir: 1 | -1) => onScroll(Math.max(0, pos + dir * 60))

  return (
    <div className={`scrollbar scrollbar-${orientation}`}>
      {vertical && box}
      <button className="scrollbar-btn" tabIndex={-1} aria-label={vertical ? 'Scroll up' : 'Scroll left'} onPointerDown={() => step(-1)}>
        {vertical ? '▴' : '◂'}
      </button>
      <div className="scrollbar-track" ref={track} onPointerDown={onTrackDown}>
        <div
          className="scrollbar-thumb"
          style={vertical ? { top: `${posFrac * 100}%`, height: `${thumbFrac * 100}%` } : { left: `${posFrac * 100}%`, width: `${thumbFrac * 100}%` }}
          onPointerDown={onThumbDown}
          onPointerMove={onThumbMove}
          onPointerUp={onThumbUp}
        />
      </div>
      <button className="scrollbar-btn" tabIndex={-1} aria-label={vertical ? 'Scroll down' : 'Scroll right'} onPointerDown={() => step(1)}>
        {vertical ? '▾' : '▸'}
      </button>
      {!vertical && box}
    </div>
  )
}
