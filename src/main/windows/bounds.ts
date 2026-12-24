import { app, BrowserWindow, screen } from 'electron'
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs'
import { join } from 'node:path'

const statePath = () => join(app.getPath('userData'), 'window-bounds.json')
export function initialBounds(): { width: number; height: number; x?: number; y?: number } {
  try {
    const b = JSON.parse(readFileSync(statePath(), 'utf8'))
    if (![b.x, b.y, b.width, b.height].every(Number.isFinite)) throw new Error('Invalid bounds')
    const area = screen.getDisplayMatching(b).workArea
    const width = Math.min(Math.max(900, b.width), area.width), height = Math.min(Math.max(600, b.height), area.height)
    return { width, height, x: Math.max(area.x, Math.min(b.x, area.x + area.width - width)), y: Math.max(area.y, Math.min(b.y, area.y + area.height - height)) }
  } catch {
    const area = screen.getPrimaryDisplay().workArea
    return { width: Math.min(1400, area.width), height: Math.min(900, area.height) }
  }
}
/** Where a file says a window was, when that is (mostly) on a screen that is here; whole and not smaller than can be used. */
export function onScreen(b: unknown): { x: number; y: number; width: number; height: number } | null {
  const { x, y, width: w, height: h } = (b ?? {}) as Record<string, number>
  if (![x, y, w, h].every((n) => Number.isFinite(n) && Math.abs(n) < 100_000) || w < 1 || h < 1) return null
  const at = { x: Math.round(x), y: Math.round(y), width: Math.round(w), height: Math.round(h) }, { workArea: area } = screen.getDisplayMatching(at)
  const seen = (from: number, size: number, start: number, room: number) => Math.min(from + size, start + room) - Math.max(from, start)
  if (seen(at.x, at.width, area.x, area.width) < Math.min(at.width, area.width) / 2 || seen(at.y, at.height, area.y, area.height) < Math.min(at.height, area.height) / 2) return null
  const width = Math.min(Math.max(480, at.width), area.width), height = Math.min(Math.max(360, at.height), area.height)
  return { width, height, x: Math.max(area.x, Math.min(at.x, area.x + area.width - width)), y: Math.max(area.y, Math.min(at.y, area.y + area.height - height)) }
}
/** A new window on the same workbook: as large, a little further down and to the right, on the screen. */
export function beside(from: BrowserWindow): { width: number; height: number; x: number; y: number } {
  const b = from.getNormalBounds(), { workArea: area } = screen.getDisplayMatching(b), step = 28
  const width = Math.min(b.width, area.width), height = Math.min(b.height, area.height)
  const at = (now: number, size: number, start: number, room: number) => (now + step + size <= start + room ? now + step : Math.max(start, start + room - size))
  return { width, height, x: at(b.x, width, area.x, area.width), y: at(b.y, height, area.y, area.height) }
}
export function rememberBounds(win: BrowserWindow): void {
  let timer: ReturnType<typeof setTimeout> | undefined
  const persist = () => {
    if (win.isDestroyed()) return
    try { mkdirSync(app.getPath('userData'), { recursive: true }); writeFileSync(statePath(), JSON.stringify(win.getNormalBounds())) } catch { /* read-only home must not crash the app */ }
  }
  const schedule = () => { clearTimeout(timer); timer = setTimeout(persist, 300) }
  win.on('resize', schedule); win.on('move', schedule)
  win.on('close', persist)
  win.on('closed', () => clearTimeout(timer))
}
