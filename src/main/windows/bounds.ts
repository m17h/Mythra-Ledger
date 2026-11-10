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
