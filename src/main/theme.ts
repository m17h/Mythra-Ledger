/**
 * App theme on the native side: nativeTheme.themeSource drives the window frame / title bar (dark
 * title bars on Windows 10/11, NSAppearance on macOS), native menus and dialogs, and the renderer's
 * prefers-color-scheme. The choice is mirrored to <userData>/theme.json so new windows open with
 * the right background colour before the renderer has loaded its settings (no white flash).
 */
import { app, BrowserWindow, ipcMain, nativeTheme } from 'electron'
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs'
import { join } from 'node:path'
import { ipcOwner as owner } from './security'

export type ThemeSource = 'light' | 'dark' | 'system'
const LIGHT_BG = '#f3f4f6', DARK_BG = '#1f1f1f'
const file = () => join(app.getPath('userData'), 'theme.json')
const isTheme = (v: unknown): v is ThemeSource => v === 'light' || v === 'dark' || v === 'system'

export function loadTheme(): void {
  try {
    const v = JSON.parse(readFileSync(file(), 'utf8')).theme
    if (isTheme(v)) nativeTheme.themeSource = v
  } catch { /* first launch: follow Electron's default */ }
}

export function windowBackground(): string {
  return nativeTheme.shouldUseDarkColors ? DARK_BG : LIGHT_BG
}

function apply(theme: ThemeSource): void {
  if (nativeTheme.themeSource !== theme) nativeTheme.themeSource = theme
  const bg = windowBackground()
  for (const win of BrowserWindow.getAllWindows()) if (!win.isDestroyed()) win.setBackgroundColor(bg)
}

export function registerThemeIpc(): void {
  nativeTheme.on('updated', () => { const bg = windowBackground(); for (const win of BrowserWindow.getAllWindows()) if (!win.isDestroyed()) win.setBackgroundColor(bg) })
  ipcMain.handle('app:set-theme', (event, theme: unknown) => {
    owner(event)
    if (!isTheme(theme)) return
    apply(theme)
    try { mkdirSync(app.getPath('userData'), { recursive: true }); writeFileSync(file(), JSON.stringify({ theme })) } catch { /* read-only profile */ }
  })
}
