/**
 * One-time carry-over of user data from the app's pre-rename folder ("Cellar") to its current one
 * ("Mythra Ledger"): settings, recent files, window size, theme, Claude settings/history, AutoRecover
 * files, the custom dictionary and the renderer's saved preferences. Runs before the app is ready,
 * so nothing has opened the new profile yet. Existing files are never overwritten and the old folder is left untouched.
 */
import { cpSync, existsSync, mkdirSync, writeFileSync } from 'node:fs'
import { basename, dirname, join } from 'node:path'

export const LEGACY_NAME = 'Cellar'
const MARKER = '.migrated-from-cellar'
/** Chromium caches and locks: rebuilt on demand, and copying them can fail while another copy runs. */
const SKIP = new Set(['Cache', 'Code Cache', 'GPUCache', 'DawnCache', 'DawnGraphiteCache', 'DawnWebGPUCache', 'ShaderCache', 'GrShaderCache', 'Crashpad', 'blob_storage', 'Shared Dictionary', 'lockfile', 'SingletonLock', 'SingletonCookie', 'SingletonSocket'])

/** Copies the legacy profile next to `userData` into it. Returns true when anything was migrated. */
export function migrateLegacyUserData(userData: string, appName: string): boolean {
  // Only the default profile location; a test or tool that points userData elsewhere is left alone.
  if (basename(userData) !== appName) return false
  const legacy = join(dirname(userData), LEGACY_NAME)
  if (legacy === userData || !existsSync(legacy) || existsSync(join(userData, MARKER))) return false
  // A profile that already holds the renderer's storage is a real one: never merge into it.
  if (existsSync(join(userData, 'Local Storage'))) return false
  try {
    mkdirSync(userData, { recursive: true })
    cpSync(legacy, userData, { recursive: true, force: false, errorOnExist: false, filter: src => !SKIP.has(basename(src)) })
    writeFileSync(join(userData, MARKER), new Date().toISOString())
    return true
  } catch (error) {
    console.warn('Could not copy settings from the previous Cellar profile:', error)
    return false
  }
}
