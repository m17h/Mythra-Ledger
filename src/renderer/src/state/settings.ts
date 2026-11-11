/**
 * App-wide preferences (File › Options). Stored per user in localStorage; never written into
 * workbooks. Per-sheet view switches (e.g. View › Gridlines) still live on the sheet itself.
 */
import { create } from 'zustand'

export interface Settings {
  /** Draw cell gridlines. Off hides them on every sheet without changing the file. */
  showGridlines: boolean
  /** Turn off opening/closing animations. */
  reduceMotion: boolean
}

const KEY = 'cellar.settings'
const DEFAULTS: Settings = { showGridlines: true, reduceMotion: false }

function load(): Settings {
  try {
    const raw = JSON.parse(localStorage.getItem(KEY) ?? '{}') as Partial<Settings>
    return {
      showGridlines: typeof raw.showGridlines === 'boolean' ? raw.showGridlines : DEFAULTS.showGridlines,
      reduceMotion: typeof raw.reduceMotion === 'boolean' ? raw.reduceMotion : DEFAULTS.reduceMotion
    }
  } catch {
    return { ...DEFAULTS }
  }
}

function applyToDocument(s: Settings): void {
  if (typeof document !== 'undefined') document.documentElement.toggleAttribute('data-reduce-motion', s.reduceMotion)
}

export const useSettings = create<Settings & { update(patch: Partial<Settings>): void }>((set, get) => {
  const initial = typeof localStorage === 'undefined' ? { ...DEFAULTS } : load()
  applyToDocument(initial)
  return {
    ...initial,
    update(patch) {
      set(patch)
      const { update: _u, ...plain } = get()
      try { localStorage.setItem(KEY, JSON.stringify(plain)) } catch { /* storage unavailable */ }
      applyToDocument(plain)
    }
  }
})
