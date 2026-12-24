/**
 * App-wide preferences (File › Options). Stored per user in localStorage; never written into
 * workbooks. Per-sheet view switches (e.g. View › Gridlines) still live on the sheet itself.
 * Mirrors Quill's settings (theme, Quick Access Toolbar, Reduce animations).
 */
import { create } from 'zustand'
import { DEFAULT_ERROR_RULES } from '@core/commands/errorCheck'
import { applyRegion, loadRegion, type RegionSetting } from './region'

export type ErrorRuleSettings = Record<keyof typeof DEFAULT_ERROR_RULES, boolean>

export type Theme = 'light' | 'dark' | 'system'

export interface Settings {
  /** Draw cell gridlines. Off hides them on every sheet without changing the file. */
  showGridlines: boolean
  /** Turn off opening/closing animations. */
  reduceMotion: boolean
  /** Office theme: Light, Dark, or follow the operating system. */
  theme: Theme
  /** Command ids shown in the title bar's Quick Access Toolbar, in order. */
  qat: string[]
  /** Save AutoRecover information while a workbook has unsaved changes. */
  autoRecover: boolean
  /** AutoRecover interval in minutes (1–120). */
  autoRecoverMinutes: number
  /** Spelling options (Review › Spelling › Options). */
  spellIgnoreUppercase: boolean
  spellIgnoreNumbers: boolean
  spellIgnoreInternet: boolean
  /** Tables take in rows and columns typed or pasted next to them. */
  tableAutoExpand: boolean
  /** A formula entered in a table column fills the whole column. */
  tableAutoFill: boolean
  /** Pointing at a table while writing a formula inserts Table1[Column] instead of A1 references. */
  tableNamesInFormulas: boolean
  /** Look for errors in the background: green triangles in the cells' corners. */
  errorChecking: boolean
  /** What counts as an error (Formulas > Error Checking > Options). */
  errorRules: ErrorRuleSettings
  /** The name comments and notes are signed with (File > Options); empty: "Author". */
  userName: string
  /** Offer paste options beside pasted cells. */
  showPasteOptions: boolean
  /** Offer Quick Analysis at the corner of a selection with data. */
  showQuickAnalysis: boolean
  /** How numbers, dates and formulas are typed and shown (state/region.ts). */
  region: RegionSetting
  /** Experimental: run the document (workbook, engine, undo) in a background thread. Applies to new windows. */
  docHost: boolean
}

const KEY = 'cellar.settings'
export const DEFAULT_QAT = ['file.new', 'file.open', 'file.save', 'edit.undo', 'edit.redo']
export const DEFAULTS: Settings = {
  showGridlines: true, reduceMotion: false, theme: 'light', qat: DEFAULT_QAT, autoRecover: true, autoRecoverMinutes: 2,
  spellIgnoreUppercase: true, spellIgnoreNumbers: true, spellIgnoreInternet: true, docHost: false,
  tableAutoExpand: true, tableAutoFill: true, tableNamesInFormulas: true,
  errorChecking: true, errorRules: { ...DEFAULT_ERROR_RULES }, showPasteOptions: true, showQuickAnalysis: true, userName: '', region: { tag: '' }
}

const bool = (v: unknown, d: boolean) => (typeof v === 'boolean' ? v : d)
export const clampMinutes = (v: unknown): number => {
  const n = Math.round(Number(v))
  return Number.isFinite(n) ? Math.min(120, Math.max(1, n)) : DEFAULTS.autoRecoverMinutes
}

function loadRules(raw: unknown): ErrorRuleSettings {
  const given = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>
  const out = { ...DEFAULT_ERROR_RULES } as ErrorRuleSettings
  for (const k of Object.keys(out) as (keyof ErrorRuleSettings)[]) out[k] = bool(given[k], out[k])
  return out
}

export function loadSettings(storage: Pick<Storage, 'getItem'> | undefined = globalThis.localStorage): Settings {
  try {
    const raw = JSON.parse(storage?.getItem(KEY) ?? '{}') as Partial<Record<keyof Settings, unknown>>
    if (!raw || typeof raw !== 'object') return { ...DEFAULTS }
    return {
      showGridlines: bool(raw.showGridlines, DEFAULTS.showGridlines),
      reduceMotion: bool(raw.reduceMotion, DEFAULTS.reduceMotion),
      theme: raw.theme === 'dark' || raw.theme === 'system' || raw.theme === 'light' ? raw.theme : DEFAULTS.theme,
      qat: Array.isArray(raw.qat) ? [...new Set(raw.qat.filter((x): x is string => typeof x === 'string'))].slice(0, 30) : [...DEFAULTS.qat],
      autoRecover: bool(raw.autoRecover, DEFAULTS.autoRecover),
      autoRecoverMinutes: raw.autoRecoverMinutes === undefined ? DEFAULTS.autoRecoverMinutes : clampMinutes(raw.autoRecoverMinutes),
      spellIgnoreUppercase: bool(raw.spellIgnoreUppercase, DEFAULTS.spellIgnoreUppercase),
      spellIgnoreNumbers: bool(raw.spellIgnoreNumbers, DEFAULTS.spellIgnoreNumbers),
      spellIgnoreInternet: bool(raw.spellIgnoreInternet, DEFAULTS.spellIgnoreInternet),
      region: loadRegion(raw.region),
      docHost: bool(raw.docHost, DEFAULTS.docHost),
      tableAutoExpand: bool(raw.tableAutoExpand, DEFAULTS.tableAutoExpand),
      tableAutoFill: bool(raw.tableAutoFill, DEFAULTS.tableAutoFill),
      tableNamesInFormulas: bool(raw.tableNamesInFormulas, DEFAULTS.tableNamesInFormulas),
      errorChecking: bool(raw.errorChecking, DEFAULTS.errorChecking),
      errorRules: loadRules(raw.errorRules),
      userName: typeof raw.userName === 'string' ? raw.userName.slice(0, 100) : storage?.getItem('cellar.author') ?? DEFAULTS.userName,
      showPasteOptions: bool(raw.showPasteOptions, DEFAULTS.showPasteOptions),
      showQuickAnalysis: bool(raw.showQuickAnalysis, DEFAULTS.showQuickAnalysis)
    }
  } catch {
    return { ...DEFAULTS }
  }
}

/** Resolve "system" against the OS appearance. */
export function resolvedTheme(theme: Theme): 'light' | 'dark' {
  if (theme !== 'system') return theme
  return globalThis.matchMedia?.('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'
}

let lastNativeTheme: Theme | null = null
function applyToDocument(s: Settings): void {
  applyRegion(s.region)
  if (typeof document === 'undefined') return
  document.documentElement.toggleAttribute('data-reduce-motion', s.reduceMotion)
  const next = resolvedTheme(s.theme)
  if (document.documentElement.dataset.theme !== next) document.documentElement.dataset.theme = next
  // The window frame, native menus/dialogs and new-window background follow the same choice.
  if (lastNativeTheme !== s.theme) {
    lastNativeTheme = s.theme
    void (globalThis as { api?: { theme?: { set(t: Theme): Promise<void> } } }).api?.theme?.set(s.theme).catch(() => {})
  }
}

export const useSettings = create<Settings & { update(patch: Partial<Settings>): void }>((set, get) => {
  const initial = typeof localStorage === 'undefined' ? { ...DEFAULTS } : loadSettings()
  applyToDocument(initial)
  return {
    ...initial,
    update(patch) {
      if (patch.autoRecoverMinutes !== undefined) patch = { ...patch, autoRecoverMinutes: clampMinutes(patch.autoRecoverMinutes) }
      set(patch)
      const { update: _u, ...plain } = get()
      try { localStorage.setItem(KEY, JSON.stringify(plain)) } catch { /* storage unavailable */ }
      applyToDocument(plain)
    }
  }
})

// "Use system setting" follows OS changes live; other windows follow changes made in this one.
if (typeof window !== 'undefined') {
  window.matchMedia?.('(prefers-color-scheme: dark)').addEventListener?.('change', () => applyToDocument(useSettings.getState()))
  window.addEventListener?.('storage', (e) => {
    if (e.key !== KEY) return
    const next = loadSettings()
    useSettings.setState(next)
    applyToDocument(next)
  })
}
