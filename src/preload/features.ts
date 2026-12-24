/**
 * Preload APIs for app-level features: printing / PDF, AutoRecover, spelling and the theme.
 */
import { ipcRenderer, webFrame } from 'electron'

export interface RecoveryEntry { id: string; sessionId: string; path: string | null; title: string; savedAt: number; size: number }
export interface PrintJob { pageSize?: string | { width: number; height: number }; landscape?: boolean; copies?: number }

export const printApi = {
  /** Print the page currently laid out in the print root via the system print dialog. Resolves false when cancelled. */
  print: (job: PrintJob): Promise<boolean> => ipcRenderer.invoke('print:print', job),
  /** Save the laid-out pages as a PDF (shows a save dialog). Resolves the path, or null when cancelled. */
  pdf: (options: { suggestedName?: string; openAfter?: boolean }): Promise<string | null> => ipcRenderer.invoke('print:pdf', options)
}

export const recoveryApi = {
  save: (bytes: Uint8Array, meta: { path: string | null; title: string }, lock?: string): Promise<{ savedAt: number }> => ipcRenderer.invoke('recovery:save', bytes, meta, lock),
  /** Incremental recovery snapshot through the io-host. */
  saveHost: (request: unknown, meta: { path: string | null; title: string }, lock?: string): Promise<{ savedAt?: number; error?: { code: string; message: string } | null }> => ipcRenderer.invoke('recovery:save-host', request, meta, lock),
  /**
   * Approve ONE AutoRecover snapshot written by the io-host from a direct port (the producer sends
   * { type: 'save', id, token, request } on that port). null: no io-host, use saveHost.
   */
  approveSnapshot: (meta: { path: string | null; title: string }, lock?: string): Promise<{ token: string } | null> => ipcRenderer.invoke('recovery:approve-snapshot', meta, lock),
  /** Resolves when main has committed that snapshot (await before sending more journal batches). */
  snapshotDone: (token: string): Promise<{ savedAt: number } | { error: { code: string; message: string } }> => ipcRenderer.invoke('recovery:snapshot-done', token),
  /** Append a journal batch; `fileBase` starts a journal on the saved file at that path. */
  journal: (text: string, meta: { path: string | null; title: string }, fileBase?: string, lock?: string): Promise<{ savedAt: number }> => ipcRenderer.invoke('recovery:journal', text, meta, fileBase, lock),
  clear: (): Promise<void> => ipcRenderer.invoke('recovery:clear'),
  pending: (): Promise<{ entries: RecoveryEntry[]; open: string | null }> => ipcRenderer.invoke('recovery:pending'),
  read: (id: string): Promise<{ info: RecoveryEntry; bytes: Uint8Array; journal?: string }> => ipcRenderer.invoke('recovery:read', id),
  /** This window takes over a recovered entry (its AutoRecover saves now update that entry). */
  adopt: (id: string): Promise<void> => ipcRenderer.invoke('recovery:adopt', id),
  discard: (id: string): Promise<void> => ipcRenderer.invoke('recovery:discard', id),
  openInNewWindow: (id: string): Promise<void> => ipcRenderer.invoke('recovery:open-in-new-window', id),
  /**
   * The window's DocumentHost worker failed (or hangs): main keeps this window's AutoRecover copy and
   * offers to recover it (reload) — or, for a hang, to keep waiting.
   */
  hostFailed: (info: { reason: string; hung: boolean }): Promise<{ action: 'wait' | 'recover' | 'closed' | 'gone' } | null> => ipcRenderer.invoke('recovery:host-failed', info)
}

/** True when the window's own spellchecker answers webFrame queries (macOS, Linux; not Windows' native checker). */
function nativeSpellcheck(): boolean {
  try { return webFrame.isWordMisspelled('xqzvbnwkt') } catch { return false }
}

export const spellApi = {
  /**
   * Misspelled words among `words`, with suggestions. Uses the window's spellchecker when it is
   * reachable, otherwise the bundled en-US dictionary in the main process (loaded on first use).
   */
  check: async (words: string[]): Promise<{ engine: 'native' | 'builtin'; misspelled: Record<string, string[]> }> => {
    if (nativeSpellcheck()) {
      const misspelled: Record<string, string[]> = {}
      for (const w of words) if (!(w in misspelled) && webFrame.isWordMisspelled(w)) misspelled[w] = webFrame.getWordSuggestions(w).slice(0, 8)
      return { engine: 'native', misspelled }
    }
    return { engine: 'builtin', misspelled: await ipcRenderer.invoke('spell:check', words) }
  },
  /** Which engine Review › Spelling will use. */
  engine: (): 'native' | 'builtin' => (nativeSpellcheck() ? 'native' : 'builtin'),
  addToDictionary: (word: string): Promise<boolean> => ipcRenderer.invoke('spell:add-word', word),
  languages: (): Promise<{ available: string[]; current: string[]; systemManaged: boolean }> => ipcRenderer.invoke('spell:languages'),
  setLanguage: (lang: string): Promise<boolean> => ipcRenderer.invoke('spell:set-language', lang)
}

export const themeApi = {
  set: (theme: 'light' | 'dark' | 'system'): Promise<void> => ipcRenderer.invoke('app:set-theme', theme)
}
