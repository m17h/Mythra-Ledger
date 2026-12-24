/**
 * Document Recovery pane (Excel-style): after a crash or forced quit, lists the AutoRecover copies
 * left behind so the user can open (then save) or discard each one. Slides in from the left.
 */
import { useEffect, useState } from 'react'
import { FileSpreadsheet, X } from 'lucide-react'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { MOTION, motionState, usePresence } from '../motion/presence'
import { loadRecovered, startAutoRecover } from './autorecover'
import { stripExtension } from '../../../shared/fileTypes'
import { openPending } from '../versions/versions'
import '../styles/features.css'

interface Entry { id: string; path: string | null; title: string; savedAt: number; size: number }
interface Bridge {
  pending(): Promise<{ entries: Entry[]; open: string | null }>
  discard(id: string): Promise<void>
  openInNewWindow(id: string): Promise<void>
}
const bridge = (): Bridge | undefined => (window as unknown as { api?: { recovery?: Bridge } }).api?.recovery

function when(ms: number): string {
  const d = new Date(ms), today = new Date()
  const time = d.toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' })
  return d.toDateString() === today.toDateString() ? `Today, ${time}` : `${d.toLocaleDateString()} ${time}`
}

/** The current window holds nothing worth keeping (a fresh, unsaved, unedited workbook). */
function pristine(): boolean {
  const st = useDoc.getState()
  return !st.dirty && !st.filePath && !st.workbook.canUndo && st.workbook.sheets.every((s) => s.cells.size === 0)
}

export function RecoveryPane(): React.JSX.Element | null {
  const [entries, setEntries] = useState<Entry[]>([])
  const [open, setOpen] = useState(false)
  const [busy, setBusy] = useState<string | null>(null)
  const { mounted, closing } = usePresence(open, MOTION.base)

  useEffect(() => {
    startAutoRecover()
    // The window was opened to look at an older version (File > Version History).
    void openPending().catch((e) => void useUi.getState().showMessage('Version History', e instanceof Error ? e.message : String(e)))
    const api = bridge()
    if (!api) return
    void api.pending().then(async (r) => {
      if (r.open) {
        if (!await loadRecovered(r.open)) void useUi.getState().showMessage('Document Recovery', 'The recovered file was not opened. It is kept, and offered again the next time Mythra Ledger starts.')
      }
      if (r.entries.length) { setEntries(r.entries); setOpen(true) }
    }).catch((e) => {
      console.warn('Document Recovery', e)
      // The recovered copy is kept (it was not adopted); it shows again in Document Recovery next time.
      void useUi.getState().showMessage('Document Recovery', `The recovered file could not be opened. ${e instanceof Error ? e.message : ''}`)
    })
  }, [])

  const remove = (id: string) => setEntries((list) => {
    const next = list.filter((e) => e.id !== id)
    if (!next.length) setOpen(false)
    return next
  })
  const openEntry = async (e: Entry) => {
    const api = bridge()
    if (!api || busy) return
    setBusy(e.id)
    try {
      if (pristine()) {
        if (!await loadRecovered(e.id)) return
      } else await api.openInNewWindow(e.id)
      remove(e.id)
    } catch (err) {
      void useUi.getState().showMessage('Document Recovery', err instanceof Error ? err.message : String(err))
    } finally {
      setBusy(null)
    }
  }
  const discard = async (e: Entry) => {
    await bridge()?.discard(e.id).catch(() => {})
    remove(e.id)
  }
  const close = async () => {
    if (entries.length) {
      const answer = await useUi.getState().showMessage('Document Recovery', `Do you want to keep the recovered file${entries.length === 1 ? '' : 's'} to view later?\n\nIf you discard ${entries.length === 1 ? 'it' : 'them'}, the changes that weren't saved are lost.`, ['Keep', 'Discard', 'Cancel'])
      if (answer === 'Cancel') return
      if (answer === 'Discard') for (const e of entries) await bridge()?.discard(e.id).catch(() => {})
    }
    setOpen(false)
  }

  if (!mounted) return null
  return (
    <aside className="recovery-pane" data-motion="slide-left" data-state={motionState(closing)} inert={closing} aria-label="Document Recovery">
      <div className="recovery-head">
        <h2>Document Recovery</h2>
        <button type="button" className="icon-btn" aria-label="Close Document Recovery" title="Close" onClick={() => void close()}><X size={14} /></button>
      </div>
      <p className="recovery-intro">Mythra Ledger has recovered the following file{entries.length === 1 ? '' : 's'}. Save the ones you wish to keep.</p>
      <div className="recovery-label">Available files</div>
      <ul className="recovery-list">
        {entries.map((e) => (
          <li key={e.id} className="recovery-item">
            <button type="button" className="recovery-open" disabled={busy !== null} onClick={() => void openEntry(e)} title={e.path ? `Recovered from ${e.path}` : 'Open the recovered workbook'}>
              <FileSpreadsheet size={22} strokeWidth={1.5} />
              <span>
                <strong>{stripExtension(e.title)} [AutoRecovered]</strong>
                <small>Version created from the last AutoRecover</small>
                <small>{when(e.savedAt)}</small>
              </span>
            </button>
            <div className="recovery-actions">
              <button type="button" className="btn" disabled={busy !== null} onClick={() => void openEntry(e)}>{busy === e.id ? 'Opening…' : 'Open'}</button>
              <button type="button" className="btn" disabled={busy !== null} onClick={() => void discard(e)}>Discard</button>
            </div>
          </li>
        ))}
      </ul>
      <p className="recovery-note">Opened files are marked as unsaved. Use Save to keep them; your original files were not changed.</p>
      <div className="recovery-foot"><button type="button" className="btn primary" onClick={() => void close()}>Close</button></div>
    </aside>
  )
}
