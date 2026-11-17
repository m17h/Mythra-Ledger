/**
 * Spelling dialog (Review › Spelling, F7), like Excel's: Not in Dictionary (editable), Suggestions,
 * Ignore Once / Ignore All / Add to Dictionary / Change / Change All, dictionary language, options.
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import { formatAddress } from '@core/model/address'
import { cmd as hostableCmd } from '../host/cmd'
const { setRangeInputs } = hostableCmd
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { useSettings } from '../state/settings'
import { Modal, closeDialog } from './Modal'
import { selectCell } from '../commands/nav'
import { isCellLocked } from '../editing/session'
import { SpellSession, sessionIgnored, spellCells, type Issue } from '../spell/spelling'
import { hostFor } from '../host/current'
import { docQuery } from '../host/route'
import '../styles/features.css'

interface SpellBridge {
  check(words: string[]): Promise<{ engine: 'native' | 'builtin'; misspelled: Record<string, string[]> }>
  engine(): 'native' | 'builtin'
  addToDictionary(word: string): Promise<boolean>
  languages(): Promise<{ available: string[]; current: string[]; systemManaged: boolean }>
  setLanguage(lang: string): Promise<boolean>
}
const bridge = (): SpellBridge | undefined => (window as unknown as { api?: { spell?: SpellBridge } }).api?.spell

let languageNames: Intl.DisplayNames | null = null
function languageName(tag: string): string {
  try { languageNames ??= new Intl.DisplayNames(undefined, { type: 'language' }); return `${languageNames.of(tag) ?? tag} (${tag})` } catch { return tag }
}

/** F7: run the check; shows the dialog only when something is misspelled. */
export { startSpelling } from '../spell/startSpelling'

export function SpellingDialog(): React.JSX.Element | null {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const settings = useSettings()
  const api = bridge()!
  const sheet = wb.getSheet(sheetId) ?? wb.sheets[0]
  const [engine] = useState(() => api.engine())
  const [busy, setBusy] = useState(true)
  // DocumentHost: the replica holds only visible tiles, so the sheet's text cells (and whether
  // each is locked) come from the host; Change writes keep this snapshot current.
  const hosted = useRef<{ texts: Map<string, string>; locked: Map<string, boolean> } | null>(hostFor(wb) ? { texts: new Map(), locked: new Map() } : null)
  const session = useMemo(() => {
    // The built-in dictionary loads on first use (in the main process), not at startup.
    const checker = { check: async (words: string[]) => (await api.check(words)).misspelled }
    const sel = useDoc.getState().selection
    const r = sel.ranges[sel.ranges.length - 1]
    const multi = sel.ranges.length > 1 || r.start.row !== r.end.row || r.start.col !== r.end.col
    // Locked cells on a protected sheet can't be changed by typing, so Spelling skips them too.
    const h = hosted.current
    const k = (a: { row: number; col: number }) => `${a.row},${a.col}`
    return new SpellSession(sheet, h ? [] : spellCells(sheet, sel.active, multi ? r : null), checker, { ignoreUppercase: settings.spellIgnoreUppercase, ignoreNumbers: settings.spellIgnoreNumbers, ignoreInternet: settings.spellIgnoreInternet }, sessionIgnored,
      h ? { isLocked: (a) => h.locked.get(k(a)) ?? false, textAt: (a) => h.texts.get(k(a)) ?? null } : { isLocked: (a) => isCellLocked(sheet.id, a.row, a.col) })
  }, []) // eslint-disable-line react-hooks/exhaustive-deps
  const ready = useMemo(() => {
    const h = hosted.current
    if (!h) return null
    const sel = useDoc.getState().selection
    const r = sel.ranges[sel.ranges.length - 1]
    const multi = sel.ranges.length > 1 || r.start.row !== r.end.row || r.start.col !== r.end.col
    return Promise.resolve(docQuery<{ cells: { row: number; col: number }[]; texts: string[]; locked: boolean[] }>('spellCells', { from: sel.active, within: multi ? r : null })).then((d) => {
      d.cells.forEach((a, i) => { h.texts.set(`${a.row},${a.col}`, d.texts[i]); h.locked.set(`${a.row},${a.col}`, d.locked[i]) })
      session.setCells(d.cells)
    })
  }, []) // eslint-disable-line react-hooks/exhaustive-deps
  // Closing the dialog stops a long scan.
  useEffect(() => () => session.cancel(), [session])
  // Changing an Ignore option applies to the running check, from the current word on.
  const optionKey = `${settings.spellIgnoreUppercase}${settings.spellIgnoreNumbers}${settings.spellIgnoreInternet}`
  const firstOptions = useRef(optionKey)
  useEffect(() => {
    if (optionKey === firstOptions.current) return
    firstOptions.current = optionKey
    session.setOptions({ ignoreUppercase: settings.spellIgnoreUppercase, ignoreNumbers: settings.spellIgnoreNumbers, ignoreInternet: settings.spellIgnoreInternet })
    if (issue) { session.rewind(issue); void advance() }
  }, [optionKey]) // eslint-disable-line react-hooks/exhaustive-deps
  const [issue, setIssue] = useState<Issue | null>(null)
  const [done, setDone] = useState(false)
  const [replacement, setReplacement] = useState('')
  const [choice, setChoice] = useState(0)
  const [langs, setLangs] = useState<{ available: string[]; current: string[]; systemManaged: boolean } | null>(null)
  const changeRef = useRef<HTMLButtonElement>(null)

  const write = (a: { row: number; col: number }, text: string) => {
    // Protection may have been turned on while the dialog was open.
    const h = hosted.current
    if (h ? h.locked.get(`${a.row},${a.col}`) : isCellLocked(sheet.id, a.row, a.col)) return false
    setRangeInputs(wb, sheet.id, a, [[{ value: text }]], { label: 'Spelling' })
    h?.texts.set(`${a.row},${a.col}`, text)
    return true
  }
  const advance = async () => {
    setBusy(true)
    let next: Issue | null = null
    try { if (ready) await ready; next = await session.next(write) } catch (e) {
      closeDialog()
      void useUi.getState().showMessage('Spelling', `The spelling dictionary could not be loaded. ${e instanceof Error ? e.message : ''}`)
      return
    } finally { setBusy(false) }
    if (session.isCancelled) return
    setIssue(next)
    if (!next) { setDone(true); return }
    selectCell({ row: next.row, col: next.col })
    setReplacement(next.suggestions[0] ?? next.word)
    setChoice(0)
  }
  useEffect(() => {
    void advance()
    void api.languages().then(setLangs).catch(() => setLangs(null))
  }, []) // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (!done) return
    closeDialog()
    const skipped = session.skippedLocked
    const note = skipped ? `

${skipped} locked cell${skipped === 1 ? ' was' : 's were'} skipped because the sheet is protected.` : ''
    setTimeout(() => void useUi.getState().showMessage('Mythra Ledger', "Spell check complete. You're good to go!" + note), 0)
  }, [done])

  if (!issue) return null
  const before = issue.text.slice(0, issue.start), after = issue.text.slice(issue.end)
  const change = (all: boolean) => {
    const value = replacement.trim() ? replacement : issue.word
    if (value !== issue.word) {
      const text = session.change(issue, value, all)
      if (!write(issue, text)) {
        void useUi.getState().showMessage('Mythra Ledger', "The cell you're trying to change is on a protected sheet. To make a change, unprotect the sheet.")
        session.rewind(issue)
        session.skip(issue)
      }
    }
    else if (all) session.ignore(issue)
    else session.skip(issue)
    void advance()
  }
  const addWord = async () => {
    await api.addToDictionary(issue.word).catch(() => false)
    session.ignore(issue)
    void advance()
  }
  const lang = engine === 'builtin' ? 'en-US' : langs?.current[0] ?? ''
  const label = engine === 'builtin' ? 'English (United States)' : langs?.systemManaged ? 'System language' : languageName(lang || navigator.language)
  return (
    <Modal title={`Spelling: ${label}`} width={500} cancelLabel="Cancel">
      <div className="sp-grid">
        <div>
          <div className="sp-label">Not in Dictionary:</div>
          <div className="sp-word" aria-live="polite" aria-busy={busy}>{before}<mark>{issue.word}</mark>{after}</div>
          <div className="sp-where">{sheet.name}!{formatAddress({ row: issue.row, col: issue.col })}</div>
        </div>
        <div className="sp-buttons">
          <button type="button" className="btn" onClick={() => { session.skip(issue); void advance() }}>Ignore Once</button>
          <button type="button" className="btn" onClick={() => { session.ignore(issue); void advance() }}>Ignore All</button>
          <button type="button" className="btn" onClick={() => void addWord()}>Add to Dictionary</button>
        </div>
        <div>
          <label className="sp-label" htmlFor="sp-change">Change to:</label>
          <input id="sp-change" type="text" value={replacement} spellCheck={false} onChange={(e) => setReplacement(e.target.value)} style={{ width: '100%', padding: '3px 5px', border: '1px solid var(--border-strong)', borderRadius: 3, background: 'var(--surface)', color: 'var(--text)' }}
            onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); change(false) } }} />
          <div className="sp-label" style={{ marginTop: 6 }}>Suggestions:</div>
          <div className="sp-list" role="listbox" aria-label="Suggestions" tabIndex={0}
            onKeyDown={(e) => {
              if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
                e.preventDefault()
                const n = Math.max(0, Math.min(issue.suggestions.length - 1, choice + (e.key === 'ArrowDown' ? 1 : -1)))
                setChoice(n); setReplacement(issue.suggestions[n] ?? replacement)
              } else if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); change(false) }
            }}>
            {issue.suggestions.length ? issue.suggestions.map((s, i) => (
              <div key={s} role="option" aria-selected={i === choice} className={`list-item ${i === choice ? 'active' : ''}`} onClick={() => { setChoice(i); setReplacement(s) }} onDoubleClick={() => { setReplacement(s); changeRef.current?.click() }}>{s}</div>
            )) : <div className="list-item" style={{ color: 'var(--text-muted)' }}>(No Suggestions)</div>}
          </div>
        </div>
        <div className="sp-buttons">
          <button type="button" ref={changeRef} className="btn primary" onClick={() => change(false)}>Change</button>
          <button type="button" className="btn" onClick={() => change(true)}>Change All</button>
        </div>
      </div>
      <div className="ps-row" style={{ marginTop: 10, justifyContent: 'space-between' }}>
        <label className="sp-lang">Dictionary language:
          {engine === 'builtin' ? <span className="ps-hint">English (United States), Mythra Ledger's built-in dictionary</span> : langs && !langs.systemManaged && langs.available.length ? (
            <select value={lang} onChange={(e) => void api.setLanguage(e.target.value).then(() => api.languages().then(setLangs))}>
              {[...new Set([...(lang ? [lang] : []), ...langs.available])].map((l) => <option key={l} value={l}>{languageName(l)}</option>)}
            </select>
          ) : <span className="ps-hint">{langs?.systemManaged ? 'Uses your Mac\'s spelling settings' : languageName(navigator.language)}</span>}
        </label>
      </div>
      <div className="ps-row" style={{ marginTop: 6 }}>
        <label className="print-check"><input type="checkbox" checked={settings.spellIgnoreUppercase} onChange={(e) => settings.update({ spellIgnoreUppercase: e.target.checked })} /> Ignore words in UPPERCASE</label>
        <label className="print-check"><input type="checkbox" checked={settings.spellIgnoreNumbers} onChange={(e) => settings.update({ spellIgnoreNumbers: e.target.checked })} /> Ignore words that contain numbers</label>
        <label className="print-check"><input type="checkbox" checked={settings.spellIgnoreInternet} onChange={(e) => settings.update({ spellIgnoreInternet: e.target.checked })} /> Ignore Internet and file addresses</label>
      </div>
    </Modal>
  )
}
