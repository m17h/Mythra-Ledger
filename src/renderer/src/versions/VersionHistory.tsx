/** File > Version History: the stored versions of this workbook, what they differ in, and taking them back. */
import { useEffect, useMemo, useRef, useState } from 'react'
import { countText } from '@core/format'
import { ExternalLink, FileClock, LoaderCircle, Lock, Pin, PinOff, Trash2, TriangleAlert } from 'lucide-react'
import type { BookDiff, SheetDiff } from '@core/versions'
import { formatAddress } from '@core/model/address'
import type { VersionInfo } from '../../../shared/versions'
import { closeBackstage } from '../backstage/Backstage'
import type { PickedCells } from '../host/versionOps'
import { useDoc } from '../state/doc'
import { errorText } from '../state/helpers'
import { useUi } from '../state/ui'
import { askRestore, closeBeside, compareWithNow, compareWithOlder, inAll, keepNow, lineRange, linesText, loadVersions, summarise, summaryText, takeCells, takeSheet, titleOf, useVersions, versionPath, versionsApi, when } from './versions'
import './versions.css'

/** Small enough to be compared as soon as it is chosen. */
const AT_ONCE = 3 * 1024 * 1024
const size = (n: number): string => (n < 1024 * 1024 ? `${Math.max(1, Math.round(n / 1024))} KB` : `${(n / 1024 / 1024).toFixed(1)} MB`)
const KIND = { save: 'Saved', original: 'Before the first change', current: 'Kept before a restore' } as const
const kindOf = (v: VersionInfo): string => (v.kind === 'current' && v.name ? 'Named by you' : KIND[v.kind])

export function VersionHistory(): React.JSX.Element {
  const { list, error } = useVersions(), wb = useDoc((s) => s.workbook), filePath = useDoc((s) => s.filePath), path = useMemo(versionPath, [wb, filePath])
  const [chosen, setChosen] = useState<string | null>(null), [busy, setBusy] = useState<string | null>(null), [failed, setFailed] = useState<string | null>(null), [done, setDone] = useState<string | null>(null)
  const alive = useRef(true)
  useEffect(() => {
    alive.current = true
    void loadVersions().then(() => summarise(() => alive.current))
    return () => { alive.current = false; closeBeside() }
  }, [path])
  /** One thing at a time; what goes wrong is said on the page. */
  const run = async (what: string, fn: () => Promise<unknown>): Promise<void> => {
    if (busy) return
    setBusy(what); setFailed(null); setDone(null)
    try { await fn() } catch (e) { if (alive.current) setFailed(errorText(e)) } finally { if (alive.current) setBusy(null) }
  }
  const change = (fn: () => Promise<unknown> | undefined) => run('Saving…', async () => { await fn(); await loadVersions() })
  const all = list?.versions ?? [], at = Math.max(0, all.findIndex((v) => v.id === chosen)), v = all[at]
  const name = async () => { const n = await askName(''); if (n) await run('Keeping this version…', () => keepNow(n)) }

  if (!path || !versionsApi()) return <div className="bs-page"><h1>Version History</h1><p>{versionsApi() ? 'Versions are kept of workbooks that are saved as .xlsx or .xlsm. Save this workbook to start its history.' : 'Version history is available in the desktop app.'}</p></div>
  return (
    <div className="bs-page vh">
      <h1>Version History</h1>
      <div className="row gap vh-top">
        <button type="button" className="btn" disabled={!!busy || !list} onClick={() => void name()}>Name Current Version…</button>
        <label className="check"><input type="checkbox" checked={!list?.off} disabled={!!busy || !list} onChange={(e) => { const off = !e.target.checked; void change(() => versionsApi()!.setOff(path, off)) }} /> Keep versions of this workbook</label>
        <span className="muted small vh-where">Kept on this computer only.</span>
      </div>
      {list && !list.limits.on && <p className="vh-note"><TriangleAlert size={14} /><span>Version history is turned off. <button type="button" className="link" onClick={() => useUi.getState().set({ backstage: 'options' })}>Turn it on in Options</button></span></p>}
      {list?.problem && <p className="vh-note"><TriangleAlert size={14} /><span>{list.problem}</span></p>}
      {(failed ?? error) && <p className="vh-note bad" role="alert"><TriangleAlert size={14} /><span>{failed ?? error}</span></p>}
      {done && <p className="vh-note good" role="status">{done}</p>}
      {!list ? !error && <p className="muted">Loading…</p> : !v ? <p className="muted">No versions yet. One is kept each time you save.</p> : (
        <div className="vh-cols">
          <div className="vh-list" role="listbox" aria-label="Versions" tabIndex={0} onKeyDown={(e) => { const to = e.key === 'ArrowDown' ? at + 1 : e.key === 'ArrowUp' ? at - 1 : -1; if (all[to]) { e.preventDefault(); setChosen(all[to].id); (e.currentTarget.children[to] as HTMLElement).scrollIntoView({ block: 'nearest' }) } }}>
            {all.map((x) => (
              <div key={x.id} role="option" aria-selected={x === v} className={x === v ? 'vh-item on' : 'vh-item'} onClick={() => setChosen(x.id)}>
                <strong>{titleOf(x)}{(x.kept || x.name) && <Pin size={11} aria-label="Kept" />}{x.encrypted && <Lock size={11} aria-label="Encrypted" />}</strong>
                <small>{x.name ? `${when(x.savedAt)} · ` : ''}{x.summary && x.summary.against !== null ? summaryText(x.summary) : kindOf(x)}</small>
              </div>
            ))}
          </div>
          <Details key={v.id} v={v} older={all[at + 1]} path={path} busy={busy} run={run} change={change} say={setDone} />
        </div>
      )}
    </div>
  )
}

const askName = (value: string): Promise<string | null> => new Promise((resolve) => useUi.getState().openDialog({ type: 'versionName', value, done: resolve }))

function Details({ v, older, path, busy, run, change, say }: { v: VersionInfo; older: VersionInfo | undefined; path: string; busy: string | null; run(what: string, fn: () => Promise<unknown>): Promise<void>; change(fn: () => Promise<unknown> | undefined): Promise<void>; say(text: string): void }): React.JSX.Element {
  const [diff, setDiff] = useState<{ with: 'now' | 'older'; d: BookDiff; sheets?: string[] } | null>(null), here = useRef(true), wb = useDoc((s) => s.workbook), [old, setOld] = useState(false)
  // Another window of the workbook, or data that was refreshed, changed it since.
  useEffect(() => { setOld(false); return wb.on((cs) => { if (cs.origin !== 'system' && !cs.trial) setOld(true) }) }, [wb, diff])
  const api = versionsApi()!
  useEffect(() => { here.current = true; if (v.size <= AT_ONCE && !v.encrypted) void compare('now'); return () => { here.current = false } }, []) // eslint-disable-line react-hooks/exhaustive-deps
  const compare = (what: 'now' | 'older') => run('Comparing…', async () => {
    if (what === 'older' && older) { const d = await compareWithOlder(v, older); if (d && here.current) setDiff({ with: 'older', d }) }
    else { const r = await compareWithNow(v); if (r && here.current) setDiff({ with: 'now', d: r.diff, sheets: r.sheets }) }
  })
  const restore = () => run('Restoring…', async () => { if (await askRestore(v)) closeBackstage() })
  const remove = async () => { if (await useUi.getState().showMessage('Delete this version?', `The version “${titleOf(v)}” will be deleted. This cannot be undone.`, ['Delete', 'Cancel']) === 'Delete') await change(() => api.remove(path, [v.id])) }
  const rename = async () => { const n = await askName(v.name ?? ''); if (n !== null) await change(() => api.update(path, v.id, { name: n })) }
  /** After something was taken over, what differs is different. */
  const took = async (text: string) => { say(text); const r = await compareWithNow(v); if (r && here.current) setDiff({ with: 'now', d: r.diff, sheets: r.sheets }) }
  const sheet = (name: string) => run('Restoring…', async () => { if (await takeSheet(v, name)) await took(useUi.getState().status ?? 'Restored.') })
  const cells = (picked: PickedCells[]) => run('Restoring…', async () => { if (await takeCells(v, picked)) await took(useUi.getState().status ?? 'Restored.') })
  return (
    <section className="vh-detail" aria-label="The chosen version">
      <h3>{titleOf(v)}</h3>
      <p className="muted small">{v.name ? `${when(v.savedAt)} · ` : ''}{kindOf(v)} · {size(v.size)}{v.encrypted ? ' · Encrypted with the password the workbook had then' : ''}</p>
      <div className="row vh-buttons">
        <button type="button" className="btn primary" disabled={!!busy} onClick={() => void restore()}>Restore…</button>
        <button type="button" className="btn" disabled={!!busy} title="Read-only, in a new window" onClick={() => void run('Opening…', () => api.open(path, v.id))}><ExternalLink size={13} /> Open</button>
        <button type="button" className="btn" disabled={!!busy} onClick={() => void rename()}>{v.name ? 'Rename…' : 'Name…'}</button>
        {!v.name && <button type="button" className="btn" disabled={!!busy} title="Never removed to save space" onClick={() => void change(() => api.update(path, v.id, { kept: !v.kept }))}>{v.kept ? <><PinOff size={13} /> Stop Keeping</> : <><Pin size={13} /> Keep Forever</>}</button>}
        <button type="button" className="btn" disabled={!!busy} onClick={() => void remove()}><Trash2 size={13} /> Delete</button>
      </div>
      <div className="row vh-with">
        <span>Compare with</span>
        <span className="vh-seg" role="group" aria-label="Compare with">
          <button type="button" aria-pressed={diff?.with === 'now'} disabled={!!busy} onClick={() => void compare('now')}>The Workbook Now</button>
          <button type="button" aria-pressed={diff?.with === 'older'} disabled={!!busy || !older} onClick={() => void compare('older')}>The Version Before</button>
        </span>
        {busy && <span className="muted small vh-busy" role="status"><LoaderCircle size={13} className="vh-spin" /> {busy}</span>}
      </div>
      {old && diff?.with === 'now' && !busy && <p className="vh-note" role="status"><TriangleAlert size={14} /><span>The workbook has changed since. <button type="button" className="link" onClick={() => void compare('now')}>Compare again</button></span></p>}
      {diff ? <Diff key={`${diff.with}${diff.d.cells}`} {...diff} busy={!!busy} onSheet={sheet} onCells={cells} /> : !busy && <p className="muted vh-empty"><FileClock size={16} /> See what is different.</p>}
    </section>
  )
}

const cellId = (s: SheetDiff, c: { row: number; col: number }): string => `${s.name}!${c.row},${c.col}`
function Diff({ with: base, d, sheets, busy, onSheet, onCells }: { with: 'now' | 'older'; d: BookDiff; sheets?: string[]; busy: boolean; onSheet(name: string): void; onCells(picked: PickedCells[]): void }): React.JSX.Element {
  const [picked, setPicked] = useState<ReadonlySet<string>>(new Set()), [name, setName] = useState(''), now = base === 'now'
  const toggle = (ids: string[], on: boolean) => { const next = new Set(picked); for (const id of ids) if (on) next.add(id); else next.delete(id); setPicked(next) }
  const changed = d.sheets, all = inAll(d), lines = linesText(all), things = [...d.other, ...(d.names.length ? [`Defined names: ${d.names.slice(0, 8).join(', ')}${d.names.length > 8 ? '…' : ''}`] : [])]
  return (
    <>
      {now && sheets && (
        <div className="row vh-take">
          <select aria-label="Sheet to restore" value={name} disabled={busy} onChange={(e) => setName(e.target.value)}><option value="">Restore one sheet…</option>{sheets.map((s) => <option key={s}>{s}</option>)}</select>
          <button type="button" className="btn" disabled={busy || !name} onClick={() => onSheet(name)}>Restore Sheet</button>
          <button type="button" className="btn" disabled={busy || !picked.size} onClick={() => onCells(d.sheets.flatMap((s) => { const cells = s.changes.filter((c) => picked.has(cellId(s, c))).map(({ row, col, from }) => ({ row, col, ...(from ? { from } : {}) })); return cells.length ? [{ sheet: s.name, ...(s.was ? { was: s.was } : {}), cells }] : [] }))}>Restore Selected Cells{picked.size ? ` (${picked.size})` : ''}</button>
        </div>
      )}
      <p className="vh-sum">{!changed.length && !things.length ? 'Nothing is different.' : <>{d.cells || d.formats || lines.length || changed.some((s) => s.change !== 'changed') ? <><strong>{countText(d.cells)} {d.cells === 1 ? 'cell' : 'cells'}</strong> with other contents{d.formats ? `, ${countText(d.formats)} with another format` : ''}{lines.map((l) => `, ${l}`).join('')}.</> : 'The cells are the same.'}</>}</p>
      {things.length > 0 && <ul className="vh-things">{things.map((t) => <li key={t}>{t}</li>)}</ul>}
      <div className="vh-diff">
        {changed.map((s) => {
          const ids = s.changes.map((c) => cellId(s, c)), can = now && s.change === 'changed'
          return (
            <details key={s.name} open={changed.length <= 5}>
              <summary>{can && ids.length > 0 && <input type="checkbox" aria-label={`All cells of ${s.name}`} checked={ids.every((i) => picked.has(i))} onClick={(e) => e.stopPropagation()} onChange={(e) => toggle(ids, e.target.checked)} />}<strong>{s.name}</strong>{s.was && <span className="muted"> was “{s.was}”</span>}<span className="muted"> · {s.change === 'added' ? (now ? 'only in the workbook now' : 'added') : s.change === 'removed' ? (now ? 'only in this version' : 'removed') : [...(s.cells ? [`${countText(s.cells)} ${s.cells === 1 ? 'cell' : 'cells'}`] : []), ...(s.formats ? [`${countText(s.formats)} ${s.formats === 1 ? 'format' : 'formats'}`] : []), ...linesText(s), ...(s.other.length ? [`${countText(s.other.length)} other`] : [])].join(', ') || 'renamed'}</span></summary>
              {(s.lines.length > 0 || s.other.length > 0) && (
                <ul className="vh-things">
                  {s.lines.map((l) => <li key={`${l.axis}${l.change}${l.at}`}>{l.axis === 'row' ? (l.count === 1 ? 'Row' : 'Rows') : l.count === 1 ? 'Column' : 'Columns'} {lineRange(l)} {l.change}{l.text && <span className="muted">: {l.text}{l.count > 1 ? '…' : ''}</span>}</li>)}
                  {s.other.map((t) => <li key={t}>{t}</li>)}
                </ul>
              )}
              {s.changes.length > 0 && (
                <table>
                  <thead><tr>{can && <th />}<th>Cell</th><th>{now ? 'This version' : 'Before'}</th><th>{now ? 'Now' : 'This version'}</th></tr></thead>
                  <tbody>{s.changes.map((c, i) => (
                    <tr key={ids[i]}>{can && <td><input type="checkbox" aria-label={formatAddress(c)} checked={picked.has(ids[i])} onChange={(e) => toggle([ids[i]], e.target.checked)} /></td>}<td title={c.from ? `Was ${formatAddress(c.from)}` : undefined}>{formatAddress(c)}</td><td className="vh-was">{c.was ?? <i>empty</i>}</td><td className="vh-now">{c.now ?? <i>empty</i>}</td></tr>
                  ))}</tbody>
                </table>
              )}
            </details>
          )
        })}
        {d.more > 0 && <p className="muted small">and {countText(d.more)} more cells</p>}
      </div>
    </>
  )
}
