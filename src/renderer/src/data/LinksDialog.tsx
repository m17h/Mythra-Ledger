/** Data > Workbook Links (Edit Links): where the other workbooks are, how fresh their values are, and what to do with them. */
import { useState } from 'react'
import * as core from '@core/commands'
import { isBookLink, splitPath } from '@core/links'
import { Field, Modal } from '../dialogs/Modal'
import { docCall } from '../host/route'
import { useDocValue } from '../host/useDocValue'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { Problem, useTask } from '../whatif/parts'
import { allow, may } from './access'
import { changeSource, linkPath, linkSource, openSource, statusKey, updateLinks, useLinks } from './links'
import './data.css'

export function LinksDialog(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), version = useDoc((s) => s.version)
  const { status, busy } = useLinks()
  const { value: links } = useDocValue<core.LinkInfo[]>(() => docCall(wb, 'cmd', 'linkList', core.linkList, [], true), [wb, version], [])
  const [picked, setPicked] = useState<number[]>([0]), task = useTask()
  const chosen = links.filter((l) => picked.includes(l.index)), books = chosen.filter((l) => isBookLink(wb.links[l.index]))
  const one = books.length === 1 && chosen.length === 1 ? books[0] : null
  const off = busy || task.busy
  const place = (l: core.LinkInfo): string => (l.other ?? (linkPath(wb, wb.links[l.index]) ?? l.path))
  const state = (l: core.LinkInfo): string => {
    if (l.other) return 'Cannot be updated here'
    const known = status[statusKey(place(l))]
    if (known) return known
    if (l.missing.length) return `Error: Sheet not found: ${l.missing.join(', ')}`
    return l.unread ? 'Values not read yet' : 'Unknown'
  }
  const pick = (i: number, e: React.MouseEvent) => {
    if (e.shiftKey && picked.length) { const a = picked[0]; setPicked(Array.from({ length: Math.abs(i - a) + 1 }, (_, k) => a + (i < a ? -k : k))) }
    else if (e.ctrlKey || e.metaKey) setPicked(picked.includes(i) ? picked.filter((x) => x !== i) : [...picked, i])
    else setPicked([i])
  }
  // Choosing Update Values for a source is allowing it: its place is in the list.
  const update = () => task.go(async () => {
    await allow(wb, books.map((l) => linkSource(place(l))).filter((s) => !may(wb, s)))
    const { failed } = await updateLinks(wb, books.map((l) => l.index))
    if (failed.length) throw new Error(failed.map((f) => (f.message.includes(f.path) ? f.message : `${splitPath(f.path).file}: ${f.message}`)).join('\n'))
  })
  const breakThem = () => task.go(async () => {
    const b = await confirmBreak()
    if (b !== 'Break Links') return useUi.getState().openDialog({ type: 'editLinks' })
    await docCall(wb, 'cmd', 'breakLinks', core.breakLinks, [chosen.map((l) => l.index)])
    useUi.getState().openDialog({ type: 'editLinks' })
  })
  return (
    <Modal title="Workbook Links" width={660}>
      <div className="links-body">
        <div className="links-list" tabIndex={0} aria-label="Links" onKeyDown={(e) => {
          const to = e.key === 'ArrowDown' ? Math.max(...picked, -1) + 1 : e.key === 'ArrowUp' ? Math.min(...picked, links.length) - 1 : null
          if (to !== null) { e.preventDefault(); if (links[to]) setPicked([to]) }
          if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'a') { e.preventDefault(); setPicked(links.map((l) => l.index)) }
        }}>
          <table className="dlg-table selectable">
            <thead><tr><th>Source</th><th style={{ width: '38%' }}>Status</th></tr></thead>
            <tbody>
              {!links.length && <tr><td colSpan={2} className="muted">This workbook has no links to other workbooks.</td></tr>}
              {links.map((l) => {
                const { dir, file } = splitPath(place(l))
                return (
                  <tr key={l.index} className={picked.includes(l.index) ? 'active' : ''} aria-selected={picked.includes(l.index)} onClick={(e) => pick(l.index, e)}>
                    <td>{file || l.other}<div className="links-folder">{l.other ? 'Link to another program' : dir}</div></td>
                    <td>{state(l)}{!l.used && !l.other && <div className="links-folder">Not used by any formula</div>}</td>
                  </tr>
                )
              })}
            </tbody>
          </table>
        </div>
        <div className="links-buttons">
          <button className="btn" disabled={!books.length || off} onClick={update}>{off ? 'Updating…' : 'Update Values'}</button>
          <button className="btn" disabled={!one || off} onClick={() => task.go(async () => { await changeSource(wb, one!.index); useUi.getState().openDialog({ type: 'editLinks' }) })}>Change Source…</button>
          <button className="btn" disabled={!one || off} onClick={() => task.go(() => openSource(wb, one!.index))}>Open Source</button>
          <button className="btn" disabled={!chosen.length || off} onClick={breakThem}>Break Link</button>
        </div>
      </div>
      <Field label="When this workbook opens:">
        <select value={wb.props.updateLinks ?? 'ask'} disabled={!links.length} onChange={(e) => { const v = e.target.value; task.go(async () => { await docCall(wb, 'cmd', 'setLinkUpdates', core.setLinkUpdates, [v]) }) }}>
          <option value="ask">Ask whether to update the links</option>
          <option value="never">Do not ask, and do not update them</option>
          <option value="always">Do not ask, update them</option>
        </select>
      </Field>
      <p className="muted small">Links are only ever read once you have allowed it for this workbook, whatever is chosen here.</p>
      <Problem text={task.error} />
    </Modal>
  )
}

const confirmBreak = (): Promise<string> => useUi.getState().showMessage('Break Links', 'Formulas that use these workbooks will be replaced by the values they show now. Names that refer to them are deleted.', ['Break Links', 'Cancel'])
