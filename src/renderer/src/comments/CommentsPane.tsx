/** Every comment and note of the workbook, sheet by sheet. */
import { ChevronDown, ChevronUp, Eye, EyeOff, Plus, Trash2, X } from 'lucide-react'
import { countText } from '@core/format'
import { commentsOf, type CommentAt } from '@core/comments'
import { formatAddress } from '@core/model/address'
import { cmd } from '../host/cmd'
import { goToCell } from '../audit/auditActions'
import { focusGrid } from '../grid/controller'
import { MOTION, motionState, usePresentValue } from '../motion/presence'
import { attempt } from '../objects/objectEdit'
import { useDoc } from '../state/doc'
import { editNote, newComment, step, toggleNote } from './actions'
import { samePlace, useComments, type CommentPlace } from './state'
import { Avatar, ThreadView } from './ThreadView'
import './comments.css'

/** Above this many cards per sheet the rest is a click away. */
const SHOWN = 200

export function CommentsPane(): React.JSX.Element | null {
  const open = useComments((s) => s.pane), shown = usePresentValue(open ? true : null, MOTION.base)
  if (!shown.value) return null
  return (
    <aside className="pv-pane cm-pane" data-motion="slide-right" data-state={motionState(shown.closing)} inert={shown.closing} aria-label="Comments" onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape') { e.preventDefault(); focusGrid() } }}>
      <Body />
    </aside>
  )
}

function Body(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), active = useDoc((s) => s.selection.active), sheetId = useDoc((s) => s.activeSheetId)
  useDoc((s) => s.version)
  const { tab, filter, card } = useComments(), here = { sheetId, row: active.row, col: active.col }
  const lists = wb.sheets.map((s) => ({ s, list: commentsOf(s, tab).filter((c) => tab === 'note' || filter === 'all' || !!c.comment.done === (filter === 'resolved')) })).filter((x) => x.list.length)
  const go = (p: CommentPlace) => { goToCell(p); useComments.setState({ card: tab === 'comment' ? p : null }) }
  const word = tab === 'comment' ? 'Comment' : 'Note'
  return (
    <>
      <div className="pv-pane-head"><span>Comments</span><button className="icon-btn" aria-label="Close" title="Close" onClick={() => { useComments.setState({ pane: false }); focusGrid() }}><X size={15} /></button></div>
      <div className="cm-tools">
        <div className="cm-tabs" role="tablist">{(['comment', 'note'] as const).map((t) => <button key={t} role="tab" aria-selected={tab === t} onClick={() => useComments.setState({ tab: t })}>{t === 'comment' ? 'Comments' : 'Notes'}</button>)}</div>
        <span className="cm-gap" />
        <button className="icon-btn" aria-label={`New ${word}`} title={`New ${word}`} onClick={() => (tab === 'comment' ? newComment() : editNote())}><Plus size={15} /></button>
        <button className="icon-btn" aria-label={`Previous ${word}`} title={`Previous ${word}`} onClick={() => step(tab, -1)}><ChevronUp size={15} /></button>
        <button className="icon-btn" aria-label={`Next ${word}`} title={`Next ${word}`} onClick={() => step(tab, 1)}><ChevronDown size={15} /></button>
      </div>
      {tab === 'comment' && <div className="cm-tools"><select aria-label="Which comments" value={filter} onChange={(e) => useComments.setState({ filter: e.target.value as typeof filter })}><option value="all">All comments</option><option value="open">Active</option><option value="resolved">Resolved</option></select></div>}
      <div className="cm-list">
        {!lists.length && <p className="cm-none">{tab === 'note' ? 'There are no notes in this workbook.' : filter === 'all' ? 'There are no comments in this workbook. Press Ctrl+Shift+M to write one on the active cell.' : `There are no ${filter === 'open' ? 'active' : 'resolved'} comments.`}</p>}
        {lists.map(({ s, list }) => (
          <section key={s.id} aria-label={s.name}>
            <h4>{s.name}{s.props.hidden ? ' (hidden)' : ''}</h4>
            {list.slice(0, SHOWN).map((c) => {
              const p = { sheetId: s.id, row: c.row, col: c.col }, on = samePlace(p, here)
              return tab === 'comment'
                ? <ThreadView key={c.key} place={p} comment={c.comment} active={on} write={!!card?.write && samePlace(card, p)} onGo={() => go(p)} />
                : <NoteRow key={c.key} place={p} at={c} active={on} go={() => go(p)} />
            })}
            {list.length > SHOWN && <p className="cm-none">And {countText(list.length - SHOWN)} more on this sheet: use Previous and Next.</p>}
          </section>
        ))}
      </div>
    </>
  )
}

function NoteRow({ place, at, active, go }: { place: CommentPlace; at: CommentAt; active: boolean; go: () => void }): React.JSX.Element {
  const c = at.comment, cell = formatAddress(at), name = c.author
  return (
    <div className={`cm-thread cm-note-row${active ? ' active' : ''}`} role="group" aria-label={`Note on ${cell}`}>
      <div className="cm-head">
        <button className="cm-cell" title="Go to the cell" onClick={go}>{cell}</button>
        {name && <span className="cm-by">{name}</span>}
        <span className="cm-gap" />
        <button className="icon-btn" aria-label={c.visible ? 'Hide Note' : 'Show Note'} title={c.visible ? 'Hide Note' : 'Show Note'} onClick={() => toggleNote(place)}>{c.visible ? <EyeOff size={14} /> : <Eye size={14} />}</button>
        <button className="icon-btn" aria-label="Delete Note" title="Delete Note" onClick={() => attempt(() => cmd.setNote(useDoc.getState().workbook, place.sheetId, place, ''))}><Trash2 size={14} /></button>
      </div>
      <button className="cm-note-text" title="Edit the note" onClick={() => { go(); editNote(place) }}>{name && <Avatar name={name} />}<span>{c.text}</span></button>
    </div>
  )
}
