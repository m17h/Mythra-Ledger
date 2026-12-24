/** A thread of comments: what was said, and writing, changing, resolving and deleting it. */
import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react'
import { momentText } from '@core/format'
import { Check, MoreHorizontal, RotateCcw, Trash2, X } from 'lucide-react'
import { postsOf } from '@core/comments'
import { mentionsOf, peopleOf, suggestPeople } from '@core/comments/mentions'
import { formatAddress } from '@core/model/address'
import type { Comment, CommentPost } from '@core/model/types'
import { focusKeeper } from '../grid/controller'
import { openMenu } from '../menus/menus'
import { useDoc } from '../state/doc'
import { useSettings } from '../state/settings'
import { modKey } from '../state/ui'
import { authorName, editPost, postComment, removePost, resolve } from './actions'
import { placeKey, setDraft, useComments, type CommentPlace } from './state'

const TIME = new Intl.DateTimeFormat('en-US', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }), DATE = new Intl.DateTimeFormat('en-US', { year: 'numeric', month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' })
export function when(date: string | undefined): string {
  const d = date ? new Date(date) : null
  return !d || Number.isNaN(d.getTime()) ? '' : (d.getFullYear() === new Date().getFullYear() ? TIME : DATE).format(d)
}
const initials = (name: string): string => { const w = name.trim().split(/\s+/); return ((w[0]?.[0] ?? '?') + (w.length > 1 ? w[w.length - 1][0] : '')).toUpperCase() }
const TINTS = ['#8661c5', '#0f6cbd', '#0e7a0d', '#b4500b', '#b01e5a', '#4f6bed', '#00727a', '#8a5a00']
export function Avatar({ name }: { name: string }): React.JSX.Element {
  let h = 0
  for (const ch of name) h = (h * 31 + ch.charCodeAt(0)) >>> 0
  return <span className="cm-avatar" style={{ background: TINTS[h % TINTS.length] }} aria-hidden="true">{initials(name)}</span>
}

/** The name being typed after an "@" right before the cursor. */
const TYPED = /(?:^|[^\p{L}\p{N}])@([^@\n]{0,40})$/u
/** Names known in the workbook that go on what was typed after an "@". */
function suggestions(text: string, caret: number): { from: number; names: string[] } | null {
  const m = TYPED.exec(text.slice(0, caret))
  if (!m || /\s$/.test(m[1])) return null
  const people = peopleOf(useDoc.getState().workbook)
  if (!people.has(authorName())) people.set(authorName(), '')
  const names = suggestPeople(people.keys(), m[1]).filter((n) => n !== m[1])
  return names.length ? { from: caret - m[1].length, names } : null
}
const Said = ({ post }: { post: CommentPost }): React.JSX.Element => {
  const out: React.ReactNode[] = []
  let at = 0
  for (const m of mentionsOf(post)) { if (m.at < at) continue; out.push(post.text.slice(at, m.at), <span key={m.at} className="cm-mention">{post.text.slice(m.at, m.at + m.length)}</span>); at = m.at + m.length }
  return <p>{out}{post.text.slice(at)}</p>
}

/** A box that grows with its text. Ctrl+Enter takes it, Escape leaves it; "@" offers the people of the workbook. */
function Writer(p: { value: string; onChange: (v: string) => void; onPost: () => void; onCancel: () => void; label: string; focus?: boolean; placeholder?: string; action: string }): React.JSX.Element {
  const box = useRef<HTMLTextAreaElement>(null)
  useLayoutEffect(() => { const el = box.current!; el.style.height = 'auto'; el.style.height = `${Math.min(200, el.scrollHeight + 2)}px` }, [p.value])
  useEffect(() => {
    if (!p.focus) return
    const el = box.current!, take = () => { el.focus({ preventScroll: true }); return true }
    take()
    el.setSelectionRange(el.value.length, el.value.length)
    // The button or menu that opened this gives the focus back to the grid right after.
    focusKeeper.current = take
    const drop = () => { if (focusKeeper.current === take) focusKeeper.current = null }, timer = window.setTimeout(drop, 150)
    return () => { window.clearTimeout(timer); drop() }
  }, [p.focus])
  const [on, setOn] = useState(!!p.focus), [offer, setOffer] = useState<{ from: number; names: string[]; at: number } | null>(null), list = useId()
  const look = () => { const el = box.current!, s = el.selectionStart === el.selectionEnd ? suggestions(el.value, el.selectionStart) : null; setOffer((o) => s && { ...s, at: o && o.names[o.at] === s.names[o.at] ? o.at : 0 }) }
  const take = (name: string) => {
    const el = box.current!, end = el.selectionStart, from = offer!.from, tail = p.value.slice(end), next = `${name}${/^\s/.test(tail) ? '' : ' '}`
    p.onChange(p.value.slice(0, from) + next + tail)
    setOffer(null)
    requestAnimationFrame(() => { el.focus({ preventScroll: true }); el.setSelectionRange(from + next.length, from + next.length) })
  }
  return (
    <div className="cm-writer">
      <textarea ref={box} rows={1} value={p.value} aria-label={p.label} placeholder={p.placeholder} maxLength={32767} role="combobox" aria-autocomplete="list" aria-expanded={!!offer} aria-controls={offer ? list : undefined} aria-activedescendant={offer ? `${list}-${offer.at}` : undefined}
        onFocus={() => setOn(true)} onBlur={() => setOffer(null)} onChange={(e) => { p.onChange(e.target.value); look() }} onClick={look} onKeyUp={(e) => { if (/^(Arrow(Left|Right)|Home|End)$/.test(e.key)) look() }}
        onKeyDown={(e) => {
          if (offer && !modKey(e)) {
            if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); const n = offer.names.length; setOffer({ ...offer, at: (offer.at + (e.key === 'ArrowDown' ? 1 : n - 1)) % n }); return }
            if (e.key === 'Enter' || e.key === 'Tab') { e.preventDefault(); take(offer.names[offer.at]); return }
            if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); setOffer(null); return }
          }
          if (e.key === 'Enter' && modKey(e)) { e.preventDefault(); p.onPost() } else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); p.onCancel() }
        }} />
      {offer && (
        <ul id={list} className="cm-people" role="listbox" aria-label="People">
          {offer.names.map((n, i) => <li key={n} id={`${list}-${i}`} role="option" aria-selected={i === offer.at} onMouseDown={(e) => { e.preventDefault(); take(n) }} onMouseEnter={() => setOffer({ ...offer, at: i })}><Avatar name={n} />{n}</li>)}
        </ul>
      )}
      {(on || !!p.value) && (
        <div className="cm-actions">
          <button className="btn" onClick={() => { setOn(false); p.onCancel() }}>Cancel</button>
          <button className="btn primary" disabled={!p.value.trim()} title={`${p.action} (Ctrl+Enter)`} onClick={p.onPost}>{p.action}</button>
        </div>
      )}
    </div>
  )
}

function Post({ place, post, first, locked }: { place: CommentPlace; post: CommentPost; first: boolean; locked: boolean }): React.JSX.Element {
  const [draft, setDraftText] = useState<string | null>(null), name = post.author ?? 'Author'
  return (
    <div className="cm-post">
      <Avatar name={name} />
      <div className="cm-post-body">
        <div className="cm-post-head">
          <b title={name}>{name}</b>
          <time dateTime={post.date} title={post.date && momentText(new Date(post.date))}>{when(post.date)}</time>
          {!locked && draft === null && (
            <button className="icon-btn cm-more" aria-label={`More for the ${first ? 'comment' : 'reply'} of ${name}`} title={`More for the ${first ? 'comment' : 'reply'} of ${name}`} aria-haspopup="menu" onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); openMenu(r.left, r.bottom + 2, [{ label: first ? 'Edit Comment' : 'Edit Reply', action: () => setDraftText(post.text) }, { label: first ? 'Delete Thread' : 'Delete Reply', action: () => removePost(place, first ? undefined : post.id) }]) }}><MoreHorizontal size={14} /></button>
          )}
        </div>
        {draft === null ? <Said post={post} /> : <Writer value={draft} onChange={setDraftText} label="Edit" focus action="Save" onCancel={() => setDraftText(null)} onPost={() => { if (!draft.trim() || !post.id) return; editPost(place, post.id, draft); setDraftText(null) }} />}
      </div>
    </div>
  )
}

export function ThreadView({ place, comment, write, active, onClose, onGo }: { place: CommentPlace; comment: Comment | undefined; /** Puts the cursor in the reply. */ write?: boolean; active?: boolean; onClose?: () => void; onGo?: () => void }): React.JSX.Element {
  const draft = useComments((s) => s.drafts[placeKey(place)] ?? ''), me = useSettings((s) => s.userName).trim() || authorName(), root = useRef<HTMLDivElement>(null)
  const cell = formatAddress(place)
  useEffect(() => { if (active) root.current?.scrollIntoView({ block: 'nearest' }) }, [active])
  const cancel = () => { setDraft(place, ''); if (!comment || onClose) onClose?.() }
  return (
    <div ref={root} className={`cm-thread${comment?.done ? ' done' : ''}${active ? ' active' : ''}`} role="group" aria-label={comment ? `Comment on ${cell}` : `New comment on ${cell}`}>
      <div className="cm-head">
        {onGo ? <button className="cm-cell" title="Go to the cell" onClick={onGo}>{cell}</button> : <span className="cm-cell">{cell}</span>}
        {comment?.done && <span className="cm-done"><Check size={12} /> Resolved</span>}
        <span className="cm-gap" />
        {comment && (comment.done
          ? <><button className="icon-btn" aria-label="Reopen" title="Reopen" onClick={() => resolve(place, false)}><RotateCcw size={14} /></button><button className="icon-btn" aria-label="Delete Thread" title="Delete Thread" onClick={() => removePost(place)}><Trash2 size={14} /></button></>
          : <button className="icon-btn" aria-label="Resolve" title="Resolve" onClick={() => resolve(place, true)}><Check size={15} /></button>)}
        {onClose && <button className="icon-btn" aria-label="Close" title="Close" onClick={onClose}><X size={14} /></button>}
      </div>
      <div className="cm-posts">{comment && postsOf(comment).map((p, i) => <Post key={p.id ?? i} place={place} post={p} first={i === 0} locked={!!comment.done} />)}</div>
      {!comment && <div className="cm-me"><Avatar name={me} /><b>{me}</b></div>}
      {!comment?.done && <Writer value={draft} onChange={(v) => setDraft(place, v)} label={comment ? 'Reply' : 'Comment'} placeholder={comment ? 'Reply, or @ to mention someone' : 'Start a comment, or @ to mention someone'} focus={write || (!comment && !onGo)} action={comment ? 'Reply' : 'Post'} onCancel={cancel} onPost={() => postComment(place, draft)} />}
    </div>
  )
}
