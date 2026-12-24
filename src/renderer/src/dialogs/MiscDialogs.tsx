/**
 * Smaller dialogs: message box, Go To, Sort, Name Manager, row/col size,
 * Paste Special, Insert Function, Hyperlink, Comment, Unhide sheet, Insert/Delete cells.
 */
import { useMemo, useState } from 'react'
import { colToLetters, formatRange, MAX_COLS, MAX_ROWS, quoteSheetName, type RangeAddress } from '@core/model/address'
import { cmd, objectsCmd } from '../host/cmd'
import type * as cmdTypes from '@core/commands'
import type { DefinedName, ImageDef, SortKey } from '@core/model/types'
import { selectedObject } from '../objects/state'
import { listFunctions } from '@core/engine'
import { useDoc } from '../state/doc'
import { useUi, type DialogState } from '../state/ui'
import { Field, Modal, closeDialog, useDialogClosing } from './Modal'
import { ctx, goToReference } from '../commands/actions'
import type { CellValue } from '@core/model/types'
import { useDocValue } from '../host/useDocValue'
import { docQuery } from '../host/route'
import { pasteClipboard, pasteInternal } from '../clipboard/clipboard'
import { beginEdit } from '../editing/session'
import { clipToUsed } from '../grid/selection'
import { trapTabKey } from './focus'
import { motionState } from '../motion/presence'

export function MessageDialog({ d }: { d: Extract<DialogState, { type: 'message' }> }): React.JSX.Element {
  const buttons = d.buttons ?? ['OK']
  const closing = useDialogClosing()
  const done = (b: string) => {
    closeDialog()
    d.onResult?.(b)
  }
  return (
    <div className="modal-backdrop" data-motion="fade" data-state={motionState(closing)} inert={closing}>
      <div
        className="modal message"
        role="alertdialog"
        data-motion="dialog"
        data-state={motionState(closing)}
        aria-modal="true"
        aria-label={d.title}
        style={{ width: 400 }}
        onKeyDown={(e) => {
          e.stopPropagation()
          trapTabKey(e, e.currentTarget)
          if (e.key === 'Escape') done(buttons.includes('Cancel') ? 'Cancel' : buttons[buttons.length - 1])
        }}
      >
        <div className="modal-title">
          <span>{d.title}</span>
        </div>
        <div className="modal-body message-body">{d.message}</div>
        <div className="modal-footer">
          {buttons.map((b, i) => (
            <button key={b} className={`btn ${i === 0 ? 'primary' : ''}`} autoFocus={i === 0} onClick={() => done(b)}>
              {b}
            </button>
          ))}
        </div>
      </div>
    </div>
  )
}

export function SizeDialog({ axis }: { axis: 'row' | 'col' }): React.JSX.Element {
  const { sheet, wb, sheetId, sel } = ctx()
  const px = axis === 'row' ? sheet.rowHeight(sel.active.row) || sheet.props.defaultRowHeight : sheet.colWidth(sel.active.col) || sheet.props.defaultColWidth
  // Excel units: row height in points, column width in characters
  const initial = axis === 'row' ? +(px * 0.75).toFixed(2) : +Math.max(0, (px - 5) / 7).toFixed(2)
  const [v, setV] = useState(String(initial))
  return (
    <Modal
      title={axis === 'row' ? 'Row Height' : 'Column Width'}
      width={300}
      onOk={() => {
        const n = parseFloat(v)
        if (!isFinite(n) || n < 0 || (axis === 'row' ? n > 409 : n > 255)) {
          void useUi.getState().showMessage('Mythra Ledger', axis === 'row' ? 'Row height must be between 0 and 409.' : 'Column width must be between 0 and 255.')
          return false
        }
        const size = axis === 'row' ? Math.round(n / 0.75) : Math.round(n * 7 + 5)
        wb.transact(axis === 'row' ? 'Row height' : 'Column width', () => {
          for (const r of sel.ranges) {
            if (axis === 'row') cmd.setRowHeights(wb, sheetId, r.start.row, r.end.row, size)
            else cmd.setColWidths(wb, sheetId, r.start.col, r.end.col, n === 0 ? 0 : size)
          }
        })
      }}
    >
      <Field label={axis === 'row' ? 'Row height (points):' : 'Column width (characters):'} inline>
        <input autoFocus value={v} onChange={(e) => setV(e.target.value)} style={{ width: 80 }} />
      </Field>
    </Modal>
  )
}

export function InsertFunctionDialog({ initial }: { initial?: string }): React.JSX.Element {
  const all = useMemo(() => {
    try {
      return [...listFunctions()].sort((a, b) => a.name.localeCompare(b.name))
    } catch {
      return []
    }
  }, [])
  const categories = useMemo(() => ['All', ...[...new Set(all.map((f) => f.category))].sort()], [all])
  const [cat, setCat] = useState(initial && categories.includes(initial) ? initial : 'All')
  const [q, setQ] = useState('')
  const list = all.filter((f) => (cat === 'All' || f.category === cat) && (!q || f.name.toLowerCase().includes(q.toLowerCase()) || f.description.toLowerCase().includes(q.toLowerCase())))
  const [sel, setSel] = useState<string | null>(null)
  const chosen = list.find((f) => f.name === sel) ?? list[0]
  const insert = (name: string) => {
    closeDialog()
    const ui = useUi.getState()
    const e = ui.editing
    if (e) {
      const t = e.text.startsWith('=') ? e.text.slice(0, e.selStart) + name + '(' + e.text.slice(e.selEnd) : '=' + name + '('
      const c = e.text.startsWith('=') ? e.selStart + name.length + 1 : name.length + 2
      ui.patchEditing({ text: t, selStart: c, selEnd: c, point: null })
    } else setTimeout(() => beginEdit({ text: `=${name}(`, mode: 'enter' }), 0)
    return false
  }
  return (
    <Modal title="Insert Function" width={520} onOk={() => (chosen ? insert(chosen.name) : true)}>
      <Field label="Search for a function:">
        <input autoFocus value={q} onChange={(e) => setQ(e.target.value)} placeholder="Type a brief description or name" />
      </Field>
      <Field label="Category:">
        <select value={cat} onChange={(e) => setCat(e.target.value)}>
          {categories.map((c) => <option key={c}>{c}</option>)}
        </select>
      </Field>
      <div className="list-box" style={{ height: 200 }} role="listbox">
        {list.length === 0 && <div className="muted">{all.length ? 'No matching functions.' : 'The function library is not available yet.'}</div>}
        {list.map((f) => (
          <div key={f.name} role="option" aria-selected={chosen?.name === f.name} className={`list-item ${chosen?.name === f.name ? 'active' : ''}`} onClick={() => setSel(f.name)} onDoubleClick={() => insert(f.name)}>
            {f.name}
          </div>
        ))}
      </div>
      {chosen && (
        <div className="fn-help">
          <div className="mono"><b>{chosen.signature}</b></div>
          <div>{chosen.description}</div>
        </div>
      )}
    </Modal>
  )
}

/** An address as typed: a web address, or a place in the workbook ("#…"). */
function linkTarget(text: string): string {
  const t = text.trim()
  return !t || /^(https?:|mailto:|#|file:)/i.test(t) ? t : /^[^\s]+\.[a-z]{2,}/i.test(t) ? 'https://' + t : '#' + t
}

export function HyperlinkDialog(): React.JSX.Element {
  const { sheet, wb, sheetId, sel } = ctx()
  const a = sel.active
  const existing = sheet.hyperlinks.get(a.row * MAX_COLS + a.col)
  const cell = sheet.getCell(a.row, a.col)
  const [text, setText] = useState(cell && cell.value !== null ? String(typeof cell.value === 'object' ? cell.value.code : cell.value) : '')
  const [target, setTarget] = useState(existing?.target ?? '')
  const [tooltip, setTooltip] = useState(existing?.tooltip ?? '')
  return (
    <Modal
      title={existing ? 'Edit Hyperlink' : 'Insert Hyperlink'}
      width={460}
      footer={existing && <button className="btn danger" onClick={() => { wb.setHyperlink(sheetId, a.row, a.col, undefined); closeDialog() }}>Remove Link</button>}
      onOk={() => {
        const t = linkTarget(target)
        if (!t) return false
        wb.transact('Hyperlink', () => {
          wb.setHyperlink(sheetId, a.row, a.col, { target: t, tooltip: tooltip || undefined })
          const display = text || t.replace(/^#/, '')
          if (!cell || cell.formula === undefined) cmd.setCellInput(wb, sheetId, a.row, a.col, "'" + display)
        })
      }}
    >
      <Field label="Text to display:"><input autoFocus value={text} onChange={(e) => setText(e.target.value)} /></Field>
      <Field label="Address:"><input value={target} onChange={(e) => setTarget(e.target.value)} placeholder="https://example.com  or  Sheet2!A1" /></Field>
      <Field label="ScreenTip:"><input value={tooltip} onChange={(e) => setTooltip(e.target.value)} /></Field>
    </Modal>
  )
}

/** The link of a shape or picture. */
export function ObjectLinkDialog(): React.JSX.Element | null {
  const s = selectedObject(), link = s && s.kind !== 'chart' ? (s.obj as ImageDef).link : undefined
  const [target, setTarget] = useState(link?.target ?? ''), [tooltip, setTooltip] = useState(link?.tooltip ?? '')
  if (!s) return null
  const save = (to: ImageDef['link'], label: string) => objectsCmd.updateObjects(ctx().wb, s.sheetId, [{ id: s.id, set: { link: to } }], { label })
  return (
    <Modal
      title={link ? 'Edit Hyperlink' : 'Insert Hyperlink'}
      width={460}
      footer={link && <button className="btn danger" onClick={() => { save(undefined, 'Remove link'); closeDialog() }}>Remove Link</button>}
      onOk={() => {
        const t = linkTarget(target)
        if (!t) return false
        save({ target: t, ...(tooltip ? { tooltip } : {}) }, 'Hyperlink')
      }}
    >
      <Field label="Address:"><input autoFocus value={target} onChange={(e) => setTarget(e.target.value)} placeholder="https://example.com  or  Sheet2!A1" /></Field>
      <Field label="ScreenTip:"><input value={tooltip} onChange={(e) => setTooltip(e.target.value)} /></Field>
    </Modal>
  )
}

export function CommentDialog(): React.JSX.Element {
  const { sheet, wb, sheetId, sel } = ctx()
  const a = sel.active
  const existing = sheet.comments.get(a.row * MAX_COLS + a.col)
  const [text, setText] = useState(existing?.text ?? '')
  const [author, setAuthor] = useState(existing?.author ?? (localStorage.getItem('cellar.author') || ''))
  return (
    <Modal
      title={existing ? 'Edit Comment' : 'New Comment'}
      footer={existing && <button className="btn danger" onClick={() => { wb.setComment(sheetId, a.row, a.col, undefined); closeDialog() }}>Delete</button>}
      onOk={() => {
        if (author) localStorage.setItem('cellar.author', author)
        wb.transact(existing ? 'Edit comment' : 'New comment', () => wb.setComment(sheetId, a.row, a.col, text.trim() ? { ...(existing ?? {}), text, author: author || undefined } : undefined))
      }}
    >
      <Field label="Author:"><input value={author} onChange={(e) => setAuthor(e.target.value)} /></Field>
      <textarea autoFocus className="dlg-textarea" rows={6} value={text} onChange={(e) => setText(e.target.value)} />
    </Modal>
  )
}

export function UnhideSheetDialog(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const hidden = wb.sheets.filter((s) => s.props.hidden)
  const [sel, setSel] = useState(hidden[0]?.id ?? '')
  return (
    <Modal
      title="Unhide"
      width={320}
      onOk={() => {
        if (!sel) return
        cmd.setSheetProps(wb, sel, { hidden: false }, { label: 'Unhide sheet' })
        useDoc.getState().setActiveSheet(sel)
      }}
    >
      <div>Unhide sheet:</div>
      <div className="list-box" style={{ height: 140 }}>
        {hidden.map((s) => (
          <div key={s.id} className={`list-item ${sel === s.id ? 'active' : ''}`} onClick={() => setSel(s.id)}>
            {s.name}
          </div>
        ))}
      </div>
    </Modal>
  )
}

/** Insert / delete cells with shift (implemented via moveRange so references follow). */
export function InsertCellsDialog({ mode }: { mode: 'insert' | 'delete' }): React.JSX.Element {
  const [how, setHow] = useState<'shift' | 'shift2' | 'row' | 'col'>('shift2')
  const labels = mode === 'insert' ? ['Shift cells right', 'Shift cells down'] : ['Shift cells left', 'Shift cells up']
  return (
    <Modal
      title={mode === 'insert' ? 'Insert' : 'Delete'}
      width={300}
      onOk={() => {
        const { wb, sheet, sheetId, sel } = ctx()
        const r = sel.ranges[sel.ranges.length - 1]
        const h = r.end.row - r.start.row + 1
        const w = r.end.col - r.start.col + 1
        const used = sheet.usedRange()
        wb.transact(mode === 'insert' ? 'Insert cells' : 'Delete cells', () => {
          if (how === 'row') return mode === 'insert' ? cmd.insertRows(wb, sheetId, r.start.row, h) : cmd.deleteRows(wb, sheetId, r.start.row, h)
          if (how === 'col') return mode === 'insert' ? cmd.insertCols(wb, sheetId, r.start.col, w) : cmd.deleteCols(wb, sheetId, r.start.col, w)
          const right = how === 'shift'
          if (!used) return
          if (mode === 'insert') {
            const block: RangeAddress = right
              ? { start: r.start, end: { row: r.end.row, col: Math.max(r.end.col, used.end.col) } }
              : { start: r.start, end: { row: Math.max(r.end.row, used.end.row), col: r.end.col } }
            const clipped = clipToUsed(block, { start: { row: 0, col: 0 }, end: used.end })
            if (clipped) cmd.moveRange(wb, sheetId, block, sheetId, right ? { row: r.start.row, col: Math.min(MAX_COLS - 1, r.start.col + w) } : { row: Math.min(MAX_ROWS - 1, r.start.row + h), col: r.start.col })
          } else {
            cmd.clearRange(wb, sheetId, r, 'all')
            const block: RangeAddress = right
              ? { start: { row: r.start.row, col: r.end.col + 1 }, end: { row: r.end.row, col: Math.max(r.end.col + 1, used.end.col) } }
              : { start: { row: r.end.row + 1, col: r.start.col }, end: { row: Math.max(r.end.row + 1, used.end.row), col: r.end.col } }
            cmd.moveRange(wb, sheetId, block, sheetId, r.start)
          }
        })
      }}
    >
      {[['shift', labels[0]], ['shift2', labels[1]], ['row', 'Entire row'], ['col', 'Entire column']].map(([id, label]) => (
        <label key={id} className="check block">
          <input type="radio" name="ic" checked={how === id} onChange={() => setHow(id as typeof how)} /> {label}
        </label>
      ))}
    </Modal>
  )
}
