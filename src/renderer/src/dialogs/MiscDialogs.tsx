/**
 * Smaller dialogs: message box, Go To, Sort, Name Manager, row/col size,
 * Paste Special, Insert Function, Hyperlink, Comment, Unhide sheet, Insert/Delete cells.
 */
import { useMemo, useState } from 'react'
import { colToLetters, formatRange, MAX_COLS, MAX_ROWS, quoteSheetName, type RangeAddress } from '@core/model/address'
import { cmd } from '../host/cmd'
import type * as cmdTypes from '@core/commands'
import type { DefinedName, SortKey } from '@core/model/types'
import { listFunctions } from '@core/engine'
import { useDoc } from '../state/doc'
import { useUi, type DialogState } from '../state/ui'
import { Field, Modal, closeDialog, useDialogClosing } from './Modal'
import { ctx, dataRegion, goToReference, guessHeader } from '../commands/actions'
import type { CellValue } from '@core/model/types'
import { useDocValue } from '../host/useDocValue'
import { docQuery } from '../host/route'
import { hostFor } from '../host/current'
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

export function GoToDialog(): React.JSX.Element {
  const names = useDoc((s) => s.workbook.names)
  const [ref, setRef] = useState('')
  const [err, setErr] = useState('')
  return (
    <Modal
      title="Go To"
      onOk={() => {
        if (goToReference(ref)) return true
        setErr('Reference isn’t valid.')
        return false
      }}
    >
      <div className="list-box" style={{ height: 140 }}>
        {names.map((n) => (
          <div key={n.name} className={`list-item ${ref === n.name ? 'active' : ''}`} onClick={() => setRef(n.name)} onDoubleClick={() => goToReference(n.name) && closeDialog()}>
            {n.name}
          </div>
        ))}
      </div>
      <Field label="Reference:">
        <input autoFocus value={ref} onChange={(e) => setRef(e.target.value)} placeholder="e.g. B12, Sheet2!A1:C5, or a name" />
      </Field>
      {err && <div className="error-text">{err}</div>}
    </Modal>
  )
}

type SortSetup = { region: RangeAddress | null; header: boolean; headers: CellValue[] }

/** DocumentHost gate: the data region and its header row come from the whole document. */
export function SortDialog(): React.JSX.Element {
  const { sheet, wb } = ctx()
  const { value: setup, pending } = useDocValue<SortSetup | null>(() => {
    if (hostFor(wb)) return docQuery<SortSetup>('sortSetup')
    const region = dataRegion()
    const headers: CellValue[] = []
    if (region) for (let c = region.start.col; c <= region.end.col; c++) headers.push(sheet.getValue(region.start.row, c))
    return { region, header: region ? guessHeader(sheet, region) : false, headers }
  }, [], null)
  if (pending || !setup) return <Modal title="Sort"><p>Loading…</p></Modal>
  return <SortDialogBody setup={setup} />
}

function SortDialogBody({ setup }: { setup: SortSetup }): React.JSX.Element {
  const { wb, sheetId } = ctx()
  const initial = setup.region
  const [hasHeader, setHasHeader] = useState(() => setup.header)
  const [levels, setLevels] = useState<SortKey[]>(() => [{ col: Math.max(initial?.start.col ?? 0, Math.min(initial?.end.col ?? 0, useDoc.getState().selection.active.col)), descending: false }])
  const [caseSensitive, setCaseSensitive] = useState(false)
  void caseSensitive
  if (!initial) {
    return (
      <Modal title="Sort">
        <p>Select a cell in the data you want to sort.</p>
      </Modal>
    )
  }
  const cols: { col: number; label: string }[] = []
  for (let c = initial.start.col; c <= initial.end.col; c++) {
    const h = setup.headers[c - initial.start.col] ?? null
    cols.push({ col: c, label: hasHeader && h !== null && h !== '' ? String(h) : `Column ${colToLetters(c)}` })
  }
  return (
    <Modal title="Sort" width={520} onOk={() => cmd.sortRange(wb, sheetId, initial, levels, hasHeader, { label: 'Sort' })}>
      <div className="row gap">
        <button className="btn" onClick={() => setLevels([...levels, { col: cols[0].col }])}>+ Add Level</button>
        <button className="btn" disabled={levels.length <= 1} onClick={() => setLevels(levels.slice(0, -1))}>Delete Level</button>
        <span className="flex" />
        <label className="check">
          <input type="checkbox" checked={hasHeader} onChange={(e) => setHasHeader(e.target.checked)} /> My data has headers
        </label>
      </div>
      <div className="muted small">Range: {formatRange(initial)}</div>
      <table className="dlg-table">
        <thead>
          <tr><th></th><th>Column</th><th>Order</th></tr>
        </thead>
        <tbody>
          {levels.map((l, i) => (
            <tr key={i}>
              <td>{i === 0 ? 'Sort by' : 'Then by'}</td>
              <td>
                <select value={l.col} onChange={(e) => setLevels(levels.map((x, j) => (j === i ? { ...x, col: +e.target.value } : x)))} aria-label="Sort column">
                  {cols.map((c) => <option key={c.col} value={c.col}>{c.label}</option>)}
                </select>
              </td>
              <td>
                <select value={l.descending ? 'd' : 'a'} onChange={(e) => setLevels(levels.map((x, j) => (j === i ? { ...x, descending: e.target.value === 'd' } : x)))} aria-label="Sort order">
                  <option value="a">A to Z / Smallest to Largest</option>
                  <option value="d">Z to A / Largest to Smallest</option>
                </select>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </Modal>
  )
}

export function NamesDialog(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  const sheetId = useDoc((s) => s.activeSheetId)
  const [sel, setSel] = useState<number>(-1)
  const sel0 = useDoc.getState().selection
  const sheet = wb.getSheet(sheetId)!
  const defaultRef = `=${quoteSheetName(sheet.name)}!${formatRange(sel0.ranges[sel0.ranges.length - 1]).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`
  const [name, setName] = useState('')
  const [refers, setRefers] = useState(defaultRef)
  const [scope, setScope] = useState<string>('')
  const [comment, setComment] = useState('')
  const [err, setErr] = useState('')
  const names = wb.names
  const pick = (i: number) => {
    const n = names[i]
    setSel(i)
    setName(n.name)
    setRefers('=' + n.formula)
    setScope(n.scopeSheetId ?? '')
    setComment(n.comment ?? '')
    setErr('')
  }
  const save = () => {
    const nm = name.trim()
    if (!/^[A-Za-z_\\][\w.]*$/.test(nm) || /^[A-Za-z]{1,3}\d+$/.test(nm) || /^r\d*c\d*$/i.test(nm)) return setErr('The name that you entered is not valid.')
    const dup = names.findIndex((n, i) => i !== sel && n.name.toLowerCase() === nm.toLowerCase() && (n.scopeSheetId ?? '') === scope)
    if (dup >= 0) return setErr('The name already exists. Enter a unique name.')
    const entry: DefinedName = { name: nm, formula: refers.replace(/^=/, ''), scopeSheetId: scope || undefined, comment: comment || undefined }
    const next = sel >= 0 ? names.map((n, i) => (i === sel ? entry : n)) : [...names, entry]
    wb.transact('Define name', () => wb.setNames(next))
    setSel(-1)
    setName('')
    setErr('')
  }
  return (
    <Modal title="Name Manager" width={640}>
      <table className="dlg-table selectable">
        <thead>
          <tr><th>Name</th><th>Refers To</th><th>Scope</th><th>Comment</th></tr>
        </thead>
        <tbody>
          {names.length === 0 && (
            <tr><td colSpan={4} className="muted">No names defined yet.</td></tr>
          )}
          {names.map((n, i) => (
            <tr key={i} className={i === sel ? 'active' : ''} onClick={() => pick(i)}>
              <td>{n.name}</td>
              <td className="mono">={n.formula}</td>
              <td>{n.scopeSheetId ? wb.getSheet(n.scopeSheetId)?.name ?? '?' : 'Workbook'}</td>
              <td>{n.comment}</td>
            </tr>
          ))}
        </tbody>
      </table>
      <fieldset className="box">
        <legend>{sel >= 0 ? 'Edit Name' : 'New Name'}</legend>
        <Field label="Name:"><input value={name} onChange={(e) => setName(e.target.value)} /></Field>
        <Field label="Scope:">
          <select value={scope} onChange={(e) => setScope(e.target.value)}>
            <option value="">Workbook</option>
            {wb.sheets.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
        </Field>
        <Field label="Comment:"><input value={comment} onChange={(e) => setComment(e.target.value)} /></Field>
        <Field label="Refers to:"><input className="mono" value={refers} onChange={(e) => setRefers(e.target.value)} /></Field>
        {err && <div className="error-text">{err}</div>}
        <div className="row gap">
          <button className="btn primary" onClick={save}>{sel >= 0 ? 'Save' : 'Add'}</button>
          {sel >= 0 && <button className="btn" onClick={() => { setSel(-1); setName(''); setRefers(defaultRef); setComment('') }}>New…</button>}
          {sel >= 0 && <button className="btn danger" onClick={() => { wb.transact('Delete name', () => wb.setNames(names.filter((_, i) => i !== sel))); setSel(-1); setName('') }}>Delete</button>}
        </div>
      </fieldset>
    </Modal>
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

export function PasteSpecialDialog(): React.JSX.Element {
  const hasClip = !!useUi((s) => s.clip)
  const [mode, setMode] = useState<cmdTypes.PasteMode>('all')
  const [skipBlanks, setSkip] = useState(false)
  const [transpose, setTranspose] = useState(false)
  const opts: [cmdTypes.PasteMode, string][] = [
    ['all', 'All'],
    ['formulas', 'Formulas'],
    ['values', 'Values'],
    ['formats', 'Formats'],
    ['valuesAndFormats', 'Values and number formats'],
    ['noBorders', 'All except borders']
  ]
  return (
    <Modal
      title="Paste Special"
      width={360}
      onOk={() => {
        if (hasClip) pasteInternal({ mode, skipBlanks, transpose })
        else void pasteClipboard({ mode, skipBlanks, transpose })
      }}
    >
      <fieldset className="box">
        <legend>Paste</legend>
        <div className="grid2">
          {opts.map(([id, label]) => (
            <label key={id} className="check">
              <input type="radio" name="pm" checked={mode === id} onChange={() => setMode(id)} disabled={!hasClip && id !== 'all' && id !== 'values'} /> {label}
            </label>
          ))}
        </div>
      </fieldset>
      <div className="row gap">
        <label className="check"><input type="checkbox" checked={skipBlanks} onChange={(e) => setSkip(e.target.checked)} /> Skip blanks</label>
        <label className="check"><input type="checkbox" checked={transpose} onChange={(e) => setTranspose(e.target.checked)} /> Transpose</label>
      </div>
      {!hasClip && <div className="muted small">Pasting from another app: only values/text are available.</div>}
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
        let t = target.trim()
        if (!t) return false
        if (!/^(https?:|mailto:|#|file:)/i.test(t)) t = /^[^\s]+\.[a-z]{2,}/i.test(t) ? 'https://' + t : '#' + t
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
