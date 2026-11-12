/**
 * Data › What-If Analysis › Goal Seek. First the inputs (Set cell / To value / By changing cell),
 * then "Goal Seek Status": the found value is shown in the sheet; OK keeps it (one undo step),
 * Cancel restores the original input.
 */
import { useRef, useState } from 'react'
import { formatAddress, parseSheetRange, type CellAddress } from '@core/model/address'
import { cmd } from '../host/cmd'
import { after, docCall, isPromise } from '../host/route'
import type * as cmdTypes from '@core/commands'
import { parseNumber } from '@core/engine'
import { useDoc } from '../state/doc'
import { Field, Modal } from '../dialogs/Modal'
import { previewText } from './logic'
import './analysis.css'

function parseCell(text: string, defaultSheetId: string): { sheetId: string; cell: CellAddress } | string {
  const p = parseSheetRange(text.replace(/^=/, '').replace(/\$/g, ''))
  if (!p) return 'Reference isn’t valid.'
  if (p.range.start.row !== p.range.end.row || p.range.start.col !== p.range.end.col) return 'Reference must be to a single cell.'
  const wb = useDoc.getState().workbook
  const sheet = p.sheet ? wb.getSheetByName(p.sheet) : wb.getSheet(defaultSheetId)
  if (!sheet) return 'Reference isn’t valid.'
  return { sheetId: sheet.id, cell: p.range.start }
}

export function GoalSeekDialog(): React.JSX.Element {
  const doc = useDoc.getState()
  const sheetId = doc.activeSheetId
  const active = doc.selection.active
  const [setText, setSetText] = useState(formatAddress(active, true, true))
  const [toText, setToText] = useState('')
  const [byText, setByText] = useState('')
  const [error, setError] = useState('')
  const [status, setStatus] = useState<{ req: cmdTypes.GoalSeekRequest; res: cmdTypes.GoalSeekResult } | null>(null)
  const done = useRef(false)

  if (status) {
    const { req, res } = status
    const name = formatAddress(req.setCell)
    return (
      // A distinct key remounts the shell for the status phase, so its focus effect moves focus to
      // OK (the inputs that held focus are gone) and Escape/Enter keep reaching the dialog.
      <Modal
        key="status"
        title="Goal Seek Status"
        width={360}
        onOk={() => {
          done.current = true
          cmd.acceptGoalSeek(useDoc.getState().workbook, req, res)
        }}
        onCancel={() => {
          if (done.current) return
          done.current = true
          cmd.revertGoalSeek(useDoc.getState().workbook, req, res)
        }}
      >
        <div className="gs-status">
          <p>{res.found ? `Goal Seeking with Cell ${name} found a solution.` : `Goal Seeking with Cell ${name} may not have found a solution.`}</p>
          <div className="gs-grid">
            <span>Target value:</span>
            <span className="mono">{previewText(req.target)}</span>
            <span>Current value:</span>
            <span className="mono">{previewText(res.result)}</span>
          </div>
          <p className="muted small">{res.iterations} iteration{res.iterations === 1 ? '' : 's'}. OK keeps the new value in {formatAddress(req.changingCell)}; Cancel restores it.</p>
        </div>
      </Modal>
    )
  }

  const run = (): boolean => {
    setError('')
    const set = parseCell(setText, sheetId)
    if (typeof set === 'string') return fail(set)
    const by = parseCell(byText, sheetId)
    if (typeof by === 'string') return fail(by)
    const target = parseNumber(toText)
    if (target === null) return fail('Invalid value: To value must be a number.')
    const req: cmdTypes.GoalSeekRequest = { sheetId: set.sheetId, setCell: set.cell, target, changingSheetId: by.sheetId, changingCell: by.cell }
    const wb = useDoc.getState().workbook
    // Validation and the iteration read/evaluate the whole document (on the host when it runs).
    try {
      const done = after(docCall(wb, 'cmd', 'validateGoalSeek', cmd.validateGoalSeek, [req], true), (problem) => {
        if (problem) return fail(problem)
        return after(docCall(wb, 'cmd', 'goalSeek', cmd.goalSeek, [req]), (res) => { setStatus({ req, res }) })
      })
      if (isPromise(done)) done.catch((e: unknown) => fail(e instanceof Error ? e.message : String(e)))
    } catch (e) {
      return fail(e instanceof Error ? e.message : String(e))
    }
    return false
  }
  const fail = (msg: string): boolean => {
    setError(msg)
    return false
  }
  return (
    <Modal key="input" title="Goal Seek" width={340} onOk={run}>
      <div className="gs-form">
        <Field label="Set cell:">
          <input autoFocus value={setText} onChange={(e) => setSetText(e.target.value)} className="mono" />
        </Field>
        <Field label="To value:">
          <input value={toText} onChange={(e) => setToText(e.target.value)} className="mono" />
        </Field>
        <Field label="By changing cell:">
          <input value={byText} onChange={(e) => setByText(e.target.value)} className="mono" placeholder="e.g. $B$1" />
        </Field>
        {error && <div className="error-text" role="alert">{error}</div>}
      </div>
    </Modal>
  )
}
