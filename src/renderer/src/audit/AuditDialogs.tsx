/** Formulas > Error Checking and Evaluate Formula. */
import { useEffect, useRef, useState } from 'react'
import { formatAddress } from '@core/model/address'
import { localFormula } from '@core/locale/formulaText'
import { framePieces, type EvalFrame, type EvalState } from '@core/commands'
import type { ErrorDetails } from '../host/auditOps'
import { docOp, docQuery } from '../host/route'
import { Modal, closeDialog } from '../dialogs/Modal'
import { selectCell } from '../commands/nav'
import { beginEdit } from '../editing/session'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { errorRules, markAt, trace } from './state'
import { errorText } from './parts'

export function ErrorCheckingDialog(): React.JSX.Element {
  const [item, setItem] = useState<ErrorDetails | null>(null)
  const [problem, setProblem] = useState('')
  const busy = useRef(false)
  const move = async (back = false, first = false): Promise<void> => {
    if (busy.current) return
    busy.current = true
    try {
      const { selection: { active }, activeSheetId } = useDoc.getState()
      const here = first ? markAt(activeSheetId, active) : undefined
      const at = item ?? active
      const next = here ? await docQuery<ErrorDetails>('errorDetails', here)
        : await docQuery<ErrorDetails | null>('nextError', { from: first && active.row === 0 && active.col === 0 ? null : { row: at.row, col: at.col }, back, rules: errorRules() })
      // Round once: back at (or past) the start, the check is complete.
      const pos = (c: { row: number; col: number }) => c.row * 16384 + c.col
      const wrapped = !!next && !first && !!item && (back ? pos(next) >= pos(item) : pos(next) <= pos(item))
      if (!next || wrapped) {
        closeDialog()
        void useUi.getState().showMessage('Mythra Ledger', 'The error check is completed for the entire sheet.')
        return
      }
      setItem(next)
      setProblem('')
      selectCell(next)
    } catch (e) {
      setProblem(errorText(e))
    } finally {
      busy.current = false
    }
  }
  useEffect(() => { void move(false, true) }, []) // eslint-disable-line react-hooks/exhaustive-deps
  const act = (name: string, arg: object) => {
    if (!item) return
    const at = { row: item.row, col: item.col }
    Promise.resolve(docOp(name, { ranges: [{ start: at, end: at }], ...arg })).then(() => move(), (e: unknown) => setProblem(errorText(e)))
  }
  if (!item) return <Modal title="Error Checking" modeless><p role="status">{problem || 'Checking…'}</p></Modal>
  const cell = formatAddress(item)
  return (
    <Modal title="Error Checking" width={520} modeless footer={<>
      <button className="btn" style={{ marginRight: 'auto' }} onClick={() => { closeDialog(); useUi.getState().set({ backstage: 'options' }) }}>Options…</button>
      <button className="btn" onClick={() => void move(true)}>Previous</button>
      <button className="btn primary" onClick={() => void move()}>Next</button>
    </>}>
      <div className="ec-body">
        <div className="ec-info" aria-live="polite">
          <div>Error in cell <b>{cell}</b></div>
          <div className="mono ec-content">{item.content}</div>
          <b>{item.title}</b>
          <div>{item.message}</div>
        </div>
        <div className="ec-actions">
          {item.fixes.map((f) => <button key={f.fix} className="btn" onClick={() => act('fixError', { fix: f.fix })}>{f.label}</button>)}
          {item.check === 'evalError' && <button className="btn" onClick={() => useUi.getState().openDialog({ type: 'evaluateFormula' })}>Show Calculation Steps…</button>}
          {item.check === 'evalError' && <button className="btn" onClick={() => trace('error')}>Trace Error</button>}
          <button className="btn" onClick={() => act('ignoreError', { check: item.check })}>Ignore Error</button>
          <button className="btn" onClick={() => { closeDialog(); selectCell(item); beginEdit({ mode: 'edit', source: 'bar' }) }}>Edit in Formula Bar</button>
        </div>
      </div>
      {problem && <div className="error-text" role="alert">{problem}</div>}
    </Modal>
  )
}

/** The pieces with the separators of the region. They are converted together: a part of a formula cannot be read alone. */
function localPieces(f: EvalFrame): ReturnType<typeof framePieces> {
  const pieces = framePieces(f, useDoc.getState().workbook.links), text = localFormula(pieces.map((p) => p.text).join(''))
  let at = 0
  return pieces.map((p) => ({ ...p, text: text.slice(at, (at += p.text.length)) }))
}

function Frame({ f }: { f: EvalFrame }): React.JSX.Element {
  return (
    <div className="ev-frame">
      <div className="ev-ref mono">{f.reference}</div>
      <div className="ev-eq">=</div>
      <div className="ev-text mono" aria-live="polite">
        {localPieces(f).map((p, i) => (p.kind === 'next' ? <u key={i}>{p.text}</u> : p.kind === 'last' ? <i key={i}>{p.text}</i> : <span key={i}>{p.text}</span>))}
      </div>
    </div>
  )
}

export function EvaluateDialog(): React.JSX.Element {
  const [at] = useState(() => useDoc.getState().selection.active)
  const [state, setState] = useState<EvalState | null>(null)
  const [problem, setProblem] = useState('')
  const step = (name: string, arg: unknown) => {
    Promise.resolve(docQuery<EvalState | null>(name, arg)).then((s) => { if (s) setState(s); else setProblem('Select a cell that contains a formula, then try again.') }, (e: unknown) => setProblem(errorText(e)))
  }
  useEffect(() => step('evalStart', at), []) // eslint-disable-line react-hooks/exhaustive-deps
  if (!state) return <Modal title="Evaluate Formula"><p role="status">{problem || 'Loading…'}</p></Modal>
  const top = state.frames[state.frames.length - 1]
  const finished = state.frames.length === 1 && !top.next
  return (
    <Modal title="Evaluate Formula" width={620} footer={<>
      <button className="btn primary" autoFocus disabled={!finished && !top.next} onClick={() => (finished ? step('evalStart', at) : step('evalNext', state))}>{finished ? 'Restart' : 'Evaluate'}</button>
      <button className="btn" disabled={!top.next?.stepInto} onClick={() => step('evalStepIn', state)}>Step In</button>
      <button className="btn" disabled={state.frames.length < 2} onClick={() => step('evalStepOut', state)}>Step Out</button>
    </>}>
      <div className="ev-head"><span>Reference:</span><span>Evaluation:</span></div>
      <div className="ev-frames">{state.frames.map((f, i) => <Frame key={i} f={f} />)}</div>
      <p className="muted small">
        {top.formula === null ? 'The cell currently being evaluated contains a constant.' : 'To show the result of the underlined expression, click Evaluate. The most recent result appears italicized.'}
      </p>
      {problem && <div className="error-text" role="alert">{problem}</div>}
    </Modal>
  )
}
