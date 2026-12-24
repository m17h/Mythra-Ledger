/** Message bar between the formula bar and the grid (like Excel's): stays until dismissed, never blocks. */
import { Info, X } from 'lucide-react'
import { useUi } from '../state/ui'
import { useDoc } from '../state/doc'
import { run } from '../commands/registry'
import { DataBars } from '../data/DataBars'
import { focusGrid } from '../grid/controller'
import '../styles/features.css'

/** Shown as long as the workbook is marked as final. */
function FinalBar(): React.JSX.Element | null {
  const final = useDoc((s) => !!s.workbook.props.final)
  if (!final) return null
  return (
    <div className="file-notice" role="status">
      <Info size={15} aria-hidden="true" />
      <span><strong>Marked as final.</strong> An author has marked this workbook as final to discourage editing.</span>
      <button type="button" className="btn" onClick={() => { run('file.markFinal'); focusGrid() }}>Edit Anyway</button>
    </div>
  )
}

export function FileNotice(): React.JSX.Element | null {
  return <><FinalBar /><DataBars /><Notice /></>
}

function Notice(): React.JSX.Element | null {
  const notice = useUi((s) => s.notice)
  if (!notice) return null
  const dismiss = () => { useUi.getState().set({ notice: null }); focusGrid() }
  return (
    <div className="file-notice" role="status">
      <Info size={15} aria-hidden="true" />
      <span>{notice.text}</span>
      {notice.details && <button type="button" className="btn" onClick={() => void useUi.getState().showMessage('What can’t be kept', notice.details!, ['OK'])}>Details</button>}
      <button type="button" className="icon-btn" aria-label="Dismiss message" title="Dismiss" onClick={dismiss}><X size={14} /></button>
    </div>
  )
}
