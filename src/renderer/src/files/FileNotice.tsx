/** Message bar between the formula bar and the grid (like Excel's): stays until dismissed, never blocks. */
import { Info, X } from 'lucide-react'
import { useUi } from '../state/ui'
import { focusGrid } from '../grid/controller'
import '../styles/features.css'

export function FileNotice(): React.JSX.Element | null {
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
