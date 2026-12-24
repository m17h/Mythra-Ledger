/** Message bars about what a document reads outside itself (above the grid, like Excel's yellow bar). */
import { RefreshCw, ShieldAlert, X } from 'lucide-react'
import { sourceText } from '../../../shared/dataSources'
import { errorText } from '../audit/parts'
import { focusGrid } from '../grid/controller'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { dataApi, enableContent, useAccess } from './access'
import { updateLinks, useLinks } from './links'
import './data.css'

const fail = (e: unknown): void => void useUi.getState().showMessage('Mythra Ledger', errorText(e))

export function DataBars(): React.JSX.Element {
  return <><Disabled /><LinkPrompt /></>
}

function Disabled(): React.JSX.Element | null {
  const { blocked, hidden } = useAccess()
  if (!blocked.length || hidden || !dataApi()) return null
  const names = blocked.map(sourceText), more = names.length - 2
  const details = `This workbook asks to read:\n\n${names.slice(0, 40).join('\n')}${names.length > 40 ? `\n… and ${names.length - 40} more` : ''}\n\nWeb addresses can receive what is in the workbook, as part of the address. Enable this only if you trust where the workbook comes from. The choice is remembered for this file.`
  return (
    <div className="file-notice data-warning" role="status">
      <ShieldAlert size={15} aria-hidden="true" />
      <span className="data-bar-text"><strong>External data connections have been disabled.</strong> This workbook asks to read <span title={names.join('\n')}>{names.slice(0, 2).join(', ')}{more > 0 ? ` and ${more} more` : ''}</span>.</span>
      <button type="button" className="btn" onClick={() => { void enableContent().catch(fail); focusGrid() }}>Enable Content</button>
      <button type="button" className="btn" onClick={() => void useUi.getState().showMessage('External data', details, ['Enable Content', 'Cancel']).then((b) => (b === 'Enable Content' ? enableContent() : undefined)).catch(fail)}>Details</button>
      <button type="button" className="icon-btn" aria-label="Close message, leave it disabled" title="Leave disabled" onClick={() => { useAccess.setState({ hidden: true }); focusGrid() }}><X size={14} /></button>
    </div>
  )
}

function LinkPrompt(): React.JSX.Element | null {
  const ask = useLinks((s) => s.ask), wb = useDoc((s) => s.workbook)
  if (!ask.length) return null
  const done = () => { useLinks.setState({ ask: [] }); focusGrid() }
  const update = async () => {
    done()
    const { failed } = await updateLinks(wb, ask)
    if (failed.length) useUi.getState().openDialog({ type: 'editLinks' })
  }
  return (
    <div className="file-notice" role="status">
      <RefreshCw size={15} aria-hidden="true" />
      <span>This workbook has links to {ask.length === 1 ? 'another workbook' : `${ask.length} other workbooks`}. Update them to take over the newest values, or keep the values there are.</span>
      <button type="button" className="btn" onClick={() => void update().catch(fail)}>Update</button>
      <button type="button" className="btn" onClick={done}>Don’t Update</button>
    </div>
  )
}
