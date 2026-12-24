/** Arrange Windows, and Compare Side by Side (which window, when there are several). */
import { useState } from 'react'
import type { Arrangement, WindowEntry } from '../../../shared/views'
import { closeDialog, Modal } from '../dialogs/Modal'
import { viewsApi } from './windows'

const HOW: [Arrangement, string][] = [['tiled', 'Tiled'], ['horizontal', 'Horizontal'], ['vertical', 'Vertical'], ['cascade', 'Cascade']]

export function ArrangeWindowsDialog(): React.JSX.Element {
  const [how, setHow] = useState<Arrangement>('tiled')
  const [same, setSame] = useState(false)
  return (
    <Modal title="Arrange Windows" width={300} onOk={() => { void viewsApi()?.arrange(how, same) }}>
      <fieldset className="box">
        <legend>Arrange</legend>
        {HOW.map(([id, label]) => <div key={id}><label className="check"><input type="radio" name="arrange" checked={how === id} onChange={() => setHow(id)} /> {label}</label></div>)}
      </fieldset>
      <label className="check"><input type="checkbox" checked={same} onChange={(e) => setSame(e.target.checked)} /> Windows of active workbook</label>
    </Modal>
  )
}

export function CompareWindowsDialog({ windows }: { windows: WindowEntry[] }): React.JSX.Element {
  const [id, setId] = useState(windows[0]?.id)
  const compare = () => { if (id !== undefined) void viewsApi()?.compare(id) }
  return (
    <Modal title="Compare Side by Side" width={360} onOk={compare}>
      <label className="field"><span>Compare side by side with:</span>
        <select size={Math.min(8, Math.max(3, windows.length))} aria-label="Compare side by side with" value={id} onChange={(e) => setId(Number(e.target.value))} onDoubleClick={() => { compare(); closeDialog() }}>
          {windows.map((w) => <option key={w.id} value={w.id}>{w.title}</option>)}
        </select>
      </label>
    </Modal>
  )
}
