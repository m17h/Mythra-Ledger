/** Arrange Windows, Compare Side by Side (which window, when there are several), Unhide and Custom Views. */
import { useState } from 'react'
import type { Arrangement, WindowEntry } from '../../../shared/views'
import { closeDialog, Modal } from '../dialogs/Modal'
import { useDoc } from '../state/doc'
import { Check, Choices, Problem, useTask } from '../whatif/parts'
import { keepView, removeView, showView } from './customViews'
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

export function UnhideWindowDialog({ windows }: { windows: WindowEntry[] }): React.JSX.Element {
  const [id, setId] = useState(windows[0]?.id)
  const show = () => { if (id !== undefined) viewsApi()?.activate(id) }
  return (
    <Modal title="Unhide" width={360} onOk={show}>
      <label className="field"><span>Unhide workbook window:</span>
        <select size={Math.min(8, Math.max(3, windows.length))} aria-label="Unhide workbook window" value={id} onChange={(e) => setId(Number(e.target.value))} onDoubleClick={() => { show(); closeDialog() }}>
          {windows.map((w) => <option key={w.id} value={w.id}>{w.title}</option>)}
        </select>
      </label>
    </Modal>
  )
}

export function CustomViewsDialog(): React.JSX.Element {
  const views = useDoc((s) => s.workbook.props.customViews) ?? [], task = useTask()
  const [at, setAt] = useState(0), [adding, setAdding] = useState(false)
  if (adding) return <AddViewDialog key="add" names={views.map((v) => v.name)} done={(name) => { setAdding(false); if (name) setAt(Math.max(0, (useDoc.getState().workbook.props.customViews ?? []).findIndex((v) => v.name === name))) }} />
  const i = Math.min(at, views.length - 1), view = views[i]
  const show = () => { if (view) task.go(async () => { await showView(view.id); task.close() }) }
  return (
    <Modal key="list" title="Custom Views" width={400} cancelLabel="Close" footer={<button className="btn primary" disabled={!view || task.busy} onClick={show}>Show</button>}>
      <div className="wi-side">
        <div>
          {views.length ? <Choices autoFocus label="Views" items={views.map((v) => v.name)} at={i} onPick={setAt} onOpen={show} height={170} />
            : <div className="list-box wi-list muted" style={{ height: 170, padding: 10 }}>No views yet. Choose Add to keep how the workbook is shown now under a name.</div>}
        </div>
        <div className="wi-buttons">
          <button className="btn" onClick={() => setAdding(true)}>Add…</button>
          <button className="btn" disabled={!view || task.busy} onClick={() => view && task.go(() => removeView(view.id))}>Delete</button>
        </div>
      </div>
      <Problem text={task.error} />
    </Modal>
  )
}

function AddViewDialog({ names, done }: { names: string[]; done: (name?: string) => void }): React.JSX.Element {
  const [name, setName] = useState(''), [print, setPrint] = useState(true), [hidden, setHidden] = useState(true), task = useTask()
  const replaces = names.find((n) => n.toLowerCase() === name.trim().toLowerCase())
  const ok = () => {
    if (!name.trim()) { task.setError('Enter a name for the view.'); return false }
    return task.go(async () => { await keepView(name, print, hidden); done(name.trim()) })
  }
  return (
    <Modal key="add" title="Add View" width={340} onOk={ok} onCancel={() => { done(); return false }}>
      <label className="field"><span>Name:</span><input autoFocus value={name} maxLength={255} onChange={(e) => setName(e.target.value)} /></label>
      <fieldset className="box">
        <legend>Include in view</legend>
        <div><Check label="Print settings" checked={print} onChange={setPrint} /></div>
        <div><Check label="Hidden rows, columns and filter settings" checked={hidden} onChange={setHidden} /></div>
      </fieldset>
      {replaces && <p className="muted small">This replaces the view “{replaces}”.</p>}
      <Problem text={task.error} />
    </Modal>
  )
}
