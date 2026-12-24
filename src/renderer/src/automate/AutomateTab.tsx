/** The Automate tab: recording, running and managing saved actions. The bar while something is recorded. */
import { useState } from 'react'
import { AppWindow, BookOpen, ChevronDown, ChevronUp, Circle, CirclePlay, FileInput, ListVideo, Plus, RectangleHorizontal, Square, SquareMousePointer, TriangleAlert, X } from 'lucide-react'
import { describeStep } from '@core/actions'
import { run } from '../commands/registry'
import { focusGrid } from '../grid/controller'
import { openMenu } from '../menus/menus'
import { useDoc } from '../state/doc'
import { shortcutLabel, useUi } from '../state/ui'
import { AdaptiveGroup as RGroup } from '../toolbar/AdaptiveRibbon'
import { RButton, RStack } from '../toolbar/controls'
import { GalleryButton } from '../toolbar/GalleryButton'
import { useViews } from '../windows/state'
import { listActions, useLibrary, type Kept } from './library'
import { dropRecording, setRelative, useRecorder } from './record'
import './automate.css'

const useActions = (): Kept[] => { useLibrary((s) => s.actions); useDoc((s) => s.workbook.props.actions); return listActions() }
const edit = (k: Kept) => useUi.getState().openDialog({ type: 'actionEditor', draft: k.action, place: k.place, saved: true })

export function AutomateTab(): React.JSX.Element {
  const on = useRecorder((s) => s.on), relative = useRecorder((s) => s.relative), all = useActions()
  const groups = [['This workbook', all.filter((k) => k.place === 'workbook')], ['Mythra Ledger', all.filter((k) => k.place === 'app')]] as const
  return (
    <>
      <RGroup label="Record" icon={Circle}>
        <RButton icon={on ? Square : Circle} label={on ? 'Stop Recording' : 'Record Action'} command="automate.record" active={on} large title={on ? 'Stop, and save what was recorded' : 'Record what you do as an action you can run again'} />
        <RStack>
          <RButton icon={SquareMousePointer} label="Use Relative References" command="automate.relative" active={relative} showLabel title="Record places by how far they are from the active cell" />
          <RButton icon={Plus} label="New Action" command="automate.new" showLabel />
        </RStack>
      </RGroup>
      <RGroup label="Actions" icon={CirclePlay}>
        <GalleryButton icon={CirclePlay} label="Run Action" large>
          {(pick) => (
            <>
              {groups.map(([title, list]) => list.length > 0 && (
                <div key={title}>
                  <div className="gl-title">{title}</div>
                  {list.map((k) => (
                    <button key={k.action.id} data-choice className="gl-row au-row" title={k.action.description || k.action.name} onClick={() => pick(() => run('automate.run', k))}
                      onContextMenu={(e) => { e.preventDefault(); openMenu(e.clientX, e.clientY, [{ label: 'Run', action: () => run('automate.run', k) }, { label: 'Edit…', action: () => edit(k) }]) }}>
                      {k.place === 'app' ? <AppWindow size={14} /> : <BookOpen size={14} />}<span className="gd-cut au-grow">{k.action.name}</span>{k.action.shortcut && <span className="muted small">{shortcutLabel(k.action.shortcut)}</span>}
                    </button>
                  ))}
                </div>
              ))}
              {!all.length && <p className="muted au-none" style={{ maxWidth: 260 }}>No actions yet. Record what you do, or ask Claude to write one.</p>}
              <button data-choice className="gl-row gl-more" onClick={() => pick(() => run('automate.manage'))}>Manage Actions…</button>
            </>
          )}
        </GalleryButton>
        <RButton icon={ListVideo} label="Manage" command="automate.manage" large title="Manage Actions" />
        <RStack>
          <RButton icon={RectangleHorizontal} label="Insert Button" onClick={() => run('insert.control', 'button')} showLabel title="Draw a button, then right-click it to assign an action" />
          <RButton icon={FileInput} label="Import" command="automate.import" showLabel title="Import actions from a file" />
        </RStack>
      </RGroup>
    </>
  )
}

/** Shown under the formula bar while recording, on every tab. */
export function RecorderBar(): React.JSX.Element | null {
  const { on, slots, count, relative } = useRecorder(), [open, setOpen] = useState(false), windows = useViews((s) => s.count)
  if (!on) return null
  const cannot = slots.filter((s) => s.cannot), last = slots.at(-1)
  return (
    <div className="au-recorder" role="region" aria-label="Recorder">
      <div className="file-notice">
        <Circle size={13} className="au-dot" aria-hidden="true" />
        <span role="status" className="gd-cut"><strong>Recording</strong> · {count} {count === 1 ? 'step' : 'steps'}{last?.cannot ? <span className="au-cannot"> · Cannot be recorded: {last.cannot}</span> : last?.steps.length ? <span className="muted"> · {describeStep(last.steps.at(-1)!)}</span> : windows > 1 ? <span className="muted"> · Only what you do in this window is recorded</span> : null}</span>
        <label className="check au-relative"><input type="checkbox" checked={relative} onChange={(e) => { setRelative(e.target.checked); focusGrid() }} /> Relative references</label>
        <button type="button" className="btn" aria-expanded={open} onClick={() => setOpen(!open)}>Steps {open ? <ChevronUp size={12} /> : <ChevronDown size={12} />}</button>
        <button type="button" className="btn primary" onClick={() => run('automate.record')}>Stop</button>
        <button type="button" className="icon-btn" aria-label="Discard the recording" title="Discard" onClick={() => { dropRecording(); focusGrid() }}><X size={14} /></button>
      </div>
      {open && (
        <ol className="au-recorded">
          {slots.flatMap((s) => [...s.steps.map((x, i) => <li key={`${s.id}.${i}`}>{describeStep(x)}</li>), ...(s.cannot ? [<li key={s.id} className="au-cannot"><TriangleAlert size={12} /> Not recorded: {s.cannot}</li>] : [])])}
          {!slots.length && <li className="muted">Nothing yet. Change something in the workbook.</li>}
        </ol>
      )}
      {cannot.length > 0 && !last?.cannot && <p className="au-cannot small au-missing">{cannot.length} {cannot.length === 1 ? 'thing' : 'things'} could not be recorded.</p>}
    </div>
  )
}
