/**
 * Name Box + formula bar (expandable, multi-line).
 */
import { useEffect, useState } from 'react'
import { Check, ChevronDown, ChevronUp, X } from 'lucide-react'
import { absoluteRef, findName, nameProblem } from '@core/commands'
import { cmd } from '../host/cmd'
import { formulaDisplay, nameBoxDisplay } from '../state/selectors'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { FormulaInput } from '../editing/FormulaInput'
import { beginEdit, cancelEdit, commitEdit } from '../editing/session'
import { goToReference } from '../commands/actions'
import { focusGrid } from '../grid/controller'
import { run } from '../commands/registry'
import { Exit } from '../motion/Exit'
import { formulaBarKey } from './formulaBarKeyboard'

function NameBox(): React.JSX.Element {
  const allNames = useDoc((s) => s.workbook.names)
  const here = useDoc((s) => s.activeSheetId)
  const names = allNames.filter((n) => !n.hidden).filter((n) => !n.scopeSheetId || n.scopeSheetId === here)
  // Both stores can change the label; snapshots use string equality in each store.
  useDoc(s => nameBoxDisplay(s, useUi.getState().editing))
  useUi(s => nameBoxDisplay(useDoc.getState(), s.editing))
  const display = nameBoxDisplay(useDoc.getState(), useUi.getState().editing)
  const [text, setText] = useState('')
  const [focused, setFocused] = useState(false)
  const [open, setOpen] = useState(false)

  useEffect(() => {
    if (!focused) setText(display)
  }, [display, focused])

  const submit = () => {
    const { workbook: wb, selection: sel, activeSheetId: sheetId } = useDoc.getState()
    const sheet = wb.getSheet(sheetId), last = sel.ranges[sel.ranges.length - 1]
    const t = text.trim()
    if (!t) return
    if (goToReference(t)) {
      focusGrid()
      return
    }
    // define a new name for the selection
    const problem = nameProblem(wb, t)
    if (!problem && sheet) {
      cmd.defineName(wb, { name: t, formula: absoluteRef(wb, sheetId, last) })
      focusGrid()
      return
    }
    void useUi.getState().showMessage('Mythra Ledger', findName(wb, t, sheetId) ? `The name “${t}” does not refer to cells.` : `The reference or name you typed is not valid.\n\n${problem}`)
  }

  return (
    <div className="namebox">
      <input
        className="namebox-input"
        aria-label="Name Box"
        value={focused ? text : display}
        onFocus={(e) => {
          setFocused(true)
          setText(display)
          e.currentTarget.select()
        }}
        onBlur={() => setFocused(false)}
        onChange={(e) => setText(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault()
            submit()
            e.currentTarget.blur()
          } else if (e.key === 'Escape') {
            e.currentTarget.blur()
            focusGrid()
          }
        }}
      />
      <button className="namebox-drop" aria-label="Defined names" title="Defined names" onClick={() => setOpen((o) => !o)}>
        <ChevronDown size={12} />
      </button>
      <Exit>{open && (
        <ul className="namebox-list" onMouseLeave={() => setOpen(false)} data-motion="pop" data-state="open">
          {names.length === 0 && <li className="empty">No defined names</li>}
          {names.map((n) => (
            <li
              key={n.name + (n.scopeSheetId ?? '')}
              onMouseDown={(e) => {
                e.preventDefault()
                setOpen(false)
                goToReference(n.name)
                focusGrid()
              }}
            >
              {n.name}
            </li>
          ))}
        </ul>
      )}</Exit>
    </div>
  )
}

export function FormulaBar(): React.JSX.Element {
  const text = useDoc(formulaDisplay)
  const editing = useUi((s) => !!s.editing)
  const expanded = useUi((s) => s.formulaBarExpanded)

  return (
    <div className={`formula-bar ${expanded ? 'expanded' : ''}`}>
      <NameBox />
      <div className="fx-buttons">
        <button className="icon-btn" disabled={!editing} aria-label="Cancel" title="Cancel" onClick={() => cancelEdit()}>
          <X size={15} />
        </button>
        <button className="icon-btn" disabled={!editing} aria-label="Enter" title="Enter" onClick={() => void commitEdit(null)}>
          <Check size={15} />
        </button>
        <button className="icon-btn fx-label" aria-label="Insert Function" title="Insert Function" onClick={() => run('insert.function')}>
          <i>fx</i>
        </button>
      </div>
      <div className="fx-field">
        {editing ? (
          <FormulaInput source="bar" className="fx-bar-input" ariaLabel="Formula bar" />
        ) : (
          <div
            className="fx-input fx-bar-input fx-static"
            role="textbox"
            aria-label="Formula bar"
            aria-readonly="true"
            tabIndex={0}
            onKeyDown={e => formulaBarKey(e.nativeEvent, text)}
            onMouseDown={(e) => {
              e.preventDefault()
              if (beginEdit({ mode: 'edit', source: 'bar' })) useUi.getState().patchEditing({ source: 'bar', mode: 'edit' })
            }}
          >
            <div className="fx-mirror">{text}</div>
          </div>
        )}
      </div>
      <button className="icon-btn fx-expand" aria-label={expanded ? 'Collapse formula bar' : 'Expand formula bar'} title={expanded ? 'Collapse formula bar' : 'Expand formula bar'} onClick={() => useUi.getState().set({ formulaBarExpanded: !expanded })}>
        {expanded ? <ChevronUp size={14} /> : <ChevronDown size={14} />}
      </button>
    </div>
  )
}
