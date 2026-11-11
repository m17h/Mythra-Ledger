/**
 * Name Box + formula bar (expandable, multi-line).
 */
import { useEffect, useState } from 'react'
import { Check, ChevronDown, ChevronUp, X } from 'lucide-react'
import { formatAddress, formatRange, quoteSheetName } from '@core/model/address'
import * as cmd from '@core/commands'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { FormulaInput } from '../editing/FormulaInput'
import { beginEdit, cancelEdit, commitEdit } from '../editing/session'
import { goToReference } from '../commands/actions'
import { focusGrid } from '../grid/controller'
import { run } from '../commands/registry'
import { Exit } from '../motion/Exit'

function NameBox(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sel = useDoc((s) => s.selection)
  const sheetId = useDoc((s) => s.activeSheetId)
  const editing = useUi((s) => s.editing)
  const names = useDoc((s) => s.workbook.names)
  const [text, setText] = useState('')
  const [focused, setFocused] = useState(false)
  const [open, setOpen] = useState(false)
  const last = sel.ranges[sel.ranges.length - 1]
  const sheet = wb.getSheet(sheetId)

  const display = (() => {
    if (editing && editing.sheetId === sheetId) return formatAddress({ row: editing.row, col: editing.col })
    // a defined name exactly matching the selection
    if (sheet && sel.ranges.length === 1) {
      const ref = `${quoteSheetName(sheet.name)}!${formatRange(last)}`.replace(/\$/g, '').toLowerCase()
      const n = names.find((x) => x.formula.replace(/\$/g, '').replace(/^=/, '').toLowerCase() === ref)
      if (n) return n.name
    }
    return formatAddress(sel.active)
  })()

  useEffect(() => {
    if (!focused) setText(display)
  }, [display, focused])

  const submit = () => {
    const t = text.trim()
    if (!t) return
    if (goToReference(t)) {
      focusGrid()
      return
    }
    // define a new name for the selection
    if (/^[A-Za-z_\\][\w.]*$/.test(t) && sheet) {
      const formula = `${quoteSheetName(sheet.name)}!${formatRange(last).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`
      wb.setNames([...wb.names, { name: t, formula }])
      focusGrid()
      return
    }
    void useUi.getState().showMessage('Cellar', 'The reference or name you typed is not valid.')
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
      <button className="namebox-drop" aria-label="Defined names" onClick={() => setOpen((o) => !o)}>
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
  const wb = useDoc((s) => s.workbook)
  const sel = useDoc((s) => s.selection)
  const sheetId = useDoc((s) => s.activeSheetId)
  useDoc((s) => s.version)
  const editing = useUi((s) => s.editing)
  const expanded = useUi((s) => s.formulaBarExpanded)
  const sheet = wb.getSheet(sheetId)
  const m = sheet?.mergeAt(sel.active.row, sel.active.col)
  const at = m ? m.start : sel.active
  const cell = sheet?.getCell(at.row, at.col)
  const text = cmd.editText(cell, sheet ? wb.styles.get(sheet.styleIdAt(at.row, at.col)).numberFormat : undefined)
  const hidden = sheet?.props.protection?.enabled && wb.styles.get(sheet.styleIdAt(at.row, at.col)).protection?.hidden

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
            tabIndex={0}
            onMouseDown={(e) => {
              e.preventDefault()
              if (beginEdit({ mode: 'edit', source: 'bar' })) useUi.getState().patchEditing({ source: 'bar', mode: 'edit' })
            }}
          >
            <div className="fx-mirror">{hidden ? '' : text}</div>
          </div>
        )}
      </div>
      <button className="icon-btn fx-expand" aria-label={expanded ? 'Collapse formula bar' : 'Expand formula bar'} onClick={() => useUi.getState().set({ formulaBarExpanded: !expanded })}>
        {expanded ? <ChevronUp size={14} /> : <ChevronDown size={14} />}
      </button>
    </div>
  )
}
