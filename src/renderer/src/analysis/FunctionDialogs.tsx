/**
 * Insert Function (Shift+F3 / fx) and Function Arguments dialogs.
 *
 * Insert Function: search or browse by category, then OK opens Function Arguments with one input
 * per argument, the argument's description, a live "= value" preview of each argument and the
 * formula result. OK writes the call into the formula being edited, or enters it into the cell.
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import { argAt, functionArgs, listFunctions, type FunctionInfo } from '@core/engine'
import { fitNumbers } from '../grid/fitNumbers'
import { cmd } from '../host/cmd'
import { shownFormula } from '@core/model/protection'
import type { CellValue } from '@core/model/types'
export { previewText } from './logic'
import { useDoc } from '../state/doc'
import { useDocValue } from '../host/useDocValue'
import { docQuery } from '../host/route'
import { hostFor } from '../host/current'
import { evaluateText } from '../host/docOps'
import { useUi } from '../state/ui'
import { Field, Modal, closeDialog } from '../dialogs/Modal'
import { beginEdit } from '../editing/session'
import { callAtCaret, listNavIndex, previewText, searchFunctions } from './logic'
import { foreignSigns, invariantFormula, invariantInput, localFormula } from '@core/locale/formulaText'
import { region } from '@core/locale/region'
import './analysis.css'

const MRU_KEY = 'cellar.functionMru'
const DEFAULT_MRU = ['SUM', 'AVERAGE', 'IF', 'HYPERLINK', 'COUNT', 'MAX', 'SIN', 'SUMIF', 'PMT', 'STDEV']
const CATEGORY_ORDER = ['Financial', 'Date & Time', 'Math & Trig', 'Statistical', 'Lookup & Reference', 'Database', 'Text', 'Logical', 'Information', 'Engineering', 'Cube', 'Compatibility', 'Web', 'Add-in']

function mru(): string[] {
  try {
    const v = JSON.parse(localStorage.getItem(MRU_KEY) ?? 'null')
    return Array.isArray(v) ? v.filter((x) => typeof x === 'string') : DEFAULT_MRU
  } catch {
    return DEFAULT_MRU
  }
}
function pushMru(name: string): void {
  try {
    localStorage.setItem(MRU_KEY, JSON.stringify([name, ...mru().filter((n) => n !== name)].slice(0, 10)))
  } catch {
    /* storage unavailable */
  }
}

let fnCache: FunctionInfo[] | null = null
function functions(): FunctionInfo[] {
  if (!fnCache || !fnCache.length) {
    try {
      fnCache = [...listFunctions()].sort((a, b) => a.name.localeCompare(b.name))
    } catch {
      fnCache = []
    }
  }
  return fnCache
}
const fnInfo = (name: string) => functions().find((f) => f.name === name.toUpperCase())

/** fx / Shift+F3: edit the call at the caret (or the cell's single call), else browse functions. */
export function openInsertFunction(category?: string): void {
  const ui = useUi.getState()
  const e = ui.editing
  if (category) return ui.openDialog({ type: 'insertFunction', initial: category })
  if (e) {
    if (e.text.startsWith('=')) {
      const call = callAtCaret(e.text, e.selStart)
      if (call && fnInfo(call.name)) return ui.openDialog({ type: 'functionArgs', name: call.name, args: call.args, replace: { start: call.start, end: call.end } })
    }
    return ui.openDialog({ type: 'insertFunction' })
  }
  const doc = useDoc.getState()
  const shown = shownFormula(doc.workbook, doc.workbook.getSheet(doc.activeSheetId), doc.selection.active.row, doc.selection.active.col)
  if (shown !== undefined) {
    const text = localFormula('=' + shown)
    const call = callAtCaret(text, 1)
    if (call && call.start === 1 && call.end === text.length && fnInfo(call.name)) return ui.openDialog({ type: 'functionArgs', name: call.name, args: call.args, replace: { start: 1, end: text.length } })
  }
  ui.openDialog({ type: 'insertFunction' })
}

export function InsertFunctionDialog({ initial }: { initial?: string }): React.JSX.Element {
  const all = useMemo(functions, [])
  const recent = useMemo(mru, [])
  const categories = useMemo(() => {
    const present = [...new Set(all.map((f) => f.category))]
    const ordered = CATEGORY_ORDER.filter((c) => present.includes(c))
    return ['Most Recently Used', 'All', ...ordered, ...present.filter((c) => !ordered.includes(c)).sort()]
  }, [all])
  const [cat, setCat] = useState(initial && categories.includes(initial) ? initial : 'Most Recently Used')
  const [q, setQ] = useState('')
  const [searched, setSearched] = useState<string | null>(null)
  const list = useMemo(() => {
    if (searched !== null) return searchFunctions(all, searched)
    if (cat === 'Most Recently Used') return recent.map((n) => all.find((f) => f.name === n)).filter((f): f is FunctionInfo => !!f)
    return all.filter((f) => cat === 'All' || f.category === cat)
  }, [all, cat, recent, searched])
  const [sel, setSel] = useState<string | null>(null)
  const chosen = list.find((f) => f.name === sel) ?? list[0]
  const next = (name: string) => {
    useUi.getState().openDialog({ type: 'functionArgs', name, args: [] })
    return false
  }
  const listRef = useRef<HTMLDivElement>(null)
  const optionId = (name: string) => 'ifn-opt-' + name.replace(/[^A-Za-z0-9_-]/g, '_')
  // Keep the active option visible as the keyboard (or a new search) moves it.
  useEffect(() => {
    if (chosen) document.getElementById(optionId(chosen.name))?.scrollIntoView({ block: 'nearest' })
  }, [chosen])
  const onListKey = (e: React.KeyboardEvent) => {
    if (e.key === 'Enter') {
      e.preventDefault()
      e.stopPropagation()
      if (chosen) next(chosen.name)
      return
    }
    if (e.ctrlKey || e.metaKey || e.altKey) return
    const box = listRef.current
    const row = box?.querySelector<HTMLElement>('[role="option"]')
    const page = box && row ? Math.max(1, Math.floor(box.clientHeight / row.offsetHeight) - 1) : 8
    const i = listNavIndex(e.key, chosen ? list.indexOf(chosen) : -1, list.map((f) => f.name), page)
    if (i === null) return
    e.preventDefault()
    e.stopPropagation()
    setSel(list[i].name)
  }
  return (
    <Modal title="Insert Function" width={560} onOk={() => (chosen ? next(chosen.name) : true)}>
      <div className="ifn-search">
        <Field label="Search for a function:">
          <input
            autoFocus
            value={q}
            onChange={(e) => setQ(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault()
                e.stopPropagation()
                setSearched(q)
                setSel(null)
              } else if (e.key === 'ArrowDown' && list.length) {
                // Down from the search box moves into the function list.
                e.preventDefault()
                listRef.current?.focus()
              }
            }}
            placeholder="Type a brief description of what you want to do and then click Go"
          />
        </Field>
        <button className="btn" onClick={() => { setSearched(q); setSel(null) }}>Go</button>
      </div>
      <Field label="Or select a category:" inline>
        <select value={searched !== null ? 'Recommended' : cat} onChange={(e) => { setSearched(null); setCat(e.target.value); setSel(null) }} aria-label="Function category">
          {searched !== null && <option value="Recommended">Recommended</option>}
          {categories.map((c) => <option key={c}>{c}</option>)}
        </select>
      </Field>
      <div
        ref={listRef}
        className="list-box ifn-list"
        role="listbox"
        aria-label="Select a function"
        tabIndex={0}
        aria-activedescendant={chosen ? optionId(chosen.name) : undefined}
        onKeyDown={onListKey}
      >
        {list.length === 0 && <div className="muted">No functions match. Try other words.</div>}
        {list.map((f) => (
          <div key={f.name} id={optionId(f.name)} role="option" aria-selected={chosen?.name === f.name} className={`list-item ${chosen?.name === f.name ? 'active' : ''}`} onClick={() => setSel(f.name)} onDoubleClick={() => next(f.name)}>
            {f.name}
          </div>
        ))}
      </div>
      {chosen && (
        <div className="fn-help ifn-help">
          <div className="mono"><b>{region().list === ',' ? chosen.signature : chosen.signature.replaceAll(',', region().list)}</b></div>
          <div>{chosen.description}</div>
          <div className="muted small">{chosen.category}</div>
        </div>
      )}
    </Modal>
  )
}

type Evaluation = { ok: boolean; value?: CellValue | CellValue[][] }

/** Evaluate preview texts (locally, or on the DocumentHost) and look results up by text. */
function useEvaluations(texts: string[]): (text: string) => Evaluation {
  const asKept = texts.map((t) => invariantFormula(t))
  const key = JSON.stringify(asKept)
  const { value } = useDocValue<Evaluation[]>(() => {
    const doc = useDoc.getState()
    const e = useUi.getState().editing
    const at = e ? { row: e.row, col: e.col } : doc.selection.active
    const sheetId = e?.sheetId ?? doc.activeSheetId
    if (!hostFor(doc.workbook)) return asKept.map((t) => evaluateText(doc.workbook, t, sheetId, at))
    return docQuery<Evaluation[]>('evaluateMany', { texts: asKept, sheetId, at })
  }, [key, useDoc.getState().version], [])
  return (text: string) => {
    const i = texts.indexOf(text)
    return (i >= 0 ? value[i] : undefined) ?? { ok: false }
  }
}

export function FunctionArgsDialog({ name, args: initialArgs, replace }: { name: string; args?: string[]; replace?: { start: number; end: number } }): React.JSX.Element {
  const info = fnInfo(name)
  const argInfos = useMemo(() => functionArgs(name), [name])
  const [values, setValues] = useState<string[]>(() => initialArgs ?? [])
  const [focus, setFocus] = useState(0)
  const repeating = argInfos.some((a) => a.repeating)
  // Rows: every declared argument, plus (for repeating ones) the filled ones and one empty slot.
  const lastFilled = values.reduce((m, v, i) => (v.trim() ? i : m), -1)
  const rowCount = Math.min(info?.maxArgs ?? argInfos.length, Math.max(argInfos.length, repeating ? lastFilled + 2 : 0, values.length))
  const rows = Array.from({ length: rowCount }, (_, i) => ({ i, meta: argAt(argInfos, i) }))
  const callText = () => {
    const vs = values.slice(0, rowCount)
    let end = vs.length
    while (end > 0 && !vs[end - 1]?.trim()) end--
    return `${name}(${vs.slice(0, end).map((v) => v.trim()).join(region().list)})`
  }
  const evaluate = useEvaluations([callText(), ...values.slice(0, rowCount).filter((v) => v.trim())])
  const result = evaluate(callText())
  const current = argAt(argInfos, focus)
  const set = (i: number, v: string) => setValues((xs) => {
    const next = [...xs]
    while (next.length <= i) next.push('')
    next[i] = v
    return next
  })
  const ok = () => {
    const call = callText()
    pushMru(name)
    const ui = useUi.getState()
    const e = ui.editing
    if (e) {
      let text: string
      let caret: number
      if (replace) {
        text = e.text.slice(0, replace.start) + call + e.text.slice(replace.end)
        caret = replace.start + call.length
      } else if (e.text.startsWith('=')) {
        text = e.text.slice(0, e.selStart) + call + e.text.slice(e.selEnd)
        caret = e.selStart + call.length
      } else {
        text = '=' + call
        caret = text.length
      }
      ui.patchEditing({ text, selStart: caret, selEnd: caret, point: null })
      return true
    }
    const doc = useDoc.getState()
    const a = doc.selection.active
    const sheet = doc.workbook.getSheet(doc.activeSheetId)
    const kept = shownFormula(doc.workbook, sheet, a.row, a.col)
    const old = kept === undefined ? undefined : localFormula(kept)
    const formula = replace && old !== undefined ? ('=' + old).slice(0, replace.start) + call + ('=' + old).slice(replace.end) : '=' + call
    const err = foreignSigns(formula) ?? doc.workbook.engine?.validate(invariantInput(formula).slice(1))
    if (err) {
      // Let the user finish the formula in the cell, like Excel does with an incomplete call.
      closeDialog()
      setTimeout(() => beginEdit({ text: formula, mode: 'edit' }), 0)
      return false
    }
    cmd.setCellInput(doc.workbook, doc.activeSheetId, a.row, a.col, invariantInput(formula), { label: 'Insert Function' })
    fitNumbers(doc.activeSheetId, [{ start: a, end: a }])
    return true
  }
  if (!info) {
    return (
      <Modal title="Function Arguments">
        <p>The function {name} isn’t available.</p>
      </Modal>
    )
  }
  return (
    <Modal title="Function Arguments" width={560} onOk={ok}>
      <fieldset className="box fa-box">
        <legend>{info.name}</legend>
        <div className="fa-rows">
          {rows.map(({ i, meta }) => {
            const text = values[i] ?? ''
            const ev = text.trim() ? evaluate(text) : null
            const required = !!meta && !meta.arg.optional && i < argInfos.length
            return (
              <div key={i} className={`fa-row ${focus === i ? 'focused' : ''}`}>
                <label className={`fa-label ${required ? 'required' : ''}`} htmlFor={`fa-arg-${i}`} title={meta?.arg.description}>
                  {meta ? meta.displayName.replace(/^./, (c) => c.toUpperCase()) : `Argument ${i + 1}`}
                </label>
                <input
                  id={`fa-arg-${i}`}
                  className="mono"
                  autoFocus={i === 0}
                  value={text}
                  spellCheck={false}
                  onFocus={() => setFocus(i)}
                  onChange={(e) => set(i, e.target.value)}
                />
                <span className="fa-preview mono" aria-live="polite">
                  {ev ? (ev.ok ? '= ' + previewText(ev.value) : '= Invalid') : ''}
                </span>
              </div>
            )
          })}
        </div>
      </fieldset>
      <div className="fa-result-line mono">= {result.ok ? previewText(result.value) : ''}</div>
      <div className="fa-desc">{info.description}</div>
      {current && (
        <div className="fa-argdesc">
          <b>{current.displayName.replace(/^./, (c) => c.toUpperCase())}:</b> {current.arg.description}
        </div>
      )}
      <div className="fa-result">Formula result = {result.ok ? previewText(result.value) : ''}</div>
    </Modal>
  )
}
