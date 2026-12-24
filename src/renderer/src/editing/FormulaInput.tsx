/**
 * Shared text input for the in-cell editor and the formula bar: reference
 * colouring (mirror layer), function autocomplete and signature tooltip.
 */
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { argAt, functionArgs, listFunctions, type FunctionInfo } from '@core/engine'
import { useUi } from '../state/ui'
import { useDoc } from '../state/doc'
import { autocompletePrefix, coloredRefs, functionAtCaret } from '../formula/tokens'
import { editorKeyDown, type AutocompleteHandle } from '../commands/keyboard'
import { structuredCompletion, structuredRefs, tableNames, withStructured } from '../tables/structuredEdit'
import type { Workbook } from '@core/model/workbook'
import { FormulaPopup } from './FormulaPopup'
import { region } from '@core/locale/region'

let fnCache: FunctionInfo[] | null = null
function functions(): FunctionInfo[] {
  if (!fnCache || fnCache.length === 0) {
    try {
      fnCache = [...listFunctions()].sort((a, b) => a.name.localeCompare(b.name))
    } catch {
      fnCache = []
    }
  }
  return fnCache
}

export function findFunction(name: string): FunctionInfo | undefined {
  const up = name.toUpperCase()
  return functions().find((f) => f.name.toUpperCase() === up)
}

/** The current argument's description under the signature (like Excel's argument tooltip). */
function ArgHelp({ name, index }: { name: string; index: number }): React.JSX.Element | null {
  const help = useMemo(() => argAt(functionArgs(name), index), [name, index])
  if (!help) return null
  return (
    <div className="fx-arg-desc">
      <b>{help.displayName}</b> {help.arg.description}
    </div>
  )
}

interface Props {
  source: 'cell' | 'bar'
  className?: string
  style?: React.CSSProperties
  /** Called with the textarea for sizing. */
  onMeasure?: (el: HTMLTextAreaElement) => void
  placeholderText?: string
  ariaLabel: string
}

function renderColored(text: string, wb: Workbook, at: { sheetId: string; row: number; col: number } | null): React.ReactNode[] {
  const refs = at ? withStructured(coloredRefs(text), structuredRefs(wb, text, at)) : coloredRefs(text)
  const out: React.ReactNode[] = []
  let i = 0
  refs.forEach((r, k) => {
    if (r.token.start > i) out.push(text.slice(i, r.token.start))
    out.push(
      <span key={k} style={{ color: r.color }}>
        {text.slice(r.token.start, r.token.end)}
      </span>
    )
    i = r.token.end
  })
  if (i < text.length) out.push(text.slice(i))
  out.push('​')
  return out
}

export function FormulaInput({ source, className, style, onMeasure, ariaLabel }: Props): React.JSX.Element {
  const editing = useUi((s) => s.editing)
  const wb = useDoc((s) => s.workbook)
  const names = useDoc((s) => s.workbook.names)
  const ta = useRef<HTMLTextAreaElement>(null)
  const mirrorText = useRef<HTMLDivElement>(null)
  const acList = useRef<HTMLUListElement>(null)
  const [acIndex, setAcIndex] = useState(0)
  const [acDismissed, setAcDismissed] = useState<string | null>(null)
  const text = editing?.text ?? ''
  const caret = editing?.selStart ?? 0
  const focused = editing?.source === source
  const expanded = useUi((s) => s.formulaBarExpanded)
  const syncScroll = () => {
    const el = ta.current
    if (el && mirrorText.current) mirrorText.current.style.transform = `translate(${-el.scrollLeft}px, ${-el.scrollTop}px)`
  }

  // autocomplete candidates
  const ac = useMemo(() => {
    if (!editing || !focused) return null
    // Inside brackets: the table's columns and items.
    const st = structuredCompletion(wb, text, caret, editing)
    if (st) {
      if (acDismissed === `${st.start}:${st.prefix}`) return null
      return { start: st.start, prefix: st.prefix, items: st.items.map((i) => ({ name: i.name, signature: i.name, description: i.description, category: 'Column', insert: i.insert })) }
    }
    const p = autocompletePrefix(text, caret)
    if (!p || acDismissed === `${p.start}:${p.prefix}`) return null
    const up = p.prefix.toUpperCase()
    const fns = functions().filter((f) => f.name.toUpperCase().startsWith(up)).slice(0, 40)
    const nm = names.filter((n) => !n.hidden && n.name.toUpperCase().startsWith(up)).map((n) => ({ name: n.name, signature: n.name, description: n.comment ?? 'Defined name', category: 'Name' }))
    const tb = tableNames(wb, p.prefix).map((t) => ({ name: t.name, signature: t.name, description: t.description, category: 'Table' }))
    const items: { name: string; signature: string; description: string; category: string; insert?: string }[] = [...tb, ...nm, ...fns].slice(0, 40)
    return items.length ? { ...p, items } : null
  }, [editing, focused, text, caret, names, wb, acDismissed])

  const sig = useMemo(() => {
    if (!editing || !focused || !text.startsWith('=')) return null
    const f = functionAtCaret(text, caret)
    if (!f) return null
    const info = findFunction(f.name)
    return info ? { info, arg: f.argIndex } : null
  }, [editing, focused, text, caret])

  useEffect(() => setAcIndex(0), [ac?.prefix])
  useEffect(() => {
    acList.current?.querySelector('[aria-selected="true"]')?.scrollIntoView({ block: 'nearest' })
  }, [acIndex, ac?.prefix])

  // focus when this input owns the edit
  useLayoutEffect(() => {
    if (focused && ta.current && document.activeElement !== ta.current && !document.activeElement?.closest('.modal, .floating-layer, .rb-combo, .mini-toolbar')) ta.current.focus({ preventScroll: true })
  }, [focused])

  // push caret from store into the textarea
  useLayoutEffect(() => {
    const el = ta.current
    if (!el || !editing) return
    if (el.value !== editing.text) el.value = editing.text
    if (focused && (el.selectionStart !== editing.selStart || el.selectionEnd !== editing.selEnd)) {
      try {
        el.setSelectionRange(editing.selStart, editing.selEnd)
      } catch {
        /* ignore */
      }
    }
    onMeasure?.(el)
    syncScroll()
  }, [editing, focused, onMeasure])

  const accept = (index: number): boolean => {
    if (!ac || !editing) return false
    const item = ac.items[index]
    if (!item) return false
    const insert = ('insert' in item ? item.insert : undefined) ?? item.name + (item.category === 'Name' || item.category === 'Table' ? '' : '(')
    const t = editing.text.slice(0, ac.start) + insert + editing.text.slice(caret)
    const c = ac.start + insert.length
    useUi.getState().patchEditing({ text: t, selStart: c, selEnd: c, point: null })
    return true
  }

  const handle: AutocompleteHandle = {
    open: !!ac,
    move: (d) => setAcIndex((i) => (ac ? (i + d + ac.items.length) % ac.items.length : 0)),
    accept: () => accept(acIndex),
    close: () => ac && setAcDismissed(`${ac.start}:${ac.prefix}`)
  }

  const onKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    const el = e.currentTarget
    if (!useUi.getState().editing) return
    if (editorKeyDown(e.nativeEvent, source, handle, () => ({ start: el.selectionStart, end: el.selectionEnd }))) {
      e.preventDefault()
      e.stopPropagation()
    }
  }

  const onChange = (e: React.ChangeEvent<HTMLTextAreaElement>) => {
    const el = e.currentTarget
    setAcDismissed(null)
    useUi.getState().patchEditing({ text: el.value, selStart: el.selectionStart, selEnd: el.selectionEnd, point: null })
  }

  const onSelect = (e: React.SyntheticEvent<HTMLTextAreaElement>) => {
    const el = e.currentTarget
    const ed = useUi.getState().editing
    if (!ed) return
    if (ed.selStart !== el.selectionStart || ed.selEnd !== el.selectionEnd) useUi.getState().patchEditing({ selStart: el.selectionStart, selEnd: el.selectionEnd })
  }

  const onFocus = () => {
    const ed = useUi.getState().editing
    if (ed && ed.source !== source) useUi.getState().patchEditing({ source, mode: source === 'bar' ? 'edit' : ed.mode })
  }

  const sigParts = useMemo(() => {
    if (!sig) return null
    const s = sig.info.signature
    const open = s.indexOf('(')
    const close = s.lastIndexOf(')')
    if (open < 0) return { head: s, args: [] as string[], tail: '' }
    const args = s.slice(open + 1, close < 0 ? undefined : close).split(',').map((a) => a.trim()).filter(Boolean)
    return { head: s.slice(0, open + 1), args, tail: ')' }
  }, [sig])

  return (
    <>
      <div className={`fx-input ${className ?? ''}`} style={style}>
        <div className="fx-mirror" aria-hidden="true">
          <div ref={mirrorText}>{renderColored(text, wb, editing)}</div>
        </div>
        <textarea
          ref={ta}
          className="fx-textarea"
          data-editor={source}
          defaultValue={text}
          // Native spellcheck (squiggles + right-click suggestions) for text, never for formulas.
          spellCheck={!/^[=+\-@]/.test(text)}
          autoComplete="off"
          aria-label={ariaLabel}
          onKeyDown={onKeyDown}
          onChange={onChange}
          onSelect={onSelect}
          onFocus={onFocus}
          onScroll={syncScroll}
          wrap={source === 'bar' && expanded ? 'soft' : 'off'}
        />
      </div>
      <FormulaPopup anchor={ta} open={!!(focused && ac)}>
        {ac && (
          <ul className="fx-autocomplete" ref={acList} role="listbox">
            {ac.items.map((f, i) => (
              <li
                key={f.name}
                role="option"
                aria-selected={i === acIndex}
                className={i === acIndex ? 'active' : ''}
                onMouseDown={(e) => {
                  e.preventDefault()
                  setAcIndex(i)
                  accept(i)
                }}
              >
                <span className="fx-ac-name">{f.name}</span>
                {i === acIndex && <span className="fx-ac-desc">{f.description}</span>}
              </li>
            ))}
          </ul>
        )}
      </FormulaPopup>
      <FormulaPopup anchor={ta} open={!!(focused && !ac && sig && sigParts)}>
        {sig && sigParts && (
          <div className="fx-signature">
            {sigParts.head}
            {sigParts.args.map((a, i) => (
              <span key={i}>
                {i > 0 ? `${region().list} ` : ''}
                {i === Math.min(sig.arg, sigParts.args.length - 1) || (sigParts.args[sigParts.args.length - 1] === '...' && i === sigParts.args.length - 2 && sig.arg >= i) ? <b>{a}</b> : a}
              </span>
            ))}
            {sigParts.tail}
            <ArgHelp name={sig.info.name} index={sig.arg} />
          </div>
        )}
      </FormulaPopup>
    </>
  )
}
