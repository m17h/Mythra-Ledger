/** Editing the text of a shape where it stands on the sheet. The text is taken over when the editor closes. */
import { useEffect, useLayoutEffect, useRef } from 'react'
import { create } from 'zustand'
import { parasHtml, textStyle, type ShapeContext } from '@core/shapes/render'
import { lookAt, plainText, setLook, setParas, textLength, type LookPatch, type TextRange } from '@core/shapes/text'
import type { ShapeDef, ShapeText, TextLook, TextPara } from '@core/shapes/types'
import { focusGrid, focusKeeper } from '../grid/controller'
import { modKey } from '../state/ui'
import { useObjects } from './state'
import { readRange, readText, writeRange } from './textDom'

export interface TextEditing {
  id: string
  text: ShapeText
  range: TextRange
  /** Look of what is selected, or of what would be typed. */
  look: TextLook
}
/** The text being edited, as it is now. */
export const useTextEditing = create<{ now: TextEditing | null }>(() => ({ now: null }))
/** Format the selected characters or paragraphs of the text being edited. False when none is. */
export const textEditor: { current: { look(patch: LookPatch): void; paras(patch: Partial<Omit<TextPara, 'runs'>>): void; close(): void } | null } = { current: null }

export const cssObject = (css: string): React.CSSProperties => Object.fromEntries(css.split(';').filter(Boolean).map((d) => { const i = d.indexOf(':'), k = d.slice(0, i).trim(); return [k.startsWith('-webkit-') ? 'Webkit' + k.slice(7).replace(/-(.)/g, (_, c: string) => c.toUpperCase()) : k.replace(/-(.)/g, (_, c: string) => c.toUpperCase()), d.slice(i + 1).trim()] }))
const EMPTY: ShapeText = { paras: [{ runs: [] }] }

export function TextEditor(p: { shape: ShapeDef; w: number; h: number; ctx: ShapeContext; typed?: string; all?: boolean; /** Where in the window the caret goes. */ at?: { x: number; y: number }; onDone: (text: ShapeText) => void }): React.JSX.Element {
  const root = useRef<HTMLDivElement>(null), base = useRef<ShapeText>(p.shape.text?.paras.length ? p.shape.text : { ...p.shape.text, ...EMPTY })
  const range = useRef<TextRange>([0, 0]), pending = useRef<LookPatch | null>(null), done = useRef(p.onDone), changed = useRef(false)
  done.current = p.onDone
  const ctx = { ...p.ctx, editing: true }

  const publish = () => {
    const text = readText(root.current!, base.current)
    range.current = readRange(root.current!) ?? range.current
    useTextEditing.setState({ now: { id: p.shape.id, text, range: range.current, look: { ...lookAt(text, range.current), ...(pending.current as TextLook) } } })
    return text
  }
  const show = (text: ShapeText, at: TextRange) => {
    base.current = text
    root.current!.innerHTML = parasHtml(text, ctx)
    root.current!.focus({ preventScroll: true })
    writeRange(root.current!, at)
    range.current = at
    publish()
  }

  useLayoutEffect(() => {
    const el = root.current!
    show(base.current, [0, 0])
    const end = textLength(base.current.paras)
    writeRange(el, p.typed === undefined && p.all ? [0, end] : [end, end])
    const spot = p.at && document.caretRangeFromPoint?.(p.at.x, p.at.y)
    if (spot && el.contains(spot.startContainer)) { const sel = document.getSelection()!; sel.removeAllRanges(); sel.addRange(spot) }
    if (p.typed) { document.execCommand('insertText', false, p.typed); changed.current = true }
    publish()
    textEditor.current = {
      look(patch) {
        const text = readText(el, base.current), at = readRange(el) ?? range.current
        if (at[0] === at[1] && textLength(text.paras)) { pending.current = { ...pending.current, ...patch }; el.focus({ preventScroll: true }); writeRange(el, at); publish(); return }
        changed.current = true
        show(setLook(text, patch, at), at)
      },
      paras(patch) { const text = readText(el, base.current), at = readRange(el) ?? range.current; changed.current = true; show(setParas(text, patch, at), at) },
      close: () => useObjects.setState({ editing: null })
    }
    const keep = () => { el.focus({ preventScroll: true }); writeRange(el, range.current); return true }
    focusKeeper.current = keep
    const onSelection = () => { const at = readRange(el); if (at && (at[0] !== range.current[0] || at[1] !== range.current[1])) { pending.current = null; publish() } }
    document.addEventListener('selectionchange', onSelection)
    return () => {
      document.removeEventListener('selectionchange', onSelection)
      textEditor.current = null
      if (focusKeeper.current === keep) focusKeeper.current = null
      const text = readText(el, base.current)
      useTextEditing.setState({ now: null })
      if (changed.current && JSON.stringify(text) !== JSON.stringify(p.shape.text)) done.current(text)
    }
  }, []) // eslint-disable-line react-hooks/exhaustive-deps
  // Typing anywhere else in the window ends it, so that keys do not go two ways.
  useEffect(() => {
    const onFocus = (e: FocusEvent) => { const t = e.target as Element | null; if (t?.closest?.('.grid-focus-sink')) useObjects.setState({ editing: null }) }
    window.addEventListener('focusin', onFocus)
    return () => window.removeEventListener('focusin', onFocus)
  }, [])

  const style = textStyle(p.shape, base.current, p.w, p.h, ctx)
  return (
    <div style={{ ...cssObject(style.box), overflow: 'visible', pointerEvents: 'none' }}>
      <div
        ref={root} className="shape-text-editor" style={{ ...cssObject(style.block), pointerEvents: 'auto', minWidth: 2 }}
        contentEditable suppressContentEditableWarning role="textbox" aria-multiline="true" aria-label={`Text of ${p.shape.name ?? 'shape'}`} spellCheck={false}
        onPointerDown={(e) => e.stopPropagation()} onContextMenu={(e) => e.stopPropagation()}
        onInput={(e) => {
          changed.current = true
          const typed = (e.nativeEvent as InputEvent).data, patch = pending.current
          pending.current = null
          if (patch && typed) {
            const at = readRange(root.current!) ?? range.current
            show(setLook(readText(root.current!, base.current), patch, [at[1] - typed.length, at[1]]), at)
          } else publish()
        }}
        onPaste={(e) => { e.preventDefault(); const t = e.clipboardData.getData('text/plain').replace(/\r\n?/g, '\n'); t.split('\n').forEach((line, i) => { if (i) document.execCommand('insertParagraph'); if (line) document.execCommand('insertText', false, line) }) }}
        onCopy={(e) => { const t = useTextEditing.getState().now; if (t) { e.preventDefault(); e.clipboardData.setData('text/plain', plainText(t.text).slice(...t.range)) } }}
        onKeyDown={(e) => {
          e.stopPropagation()
          const k = e.key.toLowerCase(), look = useTextEditing.getState().now?.look ?? {}
          if (e.key === 'Escape') { e.preventDefault(); useObjects.setState({ editing: null }); return }
          if (e.key === 'Tab') { e.preventDefault(); document.execCommand('insertText', false, '\t'); return }
          if (!modKey(e) || e.altKey) return
          const patch: LookPatch | null = k === 'b' ? { bold: !look.bold } : k === 'i' ? { italic: !look.italic } : k === 'u' ? { underline: look.underline ? undefined : 'single' } : k === '5' ? { strike: look.strike ? undefined : true } : null
          if (patch) { e.preventDefault(); textEditor.current?.look(patch) }
          if (e.key === 'Enter') { e.preventDefault(); useObjects.setState({ editing: null }); focusGrid() }
        }}
      />
    </div>
  )
}
