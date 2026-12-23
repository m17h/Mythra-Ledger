/**
 * In-cell editor for text with formatting inside it. The text and its runs live in the edit state;
 * this draws them and turns what the browser wants to change (`beforeinput`) into edits of that
 * state, so the two cannot drift apart. Only an input method composes in the DOM first.
 */
import { useEffect, useLayoutEffect, useRef } from 'react'
import { flushSync } from 'react-dom'
import { segments } from '@core/model/richText'
import type { DeepReadonly } from '@core/model/styles'
import type { FontStyle } from '@core/model/types'
import { useUi } from '../state/ui'
import { editorKeyDown } from '../commands/keyboard'
import { undoEdit } from './richEdit'

const NO_LIST = { open: false, move: () => {}, accept: () => false, close: () => {} }

function offsetIn(root: Node, node: Node, offset: number): number {
  const r = document.createRange()
  r.selectNodeContents(root)
  try { r.setEnd(node, offset) } catch { return 0 }
  return r.toString().length
}

function pointAt(root: Node, offset: number): [Node, number] {
  const walk = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
  let last: Text | null = null
  for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
    if (offset <= n.length) return [n, offset]
    offset -= n.length
    last = n
  }
  return last ? [last, last.length] : [root, 0]
}

export interface RichInputProps {
  className?: string
  style?: React.CSSProperties
  /** Look of a run; without a font it looks like the cell. */
  look: (font: DeepReadonly<FontStyle> | undefined) => Partial<CSSStyleDeclaration>
  /** Changes when `look` does. */
  lookKey: string
  onMeasure?: (el: HTMLElement) => void
  ariaLabel: string
}

export function RichInput({ className, style, look, lookKey, onMeasure, ariaLabel }: RichInputProps): React.JSX.Element {
  const editing = useUi((s) => s.editing)
  const ref = useRef<HTMLDivElement>(null)
  const composing = useRef(false)
  const drawn = useRef('')
  const focused = editing?.source === 'cell'

  const selection = () => {
    const root = ref.current, s = document.getSelection()
    if (!root || !s?.anchorNode || !s.focusNode || !root.contains(s.anchorNode) || !root.contains(s.focusNode)) return null
    const a = offsetIn(root, s.anchorNode, s.anchorOffset), b = offsetIn(root, s.focusNode, s.focusOffset)
    return { start: Math.min(a, b), end: Math.max(a, b) }
  }

  useLayoutEffect(() => {
    const root = ref.current
    if (!root || !editing || composing.current) return
    const { text, runs, selStart, selEnd } = editing
    const key = JSON.stringify([text, runs, lookKey])
    if (key !== drawn.current) {
      const spans: Node[] = segments(text, runs?.length ? runs : [{ at: 0 }]).map((s) => {
        const el = document.createElement('span')
        el.textContent = s.text
        Object.assign(el.style, look(s.font))
        return el
      })
      // The line after a final line break shows only with something on it.
      if (!text || text.endsWith('\n')) spans.push(document.createElement('br'))
      root.replaceChildren(...spans)
      drawn.current = key
    }
    if (focused) {
      if (document.activeElement !== root && !document.activeElement?.closest('.modal, .floating-layer, .rb-combo, .mini-toolbar')) root.focus({ preventScroll: true })
      const now = selection()
      if (!now || now.start !== selStart || now.end !== selEnd) document.getSelection()?.setBaseAndExtent(...pointAt(root, selStart), ...pointAt(root, selEnd))
    }
    onMeasure?.(root)
    const box = root.getBoundingClientRect(), s = document.getSelection()
    const caret = focused && s?.rangeCount ? s.getRangeAt(0).getBoundingClientRect() : null
    if (caret?.height) {
      if (caret.right > box.right - 3) root.scrollLeft += caret.right - box.right + 6
      else if (caret.left < box.left) root.scrollLeft -= box.left - caret.left + 6
      if (caret.bottom > box.bottom) root.scrollTop += caret.bottom - box.bottom
      else if (caret.top < box.top) root.scrollTop -= box.top - caret.top
    }
  }, [editing, focused, lookKey, look, onMeasure])

  useEffect(() => {
    const root = ref.current!
    // Drawn at once: the browser's next event refers to the text as it is then.
    const patch = (text: string, caret: number) => flushSync(() => useUi.getState().patchEditing({ text, selStart: caret, selEnd: caret, point: null }))
    const before = (ev: InputEvent) => {
      const ed = useUi.getState().editing
      if (!ed || composing.current || ev.isComposing || ev.inputType === 'insertCompositionText') return
      ev.preventDefault()
      if (ev.inputType === 'historyUndo' || ev.inputType === 'historyRedo') return void undoEdit(ev.inputType === 'historyUndo' ? -1 : 1)
      const r = ev.getTargetRanges()[0]
      let start = r ? offsetIn(root, r.startContainer, r.startOffset) : ed.selStart
      let end = r ? offsetIn(root, r.endContainer, r.endOffset) : ed.selEnd
      const insert = ev.inputType.startsWith('insert')
      if (!insert && !ev.inputType.startsWith('delete')) return
      if (!insert && !r && start === end) {
        // Chromium does not say what Backspace and the like would delete: let it select that.
        document.getSelection()?.modify('extend', ev.inputType.endsWith('Forward') ? 'forward' : 'backward', ev.inputType.includes('Word') ? 'word' : ev.inputType.includes('Line') ? 'lineboundary' : 'character')
        const s = selection()
        if (s) ({ start, end } = s)
      }
      if (start > end) [start, end] = [end, start]
      const typed = !insert ? '' : /insert(LineBreak|Paragraph)/.test(ev.inputType) ? '\n' : (ev.data ?? ev.dataTransfer?.getData('text/plain') ?? '').replace(/\r\n?/g, '\n')
      if (start === end && !typed) return
      patch(ed.text.slice(0, start) + typed + ed.text.slice(end), start + typed.length)
    }
    const compose = () => { composing.current = true }
    const composed = () => {
      composing.current = false
      drawn.current = ''
      const text = root.textContent ?? '', at = selection()?.end ?? text.length
      patch(text, at)
    }
    const select = () => {
      const ed = useUi.getState().editing
      if (composing.current || document.activeElement !== root || !ed) return
      const s = selection()
      if (s && (s.start !== ed.selStart || s.end !== ed.selEnd)) useUi.getState().patchEditing({ selStart: s.start, selEnd: s.end })
    }
    // While a toolbar box or a dialog has the keyboard, the selection it will format stays visible.
    const marks = CSS.highlights
    const blur = () => {
      const s = document.getSelection()
      if (s?.rangeCount && root.contains(s.anchorNode) && !s.isCollapsed) marks?.set('edit-selection', new Highlight(s.getRangeAt(0).cloneRange()))
    }
    const focus = () => {
      marks?.delete('edit-selection')
      const ed = useUi.getState().editing
      if (ed && ed.source !== 'cell') useUi.getState().patchEditing({ source: 'cell' })
      else if (ed) document.getSelection()?.setBaseAndExtent(...pointAt(root, ed.selStart), ...pointAt(root, ed.selEnd))
    }
    const drag = (e: Event) => e.preventDefault()
    root.addEventListener('beforeinput', before)
    root.addEventListener('compositionstart', compose)
    root.addEventListener('compositionend', composed)
    root.addEventListener('blur', blur)
    root.addEventListener('focus', focus)
    root.addEventListener('dragstart', drag)
    document.addEventListener('selectionchange', select)
    return () => {
      marks?.delete('edit-selection')
      root.removeEventListener('beforeinput', before)
      root.removeEventListener('compositionstart', compose)
      root.removeEventListener('compositionend', composed)
      root.removeEventListener('blur', blur)
      root.removeEventListener('focus', focus)
      root.removeEventListener('dragstart', drag)
      document.removeEventListener('selectionchange', select)
    }
  }, [])

  return (
    <div className={`fx-input ${className ?? ''}`} style={style}>
      <div
        ref={ref}
        className="rich-input"
        data-editor="cell"
        contentEditable="plaintext-only"
        suppressContentEditableWarning
        role="textbox"
        aria-multiline="true"
        aria-label={ariaLabel}
        spellCheck
        onKeyDown={(e) => {
          if (composing.current || e.nativeEvent.isComposing) return
          const at = selection() ?? { start: editing?.selStart ?? 0, end: editing?.selEnd ?? 0 }
          if (editorKeyDown(e.nativeEvent, 'cell', NO_LIST, () => at)) {
            e.preventDefault()
            e.stopPropagation()
          }
        }}
      />
    </div>
  )
}
