/**
 * Sheet tab bar: switch, add, rename (double-click), drag to reorder, context menu, scroll arrows.
 */
import { sheetTabDisplay } from '../state/selectors'
import { useEffect, useRef, useState } from 'react'
import { ChevronLeft, ChevronRight, Plus } from 'lucide-react'
import { cmd } from '../host/cmd'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { run } from '../commands/registry'
import { refusal } from '../protection/guard'
import { openMenu, sheetTabMenu } from '../menus/menus'
import { canPoint, commitEdit } from '../editing/session'
import { focusGrid } from '../grid/controller'

export function SheetTabs(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const activeId = useDoc((s) => s.activeSheetId)
  useDoc(sheetTabDisplay)
  /** The structure is protected: no adding, renaming or moving. */
  const fixed = useDoc(() => refusal('sheet.move') !== null)
  const [renaming, setRenaming] = useState<string | null>(null)
  const [name, setName] = useState('')
  const [dragId, setDragId] = useState<string | null>(null)
  const [dropIndex, setDropIndex] = useState<number | null>(null)
  const strip = useRef<HTMLDivElement>(null)
  const sheets = wb.sheets.filter((s) => !s.props.hidden)

  useEffect(() => {
    const h = (e: Event) => {
      const id = (e as CustomEvent<string>).detail
      const s = wb.getSheet(id)
      if (!s) return
      setRenaming(id)
      setName(s.name)
    }
    window.addEventListener('cellar:renameSheet', h)
    return () => window.removeEventListener('cellar:renameSheet', h)
  }, [wb])

  useEffect(() => {
    strip.current?.querySelector('.sheet-tab.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' })
  }, [activeId])

  const select = async (id: string) => {
    if (id === activeId) return
    const ui = useUi.getState()
    if (ui.editing) {
      // pointing at another sheet while building a formula keeps the edit open
      if (!canPoint()) {
        const ok = await commitEdit(null)
        if (!ok) return
      } else ui.patchEditing({ source: 'bar', mode: 'enter' })
    }
    useDoc.getState().setActiveSheet(id)
  }

  const finishRename = () => {
    if (!renaming) return
    const id = renaming
    setRenaming(null)
    const s = wb.getSheet(id)
    if (!s || name.trim() === s.name) return focusGrid()
    try {
      cmd.renameSheet(wb, id, name.trim())
    } catch (err) {
      void useUi.getState().showMessage('Rename Sheet', err instanceof Error ? err.message : String(err))
    }
    focusGrid()
  }

  const scroll = (d: number) => strip.current?.scrollBy({ left: d * 120, behavior: 'smooth' })

  return (
    <div className="sheet-tabs">
      <button className="icon-btn" aria-label="Scroll tabs left" title="Scroll tabs left" onClick={() => scroll(-1)}>
        <ChevronLeft size={14} />
      </button>
      <button className="icon-btn" aria-label="Scroll tabs right" title="Scroll tabs right" onClick={() => scroll(1)}>
        <ChevronRight size={14} />
      </button>
      <div className="sheet-strip" ref={strip} role="tablist" aria-label="Sheets">
        {sheets.map((s, i) => (
          <div
            key={s.id}
            role="tab"
            aria-selected={s.id === activeId}
            className={`sheet-tab ${s.id === activeId ? 'active' : ''} ${dropIndex === i && dragId ? 'drop-before' : ''}`}
            style={s.props.tabColor ? ({ '--tab-color': useDoc.getState().workbook.color(s.props.tabColor) } as React.CSSProperties) : undefined}
            draggable={renaming !== s.id && !fixed}
            onMouseDown={(e) => {
              if (useUi.getState().editing && renaming !== s.id) e.preventDefault()
            }}
            onClick={() => void select(s.id)}
            onDoubleClick={() => run('sheet.rename', s.id)}
            onContextMenu={(e) => {
              e.preventDefault()
              void select(s.id)
              openMenu(e.clientX, e.clientY, sheetTabMenu(s.id))
            }}
            onDragStart={(e) => {
              setDragId(s.id)
              e.dataTransfer.effectAllowed = 'move'
              e.dataTransfer.setData('text/x-cellar-sheet', s.id)
            }}
            onDragOver={(e) => {
              if (!dragId) return
              e.preventDefault()
              const r = (e.currentTarget as HTMLElement).getBoundingClientRect()
              setDropIndex(e.clientX < r.left + r.width / 2 ? i : i + 1)
            }}
            onDragEnd={() => {
              setDragId(null)
              setDropIndex(null)
            }}
            onDrop={(e) => {
              e.preventDefault()
              if (dragId && dropIndex !== null) {
                const target = sheets[Math.min(dropIndex, sheets.length - 1)]
                const from = wb.sheetIndex(dragId)
                let to = dropIndex >= sheets.length ? wb.sheets.length - 1 : wb.sheetIndex(target.id)
                if (to > from && dropIndex < sheets.length) to--
                if (to !== from) wb.transact('Move sheet', () => wb.moveSheet(dragId, to))
              }
              setDragId(null)
              setDropIndex(null)
            }}
          >
            {renaming === s.id ? (
              <input
                className="sheet-rename"
                data-motion="fade"
                data-state="open"
                autoFocus
                value={name}
                aria-label="Sheet name"
                onChange={(e) => setName(e.target.value)}
                onBlur={finishRename}
                onFocus={(e) => e.currentTarget.select()}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') finishRename()
                  if (e.key === 'Escape') {
                    setRenaming(null)
                    focusGrid()
                  }
                  e.stopPropagation()
                }}
              />
            ) : (
              <span>{s.name}</span>
            )}
          </div>
        ))}
      </div>
      <button className="icon-btn sheet-add" aria-label="New sheet" title="New Sheet (Shift+F11)" disabled={fixed} onClick={() => run('insert.sheet')}>
        <Plus size={15} />
      </button>
    </div>
  )
}
