/** The rows of a query for looking at: only what is in view is in the page. */
import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { ChevronDown } from 'lucide-react'
import { isError, toText, type QueryColumn } from '@core/query'
import type { CellValue } from '@core/model/types'
import { TYPE_NAMES, TYPE_SIGNS } from './stepText'

const ROW = 23, HEAD = 34, NUMBERS = 52
const WIDTH = 140

export interface GridUse {
  chosen: string[]
  onChoose(names: string[]): void
  onRename(name: string): void
  /** Menus of a column; `at` is the button they open under. */
  typeMenu(name: string, at: HTMLElement): void
  filterMenu(name: string, at: HTMLElement): void
  columnMenu(name: string, x: number, y: number): void
}

export function QueryGrid({ columns, rows, locale, use }: { columns: QueryColumn[]; rows: CellValue[][]; locale?: string; use?: GridUse }): React.JSX.Element {
  const box = useRef<HTMLDivElement>(null), [view, setView] = useState({ x: 0, y: 0, w: 900, h: 500 }), from = useRef<string | null>(null)
  const look = () => { const b = box.current; if (b) setView((v) => (v.x === b.scrollLeft && v.y === b.scrollTop && v.w === b.clientWidth && v.h === b.clientHeight ? v : { x: b.scrollLeft, y: b.scrollTop, w: b.clientWidth, h: b.clientHeight })) }
  useLayoutEffect(look, [columns.length, rows.length])
  useEffect(() => { if (typeof ResizeObserver === 'undefined' || !box.current) return; const o = new ResizeObserver(look); o.observe(box.current); return () => o.disconnect() }, [])
  const c0 = Math.max(0, Math.floor((view.x - NUMBERS) / WIDTH) - 1), c1 = Math.min(columns.length, c0 + Math.ceil((view.w || 900) / WIDTH) + 3)
  const r0 = Math.max(0, Math.floor(view.y / ROW) - 5), r1 = Math.min(rows.length, r0 + Math.ceil((view.h || 500) / ROW) + 10)
  const shown = columns.slice(c0, c1), left = (i: number) => NUMBERS + (c0 + i) * WIDTH
  const choose = (name: string, e: { shiftKey: boolean; ctrlKey: boolean; metaKey: boolean }) => {
    if (!use) return
    const names = columns.map((c) => c.name)
    if (e.shiftKey && from.current && names.includes(from.current)) { const [a, b] = [names.indexOf(from.current), names.indexOf(name)].sort((x, y) => x - y); return use.onChoose(names.slice(a, b + 1)) }
    from.current = name
    use.onChoose(e.ctrlKey || e.metaKey ? (use.chosen.includes(name) ? use.chosen.filter((n) => n !== name) : [...use.chosen, name]) : [name])
  }
  return (
    <div ref={box} className="gd-grid" onScroll={look} role="grid" aria-label="Preview" aria-rowcount={rows.length + 1} aria-colcount={columns.length} tabIndex={0}
      onKeyDown={(e) => {
        if (!use || e.target !== e.currentTarget || !columns.length) return
        const names = columns.map((c) => c.name), d = e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0
        if (!d) return
        e.preventDefault()
        const at = Math.max(0, Math.min(names.length - 1, names.indexOf(use.chosen.at(-1) ?? '') + d)), b = box.current!
        choose(names[at], { shiftKey: e.shiftKey, ctrlKey: false, metaKey: false })
        if (NUMBERS + (at + 1) * WIDTH > b.scrollLeft + b.clientWidth) b.scrollLeft = NUMBERS + (at + 1) * WIDTH - b.clientWidth
        else if (at * WIDTH < b.scrollLeft) b.scrollLeft = at * WIDTH
      }}>
      <div className="gd-space" style={{ width: NUMBERS + columns.length * WIDTH, height: HEAD + rows.length * ROW }}>
        <div className="gd-head" role="row" style={{ height: HEAD }}>
          {shown.map((c, i) => (
            <div key={c.name} role="columnheader" aria-selected={use?.chosen.includes(c.name)} className={`gd-th ${use?.chosen.includes(c.name) ? 'active' : ''}`} style={{ left: left(i), width: WIDTH }} title={`${c.name}\n${TYPE_NAMES.find(([t]) => t === c.type)?.[1]}`}
              onClick={(e) => choose(c.name, e)} onDoubleClick={() => use?.onRename(c.name)}
              onContextMenu={(e) => { if (!use) return; e.preventDefault(); if (!use.chosen.includes(c.name)) use.onChoose([c.name]); use.columnMenu(c.name, e.clientX, e.clientY) }}>
              {use ? <button type="button" className="gd-type" aria-label={`Type of ${c.name}`} title="Change the type" onClick={(e) => { e.stopPropagation(); use.typeMenu(c.name, e.currentTarget) }}>{TYPE_SIGNS[c.type]}</button> : <span className="gd-type">{TYPE_SIGNS[c.type]}</span>}
              <span className="gd-cut">{c.name}</span>
              {use && <button type="button" className="gd-drop" aria-label={`Sort and filter ${c.name}`} title="Sort and filter" onClick={(e) => { e.stopPropagation(); use.filterMenu(c.name, e.currentTarget) }}><ChevronDown size={12} /></button>}
            </div>
          ))}
        </div>
        {rows.slice(r0, r1).map((r, k) => (
          <div key={r0 + k} role="row" className="gd-tr" style={{ top: HEAD + (r0 + k) * ROW, height: ROW }}>
            <span className="gd-no" style={{ width: NUMBERS }}>{r0 + k + 1}</span>
            {shown.map((c, i) => {
              const v = r[c0 + i] ?? null, bad = isError(v), text = bad ? 'Error' : v === null ? 'null' : toText(v, c.type, locale)
              return <span key={c.name} role="gridcell" className={`gd-td ${bad ? 'bad' : v === null ? 'none' : typeof v === 'number' ? 'right' : ''} ${use?.chosen.includes(c.name) ? 'active' : ''}`} style={{ left: left(i), width: WIDTH }} title={bad ? (v as { code: string }).code : text}>{text.length > 200 ? `${text.slice(0, 200)}…` : text}</span>
            })}
          </div>
        ))}
      </div>
      {!rows.length && columns.length > 0 && <p className="gd-empty">There are no rows.</p>}
    </div>
  )
}
