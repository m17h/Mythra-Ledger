/** Outline symbols beside the row headers and above the column headers: levels, brackets, + / -. */
import { useSyncExternalStore } from 'react'
import { colToLetters } from '@core/model/address'
import { summaryBefore } from '@core/model/outline'
import type { Sheet } from '@core/model/sheet'
import type { RowColGroup } from '@core/model/types'
import { cmd } from '../host/cmd'
import { commitEdit } from '../editing/session'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { attempt } from '../tables/tableActions'
import { focusGrid, subscribeViewport, viewportTick } from './controller'
import { usePane } from './panes'
import { outlineLayout } from './outlineLayout'
import type { Viewport } from './layout'

type Axis = 'row' | 'col'

/** Finish a cell edit first (a refused entry keeps the editor open and the outline as it is). */
async function act(fn: () => void): Promise<void> {
  if (useUi.getState().editing && !(await commitEdit(null))) return
  attempt(fn)
  focusGrid()
}
const keepFocus = (e: React.MouseEvent) => e.preventDefault()

export function OutlineGutter({ axis, sheet, vp: fallback }: { axis: Axis; sheet: Sheet; vp: Viewport }): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  useDoc((s) => s.version)
  const off = useUi((s) => s.hideOutline), pane = usePane()
  const groups = axis === 'row' ? sheet.props.rowGroups : sheet.props.colGroups
  if (off || !groups.length) return null
  const vp = pane.ctl.current?.viewport() ?? fallback
  const lay = outlineLayout(vp, axis, groups, axis === 'row' ? sheet.hiddenRows : sheet.hiddenCols, summaryBefore(sheet.props, axis))
  if (!lay) return null
  const row = axis === 'row'
  const { slot } = lay
  // along the axis -> main, across it -> cross
  const box = (main: number, mainSize: number, cross: number, crossSize: number): React.CSSProperties =>
    row ? { top: main, height: mainSize, left: cross, width: crossSize } : { left: main, width: mainSize, top: cross, height: crossSize }
  const mid = (level: number) => 2 + (level - 0.5) * slot
  const name = (g: RowColGroup) => (row ? `rows ${g.start + 1} to ${g.end + 1}` : `columns ${colToLetters(g.start)} to ${colToLetters(g.end)}`)
  const toggle = (g: RowColGroup, collapsed: boolean) => void act(() => cmd.setGroupCollapsed(useDoc.getState().workbook, sheet.id, axis, { start: g.start, end: g.end, level: g.level }, collapsed))
  const header = row ? vp.geom.headerH : vp.geom.headerW
  const lvl = Math.min(slot - 2, header - 2, 16)

  return (
    <div className={`outline-gutter outline-${axis}`} style={row ? { width: lay.thickness } : { height: lay.thickness }} role="group" aria-label={row ? 'Row outline' : 'Column outline'} onMouseDown={keepFocus}>
      {lvl >= 7 && Array.from({ length: lay.levels }, (_, i) => (
        <button
          key={i}
          type="button"
          tabIndex={-1}
          className="outline-btn outline-level"
          style={{ ...box((header - lvl) / (row ? 2 : 1) - (row ? 0 : 2), lvl, mid(i + 1) - lvl / 2, lvl), fontSize: Math.max(7, Math.round(lvl * 0.68)) }}
          title={`Show ${row ? 'row' : 'column'} level ${i + 1}`}
          aria-label={`Show ${row ? 'row' : 'column'} level ${i + 1}`}
          onClick={() => void act(() => cmd.showOutlineLevel(useDoc.getState().workbook, sheet.id, axis, i + 1))}
        >{i + 1}</button>
      ))}
      {lay.panes.map((p, n) => (
        <div key={n} className="outline-pane" style={row ? { top: p.pos, height: p.size, left: 0, right: 0 } : { left: p.pos, width: p.size, top: 0, bottom: 0 }}>
          {p.dots.map((d) => <span key={`d${d.at}`} className="outline-dot" style={box(d.at - 1, 2, mid(d.level + 1) - 1, 2)} />)}
          {p.bars.map((b) => (
            <span key={`b${b.group.level}:${b.group.start}`} className="outline-bar" style={box(b.from, b.to - b.from, mid(b.group.level) - 5, 10)} title="Hide detail" onClick={() => toggle(b.group, true)}>
              <i style={box(b.tick === 'from' ? 2 : 0, b.to - b.from - (b.tick ? 2 : 0), 4, 2)} />
              {b.tick && <i style={box(b.tick === 'from' ? 2 : b.to - b.from - 4, 2, 4, 6)} />}
            </span>
          ))}
          {p.buttons.map((b) => (
            <button
              key={`g${b.group.level}:${b.group.start}`}
              type="button"
              tabIndex={-1}
              className="outline-btn"
              style={{ ...box(b.at - b.size / 2, b.size, mid(b.group.level) - b.size / 2, b.size), fontSize: b.size }}
              title={b.collapsed ? 'Show detail' : 'Hide detail'}
              aria-label={`${b.collapsed ? 'Show' : 'Hide'} detail for ${name(b.group)}`}
              aria-expanded={!b.collapsed}
              onClick={() => toggle(b.group, !b.collapsed)}
            >
              <svg viewBox="0 0 9 9" aria-hidden="true"><path d={b.collapsed ? 'M1.5 4.5h6M4.5 1.5v6' : 'M1.5 4.5h6'} /></svg>
            </button>
          ))}
        </div>
      ))}
    </div>
  )
}
