/**
 * The "Table Design" contextual tab, the table style gallery (also Home > Format as Table) and the
 * outline group of the Data tab.
 */
import { useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { ChevronDown, Columns3, Filter, FunctionSquare, Group, ListCollapse, ListTree, Maximize2, Palette, Settings2, Shrink, SquareMinus, SquarePlus, Table, Trash2, Ungroup } from 'lucide-react'
import { customStyleGroup, TABLE_STYLE_GROUPS, tableCellStyle, tableStyle, tableStyleLabel, type TableCellStyle } from '@core/model/tableStyles'
import { tableAt } from '@core/model/tables'
import { TOTALS_FUNCTIONS } from '@core/commands'
import type { TableDef } from '@core/model/types'
import { useDoc } from '../state/doc'
import { selectedSheet } from '../state/selectors'
import { useUi, type MenuItem, type UiState } from '../state/ui'
import { run } from '../commands/registry'
import { focusGrid, gridCtl, subscribeViewport, viewportTick } from '../grid/controller'
import { cellRect, visibleRangeBounds } from '../grid/layout'
import { openMenu } from '../menus/menus'
import { FloatingLayer, RButton, RDropdown, RStack } from '../toolbar/controls'
import { AdaptiveGroup as RGroup } from '../toolbar/AdaptiveRibbon'
import { usePresence } from '../motion/presence'
import './tables.css'

type TabId = UiState['ribbonTab']

function useActiveTable(): TableDef | undefined {
  return useDoc((s) => tableAt(selectedSheet(s), s.selection.active.row, s.selection.active.col))
}

type LookOptions = Pick<TableDef, 'headerRow' | 'totalsRow' | 'showBandedRows' | 'showBandedColumns' | 'showFirstColumn' | 'showLastColumn'>
const PLAIN: LookOptions = { headerRow: true, totalsRow: false, showBandedRows: true }

/** A small picture of a style: 5 rows of 5 cells, with the table's own options (as Excel previews them). */
export function StyleThumb({ name, options = PLAIN }: { name: string; options?: LookOptions }): React.JSX.Element {
  const colors = useDoc((s) => s.workbook.theme.colors), custom = useDoc((s) => s.workbook.props.tableStyles)
  const cells = useMemo(() => {
    const def = name ? tableStyle(name, colors, custom) : undefined
    const t = { ...options, range: { start: { row: 0, col: 0 }, end: { row: 4, col: 4 } } }
    return Array.from({ length: 25 }, (_, i) => (def ? tableCellStyle(def, t, Math.floor(i / 5), i % 5) : null))
  }, [name, options, colors, custom])
  return <StylePicture cells={cells} />
}

/** Painted cells in rows of 5, as a small picture. */
export function StylePicture({ cells }: { cells: (TableCellStyle | null)[] }): React.JSX.Element {
  const n = cells.length / 5
  const W = 11, H = n > 5 ? 6 : 8
  return (
    <svg className="ts-thumb" width={5 * W + 1} height={n * H + 1} viewBox={`0 0 ${5 * W + 1} ${n * H + 1}`} aria-hidden="true">
      <rect width="100%" height="100%" fill="#ffffff" />
      {cells.map((c, i) => c?.fill && <rect key={i} x={(i % 5) * W} y={Math.floor(i / 5) * H} width={W + 1} height={H + 1} fill={c.fill} />)}
      {cells.map((c, i) => {
        const x = (i % 5) * W, y = Math.floor(i / 5) * H
        const line = (k: string, x1: number, y1: number, x2: number, y2: number, e?: { color?: string }) => e && <line key={k} x1={x1 + 0.5} y1={y1 + 0.5} x2={x2 + 0.5} y2={y2 + 0.5} stroke={e.color ?? '#000000'} strokeWidth={1} />
        return (
          <g key={i}>
            {line('t', x, y, x + W, y, c?.top)}
            {line('b', x, y + H, x + W, y + H, c?.bottom)}
            {line('l', x, y, x, y + H, c?.left)}
            {line('r', x + W, y, x + W, y + H, c?.right)}
            <rect x={x + 3} y={y + H / 2} width={W - 5} height={1} fill={c?.color ?? '#000000'} />
          </g>
        )
      })}
    </svg>
  )
}

interface GalleryProps {
  /** What the styles are for: "Table styles". */
  title: string
  groups: { label: string; names: string[] }[]
  /** The style in use; undefined = none to clear. */
  current?: string
  nameOf: (name: string) => string
  thumb: (name: string) => React.ReactNode
  clear: string
  onPick: (name: string | null) => void
}

function Gallery({ title, groups, current, nameOf, thumb, clear, onPick }: GalleryProps): React.JSX.Element {
  const ref = useRef<HTMLDivElement>(null)
  // Arrow keys move through the swatches (they lie in rows of 7).
  const onKey = (e: React.KeyboardEvent) => {
    const step = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: 7, ArrowUp: -7 }[e.key]
    if (!step) return
    const all = [...ref.current!.querySelectorAll<HTMLButtonElement>('.ts-item')]
    const next = all[all.indexOf(document.activeElement as HTMLButtonElement) + step]
    e.preventDefault()
    next?.focus()
    next?.scrollIntoView({ block: 'nearest' })
  }
  return (
    <div className="ts-gallery" role="dialog" aria-label={title} ref={ref} onKeyDown={onKey}>
      {groups.map((g) => (
        <div key={g.label}>
          <div className="ts-title">{g.label}</div>
          <div className="ts-grid">
            {g.names.map((n) => (
              <button key={n} className={`ts-item ${n === current ? 'active' : ''}`} title={nameOf(n)} aria-label={nameOf(n)} aria-pressed={n === current} onClick={() => onPick(n)}>
                {thumb(n)}
              </button>
            ))}
          </div>
        </div>
      ))}
      {current !== undefined && <button className="ts-clear" onClick={() => onPick(null)}>{clear}</button>}
    </div>
  )
}

/** Large ribbon button that opens the gallery. `command` gets the chosen style's name. */
export function GalleryButton({ label, large, disabled, ...gallery }: GalleryProps & { label: string; large?: boolean; disabled?: boolean }): React.JSX.Element {
  const ref = useRef<HTMLButtonElement>(null)
  const [open, setOpen] = useState(false)
  const presence = usePresence(open)
  return (
    <>
      <button ref={ref} className={`rb-btn rb-dropdown ${large ? 'rb-large' : ''}`} aria-label={label} aria-haspopup="dialog" aria-expanded={open} title={label} disabled={disabled} onMouseDown={(e) => e.preventDefault()} onClick={() => setOpen((o) => !o)}>
        {large ? <Palette size={22} strokeWidth={1.75} /> : <Table size={16} strokeWidth={1.75} />}
        <span className="rb-label">{label}</span>
        <ChevronDown size={10} className="rb-caret" />
      </button>
      {presence.mounted && (
        <FloatingLayer anchor={ref} onClose={() => setOpen(false)} maxHeight={460} closing={presence.closing} onPlaced={() => document.querySelector<HTMLElement>('.ts-gallery .ts-item.active, .ts-gallery .ts-item')?.focus({ preventScroll: true })}>
          <Gallery {...gallery} onPick={(n) => { setOpen(false); gallery.onPick(n); focusGrid() }} />
        </FloatingLayer>
      )}
    </>
  )
}

/** The styles of the gallery: those of the file first, then Excel's. */
function useTableStyleGroups(): { label: string; names: string[] }[] {
  const custom = useDoc((s) => s.workbook.props.tableStyles)
  return useMemo(() => [...customStyleGroup(custom, 'table'), ...TABLE_STYLE_GROUPS], [custom])
}

export function StyleGalleryButton({ label, large, table, onPick }: { label: string; large?: boolean; table?: TableDef; onPick: (name: string | null) => void }): React.JSX.Element {
  const groups = useTableStyleGroups()
  return <GalleryButton label={label} large={large} title="Table styles" groups={groups} current={table ? (table.styleName ?? '') : undefined} nameOf={tableStyleLabel} thumb={(n) => <StyleThumb name={n} options={table} />} clear="Clear (no table style)" onPick={onPick} />
}

/** Home > Format as Table: pick a style; outside a table the Create Table dialog follows. */
export function FormatAsTableButton(): React.JSX.Element {
  const table = useActiveTable()
  return <StyleGalleryButton label="Format as Table" table={table} onPick={(n) => (n === null ? run('table.style', null) : run('insert.table', n))} />
}

function TableNameBox({ table }: { table: TableDef }): React.JSX.Element {
  const [text, setText] = useState(table.name)
  useEffect(() => setText(table.name), [table.id, table.name])
  const commit = () => { if (text.trim() && text.trim() !== table.name) run('table.rename', text); else setText(table.name) }
  return (
    <input
      className="tbl-name"
      aria-label="Table Name"
      title="Table Name: used in formulas, such as =SUM(Table1[Sales])"
      value={text}
      spellCheck={false}
      onChange={(e) => setText(e.target.value)}
      onFocus={(e) => e.currentTarget.select()}
      onBlur={() => setText(table.name)}
      onKeyDown={(e) => {
        if (e.key === 'Enter') { e.preventDefault(); commit(); focusGrid() }
        else if (e.key === 'Escape') { setText(table.name); focusGrid() }
        e.stopPropagation()
      }}
    />
  )
}

export function TableDesignTab(): React.JSX.Element | null {
  const t = useActiveTable()
  if (!t) return null
  const check = (label: string, key: string, on: boolean, disabled = false) => (
    <label className="rb-check">
      <input type="checkbox" checked={on} disabled={disabled} onChange={() => { run('table.option', key); focusGrid() }} /> {label}
    </label>
  )
  return (
    <>
      <RGroup label="Properties" icon={Table}>
        <RStack>
          <span className="tbl-name-label">Table Name:</span>
          <TableNameBox table={t} />
          <RButton icon={Maximize2} label="Resize Table" command="table.resize" showLabel />
        </RStack>
      </RGroup>
      <RGroup label="Tools" icon={Trash2}>
        <RStack>
          <RButton icon={Trash2} label="Remove Duplicates" command="data.removeDuplicates" showLabel />
          <RButton icon={Shrink} label="Convert to Range" command="table.convert" showLabel title="Convert to Range: keep the cells and their look, drop the table" />
          <RButton icon={Filter} label="Insert Slicer" command="insert.slicer" showLabel title="Insert Slicer: buttons that filter this table" />
        </RStack>
      </RGroup>
      <RGroup label="Table Style Options" icon={Columns3}>
        <RStack>
          {check('Header Row', 'headerRow', t.headerRow)}
          {check('Total Row', 'totalsRow', t.totalsRow)}
          {check('Banded Rows', 'showBandedRows', !!t.showBandedRows)}
        </RStack>
        <RStack>
          {check('First Column', 'showFirstColumn', !!t.showFirstColumn)}
          {check('Last Column', 'showLastColumn', !!t.showLastColumn)}
          {check('Banded Columns', 'showBandedColumns', !!t.showBandedColumns)}
        </RStack>
        <RStack>{check('Filter Button', 'filterButton', t.headerRow && t.filterButton !== false, !t.headerRow)}</RStack>
      </RGroup>
      <RGroup label="Table Styles" icon={Palette}>
        <QuickStyles table={t} />
        <StyleGalleryButton label="More Styles" large table={t} onPick={(n) => run('table.style', n)} />
      </RGroup>
    </>
  )
}

/** The seven styles around the current one, as the ribbon shows them before the gallery opens. */
function QuickStyles({ table }: { table: TableDef }): React.JSX.Element {
  const groups = useTableStyleGroups()
  const names = useMemo(() => {
    const g = groups.find((x) => x.names.includes(table.styleName ?? '')) ?? TABLE_STYLE_GROUPS[1]
    const i = Math.max(0, g.names.indexOf(table.styleName ?? ''))
    const from = Math.min(Math.floor(i / 7) * 7, Math.max(0, g.names.length - 7))
    return g.names.slice(from, from + 7)
  }, [table.styleName, groups])
  return (
    <div className="ts-quick" role="group" aria-label="Table styles">
      {names.map((n) => (
        <button key={n} className={`ts-item ${n === table.styleName ? 'active' : ''}`} title={tableStyleLabel(n)} aria-label={tableStyleLabel(n)} aria-pressed={n === table.styleName} onMouseDown={(e) => e.preventDefault()} onClick={() => { run('table.style', n); focusGrid() }}>
          <StyleThumb name={n} options={table} />
        </button>
      ))}
    </div>
  )
}

export function TableTabBody({ tab }: { tab: TabId }): React.JSX.Element | null {
  return tab === 'tableDesign' ? <TableDesignTab /> : null
}

export function TableContextualTab({ tab, collapsed }: { tab: TabId; collapsed: boolean }): React.JSX.Element | null {
  const t = useActiveTable()
  const on = tab === 'tableDesign'
  useEffect(() => {
    if (on && !t) useUi.getState().set({ ribbonTab: 'home' })
  }, [on, t])
  if (!t) return null
  return (
    <button
      role="tab"
      aria-selected={on}
      className={`ribbon-tab contextual ${on ? 'active' : ''}`}
      onClick={() => useUi.getState().set({ ribbonTab: 'tableDesign', ribbonCollapsed: false })}
      onDoubleClick={() => useUi.getState().set({ ribbonCollapsed: !collapsed })}
    >
      Table Design
    </button>
  )
}

/** Data > Outline. */
export function OutlineGroup(): React.JSX.Element {
  const m = (label: string, command: string): MenuItem => ({ label, command })
  return (
    <RGroup label="Outline" icon={ListTree} compact>
      <RDropdown icon={Group} label="Group" large items={() => [m('Group…', 'data.group'), m('Auto Outline', 'data.autoOutline')]} />
      <RDropdown icon={Ungroup} label="Ungroup" large items={() => [m('Ungroup…', 'data.ungroup'), m('Clear Outline', 'data.clearOutline')]} />
      <RButton icon={ListCollapse} label="Subtotal" command="data.subtotal" large title="Subtotal: totals at each change in a column" />
      <RStack>
        <RButton icon={SquarePlus} label="Show Detail" command="data.showDetail" showLabel />
        <RButton icon={SquareMinus} label="Hide Detail" command="data.hideDetail" showLabel />
        <RButton icon={Settings2} label="Settings" command="data.outlineSettings" showLabel title="Outline settings: where summary rows and columns are" />
      </RStack>
    </RGroup>
  )
}

/** The function list at the right of the active cell in a total row. */
export function TotalsButton(): React.JSX.Element | null {
  useSyncExternalStore(subscribeViewport, viewportTick)
  const table = useActiveTable()
  const at = useDoc((s) => s.selection.active)
  const editing = useUi((s) => s.editing)
  const vp = gridCtl.current?.viewport()
  if (!table?.totalsRow || at.row !== table.range.end.row || editing || !vp || !visibleRangeBounds(vp, { start: at, end: at })) return null
  const column = table.columns[at.col - table.range.start.col]
  const current = column?.totalsFunction ?? 'none'
  const rc = cellRect(vp, at.row, at.col)
  return (
    <button
      className="dv-arrow"
      style={{ left: rc.x + rc.w + 1, top: rc.y + rc.h - Math.min(rc.h, 20) }}
      aria-label={`Total for ${column?.name ?? 'this column'}`}
      title="Total for this column"
      onPointerDown={(e) => e.preventDefault()}
      onClick={(e) => {
        const b = e.currentTarget.getBoundingClientRect()
        openMenu(b.left, b.bottom + 1, [
          ...TOTALS_FUNCTIONS.map((f): MenuItem => ({ label: f.label, command: 'table.totals', arg: f.id, checked: f.id === current })),
          { separator: true },
          { label: 'More Functions…', command: 'insert.function', checked: current === 'custom' }
        ], e.currentTarget)
      }}
    >
      <FunctionSquare size={12} aria-hidden="true" />
    </button>
  )
}
