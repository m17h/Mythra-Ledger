/** Selection Pane: every object of the sheet, front to back, to select, name, hide and reorder. */
import { useRef, useState } from 'react'
import { ChevronDown, ChevronUp, Eye, EyeOff, X } from 'lucide-react'
import { defaultLabel } from '@core/commands/objects'
import { objectTree, type ObjectNode } from '@core/shapes/place'
import { objectsCmd as objects } from '../host/cmd'
import { useDoc } from '../state/doc'
import { openMenu } from '../menus/menus'
import { focusGrid, revealCell } from '../grid/controller'
import { attempt, orderSelected } from './objectEdit'
import { selectionMenu } from './objectActions'
import { useObjects } from './state'

export function SelectionPaneBody(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), sheetId = useDoc((s) => s.activeSheetId)
  useDoc((s) => s.version)
  const ids = useObjects((s) => s.ids), selected = useObjects((s) => s.selected), [naming, setNaming] = useState<string | null>(null), [over, setOver] = useState<{ id: string; where: 'front' | 'behind' } | null>(null), dragged = useRef<string | null>(null)
  const sheet = wb.getSheet(sheetId), tree = sheet && !sheet.props.chartSheet ? objectTree(sheet.props) : [], set = new Set(selected?.sheetId === sheetId ? ids : [])
  const rows: { node: ObjectNode; depth: number; off: boolean }[] = []
  const walk = (list: ObjectNode[], depth: number, off: boolean) => { for (const node of [...list].reverse()) { const hidden = off || !!node.ref.obj.hidden; rows.push({ node, depth, off: hidden }); walk(node.kids, depth + 1, hidden) } }
  walk(tree, 0, false)
  const change = (list: string[], patch: { hidden?: true | undefined; name?: string }, label: string) => attempt(() => objects.updateObjects(wb, sheetId, list.map((id) => ({ id, set: patch })), { label }))
  const nameOf = (n: ObjectNode) => n.ref.obj.name || defaultLabel(n.ref)
  const pick = (n: ObjectNode, more: boolean) => {
    const id = n.ref.obj.id
    useObjects.getState().select({ sheetId, id, kind: n.ref.kind }, more && set.size ? (set.has(id) ? [...set].filter((x) => x !== id || set.size === 1) : [...set, id]) : [id])
    if (!n.ref.obj.anchor.at) revealCell(n.ref.obj.anchor.from)
  }
  return (
    <>
      <div className="pv-pane-head"><span>Selection</span><button className="icon-btn" aria-label="Close" title="Close" onClick={() => { useObjects.setState({ pane: null }); focusGrid() }}><X size={15} /></button></div>
      <div className="sel-pane-foot" style={{ borderTop: 0 }}>
        <button className="btn" disabled={!rows.length} onClick={() => change(tree.filter((n) => n.ref.obj.hidden).map((n) => n.ref.obj.id), { hidden: undefined }, 'Show all')}>Show All</button>
        <button className="btn" disabled={!rows.length} onClick={() => change(tree.filter((n) => !n.ref.obj.hidden).map((n) => n.ref.obj.id), { hidden: true }, 'Hide all')}>Hide All</button>
        <span style={{ flex: 1 }} />
        <button className="icon-btn" aria-label="Bring Forward" title="Bring Forward" disabled={!set.size} onClick={() => orderSelected('forward')}><ChevronUp size={15} /></button>
        <button className="icon-btn" aria-label="Send Backward" title="Send Backward" disabled={!set.size} onClick={() => orderSelected('backward')}><ChevronDown size={15} /></button>
      </div>
      {!rows.length && <p className="cf-note" style={{ padding: '0 12px' }}>There are no objects on this sheet.</p>}
      <ul className="sel-pane-list" role="listbox" aria-label="Objects on this sheet, front to back" aria-multiselectable="true">
        {rows.map(({ node, depth, off }) => {
          const o = node.ref.obj, id = o.id, on = set.has(id)
          return (
            <li key={id} role="option" aria-selected={on} className={`${on ? 'active' : ''} ${off ? 'off' : ''} ${over?.id === id ? `over-${over.where}` : ''}`} style={{ paddingLeft: 8 + depth * 16 }} draggable={naming !== id}
              onDragStart={(e) => { dragged.current = id; e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', nameOf(node)) }} onDragEnd={() => { dragged.current = null; setOver(null) }}
              onDragOver={(e) => {
                const from = dragged.current && objects.findObject(wb, sheetId, dragged.current)
                if (!from || from.obj.group !== o.group || from.obj.id === id) return setOver(null)
                e.preventDefault()
                const r = e.currentTarget.getBoundingClientRect(), where = e.clientY < r.top + r.height / 2 ? 'front' as const : 'behind' as const
                if (over?.id !== id || over.where !== where) setOver({ id, where })
              }}
              onDrop={(e) => { e.preventDefault(); const from = dragged.current; if (from && over) attempt(() => objects.moveInOrder(wb, sheetId, from, id, over.where)); setOver(null) }}
              onContextMenu={(e) => { e.preventDefault(); if (!on) pick(node, false); openMenu(e.clientX, e.clientY, selectionMenu(sheetId, node.ref.kind === 'chart' && (!on || set.size === 1) ? id : undefined)) }}>
              {naming === id
                ? <input autoFocus aria-label="Name" defaultValue={nameOf(node)} onFocus={(e) => e.target.select()} onBlur={(e) => { const t = e.target.value.trim(); setNaming(null); if (t && t !== nameOf(node)) change([id], { name: t }, 'Rename object') }}
                    onKeyDown={(e) => { if (e.key === 'Enter') e.currentTarget.blur(); else if (e.key === 'Escape') { e.stopPropagation(); e.currentTarget.value = nameOf(node); e.currentTarget.blur() } }} />
                : <button className="name" title={nameOf(node)} onClick={(e) => pick(node, e.ctrlKey || e.metaKey || e.shiftKey)} onDoubleClick={() => setNaming(id)} onKeyDown={(e) => { if (e.key === 'F2') { e.preventDefault(); setNaming(id) } }}>{nameOf(node)}</button>}
              <button className="icon-btn" aria-label={`${o.hidden ? 'Show' : 'Hide'} ${nameOf(node)}`} title={o.hidden ? 'Show' : 'Hide'} onClick={() => change([id], { hidden: o.hidden ? undefined : true }, o.hidden ? 'Show object' : 'Hide object')}>{o.hidden ? <EyeOff size={14} /> : <Eye size={14} />}</button>
            </li>
          )
        })}
      </ul>
    </>
  )
}
