/** Formulas > Watch Window: chosen cells with their values, whatever sheet is on screen. */
import { useState } from 'react'
import { Eye, Trash2, X } from 'lucide-react'
import { formatAddress } from '@core/model/address'
import type { WatchRow } from '@core/commands'
import { localInput } from '@core/locale/formulaText'
import { cmd } from '../host/cmd'
import { docQuery } from '../host/route'
import { useDocValue } from '../host/useDocValue'
import { MOTION, motionState, usePresence } from '../motion/presence'
import { run } from '../commands/registry'
import { useDoc } from '../state/doc'
import { attempt } from '../tables/tableActions'
import { goToCell } from './auditActions'
import { useAudit } from './state'
import './audit.css'

export function WatchWindow(): React.JSX.Element | null {
  const open = useAudit((s) => s.watchOpen)
  const { mounted, closing } = usePresence(open, MOTION.base)
  return mounted ? <WatchPane closing={closing} /> : null
}

const idOf = (w: Pick<WatchRow, 'sheetId' | 'row' | 'col'>) => `${w.sheetId}:${w.row}:${w.col}`

function WatchPane({ closing }: { closing: boolean }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const version = useDoc((s) => s.version)
  const { value: rows } = useDocValue<WatchRow[]>(() => docQuery('watchRows'), [wb, version], [])
  const [picked, setPicked] = useState<Set<string>>(new Set())
  const chosen = rows.filter((r) => picked.has(idOf(r)))
  const click = (w: WatchRow, add: boolean) => {
    const n = new Set(add ? picked : [])
    if (!n.delete(idOf(w))) n.add(idOf(w))
    setPicked(n)
  }
  const remove = () => { if (chosen.length) attempt(() => cmd.deleteWatches(wb, chosen)); setPicked(new Set()) }
  return (
    <section className="watch-window" aria-label="Watch Window" data-motion="fade" data-state={motionState(closing)} inert={closing}>
      <header>
        <b>Watch Window</b>
        <button className="btn" onClick={() => run('formulas.addWatch')} title="Watch the selected cells"><Eye size={13} /> Add Watch</button>
        <button className="btn" disabled={!chosen.length} onClick={remove}><Trash2 size={13} /> Delete Watch</button>
        <span className="flex" />
        <button className="icon-btn" aria-label="Close Watch Window" title="Close Watch Window" onClick={() => useAudit.getState().set({ watchOpen: false })}><X size={14} /></button>
      </header>
      <div className="watch-list" tabIndex={0} onKeyDown={(e) => { if (e.key === 'Delete') { e.preventDefault(); remove() } }}>
        <table className="dlg-table selectable">
          <thead><tr><th>Sheet</th><th>Name</th><th>Cell</th><th>Value</th><th>Formula</th></tr></thead>
          <tbody>
            {rows.length === 0 && <tr><td colSpan={5} className="muted">Select cells and choose Add Watch to follow their values here.</td></tr>}
            {rows.map((w) => (
              <tr key={idOf(w)} className={picked.has(idOf(w)) ? 'active' : ''} onClick={(e) => click(w, e.ctrlKey || e.metaKey)} onDoubleClick={() => goToCell(w)} title="Double-click to go to the cell">
                <td>{w.sheet}</td><td>{w.name}</td><td>{formatAddress(w)}</td><td className="watch-value">{w.value}</td><td className="mono">{localInput(w.formula)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  )
}
