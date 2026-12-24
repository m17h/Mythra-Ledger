/** File > Info > Protect Workbook: what guards this workbook now, and the ways to change that. */
import { BookLock, Check, FileLock2, KeyRound, Lock, Stamp, type LucideIcon } from 'lucide-react'
import { run } from '../commands/registry'
import { useDoc } from '../state/doc'
import { isEncrypted } from '../files/lock'
import { closeBackstage } from './Backstage'

export function ProtectCard(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  const { final, protection, fileSharing } = wb.props, guarded = wb.sheets.filter((s) => s.props.protection?.enabled)
  const encrypted = isEncrypted(wb)
  const items: [string, string, string, LucideIcon, boolean][] = [
    ['file.encrypt', 'Encrypt with Password…', encrypted ? 'A password is needed to open this workbook. Change or remove it.' : 'Ask for a password to open this workbook, and encrypt what is in the file.', FileLock2, encrypted],
    ['file.saveOptions', 'Password to Modify…', 'Ask for a password before the file can be overwritten, or suggest opening it read-only.', KeyRound, !!(fileSharing?.password || fileSharing?.readOnlyRecommended)],
    ['review.protectSheet', guarded.some((s) => s.id === useDoc.getState().activeSheetId) ? 'Unprotect Current Sheet…' : 'Protect Current Sheet…', guarded.length ? `Protected: ${guarded.map((s) => s.name).join(', ')}.` : 'Choose what can be changed on the sheet.', Lock, guarded.length > 0],
    ['review.protectWorkbook', protection?.structure ? 'Unprotect Structure…' : 'Protect Structure…', 'Keep sheets from being added, deleted, renamed, moved or hidden.', BookLock, !!protection?.structure],
    ['file.markFinal', final ? 'Edit Anyway' : 'Mark as Final…', final ? 'The workbook is marked as final. Take the mark away to edit it.' : 'Let readers know that the workbook is finished.', Stamp, !!final]
  ]
  return (
    <section className="bs-card">
      <h3>Protect Workbook</h3>
      <div className="bs-protect">
        {items.map(([id, label, desc, I, on]) => (
          <button type="button" key={id} className={on ? 'on' : ''} onClick={() => { closeBackstage(); if (id === 'file.encrypt') window.dispatchEvent(new CustomEvent('cellar:command', { detail: id })); else run(id) }}>
            <I size={18} aria-hidden="true" /><span><strong>{label}</strong><small>{desc}</small></span>{on && <Check size={15} aria-label="On" />}
          </button>
        ))}
      </div>
    </section>
  )
}
