/** Commands of Review > Protect and File > Info > Protect Workbook. */
import { register, type CommandDef } from '../commands/registry'
import { useDoc } from '../state/doc'
import { useUi, type DialogState } from '../state/ui'
import { toggleFinal, unprotectSheet, unprotectWorkbook } from './actions'

export function registerProtectionActions(): void {
  const open = (d: DialogState) => useUi.getState().openDialog(d)
  const idle = () => !useUi.getState().editing
  const sheet = (arg?: unknown) => {
    const doc = useDoc.getState()
    if (typeof arg === 'string' && arg !== doc.activeSheetId && doc.workbook.getSheet(arg)) doc.setActiveSheet(arg)
    const { workbook, activeSheetId: id } = useDoc.getState()
    if (workbook.getSheet(id)?.props.protection?.enabled) return unprotectSheet(id)
    open({ type: 'protectSheet' })
  }
  const defs: CommandDef[] = [
    { id: 'sheet.protect', label: 'Protect Sheet', run: sheet, enabled: idle },
    { id: 'review.protectSheet', label: 'Protect Sheet', run: sheet, enabled: idle },
    { id: 'review.protectWorkbook', label: 'Protect Workbook', enabled: idle, run: () => (useDoc.getState().workbook.props.protection?.structure ? unprotectWorkbook() : open({ type: 'protectWorkbook' })) },
    { id: 'review.editRanges', label: 'Allow Edit Ranges', enabled: idle, run: () => open({ type: 'editRanges' }) },
    { id: 'file.markFinal', label: 'Mark as Final', enabled: idle, run: () => toggleFinal() },
    { id: 'file.saveOptions', label: 'Password to Modify', enabled: idle, run: () => open({ type: 'saveOptions' }) }
  ]
  register(defs)
}
