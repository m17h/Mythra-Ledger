/** Commands for data from outside the workbook. */
import { register } from '../commands/registry'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'

const notEditing = (): boolean => !useUi.getState().editing

export function registerDataActions(): void {
  register([
    { id: 'data.editLinks', label: 'Workbook Links…', run: () => useUi.getState().openDialog({ type: 'editLinks' }), enabled: () => notEditing() && useDoc.getState().workbook.links.length > 0 }
  ])
}
