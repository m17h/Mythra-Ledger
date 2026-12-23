/** Commands for What-If Analysis, Solver, Forecast Sheet, Consolidate, Data Analysis and Quick Analysis. */
import { register } from '../commands/registry'
import { useUi, type DialogState } from '../state/ui'

const notEditing = () => !useUi.getState().editing
const open = (d: DialogState) => () => useUi.getState().openDialog(d)

export function registerWhatIfActions(): void {
  register([
    { id: 'data.dataTable', label: 'Data Table…', run: open({ type: 'dataTable' }), enabled: notEditing },
    { id: 'data.scenarios', label: 'Scenario Manager…', run: open({ type: 'scenarios' }), enabled: notEditing },
    { id: 'data.solver', label: 'Solver…', run: open({ type: 'solver' }), enabled: notEditing },
    { id: 'data.forecastSheet', label: 'Forecast Sheet…', run: open({ type: 'forecastSheet' }), enabled: notEditing },
    { id: 'data.consolidate', label: 'Consolidate…', run: open({ type: 'consolidate' }), enabled: notEditing },
    { id: 'data.analysis', label: 'Data Analysis…', run: open({ type: 'dataAnalysis' }), enabled: notEditing },
    { id: 'data.quickAnalysis', label: 'Quick Analysis', run: async () => (await import('./QuickAnalysis')).openQuickAnalysis(), enabled: notEditing, shortcut: 'Ctrl+Q' }
  ])
}
