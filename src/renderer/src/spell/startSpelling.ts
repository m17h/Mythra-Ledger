import { useUi } from '../state/ui'
/** Keep command admission small; the checker and dialog are loaded only when opened. */
export function startSpelling(): void {
  if (typeof window === 'undefined' || !window.api?.spell) {
    void useUi.getState().showMessage('Spelling', 'Spelling needs the Mythra Ledger desktop app.')
    return
  }
  useUi.getState().openDialog({ type: 'spelling' })
}
