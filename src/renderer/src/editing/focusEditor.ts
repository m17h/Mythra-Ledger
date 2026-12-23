import { useUi } from '../state/ui'

/** Put the keyboard back into the edit in progress. False when nothing is being edited. */
export function focusEditor(): boolean {
  const e = useUi.getState().editing
  if (!e) return false
  document.querySelector<HTMLElement>(`[data-editor="${e.source}"]`)?.focus({ preventScroll: true })
  return true
}
