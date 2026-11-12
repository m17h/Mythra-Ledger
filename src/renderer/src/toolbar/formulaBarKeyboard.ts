import { beginEdit } from '../editing/session'
import { focusGrid } from '../grid/controller'

export function formulaBarKey(event: Pick<KeyboardEvent, 'key' | 'ctrlKey' | 'metaKey' | 'altKey' | 'preventDefault'>, text: string): void {
  if (event.key === 'Escape') { event.preventDefault(); focusGrid(); return }
  if (event.ctrlKey || event.metaKey || event.altKey) return
  if (event.key === 'Enter' || event.key === 'F2') {
    event.preventDefault(); beginEdit({ source: 'bar', mode: 'edit' })
  } else if (event.key.length === 1) {
    event.preventDefault(); beginEdit({ source: 'bar', mode: 'edit', text: text + event.key })
  }
}
