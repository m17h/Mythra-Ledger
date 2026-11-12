/** Narrow command snapshots: subscribe to availability, not document revisions. */
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { isEnabled } from '../commands/registry'

export function useCommandEnabled(id?: string): boolean {
  const read = () => !id || isEnabled(id)
  // Either source can change availability. Return a fresh read, not the AND of two snapshots:
  // the other store's last snapshot may legitimately predate this update.
  useDoc(read)
  useUi(read)
  return read()
}
