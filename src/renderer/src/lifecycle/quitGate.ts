/** No Electron/DOM dependency for consumers (including worker-mode command routing). */
let pending = false
let permits = 0
const listeners = new Set<(pending: boolean) => void>()
export const isQuitPending = (): boolean => pending && permits === 0
export function onQuitPending(listener: (pending: boolean) => void): () => void {
  listeners.add(listener)
  return () => { listeners.delete(listener) }
}
function update(value: boolean): void {
  if (pending === value) return
  pending = value
  for (const listener of listeners) listener(value)
}
/** Only main's dirty-query/save handshake may finish an editor draft while quitting. */
export async function withQuitWork<T>(work: () => T | Promise<T>): Promise<T> {
  permits++
  try { return await work() } finally { permits-- }
}
export function installQuitGate(allowValidationInput: () => boolean = () => false): () => void {
  const api = typeof window === 'undefined' ? undefined : window.api?.app
  if (!api?.onQuitPending) return () => {}
  let disposed = false, signalled = false
  const off = api.onQuitPending(value => { signalled = true; update(value) })
  void api.getQuitPending?.().then(value => { if (!disposed && !signalled) update(value) }).catch(() => {})
  const block = (event: Event) => {
    // Validation prompts remain operable; normal document input is paused until cancel/exit.
    if (!pending || (allowValidationInput() && event.target instanceof Element && event.target.closest('.modal'))) return
    event.preventDefault()
    event.stopImmediatePropagation()
  }
  const types = ['pointerdown', 'click', 'keydown', 'beforeinput', 'paste', 'cut', 'drop']
  for (const type of types) window.addEventListener(type, block, true)
  return () => {
    disposed = true; off()
    for (const type of types) window.removeEventListener(type, block, true)
    update(false)
  }
}
