/** A second window on a workbook that another window owns (View > New Window): main says so in its address. */
let cached: boolean | null = null
export function isAttached(): boolean {
  return (cached ??= typeof window !== 'undefined' && new URLSearchParams(globalThis.location?.search ?? '').get('attach') === '1')
}
/** Tests only. */
export function setAttachedForTest(on: boolean | null): void { cached = on }

/** What main sends an attached window: the way to its document, and how to show it. */
export const connection: { port: Promise<MessagePort>; state: unknown } = { port: new Promise(() => {}), state: null }
/** Ask for it. Once per page, before the document store is made. */
export function connect(): void {
  connection.port = new Promise((resolve) => {
    if (typeof window === 'undefined') return
    window.addEventListener('message', (e: MessageEvent) => {
      const got = e.source === window && (e.data as { cellarConnectView?: { state: unknown } } | null)?.cellarConnectView
      if (!got || !e.ports[0]) return
      connection.state = got.state
      resolve(e.ports[0])
    })
    window.api?.views?.ready()
  })
}
