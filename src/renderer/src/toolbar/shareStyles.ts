/** Merge Styles across windows: every window answers with the cell styles of the workbook it shows. */
import type { NamedStyle } from '@core/model/types'
import { useDoc } from '../state/doc'

export interface OpenWorkbookStyles { name: string; styles: NamedStyle[] }
type Message = { ask: string; from: string } | { answer: string; book: OpenWorkbookStyles }

const CHANNEL = 'cellar.styles'
const SELF = globalThis.crypto?.randomUUID?.() ?? String(Math.random())

export function answerStyleRequests(): void {
  if (typeof BroadcastChannel === 'undefined') return
  const channel = new BroadcastChannel(CHANNEL)
  channel.onmessage = (e: MessageEvent<Message>) => {
    if (!('ask' in e.data) || e.data.from === SELF) return
    const s = useDoc.getState()
    channel.postMessage({ answer: e.data.ask, book: { name: s.filePath?.split(/[\\/]/).pop() || s.workbook.props.title || 'Unsaved workbook', styles: structuredClone(s.workbook.props.cellStyles ?? []) } } satisfies Message)
  }
}

/** Styles of the workbooks in other windows (all answer within the time given, or are left out). */
export function askOpenWorkbooks(wait = 250): Promise<OpenWorkbookStyles[]> {
  if (typeof BroadcastChannel === 'undefined') return Promise.resolve([])
  return new Promise((resolve) => {
    const channel = new BroadcastChannel(CHANNEL), id = crypto.randomUUID(), books: OpenWorkbookStyles[] = []
    channel.onmessage = (e: MessageEvent<Message>) => { if ('answer' in e.data && e.data.answer === id) books.push(e.data.book) }
    channel.postMessage({ ask: id, from: SELF } satisfies Message)
    setTimeout(() => { channel.close(); resolve(books) }, wait)
  })
}
