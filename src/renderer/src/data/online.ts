/**
 * What WEBSERVICE and IMAGE ask of the web, for the document in the window. The cells ask through
 * `wb.online` (core/online), also when they are calculated on the DocumentHost. An address is read
 * only when the user allows this document to read its host (access.ts); otherwise the message bar
 * names the host and the cells keep their values or show #BLOCKED!. Opening a file reads nothing by
 * itself, except for files the user has allowed before.
 */
import * as core from '@core/commands'
import type { Workbook } from '@core/model/workbook'
import { MAX_ANSWER, onlineKey, readKey, webAddress, type OnlineAnswer, type OnlineKey } from '@core/online'
import { MAX_PICTURE, pictureUrl } from '@core/online/pictures'
import { pageText } from '@core/query/sources'
import { webSource } from '../../../shared/dataSources'
import { redrawGrid } from '../grid/controller'
import { onMissingPictures } from '../grid/cellPictures'
import { hostFor } from '../host/current'
import { docCall } from '../host/route'
import { onDocChange, useDoc } from '../state/doc'
import { accessReady, asksFor, dataApi, may, onAllowed, reviewWanted, want } from './access'
import { typedAllowed } from './links'
import { isAttached } from '../windows/attached'

/** So many addresses are read at once. */
const AT_ONCE = 6
const TIMEOUT = 30_000
/** Answers that come within this time are calculated together. */
const GATHER = 60

const current = (wb: Workbook): boolean => useDoc.getState().workbook === wb
const call = async <T>(wb: Workbook, name: string, fn: (wb: Workbook, ...a: never[]) => T, args: unknown[]): Promise<T> => docCall<T>(wb, 'cmd', name, fn, args, true)
const trouble = (e: unknown): void => console.error('Could not read from the web for this workbook:', e)

interface Asking {
  /** What may not be read yet, with the source the user has to allow for it. */
  blocked: Map<OnlineKey, string>
  /** Being read, or waiting for its turn. */
  busy: Set<OnlineKey>
  /** Pictures nobody had when they were to be drawn: asked for once. */
  sought: Set<string>
}
const asking = new WeakMap<Workbook, Asking>()
const askingOf = (wb: Workbook): Asking => { let a = asking.get(wb); if (!a) asking.set(wb, (a = { blocked: new Map(), busy: new Set(), sought: new Set() })); return a }

const queue: { wb: Workbook; key: OnlineKey }[] = []
let reading = 0
let ready: { wb: Workbook; answers: [OnlineKey, OnlineAnswer][] } | null = null, timer: ReturnType<typeof setTimeout> | undefined

/** Give answers to the cells, several at a time. */
function give(wb: Workbook, key: OnlineKey, answer: OnlineAnswer): void {
  askingOf(wb).busy.delete(key)
  if (!current(wb)) return
  if ('image' in answer) wb.online.pictures.set(readKey(key).url, answer.image)
  if (ready?.wb !== wb) ready = { wb, answers: [] }
  ready.answers.push([key, answer])
  if (!reading && !queue.length) return hand()
  timer ??= setTimeout(hand, GATHER)
}
function hand(): void {
  clearTimeout(timer)
  timer = undefined
  const r = ready
  ready = null
  if (!r || !current(r.wb)) return
  void call(r.wb, 'onlineAnswers', core.onlineAnswers, [r.answers]).then(() => {
    redrawGrid()
    // What is worked out from values (error marks, conditional formats, charts) looks again.
    if (current(r.wb)) useDoc.setState({ version: useDoc.getState().version + 1 })
  }).catch(trouble)
}

function next(): void {
  while (reading < AT_ONCE && queue.length) {
    const { wb, key } = queue.shift()!
    if (!current(wb)) { askingOf(wb).busy.delete(key); continue }
    reading++
    void read(wb, key).catch((e): OnlineAnswer => { trouble(e); return failed(key) }).then((a) => { reading--; give(wb, key, a); next() })
  }
}

/** As Excel shows an address that does not answer. */
const failed = (key: OnlineKey): OnlineAnswer => ({ error: readKey(key).kind === 'image' ? '#CONNECT!' : '#VALUE!' })

async function read(wb: Workbook, key: OnlineKey): Promise<OnlineAnswer> {
  const { kind, url } = readKey(key), image = kind === 'image', source = webSource(url), api = dataApi()
  if (!source || !api) return failed(key)
  const r = await api.web(crypto.randomUUID(), url, { maxBytes: image ? MAX_PICTURE : 4 * MAX_ANSWER, timeoutMs: TIMEOUT, ...(image ? { accept: 'image/png,image/jpeg,image/gif,image/webp,image/bmp,*/*;q=0.5' } : {}) })
  if (!('ok' in r)) return r.failure === 'local' ? refuse(wb, key, source.replace(/^web:/, 'local:')) : r.failure === 'refused' && !may(wb, source) ? refuse(wb, key, source) : failed(key)
  if (image) { const picture = pictureUrl(r.ok.bytes); return picture ? { image: picture } : failed(key) }
  const text = pageText(r.ok.bytes, r.ok.type)
  return text && text.length <= MAX_ANSWER ? { text } : failed(key)
}

function refuse(wb: Workbook, key: OnlineKey, source: string): OnlineAnswer {
  askingOf(wb).blocked.set(key, source)
  if (current(wb)) want(wb, [source])
  return { blocked: true }
}

/** Cells need these answers. */
async function wanted(wb: Workbook, keys: Iterable<OnlineKey>): Promise<void> {
  await accessReady(wb)
  await typedAllowed()
  if (!current(wb)) return
  const a = askingOf(wb), no: OnlineKey[] = []
  for (const key of keys) {
    if (a.busy.has(key)) continue
    const source = webSource(readKey(key).url)
    a.busy.add(key)
    if (source && !may(wb, source)) no.push(key)
    else { a.blocked.delete(key); queue.push({ wb, key }) }
  }
  for (const key of no) give(wb, key, refuse(wb, key, webSource(readKey(key).url)!))
  next()
}

/**
 * A workbook was opened: name the hosts it would read in the message bar. When the user allowed them
 * before, what the file has no value for is read; the values it has stay until they are asked for again.
 */
export async function onlineOnOpen(wb: Workbook): Promise<void> {
  if (!dataApi()) return
  const { keys, open } = await call(wb, 'onlineOpen', core.onlineOpen, [])
  if (!keys.length || !current(wb)) return
  await accessReady(wb)
  const { blocked } = askingOf(wb)
  for (const key of keys) {
    const source = webSource(readKey(key).url)
    if (source && !may(wb, source) && !blocked.has(key)) blocked.set(key, source)
  }
  if (!current(wb)) return
  want(wb, [...new Set(blocked.values())])
  const now = open.filter((k) => !blocked.has(k))
  if (now.length) await call(wb, 'askAgain', core.askAgain, [now])
}

/** Read again what failed ('failed', Calculate Now) or everything ('all', Calculate Everything). */
export const readAgain = (wb: Workbook, which: 'failed' | 'all'): void => { if (dataApi()) void call(wb, 'askAgain', core.askAgain, [which]).catch(trouble) }

/** Pictures the window has no bytes of: the DocumentHost may have them, otherwise they are read again. */
async function seek(wb: Workbook, sources: string[]): Promise<void> {
  const { sought } = askingOf(wb), list = sources.filter((s) => !sought.has(s))
  if (!list.length) return
  for (const s of list) sought.add(s)
  await fetchPictures(wb, list)
  const lost = list.filter((s) => !wb.online.pictures.has(s) && webAddress(s))
  if (lost.length && dataApi() && !isAttached()) await wanted(wb, lost.map((s) => onlineKey('image', s)))
}
async function fetchPictures(wb: Workbook, list: string[] | null): Promise<void> {
  if (!hostFor(wb)) return
  for (const [src, data] of await call(wb, 'cellPictures', core.cellPictures, [list, [...wb.online.pictures.keys()]])) wb.online.pictures.set(src, data)
  redrawGrid()
}
asksFor((wb) => asking.get(wb)?.blocked.values() ?? [])

/** Install once: answers for the document in the window. */
export function installOnline(): () => void {
  let shown: Workbook | null = null
  const follow = () => {
    const wb = useDoc.getState().workbook
    if (wb === shown) return
    shown?.online.listen(null)
    shown = wb
    // Where nothing can be read (no bridge), nobody listens: the cells keep what they have.
    if (dataApi() && !isAttached()) wb.online.listen((keys) => void wanted(wb, keys).catch(trouble))
  }
  const offDoc = useDoc.subscribe(follow)
  const offMissing = onMissingPictures((wb, sources) => void seek(wb, sources).catch(trouble))
  const offAllowed = onAllowed(() => {
    const wb = useDoc.getState().workbook, { blocked } = askingOf(wb)
    const keys = [...blocked].flatMap(([k, s]) => (may(wb, s) ? [k] : []))
    if (!keys.length) return
    for (const k of keys) blocked.delete(k)
    void call(wb, 'askAgain', core.askAgain, [keys]).catch(trouble)
  })
  // A formula that asked was changed or deleted: the bar does not ask for it any more.
  let review: ReturnType<typeof setTimeout> | undefined
  const offChange = onDocChange((_, wb) => {
    if (!asking.get(wb)?.blocked.size) return
    clearTimeout(review)
    review = setTimeout(() => {
      if (!current(wb)) return
      void call(wb, 'onlineKeys', core.onlineKeys, []).then((keys) => {
        const still = new Set(keys), { blocked } = askingOf(wb)
        for (const k of [...blocked.keys()]) if (!still.has(k)) blocked.delete(k)
        reviewWanted(wb)
      }).catch(trouble)
    }, 200)
  })
  follow()
  return () => { offDoc(); offMissing(); offAllowed(); offChange(); clearTimeout(review); shown?.online.listen(null) }
}
