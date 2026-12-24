/**
 * Several windows on one workbook (View > New Window), and the placing of windows. One window owns
 * the document: it holds it, saves it, recovers it. The others are attached to it: main hands them a
 * port to the owner (renderer: host/views.ts), and never reads what goes over it. Closing the owner
 * while others are open closes one of those instead, whose place, sheet and view the owner takes
 * over, so that the document never moves and is asked about once, with the last window.
 */
import { BrowserWindow, ipcMain, MessageChannelMain, screen, type IpcMainEvent } from 'electron'
import { randomUUID } from 'node:crypto'
import { ARRANGEMENTS, type Arrangement, type DocumentInfo, type PassedCommand, type PointedCell, type Pointing, type WindowAnswer, type WindowEntry, type WindowQuestion, type WindowsInfo } from '../../shared/views'
import { isQuitPending } from '../quitState'
import { ipcOwner } from '../security'
import { arrange, type Place } from './arrange'

interface Group { owner: BrowserWindow; /** In the order of their numbers, the owner among them. */ order: BrowserWindow[]; doc: DocumentInfo; /** A formula written in this window takes cells of the others. */ pointing?: { by: BrowserWindow; state: Pointing } }
const groups = new Map<number, Group>()
/** Attached windows, and what they start with. */
const attached = new Map<number, { group: Group; state: unknown }>()
/** When each window was in front last. */
const used = new Map<number, number>()
let clock = 0
const questions = new Map<string, { windowId: number; resolve(a: WindowAnswer | null): void }>()
let pair: { a: BrowserWindow; b: BrowserWindow; sync: boolean; before: [Placement, Placement] } | null = null
/** An attached window's answer may wait for a long calculation of the document. */
const PATIENCE = 60_000

const alive = (w: BrowserWindow | null | undefined): w is BrowserWindow => !!w && !w.isDestroyed()
const send = (w: BrowserWindow, channel: string, ...args: unknown[]): void => { if (alive(w) && !w.webContents.isDestroyed()) w.webContents.send(channel, ...args) }
const groupOf = (w: BrowserWindow): Group | undefined => attached.get(w.id)?.group ?? groups.get(w.id)
export const isAttachedWindow = (w: BrowserWindow): boolean => attached.has(w.id)
/** The window that has the document of this one. */
export const documentWindow = (w: BrowserWindow): BrowserWindow => attached.get(w.id)?.group.owner ?? w

const nameOf = (d: DocumentInfo): string => (d.path ? d.path.split(/[\\/]/).at(-1)! : d.title?.slice(0, 200) || 'Untitled')
const shownName = (w: BrowserWindow): string => {
  const g = groupOf(w)
  return g ? `${nameOf(g.doc)}${g.order.length > 1 ? `:${g.order.indexOf(w) + 1}` : ''}` : 'Untitled'
}

/** Titles, and what each window has to know about the others. */
function tell(g: Group): void {
  g.order.forEach((w, i) => {
    if (!alive(w)) return
    w.setTitle(`${g.doc.dirty ? '● ' : ''}${shownName(w)} — Mythra Ledger`)
    if (process.platform === 'darwin') { w.setDocumentEdited(g.doc.dirty); w.setRepresentedFilename(g.doc.path ?? '') }
    send(w, 'views:info', { index: i + 1, count: g.order.length, pair: pairInfo(w), ...(w === g.owner ? {} : { doc: g.doc }) } satisfies WindowsInfo)
  })
  // The document lives in the owner's page: it has to go on working behind the others.
  if (alive(g.owner)) g.owner.webContents.setBackgroundThrottling?.(g.order.length === 1)
}
const pairInfo = (w: BrowserWindow): WindowsInfo['pair'] => (pair && (pair.a === w || pair.b === w) ? { sync: pair.sync } : null)
const tellAll = (): void => { for (const g of groups.values()) tell(g) }

function setPointing(g: Group, by: BrowserWindow, state: Pointing | null): void {
  // Another window's formula goes on: only the one that points can end it.
  if (!state && g.pointing?.by !== by) return
  const last = g.pointing?.by
  g.pointing = state ? { by, state } : undefined
  for (const w of g.order) if (w !== by) send(w, 'views:pointing', state)
  if (last && last !== by) send(by, 'views:pointing', null)
}

/** Every window is registered when it is made. */
export function trackWindow(win: BrowserWindow, of?: { group: BrowserWindow; state: unknown }): void {
  const group = of && groups.get(documentWindow(of.group).id), id = win.id
  if (group) {
    group.order.push(win)
    attached.set(id, { group, state: of!.state })
    // It holds nothing: a page that is gone takes nothing with it but this window.
    win.webContents.on('render-process-gone', () => { if (alive(win)) win.destroy() })
  } else {
    groups.set(id, { owner: win, order: [win], doc: { path: null, dirty: false } })
    win.webContents.on('render-process-gone', () => closeOthers(win))
  }
  used.set(id, ++clock)
  win.on('focus', () => used.set(id, ++clock))
  win.on('closed', () => {
    used.delete(id)
    for (const [q, asked] of questions) if (asked.windowId === id) { questions.delete(q); asked.resolve(null) }
    if (pair && (pair.a === win || pair.b === win)) { pair = null; tellAll() }
    const g = attached.get(id)?.group ?? groups.get(id)
    attached.delete(id)
    if (!g) return
    if (g.owner === win) { closeOthers(win); groups.delete(id); return }
    g.order = g.order.filter((w) => w !== win)
    setPointing(g, win, null)
    send(g.owner, 'views:closed', id)
    tell(g)
  })
}

export function documentChanged(win: BrowserWindow, doc: DocumentInfo): void {
  const g = groups.get(win.id)
  if (!g) { win.setTitle(`${doc.dirty ? '● ' : ''}${nameOf(doc)} — Mythra Ledger`); return }
  g.doc = doc
  tell(g)
}

function closeOthers(owner: BrowserWindow): void {
  const g = groups.get(owner.id)
  if (g) for (const w of g.order.filter((x) => x !== owner)) if (alive(w)) w.destroy()
}

/** null: no answer, the window is gone or does not react. */
function ask(win: BrowserWindow, q: { what: 'commit' | 'state' } | { what: 'take'; state: unknown }): Promise<WindowAnswer | null> {
  if (!alive(win)) return Promise.resolve(null)
  return new Promise((resolve) => {
    const id = randomUUID(), timer = setTimeout(() => { questions.delete(id); resolve(null) }, PATIENCE)
    questions.set(id, { windowId: win.id, resolve: (a) => { clearTimeout(timer); resolve(a) } })
    send(win, 'views:question', { id, ...q } as WindowQuestion)
  })
}

/** May this attached window go? What is being typed in it is finished first; false: that needs the user. */
export async function finishAttached(win: BrowserWindow): Promise<boolean> {
  if (win.webContents.isDestroyed()) return true
  const answer = await ask(win, { what: 'commit' })
  // Without an answer there is nothing to wait for: the document is not in this window.
  return answer?.ok !== false
}

/** Finish what is being typed in the other windows of a document that is about to be kept or replaced. False: one of them needs the user. */
export async function finishOthers(owner: BrowserWindow): Promise<boolean> {
  for (const w of groups.get(owner.id)?.order.filter((x) => x !== owner && alive(x)) ?? []) {
    if (!alive(w) || await finishAttached(w)) continue
    if (alive(w)) toFront(w)
    return false
  }
  return true
}

interface Placement { bounds: Place; maximized: boolean; full: boolean }
const placement = (w: BrowserWindow): Placement => ({ bounds: w.getNormalBounds(), maximized: w.isMaximized(), full: w.isFullScreen() })
function put(w: BrowserWindow, p: Placement): void {
  if (w.isMinimized()) w.restore()
  if (w.isFullScreen() && !p.full) w.setFullScreen(false)
  if (w.isMaximized() && !p.maximized) w.unmaximize()
  if (!p.maximized && !p.full) place(w, p.bounds)
  else if (!w.isMaximized() && !w.isFullScreen()) w.setBounds(p.bounds)
  if (p.maximized) w.maximize()
  if (p.full) w.setFullScreen(true)
}
function place(w: BrowserWindow, at: Place): void {
  // Windows beside each other are smaller than one alone may be made.
  w.setMinimumSize(Math.min(900, at.width), Math.min(600, at.height))
  w.setBounds(at)
}

/** Closing the owner while others show its document. False: there are none, close it as always. */
export async function closeInstead(owner: BrowserWindow): Promise<boolean> {
  const g = groups.get(owner.id), others = g?.order.filter((w) => w !== owner && alive(w)) ?? []
  if (!g || !others.length) return false
  const next = others.reduce((a, b) => ((used.get(b.id) ?? 0) > (used.get(a.id) ?? 0) ? b : a))
  if ((await ask(owner, { what: 'commit' }))?.ok !== true) return true
  const answer = await ask(next, { what: 'state' })
  if (!alive(next) || !alive(owner)) return true
  if (!answer?.ok) { next.show(); next.focus(); return true }
  await ask(owner, { what: 'take', state: answer.state })
  if (!alive(next) || !alive(owner)) return true
  const at = placement(next), paired = pair && [pair.a, pair.b].includes(next) && ![pair.a, pair.b].includes(owner) ? pair : null
  // The owner gets the number and the place of the window it stands for.
  g.order = g.order.filter((w) => w !== owner).map((w) => (w === next ? owner : w))
  if (paired) { if (paired.a === next) paired.a = owner; else paired.b = owner }
  put(owner, at)
  owner.show(); owner.focus()
  next.destroy()
  tell(g)
  return true
}

const newest = (): BrowserWindow[] => BrowserWindow.getAllWindows().filter((w) => alive(w) && w.isVisible() && (groups.has(w.id) || attached.has(w.id))).sort((a, b) => (used.get(b.id) ?? 0) - (used.get(a.id) ?? 0))

function sideBySide(a: BrowserWindow, b: BrowserWindow): void {
  const area = screen.getDisplayMatching(a.getBounds()).workArea, [top, bottom] = arrange('horizontal', 2, area)
  for (const [w, at] of [[a, top], [b, bottom]] as const) put(w, { bounds: at, maximized: false, full: false })
  b.moveTop(); a.moveTop(); a.focus()
}

export function registerViewsIpc(createAttached: (from: BrowserWindow, state: unknown) => BrowserWindow): void {
  const on = (channel: string, fn: (win: BrowserWindow, event: IpcMainEvent, ...args: any[]) => void) => ipcMain.on(channel, (event, ...args) => {
    let win: BrowserWindow
    try { win = ipcOwner(event) } catch { return }
    fn(win, event, ...args)
  })
  ipcMain.handle('views:open', (event, state: unknown) => {
    const win = ipcOwner(event), g = groupOf(win)
    if (isQuitPending() || !g) return
    if (g.order.length >= 16) throw new Error('A workbook can be shown in 16 windows at most.')
    createAttached(win, state)
    tell(g)
  })
  // The attached page listens: connect it to the page that has the document.
  on('views:ready', (win) => {
    const a = attached.get(win.id)
    if (!a || !alive(a.group.owner)) return
    const { port1, port2 } = new MessageChannelMain()
    a.group.owner.webContents.postMessage('views:serve', win.id, [port1])
    win.webContents.postMessage('views:connect', a.state, [port2])
    a.state = null
    if (a.group.pointing) send(win, 'views:pointing', a.group.pointing.state)
    tell(a.group)
  })
  on('views:shown', (win) => { if (attached.has(win.id) && !win.isVisible()) { win.show(); win.focus() } })
  on('views:close-others', (win) => closeOthers(win))
  ipcMain.handle('views:finish-others', (event) => finishOthers(ipcOwner(event)))
  on('views:answer', (win, _event, id: string, a: WindowAnswer) => {
    const q = questions.get(id)
    if (q?.windowId !== win.id || !a || typeof a.ok !== 'boolean') return
    questions.delete(id)
    q.resolve(a)
  })
  on('views:pass', (win, _event, command: PassedCommand, front: boolean) => {
    const owner = documentWindow(win)
    if (owner === win || isQuitPending() || typeof command?.command !== 'string') return
    if (front) toFront(owner)
    send(owner, 'views:passed', command)
  })
  on('views:front', (win) => toFront(win))
  on('views:clip', (win, _event, clip: unknown) => { for (const w of groupOf(win)?.order ?? []) if (w !== win) send(w, 'views:clip', clip) })
  on('views:pointing', (win, _event, state: Pointing | null) => {
    const g = groupOf(win)
    if (g && (state === null || (typeof state === 'object' && (state.at === null || typeof state.at === 'object')))) setPointing(g, win, state)
  })
  on('views:point', (win, _event, cell: PointedCell) => {
    const to = groupOf(win)?.pointing?.by
    if (!alive(to) || to === win || typeof cell?.sheetId !== 'string' || !(cell.row >= 0 && cell.col >= 0) || !Number.isInteger(cell.row) || !Number.isInteger(cell.col)) return
    send(to, 'views:point', { sheetId: cell.sheetId, row: cell.row, col: cell.col, extend: cell.extend === true, done: cell.done === true } satisfies PointedCell)
    // Typing goes on where the formula is.
    if (cell.done) toFront(to)
  })
  ipcMain.handle('views:list', (event): WindowEntry[] => {
    const win = ipcOwner(event), g = groupOf(win)
    return [...groups.values()].flatMap((x) => x.order).filter(alive).map((w) => ({ id: w.id, title: shownName(w), current: w === win, sameWorkbook: groupOf(w) === g }))
  })
  on('views:activate', (_win, _event, id: number) => { const w = typeof id === 'number' ? BrowserWindow.fromId(id) : null; if (alive(w) && groupOf(w)) toFront(w) })
  on('views:next', (win, _event, back: boolean) => {
    const all = [...groups.values()].flatMap((g) => g.order).filter(alive), i = all.indexOf(win)
    if (all.length > 1) toFront(all[(i + (back ? all.length - 1 : 1)) % all.length])
  })
  ipcMain.handle('views:arrange', (event, how: Arrangement, sameWorkbook: boolean) => {
    const win = ipcOwner(event)
    if (!ARRANGEMENTS.includes(how)) return
    const list = newest().filter((w) => !w.isMinimized() && (!sameWorkbook || groupOf(w) === groupOf(win)))
    const places = arrange(how, list.length, screen.getDisplayMatching(win.getBounds()).workArea)
    list.forEach((w, i) => put(w, { bounds: places[i], maximized: false, full: false }))
    for (const w of [...list].reverse()) w.moveTop()
    win.focus()
  })
  ipcMain.handle('views:compare', (event, id: number | null) => {
    const win = ipcOwner(event), other = typeof id === 'number' ? BrowserWindow.fromId(id) : null
    if (pair) {
      const { a, b, before } = pair
      pair = null
      if (alive(a)) put(a, before[0])
      if (alive(b)) put(b, before[1])
    }
    if (alive(other) && other !== win && groupOf(other)) {
      pair = { a: win, b: other, sync: true, before: [placement(win), placement(other)] }
      sideBySide(win, other)
    } else toFront(win)
    tellAll()
  })
  on('views:sync', (_win, _event, value: boolean) => { if (pair) { pair.sync = value === true; tellAll() } })
  on('views:reset-position', (win) => { if (pair) sideBySide(win === pair.b ? pair.b : pair.a, win === pair.b ? pair.a : pair.b) })
  on('views:scrolled', (win, _event, rows: number, cols: number, pane: unknown) => {
    if (!pair?.sync || !Number.isFinite(rows) || !Number.isFinite(cols) || typeof pane !== 'string') return
    if (win === pair.a) send(pair.b, 'views:scroll', { rows, cols, pane })
    else if (win === pair.b) send(pair.a, 'views:scroll', { rows, cols, pane })
  })
}
function toFront(w: BrowserWindow): void {
  if (w.isMinimized()) w.restore()
  w.show(); w.focus()
}
