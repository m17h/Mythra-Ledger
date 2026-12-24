import { EventEmitter } from 'node:events'
import { beforeEach, describe, expect, it, vi } from 'vitest'

const m = vi.hoisted(() => ({ handlers: new Map<string, (...a: any[]) => any>(), listeners: new Map<string, (...a: any[]) => any>(), all: [] as any[] }))
vi.mock('electron', () => ({
  app: { isPackaged: true },
  BrowserWindow: { fromWebContents: (c: any) => m.all.find((w) => w.webContents === c), fromId: (id: number) => m.all.find((w) => w.id === id) ?? null, getAllWindows: () => m.all },
  ipcMain: { handle: (c: string, f: any) => m.handlers.set(c, f), on: (c: string, f: any) => m.listeners.set(c, f) },
  MessageChannelMain: class { port1 = 'one'; port2 = 'two' },
  screen: { getDisplayMatching: () => ({ workArea: { x: 0, y: 0, width: 1920, height: 1040 } }) }
}))
import { arrange } from './arrange'
import { closeInstead, documentChanged, documentWindow, finishAttached, frontWindow, isAttachedWindow, registerViewsIpc, showLate, trackWindow, unhide } from './views'

let nextId = 1
class Win extends EventEmitter {
  id = nextId++; title = ''; destroyed = false; visible = true; bounds = { x: 10, y: 20, width: 1000, height: 700 }; maximized = false; sent: any[][] = []; ports: any[][] = []
  answers: (q: any) => any = (q) => ({ ok: true, ...(q.what === 'state' ? { state: `view of ${this.id}` } : {}) })
  webContents = Object.assign(new EventEmitter(), {
    mainFrame: { url: 'app://cellar/index.html' }, isDestroyed: () => this.destroyed, setBackgroundThrottling: vi.fn(),
    send: (c: string, ...a: any[]) => { this.sent.push([c, ...a]); if (c === 'views:question') { const r = this.answers(a[0]); if (r) queueMicrotask(() => this.say('views:answer', a[0].id, r)) } },
    postMessage: (c: string, d: any, p: any[]) => { this.ports.push([c, d, p]) }
  })
  constructor() { super(); m.all.push(this) }
  event() { return { sender: this.webContents, senderFrame: this.webContents.mainFrame } }
  say(c: string, ...a: any[]) { m.listeners.get(c)!(this.event(), ...a) }
  call(c: string, ...a: any[]) { return m.handlers.get(c)!(this.event(), ...a) }
  isDestroyed() { return this.destroyed } isVisible() { return this.visible } isMinimized() { return false } isMaximized() { return this.maximized } isFullScreen() { return false }
  restore() {} show() { this.visible = true; this.emit('show') } showInactive() { this.show() } hide() { this.visible = false } focus() { this.emit('focus') } moveTop() {} setMinimumSize() {} setDocumentEdited() {} setRepresentedFilename() {}
  maximize() { this.maximized = true } unmaximize() { this.maximized = false }
  setTitle(t: string) { this.title = t } getBounds() { return this.bounds } getNormalBounds() { return this.bounds } setBounds(b: any) { this.bounds = b }
  destroy() { if (this.destroyed) return; this.destroyed = true; m.all = m.all.filter((w) => w !== this); this.emit('closed') }
  asked() { return this.sent.filter(([c]) => c === 'views:question').map(([, q]) => (q.what === 'take' ? `take ${q.state}` : q.what)) }
  info() { return this.sent.filter(([c]) => c === 'views:info').at(-1)?.[1] }
}
registerViewsIpc((from, state) => { const w = new Win(); w.visible = false; trackWindow(w as any, { group: from, state }); return w as any })
const book = (path: string) => { const w = new Win(); trackWindow(w as any); documentChanged(w as any, { path, dirty: false }); return w }
const more = async (from: Win, state: unknown = 's') => { await from.call('views:open', state); const w = m.all.at(-1) as Win; w.say('views:ready'); w.say('views:shown'); return w }
const titles = () => m.all.map((w) => w.title.replace(' — Mythra Ledger', ''))
beforeEach(() => { for (const w of [...m.all]) w.destroy(); m.all = [] })

describe('windows on one workbook', () => {
  it('are connected to the first one and numbered while there are several', async () => {
    const a = book('C:\\x\\Book.xlsx')
    expect(titles()).toEqual(['Book.xlsx'])
    const b = await more(a, { sheetId: 'x' })
    expect(a.ports).toEqual([['views:serve', b.id, ['one']]])
    expect(b.ports).toEqual([['views:connect', { sheetId: 'x' }, ['two']]])
    expect(b.visible).toBe(true)
    // From an attached window another one of the same document is opened.
    const c = await more(b)
    expect(a.ports.at(-1)).toEqual(['views:serve', c.id, ['one']])
    documentChanged(a as any, { path: 'C:\\x\\Book.xlsx', dirty: true })
    expect(titles()).toEqual(['● Book.xlsx:1', '● Book.xlsx:2', '● Book.xlsx:3'])
    expect(c.info()).toMatchObject({ index: 3, count: 3, doc: { path: 'C:\\x\\Book.xlsx', dirty: true } })
    expect(a.info().doc).toBeUndefined()
    expect(isAttachedWindow(b as any) && !isAttachedWindow(a as any)).toBe(true)
    expect(documentWindow(c as any)).toBe(a)
    // The page with the document goes on working behind the others.
    expect(a.webContents.setBackgroundThrottling).toHaveBeenLastCalledWith(false)
    b.destroy()
    expect(titles()).toEqual(['● Book.xlsx:1', '● Book.xlsx:2'])
    expect(a.sent).toContainEqual(['views:closed', b.id])
    c.destroy()
    expect(titles()).toEqual(['● Book.xlsx'])
    expect(a.webContents.setBackgroundThrottling).toHaveBeenLastCalledWith(true)
  })

  it('closing the first one closes another instead, which it stands in for', async () => {
    const a = book('Book.xlsx'), b = await more(a), c = await more(a)
    b.bounds = { x: 500, y: 300, width: 950, height: 640 }
    b.focus()
    expect(await closeInstead(a as any)).toBe(true)
    expect([a.destroyed, b.destroyed, c.destroyed]).toEqual([false, true, false])
    expect(a.asked()).toEqual(['commit', `take view of ${b.id}`])
    expect(a.bounds).toEqual(b.bounds)
    expect(titles()).toEqual(['Book.xlsx:1', 'Book.xlsx:2'])
    expect(await closeInstead(a as any)).toBe(true)
    expect(c.destroyed).toBe(true)
    // The last one is closed as always, with the question about saving.
    expect(await closeInstead(a as any)).toBe(false)
    expect(a.destroyed).toBe(false)
  })

  it('an edit that cannot be finished keeps the window open', async () => {
    const a = book('Book.xlsx'), b = await more(a)
    a.answers = () => ({ ok: false })
    expect(await closeInstead(a as any)).toBe(true)
    expect([a.destroyed, b.destroyed]).toEqual([false, false])
    a.answers = () => ({ ok: true }); b.answers = () => ({ ok: false })
    expect(await closeInstead(a as any)).toBe(true)
    expect([a.destroyed, b.destroyed]).toEqual([false, false])
    expect(await finishAttached(b as any)).toBe(false)
    b.answers = () => ({ ok: true })
    expect(await finishAttached(b as any)).toBe(true)
  })

  it('typing is finished in all others before the document is kept or replaced', async () => {
    const a = book('Book.xlsx'), b = await more(a), c = await more(a)
    expect(await a.call('views:finish-others')).toBe(true)
    expect([a.asked(), b.asked(), c.asked()]).toEqual([[], ['commit'], ['commit']])
    const front = vi.spyOn(c, 'focus')
    c.answers = () => ({ ok: false })
    expect(await a.call('views:finish-others')).toBe(false)
    expect(front).toHaveBeenCalled()
    expect(await book('Alone.xlsx').call('views:finish-others')).toBe(true)
  })

  it('all go with the document: it is replaced, its page crashes, its window is gone', async () => {
    const a = book('Book.xlsx'), other = book('Other.xlsx')
    let b = await more(a)
    b.say('views:close-others')
    expect(a.destroyed).toBe(false)
    a.say('views:close-others')
    expect(b.destroyed).toBe(true)
    b = await more(a); a.webContents.emit('render-process-gone')
    expect([b.destroyed, a.destroyed]).toEqual([true, false])
    b = await more(a); const c = await more(a); b.webContents.emit('render-process-gone')
    expect([a.destroyed, b.destroyed, c.destroyed]).toEqual([false, true, false])
    a.destroy()
    expect([c.destroyed, other.destroyed]).toEqual([true, false])
  })

  it('pass commands to the first one, and what was copied to all others', async () => {
    const a = book('Book.xlsx'), b = await more(a), c = await more(a), other = book('Other.xlsx')
    b.say('views:pass', { command: 'file.save' }, false)
    expect(a.sent.at(-1)).toEqual(['views:passed', { command: 'file.save' }])
    a.say('views:pass', { command: 'file.save' }, true)
    b.say('views:pass', null, true)
    expect(a.sent.filter(([x]) => x === 'views:passed')).toHaveLength(1)
    b.say('views:clip', { text: 'x' })
    for (const [w, n] of [[a, 1], [b, 0], [c, 1], [other, 0]] as const) expect(w.sent.filter(([x]) => x === 'views:clip')).toHaveLength(n)
  })

  it('are listed, and gone through in turn', async () => {
    const a = book('Book.xlsx'), b = await more(a), other = book('Other.xlsx')
    expect(await b.call('views:list')).toEqual([
      { id: a.id, title: 'Book.xlsx:1', current: false, sameWorkbook: true, hidden: false }, { id: b.id, title: 'Book.xlsx:2', current: true, sameWorkbook: true, hidden: false }, { id: other.id, title: 'Other.xlsx', current: false, sameWorkbook: false, hidden: false }
    ])
    const front: number[] = []
    for (const w of [a, b, other]) w.on('focus', () => front.push(w.id))
    b.say('views:next', false); b.say('views:next', true); other.say('views:next', false); a.say('views:activate', other.id); a.say('views:activate', 9999)
    expect(front).toEqual([other.id, a.id, a.id, other.id])
  })
})

describe('hiding windows', () => {
  const later = () => new Promise((r) => setImmediate(r))
  it('takes a window away until it is shown again; one always stays', async () => {
    const a = book('A.xlsx')
    expect(await a.call('views:hide')).toBe(false)
    expect(a.visible).toBe(true)
    const a2 = await more(a), b = book('B.xlsx')
    await a.call('views:compare', a2.id)
    a2.focus()
    expect(await a.call('views:hide')).toBe(true)
    expect([a.visible, a2.info().hidden, b.info().hidden, a2.info().pair]).toEqual([false, 1, 1, null])
    expect(frontWindow()).toBe(a2)
    expect((await b.call('views:list')).map((w: any) => w.hidden)).toEqual([true, false, false])
    // Going through the windows and arranging them leaves it out.
    const front: number[] = []
    for (const w of [a, a2, b]) w.on('focus', () => front.push(w.id))
    a2.say('views:next', false); b.say('views:next', false)
    expect(front).toEqual([b.id, a2.id])
    const was = a.bounds
    await b.call('views:arrange', 'tiled', false)
    expect(a.bounds).toBe(was)
    showLate(a as any)
    expect(a.visible).toBe(false)
    b.say('views:activate', a.id)
    expect([a.visible, b.info().hidden]).toEqual([true, 0])
    await a.call('views:hide')
    unhide(b as any); unhide(a as any)
    expect([a.visible, b.info().hidden]).toEqual([true, 0])
  })

  it('a hidden one comes back when nothing else can be seen, or nothing of its workbook', async () => {
    const a = book('A.xlsx'), b = book('B.xlsx')
    await a.call('views:hide')
    b.destroy()
    await later()
    expect([a.visible, a.info().hidden]).toEqual([true, 0])
    // The first window of a workbook is hidden, and its second one is closed.
    const a2 = await more(a), c = book('C.xlsx')
    await a.call('views:hide')
    a2.destroy()
    await later()
    expect([a.visible, c.visible]).toEqual([true, true])
    // Closing the first one closes one that can be seen instead, if there is one.
    const seen = await more(a), away = await more(a)
    await away.call('views:hide')
    expect(await closeInstead(a as any)).toBe(true)
    expect([seen.destroyed, away.destroyed]).toEqual([true, false])
    expect(await closeInstead(a as any)).toBe(true)
    expect([away.destroyed, a.visible]).toEqual([true, true])
  })
})

describe('the windows of a file', () => {
  it('open where they were, hidden ones hidden, without taking the keys', async () => {
    const a = book('A.xlsx'), focused: number[] = []
    a.on('focus', () => focused.push(a.id))
    await a.call('views:restore', [{ bounds: { x: 100, y: 50, width: 800, height: 500 } }, { state: 'two', bounds: { x: 900, y: 60, width: 700, height: 600 } }, { state: 'three', hidden: true, bounds: { x: 9000, y: 60, width: 700, height: 600 } }, null])
    const [, b, c, d] = m.all as Win[]
    for (const w of [b, c, d]) { w.on('focus', () => focused.push(w.id)); w.say('views:ready'); w.say('views:shown') }
    expect([a, b, c, d].map((w) => w.visible)).toEqual([true, true, false, true])
    expect([a.bounds, b.bounds, c.bounds.x]).toEqual([{ x: 100, y: 50, width: 800, height: 500 }, { x: 900, y: 60, width: 700, height: 600 }, 10])
    expect(b.ports).toEqual([['views:connect', 'two', ['two']]])
    expect(focused).toEqual([])
    expect(titles()).toEqual(['A.xlsx:1', 'A.xlsx:2', 'A.xlsx:3', 'A.xlsx:4'])
    // An attached window opens none, and there is an end to it.
    await b.call('views:restore', [{}, {}])
    await a.call('views:restore', 'nonsense')
    expect(m.all).toHaveLength(4)
    await a.call('views:restore', Array.from({ length: 40 }, () => ({})))
    expect(m.all).toHaveLength(16)
  })

  it('say how they are for the file: the one with the document first; one that says nothing is null', async () => {
    const a = book('A.xlsx'), b = await more(a), c = await more(a), late = (await a.call('views:open', 'x'), m.all.at(-1) as Win)
    for (const w of [a, b]) w.answers = (q) => ({ ok: true, state: `${q.what} ${w.id}` })
    c.answers = () => ({ ok: false })
    await c.call('views:hide')
    expect(await a.call('views:states')).toEqual([[a, `place ${a.id}`, false], [b, `place ${b.id}`, false], [c, null, true], [late, null, false]].map(([w, state, hidden]: any) => ({ state, bounds: w.bounds, hidden })))
    expect(late.asked()).toEqual([])
    expect(await b.call('views:states')).toEqual([])
  })

  it('whose first one is hidden shows the others', async () => {
    const a = book('A.xlsx')
    await a.call('views:restore', [{ hidden: true }, { hidden: true }])
    expect(a.visible).toBe(true)
    m.all.at(-1).destroy()
    await a.call('views:restore', [{ hidden: true }, {}])
    expect(a.visible).toBe(false)
  })
})

describe('placing windows', () => {
  const area = { x: 0, y: 0, width: 1900, height: 1000 }
  const s = (how: any, n: number) => arrange(how, n, area).map((p) => `${p.x},${p.y} ${p.width}x${p.height}`)
  it('fills the screen without gaps', () => {
    expect(s('horizontal', 2)).toEqual(['0,0 1900x500', '0,500 1900x500'])
    expect(s('vertical', 2)).toEqual(['0,0 950x1000', '950,0 950x1000'])
    expect(s('tiled', 1)).toEqual(['0,0 1900x1000'])
    expect(s('tiled', 2)).toEqual(['0,0 950x1000', '950,0 950x1000'])
    expect(s('tiled', 3)).toEqual(['0,0 950x1000', '950,0 950x500', '950,500 950x500'])
    expect(s('tiled', 0)).toEqual([])
    for (let n = 1; n <= 16; n++) for (const how of ['tiled', 'horizontal', 'vertical'] as const) {
      const all = arrange(how, n, { x: 7, y: 11, width: 1919, height: 1041 })
      expect(all).toHaveLength(n)
      expect(all.reduce((sum, p) => sum + p.width * p.height, 0)).toBe(1919 * 1041)
    }
    expect(s('cascade', 3)).toEqual(['56,56 1844x944', '28,28 1844x944', '0,0 1844x944'])
  })

  it('side by side: over each other, scrolling together, and back where they were', async () => {
    const a = book('A.xlsx'), b = book('B.xlsx')
    a.maximized = true; b.bounds = { x: 5, y: 5, width: 1000, height: 800 }
    await a.call('views:compare', b.id)
    expect([a.bounds, b.bounds]).toEqual([{ x: 0, y: 0, width: 1920, height: 520 }, { x: 0, y: 520, width: 1920, height: 520 }])
    expect([a.info().pair, b.info().pair]).toEqual([{ sync: true }, { sync: true }])
    b.say('views:scrolled', 3, 0, 'tl')
    expect(a.sent.at(-1)).toEqual(['views:scroll', { rows: 3, cols: 0, pane: 'tl' }])
    b.say('views:scrolled', NaN, 0, 'tl')
    a.say('views:sync', false)
    const n = a.sent.length
    b.say('views:scrolled', 3, 0, 'tl')
    expect(a.sent).toHaveLength(n)
    a.bounds = { x: 1, y: 1, width: 900, height: 600 }
    a.say('views:reset-position')
    expect(a.bounds).toEqual({ x: 0, y: 0, width: 1920, height: 520 })
    await a.call('views:compare', null)
    expect([a.maximized, b.bounds, a.info().pair]).toEqual([true, { x: 5, y: 5, width: 1000, height: 800 }, null])
    await a.call('views:compare', b.id)
    b.destroy()
    expect(a.info().pair).toBeNull()
  })

  it('a formula written in one window takes cells pressed in the others of its workbook', async () => {
    const a = book('A.xlsx'), b = await more(a), c = book('C.xlsx'), of = (w: Win, ch: string) => w.sent.filter(([x]) => x === ch).map(([, v]) => v)
    const at = { at: { sheetId: 's', start: { row: 0, col: 0 }, end: { row: 1, col: 0 } } }, cell = { sheetId: 's', row: 2, col: 3, extend: false, done: false }
    b.say('views:point', cell)
    expect(of(a, 'views:point')).toEqual([])
    a.say('views:pointing', { at: null })
    a.say('views:pointing', at)
    expect([of(b, 'views:pointing'), of(a, 'views:pointing'), of(c, 'views:pointing')]).toEqual([[{ at: null }, at], [], []])
    // One opened meanwhile knows it too.
    const d = await more(a)
    expect(of(d, 'views:pointing')).toEqual([at])
    b.say('views:point', cell); c.say('views:point', cell); a.say('views:point', cell)
    for (const bad of [null, { ...cell, sheetId: 1 }, { ...cell, row: -1 }, { ...cell, col: 1.5 }, { ...cell, row: 'x' }]) b.say('views:point', bad)
    expect(of(a, 'views:point')).toEqual([cell])
    const front = vi.fn()
    a.on('focus', front)
    b.say('views:point', { ...cell, extend: true, done: true })
    expect([of(a, 'views:point').at(-1), front.mock.calls.length]).toEqual([{ ...cell, extend: true, done: true }, 1])
    // Another window begins one of its own; the end of the first no longer matters, that of the second does.
    b.say('views:pointing', { at: null })
    expect(of(a, 'views:pointing')).toEqual([{ at: null }])
    a.say('views:pointing', null)
    expect(of(d, 'views:pointing').at(-1)).toEqual({ at: null })
    b.destroy()
    expect([of(a, 'views:pointing').at(-1), of(d, 'views:pointing').at(-1)]).toEqual([null, null])
  })

  it('hidden windows know of a formula that waits for cells, and stay hidden while others are pressed', async () => {
    const a = book('A.xlsx'), b = await more(a), c = await more(a), of = (w: Win, ch: string) => w.sent.filter(([x]) => x === ch).map(([, v]) => v)
    await c.call('views:hide')
    a.say('views:pointing', { at: null })
    b.say('views:point', { sheetId: 's', row: 2, col: 3, extend: false, done: false })
    b.say('views:point', { sheetId: 's', row: 2, col: 3, extend: false, done: true })
    expect([a.visible, b.visible, c.visible, c.info().hidden]).toEqual([true, true, false, 1])
    // Shown again while the formula still waits, its cells can be taken at once.
    a.say('views:activate', c.id)
    expect([c.visible, of(c, 'views:pointing')]).toEqual([true, [{ at: null }]])
    c.say('views:point', { sheetId: 's', row: 7, col: 0, extend: false, done: true })
    expect(of(a, 'views:point').at(-1)).toMatchObject({ row: 7 })
    // The window with the formula comes from behind, and one that is hidden after its edit no longer takes any.
    a.say('views:pointing', null)
    await a.call('views:hide')
    c.say('views:point', { sheetId: 's', row: 8, col: 0, extend: false, done: true })
    expect([a.visible, of(a, 'views:point').at(-1).row]).toEqual([false, 7])
  })

  it('arranges all windows or those of the workbook', async () => {
    const a = book('A.xlsx'), b = book('B.xlsx'), a2 = await more(a)
    b.bounds = { x: 1, y: 2, width: 1000, height: 700 }
    a.focus()
    await a.call('views:arrange', 'vertical', true)
    expect([a.bounds.x, a2.bounds.x, b.bounds.x]).toEqual([0, 960, 1])
    await a.call('views:arrange', 'horizontal', false)
    expect([a, a2, b].reduce((n, w) => n + w.bounds.height, 0)).toBe(1040)
    const was = a.bounds
    await a.call('views:arrange', 'nonsense', false)
    expect(a.bounds).toBe(was)
  })
})
