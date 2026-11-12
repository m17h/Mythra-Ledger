// DocumentHost UI-responsiveness harness (docs/PERFORMANCE_PLAN.md, "DocumentHost").
// Build first (npx electron-vite build), generate a file (npx vitest run --config bench/dochost/vitest.config.ts,
// GEN_ROWS=200000 GEN_OUT=<dir>), then: [CELLAR_DOCHOST=1] [OUT=<dir>] npx electron bench/dochost/run.mjs <file.xlsx>
// Writes <mode>-*.png and <mode>-results.json to OUT (default: a temp dir).
import { app, BrowserWindow } from 'electron'
import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'

const out = process.env.OUT ? resolve(process.env.OUT) : mkdtempSync(join(tmpdir(), 'cellar-dochost-out-'))
app.setPath('userData', mkdtempSync(join(tmpdir(), 'cellar-dochost-')))
app.on('web-contents-created', (_e, wc) => {  wc.on('preload-error', (_e, p, err) => console.log('preload-error', p, err)) })
await import('../../out/main/index.js')
const mode = process.env.CELLAR_DOCHOST === '1' ? 'on' : 'off'
const only = process.env.PHASES ? process.env.PHASES.split(',') : null
const sleep = (ms) => new Promise((r) => setTimeout(r, ms))
const results = { mode, phases: {} }

const PERF = `
window.__perf = { gaps: [], long: [], events: [], last: performance.now(), on: true }
new PerformanceObserver((l) => { for (const e of l.getEntries()) __perf.long.push(Math.round(e.duration)) }).observe({ type: 'longtask' })
new PerformanceObserver((l) => { for (const e of l.getEntries()) __perf.events.push({ name: e.name, d: Math.round(e.duration), p: Math.round(e.processingEnd - e.processingStart) }) }).observe({ type: 'event', durationThreshold: 16 })
const loop = () => { const t = performance.now(); if (__perf.on) __perf.gaps.push(t - __perf.last); __perf.last = t; requestAnimationFrame(loop) }
requestAnimationFrame(loop)
true`
const RESET = `__perf.gaps = []; __perf.long = []; __perf.events = []; __perf.last = performance.now(); true`
const COLLECT = `(() => { const g = __perf.gaps.slice().sort((a, b) => a - b); const q = (p) => Math.round(g[Math.min(g.length - 1, Math.floor(g.length * p))] ?? 0);
  return { frames: g.length, p50: q(0.5), p95: q(0.95), maxGap: Math.round(g[g.length - 1] ?? 0), over33: g.filter((x) => x > 33.4).length, longTasks: __perf.long.length, maxLong: Math.max(0, ...__perf.long), longTotal: __perf.long.reduce((a, b) => a + b, 0), slowEvents: __perf.events.length, maxEvent: Math.max(0, ...__perf.events.map((e) => e.d)), maxEventProcessing: Math.max(0, ...__perf.events.map((e) => e.p)) } })()`

app.whenReady().then(async () => {
  let win
  await sleep(1500)
  while (!(win = BrowserWindow.getAllWindows().find((w) => !w.isDestroyed()))) await sleep(100)
  console.log('windows', BrowserWindow.getAllWindows().length)
  win.webContents.on('console-message', (e) => { const m = e.message ?? ''; if (e.level === 'error' || /cellar|DocumentHost/i.test(m)) console.log('[renderer]', e.level, m.slice(0, 400)) })
  win.webContents.on('render-process-gone', (_e, d) => console.log('renderer gone', JSON.stringify(d)))
  win.on('closed', () => console.log('window closed'))
  const js = (s) => win.webContents.executeJavaScript(s)
  const shot = async (name) => writeFileSync(join(out, `${mode}-${name}.png`), (await win.webContents.capturePage()).toPNG())
  while (!(await js('!!document.querySelector(".status-bar")').catch(() => false))) await sleep(200)
  await js(PERF)
  if (process.env.NO_AUTORECOVER === '1') await js('(() => { const k = "cellar.settings"; const v = JSON.parse(localStorage.getItem(k) || "{}"); v.autoRecover = false; localStorage.setItem(k, JSON.stringify(v)); window.dispatchEvent(new StorageEvent("storage", { key: k })); return true })()')
  const status = () => js('document.querySelector(".status-bar")?.textContent ?? ""')
  const t0 = Date.now()
  // Wait for the file to open (title shows the file, no opening/calculating status).
  for (;;) {
    const s = await status()
    const title = win.getTitle()
    if (/big-|save-test/.test(title) && !/Opening|Calculating/.test(s)) break
    if (Date.now() - t0 > 300_000) throw new Error('open timeout: ' + s)
    await sleep(250)
  }
  results.openMs = Date.now() - t0
  win.setSize(1400, 900)
  await sleep(1500)
  await shot('opened')
  const key = (keyCode, modifiers = []) => {
    win.webContents.sendInputEvent({ type: 'keyDown', keyCode, modifiers })
    if (keyCode.length === 1) win.webContents.sendInputEvent({ type: 'char', keyCode, modifiers })
    win.webContents.sendInputEvent({ type: 'keyUp', keyCode, modifiers })
  }
  const wheel = (dy) => win.webContents.sendInputEvent({ type: 'mouseWheel', x: 600, y: 450, deltaX: 0, deltaY: -dy, canScroll: true })
  const click = (x, y) => {
    win.webContents.sendInputEvent({ type: 'mouseDown', x, y, button: 'left', clickCount: 1 })
    win.webContents.sendInputEvent({ type: 'mouseUp', x, y, button: 'left', clickCount: 1 })
  }
  const command = (id) => js(`window.dispatchEvent(new CustomEvent('cellar:command', { detail: ${JSON.stringify(id)} })); true`)
  const hostIdle = async () => {
    if (mode !== 'on') return
    for (let i = 0; i < 2000; i++) {
      if (await js('(() => { const h = globalThis.__cellarDocHost; return !h || h.viewportReady })()')) return
      await sleep(10)
    }
  }
  const phase = async (name, fn, settle = 1500) => {
    if (only && !only.includes(name)) return
    await js(RESET)
    const t = Date.now()
    await fn()
    await hostIdle()
    const doneMs = Date.now() - t
    await sleep(settle)
    await hostIdle()
    const r = await js(COLLECT)
    results.phases[name] = { ...r, wallMs: doneMs }
    console.log(mode, name, JSON.stringify(results.phases[name]))
    await shot(name)
  }
  const scrollWhile = async (n, dy = 300) => { for (let i = 0; i < n; i++) { wheel(dy); await sleep(16) } }

  win.focus()
  win.webContents.focus()
  click(150, 300)
  await sleep(300)
  await phase('scroll', () => scrollWhile(90, 600))
  await phase('scrollBack', () => scrollWhile(90, -600))
  key('Home', ['control'])
  await sleep(500)
  await phase('typing', async () => {
    for (let i = 0; i < 10; i++) {
      for (const ch of String(1000 + i)) { key(ch); await sleep(30) }
      key('Return')
      await sleep(60)
    }
  })
  await phase('select', async () => { for (let i = 0; i < 40; i++) { key('Down', ['shift']); await sleep(20) } })
  key('Home', ['control'])
  await sleep(300)
  await phase('ctrlDown', async () => { key('Down', ['control']); await sleep(50) })
  key('Home', ['control'])
  await sleep(300)
  await phase('insertRow', async () => { await command('insert.rowsAbove'); await scrollWhile(40) })
  await phase('undoInsert', async () => { await command('edit.undo'); await scrollWhile(40, -300) })
  key('Home', ['control'])
  await sleep(300)
  await phase('sort', async () => { await command('data.sortDesc'); await scrollWhile(60) }, 3000)
  await phase('undoSort', async () => { await command('edit.undo'); await scrollWhile(60, -300) }, 3000)
  key('Home', ['control'])
  key('Right', [])
  await sleep(300)
  await phase('fillDown', async () => { key('Space', ['control']); await sleep(100); await command('edit.fillDown'); await scrollWhile(60) }, 3000)
  await phase('undoFill', async () => { await command('edit.undo'); await scrollWhile(40, -300) }, 3000)
  if (!only || only.includes('save')) {
    key('Home', ['control']); await sleep(200)
    for (const ch of '777') key(ch)
    key('Return'); await sleep(500)
    const before = win.getTitle()
    await command('file.save')
    let after = ''
    for (let i = 0; i < 300; i++) { await sleep(100); after = win.getTitle(); if (!after.includes('●') && !after.includes('•')) break }
    results.save = { before, after, status: await status(), route: await js('globalThis.__cellarLastSaveRoute ?? "ipc"') }
    console.log('save', JSON.stringify(results.save))
  }
  results.autoRecoverRoute = await js('globalThis.__cellarLastArRoute ?? null')
  writeFileSync(join(out, `${mode}-results.json`), JSON.stringify(results, null, 2))
  app.exit(0)
}).catch((e) => { console.error(e); app.exit(1) })
