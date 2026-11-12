// In-app IO timings on the BUILT app (npm run build first), with an isolated userData folder.
//   node scripts/io-in-app-bench.mjs <workbook.xlsx>
// Drives the renderer over the DevTools protocol: open (first screen / fully loaded), Ctrl+S
// (synchronous part / done), unchanged resave, one-cell edit + resave, AutoRecover journal batch.
// Reads the performance marks the IO code sets (cellar-*) and the renderer's long tasks.
import { spawn } from 'node:child_process'
import { mkdtempSync, rmSync, copyFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'

const source = resolve(process.argv[2] ?? '')
const work = mkdtempSync(join(tmpdir(), 'cellar-inapp-'))
const file = join(work, 'Bench.xlsx')
copyFileSync(source, file)
const userData = join(work, 'userData')
const electron = createRequire(import.meta.url)('electron')
const port = 9300 + Math.floor(Math.random() * 500)
const app = spawn(electron, ['.', `--remote-debugging-port=${port}`, `--user-data-dir=${userData}`], { stdio: process.env.CELLAR_DEBUG ? 'inherit' : 'ignore', env: { ...process.env, ELECTRON_RENDERER_URL: '' } })
const sleep = ms => new Promise(r => setTimeout(r, ms))

async function target() {
  for (let i = 0; i < 100; i++) {
    try {
      const list = await (await fetch(`http://127.0.0.1:${port}/json`)).json()
      const page = list.find(t => t.type === 'page' && /index\.html/.test(t.url))
      if (page) return page.webSocketDebuggerUrl
    } catch { /* not up yet */ }
    await sleep(200)
  }
  throw new Error('No renderer target')
}

const ws = new WebSocket(await target())
await new Promise(r => ws.addEventListener('open', r, { once: true }))
let id = 0
const waiters = new Map()
ws.addEventListener('message', e => {
  const m = JSON.parse(e.data)
  if (m.method === 'Runtime.consoleAPICalled' && process.env.CELLAR_DEBUG) console.error('[renderer]', m.params.type, m.params.args.map(a => a.value ?? a.description).join(' ').slice(0, 500))
  if (m.method === 'Runtime.exceptionThrown' && process.env.CELLAR_DEBUG) console.error('[renderer exception]', JSON.stringify(m.params.exceptionDetails).slice(0, 800))
  waiters.get(m.id)?.(m); waiters.delete(m.id)
})
const send = (method, params = {}) => new Promise(r => { const i = ++id; waiters.set(i, r); ws.send(JSON.stringify({ id: i, method, params })) })
const evaluate = async expr => (await send('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: true })).result?.result?.value
const until = async (expr, ms = 120_000) => { const t0 = Date.now(); while (Date.now() - t0 < ms) { if (await evaluate(expr)) return true; await sleep(25) } throw new Error('Timed out: ' + expr) }
const mark = name => `(performance.getEntriesByName('${name}').at(-1)?.startTime ?? null)`
const longest = async () => evaluate('(() => { const m = Math.max(0, ...window.__lt); window.__lt = []; return m })()')

await send('Runtime.enable')
await until('!!window.api && document.readyState === "complete"')
// BENCH_GROUPS=1: formula groups on. The production build compiles engine.ts's env read to
// `var env = {}`, so first patch the built bundle (out/renderer/assets/index-*.js):
//   sed -i 's/^var env = {};/var env = globalThis.__benchEnv ?? {};/' out/renderer/assets/index-*.js
// (any rebuild undoes it). results.open.groups reports how many groups the open formed.
if (process.env.BENCH_GROUPS === '1') {
  await send('Page.enable')
  await send('Page.addScriptToEvaluateOnNewDocument', { source: "globalThis.__benchEnv = { CELLAR_GROUPS: '1' }; globalThis.process = { env: { CELLAR_GROUPS: '1' } }" })
  await send('Page.reload', { ignoreCache: true })
  await until('!!globalThis.__benchEnv && !!window.api && document.readyState === "complete"')
  await sleep(1500)
}
await sleep(1500)
await evaluate(`window.__lt = []; window.__ltAll = []; new PerformanceObserver(l => { for (const e of l.getEntries()) { window.__lt.push(e.duration); window.__ltAll.push([e.startTime, e.duration]) } }).observe({ type: 'longtask', buffered: false }); true`)
const results = {}

// ---- Open
// Event-loop gap probe: a MessageChannel ping records every gap between its turns (the longest
// time the renderer could not run a task), with timestamps, for the phases below.
await evaluate(`(() => { const ch = new MessageChannel(); window.__gaps = []; let last = performance.now(); window.__probe = true
  ch.port1.onmessage = () => { const now = performance.now(); if (now - last > 4) window.__gaps.push([last, now - last]); last = now; if (window.__probe) ch.port2.postMessage(0) }
  ch.port2.postMessage(0); return true })()`)
await evaluate(`window.dispatchEvent(new CustomEvent('cellar:open-path', { detail: ${JSON.stringify(file)} })); true`)
await until(`${mark('cellar-open-loaded')} !== null`, 300_000)
const o = await evaluate(`[${mark('cellar-open-start')}, ${mark('cellar-open-first-screen')}, ${mark('cellar-open-loaded')}]`)
const calcAt = await evaluate(mark('cellar-open-calc-start'))
const gaps = await evaluate('(() => { window.__probe = false; return window.__gaps })()')
const gapStats = (from, to) => { const g = gaps.filter(([t]) => t >= from && t < to).map(([, d]) => d).sort((a, b) => a - b); return g.length ? { maxMs: Math.round(g.at(-1)), p99Ms: Math.round(g[Math.floor(g.length * 0.99)]), over16: g.filter(d => d > 16).length, over33: g.filter(d => d > 33).length } : null }
const tasks = await evaluate(`window.__ltAll.filter(([t]) => t >= ${o[0]} && t <= ${o[2]})`)
const inPhase = (from, to) => Math.round(Math.max(0, ...tasks.filter(([t]) => t >= from && t < to).map(([, d]) => d)))
results.open = { groups: await evaluate("performance.getEntriesByName('cellar-open-engine-ready').at(-1)?.detail?.groups ?? null"), firstScreenMs: Math.round(o[1] - o[0]), fullyLoadedMs: Math.round(o[2] - o[0]), calcPhaseMs: calcAt === null ? null : Math.round(o[2] - calcAt), longestTaskMs: Math.round(await longest()), longestImportTaskMs: calcAt === null ? null : inPhase(o[0], calcAt), longestCalcTaskMs: calcAt === null ? null : inPhase(calcAt, o[2] + 1), tasksOver50ms: tasks.length, importGaps: calcAt === null ? null : gapStats(o[0], calcAt), calcGaps: calcAt === null ? null : gapStats(calcAt, o[2] + 1), top: tasks.map(([t, d]) => [Math.round(t - o[0]), Math.round(d)]).sort((a, b) => b[1] - a[1]).slice(0, 6) }
await sleep(1000)

if (process.env.CELLAR_MARKS) console.error(JSON.stringify(await evaluate("performance.getEntriesByType('mark').filter(m => m.name.startsWith('cellar-')).map(m => [m.name, Math.round(m.startTime)])")))

// ---- Save (first, unchanged resave)
async function save(label) {
  await evaluate(`performance.clearMarks('cellar-save-done'); window.dispatchEvent(new CustomEvent('cellar:command', { detail: 'file.save' })); true`)
  try { await until(`${mark('cellar-save-done')} !== null`, 60_000) } catch (e) {
    console.error('marks:', await evaluate("performance.getEntriesByType('mark').map(m => m.name + '@' + Math.round(m.startTime)).join(' ')"), 'status:', await evaluate('document.body.innerText.slice(-300)'))
    throw e
  }
  if (process.env.CELLAR_MARKS) console.error(label, JSON.stringify(await evaluate("performance.getEntriesByType('mark').filter(m => m.name.startsWith('cellar-save')).map(m => [m.name, Math.round(m.startTime)])")))
  const s = await evaluate(`[${mark('cellar-save-start')}, ${mark('cellar-save-snapshot')}, ${mark('cellar-save-done')}]`)
  results[label] = { untilSnapshotMs: +(s[1] - s[0]).toFixed(1), doneMs: Math.round(s[2] - s[0]), longestTaskMs: Math.round(await longest()) }
  await sleep(500)
}
await save('firstSave')
await save('unchangedResave')

// ---- One-cell edit (type into the active cell) -> AutoRecover journal batch -> resave
await evaluate(`document.querySelector('canvas')?.focus?.(); true`)
await send('Input.insertText', { text: '7' })
await send('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 })
await send('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 })
try {
  await until(`${mark('cellar-ar-journal-done')} !== null`, 10_000)
  const j = await evaluate(`[${mark('cellar-ar-journal-start')}, ${mark('cellar-ar-journal-done')}]`)
  results.autoRecoverJournal = { batchMs: Math.round(j[1] - j[0]), longestTaskMs: Math.round(await longest()) }
} catch { results.autoRecoverJournal = 'no edit reached the journal (typing did not start a cell edit)' }
await save('editResave')

console.log(JSON.stringify(results, null, 2))
ws.close()
app.kill()
await sleep(500)
try { rmSync(work, { recursive: true, force: true }) } catch { /* locked briefly on Windows */ }
