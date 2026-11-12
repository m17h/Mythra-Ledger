// DocumentHost end-to-end scenarios in the built app (npx electron-vite build first):
//   [CELLAR_DOCHOST=1] npx electron bench/dochost/e2e.mjs
// Runs the same feature scenarios with the document in the renderer (flag off) or in the
// DocumentHost worker (flag on) and checks the results; exits 1 on any failure.
import { app, BrowserWindow } from 'electron'
import { existsSync, mkdtempSync, readdirSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'

const userData = mkdtempSync(join(tmpdir(), 'cellar-e2e-'))
app.setPath('userData', userData)
const out = process.env.OUT ? resolve(process.env.OUT) : mkdtempSync(join(tmpdir(), 'cellar-e2e-out-'))
const on = process.env.CELLAR_DOCHOST === '1'
const mode = on ? 'on' : 'off'
await import('../../out/main/index.js')
const sleep = (ms) => new Promise((r) => setTimeout(r, ms))
const results = []

app.whenReady().then(async () => {
  await sleep(1500)
  const win = BrowserWindow.getAllWindows().find((w) => !w.isDestroyed())
  win.webContents.on('console-message', (e) => { if (e.level === 'error') console.log('[renderer error]', (e.message ?? '').slice(0, 300)) })
  win.webContents.on('render-process-gone', (_e, d) => console.log('renderer gone', JSON.stringify(d)))
  await win.loadURL('app://cellar/index.html?harness=1' + (on ? '&dochost=1' : '&dochost=0'))
  const js = (s) => win.webContents.executeJavaScript(s)
  const until = async (expr, ms = 10000) => {
    const t0 = Date.now()
    for (;;) {
      if (await js(`(() => { try { return !!(${expr}) } catch { return false } })()`)) return true
      if (Date.now() - t0 > ms) return false
      await sleep(30)
    }
  }
  await until('globalThis.__cellarHarness && document.querySelector(".status-bar")', 20000)
  const H = `globalThis.__cellarHarness`
  const S = `${H}.useDoc.getState()`
  const sheetJs = `${S}.workbook.getSheet(${S}.activeSheetId)`
  const value = (r, c) => js(`${sheetJs}.getValue(${r}, ${c})`)
  const run = (id, arg) => js(`${H}.run(${JSON.stringify(id)}${arg === undefined ? '' : ', ' + JSON.stringify(arg)}); true`)
  const select = (range) => js(`(() => { const p = ${JSON.stringify(range)}; ${S}.setSelection({ active: p.start, ranges: [p] }); return true })()`)
  const typeAt = async (r, c, text) => {
    await select({ start: { row: r, col: c }, end: { row: r, col: c } })
    for (const ch of text) {
      win.webContents.sendInputEvent({ type: 'keyDown', keyCode: ch })
      win.webContents.sendInputEvent({ type: 'char', keyCode: ch })
      win.webContents.sendInputEvent({ type: 'keyUp', keyCode: ch })
    }
    win.webContents.sendInputEvent({ type: 'keyDown', keyCode: 'Return' })
    win.webContents.sendInputEvent({ type: 'keyUp', keyCode: 'Return' })
    await sleep(150)
  }
  const check = async (name, fn) => {
    const t0 = Date.now()
    let ok = false, detail = ''
    try { const r = await fn(); ok = r === true; if (r !== true) detail = JSON.stringify(r) } catch (e) { detail = String(e) }
    results.push({ name, ok, ms: Date.now() - t0, detail })
    console.log(`${mode} ${ok ? 'PASS' : 'FAIL'} ${name}${detail ? ' — ' + detail : ''}`)
  }
  // Focus the grid.
  win.focus()
  win.webContents.focus()
  win.webContents.sendInputEvent({ type: 'mouseDown', x: 300, y: 300, button: 'left', clickCount: 1 })
  win.webContents.sendInputEvent({ type: 'mouseUp', x: 300, y: 300, button: 'left', clickCount: 1 })
  await sleep(300)

  await check('type values and a formula; it recalculates', async () => {
    await typeAt(0, 0, '5')
    await typeAt(1, 0, '7')
    await typeAt(2, 0, '=A1+A2')
    return (await until(`${sheetJs}.getValue(2, 0) === 12`)) || { a3: await value(2, 0) }
  })
  await check('edit feeding the formula updates it', async () => {
    await typeAt(0, 0, '10')
    return (await until(`${sheetJs}.getValue(2, 0) === 17`)) || { a3: await value(2, 0) }
  })
  await check('copy A1:A3, paste at C1 (formula shifts)', async () => {
    await select({ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } })
    await run('edit.copy')
    await until(`${H}.useUi.getState().clip`)
    await select({ start: { row: 0, col: 2 }, end: { row: 0, col: 2 } })
    await run('edit.paste')
    return (await until(`${sheetJs}.getValue(2, 2) === 17 && ${sheetJs}.getCell(2, 2)?.formula === 'C1+C2'`)) || { c3: await value(2, 2) }
  })
  await check('cut C1:C3, paste at E5 (moves)', async () => {
    await select({ start: { row: 0, col: 2 }, end: { row: 2, col: 2 } })
    await run('edit.cut')
    await until(`${H}.useUi.getState().clip`)
    await select({ start: { row: 4, col: 4 }, end: { row: 4, col: 4 } })
    await run('edit.paste')
    return (await until(`${sheetJs}.getValue(6, 4) === 17 && ${sheetJs}.getValue(0, 2) === null`)) || { e7: await value(6, 4), c1: await value(0, 2) }
  })
  await check('insert a row above row 1, then undo', async () => {
    await select({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } })
    await run('insert.rowsAbove')
    const moved = await until(`${sheetJs}.getValue(1, 0) === 10 && ${sheetJs}.getValue(3, 0) === 17`)
    await run('edit.undo')
    const back = await until(`${sheetJs}.getValue(0, 0) === 10 && ${sheetJs}.getValue(2, 0) === 17`)
    return (moved && back) || { moved, back }
  })
  await check('sort A1:A3 descending, then undo', async () => {
    await typeAt(10, 0, '3'); await typeAt(11, 0, '1'); await typeAt(12, 0, '2')
    await select({ start: { row: 10, col: 0 }, end: { row: 12, col: 0 } })
    await run('data.sortDesc')
    const sorted = await until(`${sheetJs}.getValue(10, 0) === 3 && ${sheetJs}.getValue(11, 0) === 2 && ${sheetJs}.getValue(12, 0) === 1`)
    await run('edit.undo')
    const back = await until(`${sheetJs}.getValue(11, 0) === 1`)
    return (sorted && back) || { sorted, back }
  })
  await check('fill down a formula over 2000 rows (off screen too)', async () => {
    await typeAt(0, 6, '=ROW()*2')
    await select({ start: { row: 0, col: 6 }, end: { row: 1999, col: 6 } })
    await run('edit.fillDown')
    await select({ start: { row: 1998, col: 6 }, end: { row: 1998, col: 6 } })
    // The status bar sum is computed from the whole document in both modes.
    await select({ start: { row: 0, col: 6 }, end: { row: 1999, col: 6 } })
    const ok = await until(`document.querySelector('.status-bar')?.textContent?.includes('Sum: 4002000')`)
    return ok || { status: await js(`document.querySelector('.status-bar')?.textContent`) }
  })
  await check('Ctrl+Down jumps to the end of the filled column', async () => {
    await select({ start: { row: 0, col: 6 }, end: { row: 0, col: 6 } })
    win.webContents.sendInputEvent({ type: 'keyDown', keyCode: 'Down', modifiers: ['control'] })
    win.webContents.sendInputEvent({ type: 'keyUp', keyCode: 'Down', modifiers: ['control'] })
    return (await until(`${S}.selection.active.row === 1999`)) || { row: await js(`${S}.selection.active.row`) }
  })
  await check('insert a chart from A1:A3', async () => {
    await select({ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } })
    await run('insert.chart')
    // insert.chart opens the chart dialog (with the flag on it hydrates the data first): press OK.
    await until(`[...document.querySelectorAll('.modal button')].some((b) => /^(OK|Insert)$/.test(b.textContent?.trim() ?? ''))`)
    await js(`[...document.querySelectorAll('.modal button')].find((b) => /^(OK|Insert)$/.test(b.textContent?.trim() ?? ''))?.click(); true`)
    return (await until(`${sheetJs}.props.charts.length >= 1 && document.querySelector('.chart-svg')`)) || { charts: await js(`${sheetJs}.props.charts.length`) }
  })
  await check('Find All finds a value far off screen', async () => {
    await typeAt(1500, 3, 'needle')
    if (!(await until(`${sheetJs}.getValue(1500, 3) === 'needle'`, 3000))) return { typed: await value(1500, 3) }
    await select({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } })
    await run('edit.find')
    await until(`document.querySelector('.modal input')`)
    await js(`(() => { const i = document.querySelector('.modal input'); const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set; set.call(i, 'needle'); i.dispatchEvent(new Event('input', { bubbles: true })); return true })()`)
    await js(`[...document.querySelectorAll('.modal button')].find((b) => /find all/i.test(b.textContent))?.click(); true`)
    const ok = await until(`document.querySelector('.modal')?.textContent?.includes('1 cell(s) found')`)
    await js(`[...document.querySelectorAll('.modal button')].find((b) => /close/i.test(b.textContent))?.click(); true`)
    return ok || { text: await js(`document.querySelector('.modal')?.textContent?.slice(0, 200)`) }
  })
  await check('print preview renders the cells', async () => {
    await js(`${H}.useUi.getState().set({ backstage: 'print', menu: null }); true`)
    const ok = await until(`document.querySelector('.bs-print')?.innerHTML?.includes('needle') || document.querySelector('.bs-print')?.innerHTML?.includes('>17<')`, 15000)
    await js(`${H}.useUi.getState().set({ backstage: null }); true`)
    return ok || { html: await js(`(document.querySelector('.bs-print')?.innerHTML ?? '').length`) }
  })
  await check('AutoFit measures every cell (exactly in the worker with the flag on)', async () => {
    await js(`${S}.workbook.setCell(${S}.activeSheetId, 1700, 8, { value: 'a much longer text far below the visible rows' }); true`)
    if (!(await until(`${sheetJs}.getValue(1700, 8) !== null || globalThis.__cellarDocHost`, 3000))) return { typed: false }
    if (on) await js('globalThis.__cellarDocHost.barrier()')
    await select({ start: { row: 0, col: 8 }, end: { row: 0, col: 8 } })
    if (on) {
      const r = await js(`globalThis.__cellarDocHost.query('autofitColumns', { from: 8, to: 8 }).then((x) => JSON.stringify(x))`)
      if (!/"widths":\[\[8,\d/.test(r)) return { hostResult: r }
    }
    await run('format.autofitCols')
    return (await until(`${sheetJs}.colWidth(8) > 200`)) || { width: await js(`${sheetJs}.colWidth(8)`) }
  })
  await check('AutoRecover writes a recovery copy (journal or snapshot)', async () => {
    // AutoRecover snapshots 2 s after the last input; a new document needs a snapshot base.
    const dir = join(userData, 'AutoRecover')
    const t0 = Date.now()
    while (Date.now() - t0 < 30000) {
      if (existsSync(dir) && readdirSync(dir, { recursive: true }).some((f) => /\.(xlsx|jsonl|journal|json)$/i.test(String(f)))) {
        const route = await js(`globalThis.__cellarLastArRoute ?? 'renderer'`)
        console.log(`${mode} AutoRecover route: ${route}; files: ${readdirSync(dir, { recursive: true }).join(', ')}`)
        return true
      }
      await sleep(500)
    }
    return { files: existsSync(dir) ? readdirSync(dir, { recursive: true }) : null }
  })
  writeFileSync(join(out, `e2e-${mode}.json`), JSON.stringify(results, null, 2))
  writeFileSync(join(out, `e2e-${mode}.png`), (await win.webContents.capturePage()).toPNG())
  const failed = results.filter((r) => !r.ok).length
  console.log(`${mode}: ${results.length - failed}/${results.length} passed (${out})`)
  app.exit(failed ? 1 : 0)
}).catch((e) => { console.error(e); app.exit(1) })
