// npx electron scripts/io-packaged-smoke.mjs <path/to/resources/app.asar>
// Tests packaged ASAR IO resources in an Electron utility process, not the installer/UI launcher.
// On macOS also run the signed app normally to exercise its signed helper and TCC attribution.
import { app, utilityProcess } from 'electron'
import { existsSync, mkdirSync, rmSync, readFileSync } from 'node:fs'
import { resolve, join } from 'node:path'
import { randomUUID, createHash } from 'node:crypto'
import { createRequire } from 'node:module'

const work = resolve('.tmp', `io-packaged-smoke-${randomUUID()}`)
mkdirSync(work, { recursive: true })
const userData = join(work, 'userData')
mkdirSync(userData)
app.setPath('userData', userData) // before any application main/utility entry is imported
const asar = resolve(process.argv[2] ?? 'dist/win-unpacked/resources/app.asar')
const entry = join(asar, 'out', 'main', 'ioHost.js')
const JSZip = createRequire(import.meta.url)('jszip')
const enc = new TextEncoder(), main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const part = (name, xml) => ({ name, data: enc.encode(xml) })
const docId = randomUUID().replaceAll('-', '')
const blocks = []
for (let start = 0; start < 15000; start += 4096) {
  const n = Math.min(4096, 15000 - start) * 2, rows = new Int32Array(n), cols = new Int32Array(n), num = new Float64Array(n)
  for (let i = 0; i < n; i++) { rows[i] = start + (i >>> 1); cols[i] = i & 1; num[i] = rows[i] + cols[i] }
  blocks.push({ key: `block${start}`, block: start / 4096, n, rows, cols, num, vkind: new Uint8Array(n).fill(1), style: new Int32Array(n), flags: new Uint8Array(n), str: new Int32Array(n).fill(-1), fml: new Int32Array(n).fill(-1), arr: new Int32Array(n).fill(-1), text: new Uint8Array(), offs: new Int32Array(1) })
}
const parts = [
  part('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'),
  part('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
  part('xl/workbook.xml', `<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Data café 😀" sheetId="1" r:id="rId1"/></sheets></workbook>`),
  part('xl/_rels/workbook.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`),
  part('xl/styles.xml', `<styleSheet xmlns="${main}"><fonts count="1"><font/></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>`),
  { name: 'xl/worksheets/sheet1.xml', data: [], hostSheet: 'sheet' }
]
const hostSheets = [{ sheetId: 'sheet', sheetName: 'Data café 😀', path: 'xl/worksheets/sheet1.xml', head: `<worksheet xmlns="${main}"><dimension ref="A1"/>`, tail: '</worksheet>', xf: [], nativeRows: [], dynamic: [], dynamicRanges: {} }]
let child, finished = false, id = 0
const pending = new Map()
const watchdog = setTimeout(() => fail(new Error('Packaged IO smoke timed out')), 60000)
function fail(error) { if (finished) return; finished = true; console.error(error); cleanup(1) }
function cleanup(code) {
  clearTimeout(watchdog); child?.kill()
  setTimeout(() => {
    try { rmSync(work, { recursive: true, force: true }) }
    catch (error) { console.warn('Smoke profile cleanup deferred until Electron exits:', work, String(error)) }
    finally { app.exit(code) }
  }, 500)
}
function save(path, list) { return new Promise((resolve, reject) => { const key = ++id; pending.set(key, { resolve, reject }); child.postMessage({ type: 'save', id: key, request: { docId, namespace: 'smoke-main', path, parts, hostSheets, blocks: { sheet: list } } }) }) }
async function verify(path, result, edited) {
  const bytes = readFileSync(path)
  if (createHash('sha256').update(bytes).digest('hex') !== result.sha256) throw Error('Saved digest mismatch')
  const zip = await JSZip.loadAsync(bytes, { checkCRC32: true }), xml = await zip.file('xl/worksheets/sheet1.xml').async('string')
  if (!xml.includes(`<c r="A1"><v>${edited ? 777 : 0}</v></c>`) || !xml.includes('<c r="A15000"><v>14999</v></c>')) throw Error('Unicode-path reopen lost cell data')
}
void app.whenReady().then(async () => { try {
  if (!asar.endsWith('.asar') || !existsSync(entry)) throw Error(`Packaged ioHost.js is missing: ${entry}. Build/package current sources first.`)
  child = utilityProcess.fork(entry, [], { serviceName: 'Cellar packaged IO smoke', stdio: 'inherit' })
  child.on('exit', code => { if (!finished) fail(new Error(`Packaged io-host exited (${code})`)) })
  child.on('message', async message => {
    if (message.type === 'ready') {
      try {
        const firstPath = join(work, 'café-東京-😀.xlsx'), first = await save(firstPath, blocks)
        if (!(first.xmlWorkers > 0 && first.xmlWorkerJobs > 0) || first.xmlFallback) throw Error('Packaged XML workers were not actually used: ' + JSON.stringify(first))
        await verify(firstPath, first, false)
        blocks[0].key = 'edited'; blocks[0].num[0] = 777
        const secondPath = join(work, 'resaved-東京-😀.xlsx'), second = await save(secondPath, [blocks[0], ...blocks.slice(1).map(b => ({ ref: b.key, block: b.block }))])
        await verify(secondPath, second, true)
        if (second.reusedBlocks !== blocks.length - 1) throw Error('Packaged block reuse failed')
        console.log('PASS packaged IO Unicode save/reopen/resave + actual XML workers', JSON.stringify({ first, second }))
        finished = true; cleanup(0)
      } catch (error) { fail(error) }
    } else if (message.type === 'saved' || message.type === 'failed') {
      const p = pending.get(message.id); pending.delete(message.id)
      if (message.type === 'saved') p?.resolve(message.result); else p?.reject(new Error(message.message))
    }
  })
} catch (error) { fail(error) } })
