import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { mkdtemp, mkdir, rm, utimes, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { gzipSync } from 'node:zlib'
import { DatabaseSync } from 'node:sqlite'
import { fork } from 'node:child_process'
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'
import { covered, fileSource, folderSource, sourceText, webSource } from '../../shared/dataSources'
import { dataPath, listFolder, readData } from './files'
import { Grants } from './grants'
import { databaseRows, databaseTables, setHostForTest } from './sqlite'
import { DataError, isLocalAddress, readWeb, type WebOptions } from './web'

vi.mock('electron', () => ({ utilityProcess: {} }))
setHostForTest(() => {
  const p = fork(join(import.meta.dirname, 'sqliteHost.ts'), [], { execArgv: ['--no-warnings'], stdio: 'ignore' })
  return { send: (m) => p.send(m as object), onMessage: (cb) => p.on('message', cb), onExit: (cb) => p.on('exit', cb), kill: () => p.kill() }
})

let dir = '', server: Server, port = 0
const seen: { url: string; headers: Record<string, unknown> }[] = []
beforeAll(async () => {
  dir = await mkdtemp(join(tmpdir(), 'ledger-data-'))
  server = createServer((req, res) => {
    seen.push({ url: req.url!, headers: req.headers })
    const go = (to: string) => { res.writeHead(302, { location: to }); res.end() }
    if (req.url === '/text') return res.end('hello')
    if (req.url === '/zip') { res.writeHead(200, { 'content-encoding': 'gzip' }); return res.end(gzipSync('unpacked')) }
    if (req.url === '/bomb') { res.writeHead(200, { 'content-encoding': 'gzip' }); return res.end(gzipSync(Buffer.alloc(5_000_000))) }
    if (req.url === '/moved') return go('/text')
    if (req.url === '/loop') return go('/loop')
    if (req.url === '/file') return go('file:///etc/passwd')
    if (req.url === '/user') return go(`http://me:secret@localhost:${port}/text`)
    if (req.url === '/away') return go(`http://127.0.0.1:${port}/text`)
    if (req.url === '/slow') return
    if (req.url === '/drop') { res.writeHead(200, { 'content-length': '100' }); res.write('part'); return void setTimeout(() => res.destroy(), 20) }
    res.writeHead(req.url === '/private' ? 401 : 404); res.end()
  })
  await new Promise<void>((r) => server.listen(0, '127.0.0.1', r))
  port = (server.address() as AddressInfo).port
})
afterAll(async () => { server.closeAllConnections(); server.close(); await rm(dir, { recursive: true, force: true, maxRetries: 5 }) })

const web = (path: string, o: Partial<WebOptions> = {}) => readWeb(path.startsWith('/') ? `http://localhost:${port}${path}` : path, { granted: () => 'local', maxBytes: 1_000_000, timeoutMs: 5000, ...o })
const failure = async (p: Promise<unknown>): Promise<string> => p.then(() => 'none', (e) => (e instanceof DataError ? e.failure : `other: ${e}`))
const text = (b: Uint8Array) => new TextDecoder().decode(b)

describe('reading web addresses', () => {
  it('reads, unpacks and follows redirects, saying nothing about the user', async () => {
    seen.length = 0
    expect(text((await web('/text')).bytes)).toBe('hello')
    expect(text((await web('/zip')).bytes)).toBe('unpacked')
    const r = await web('/moved')
    expect([text(r.bytes), r.url]).toEqual(['hello', `http://localhost:${port}/text`])
    expect(Object.keys(seen[0].headers).sort()).toEqual(['accept', 'accept-encoding', 'connection', 'host', 'user-agent'])
    expect(String(seen[0].headers['user-agent'])).not.toMatch(/mythra|electron|chrome/i)
  })
  it('refuses other schemes, credentials and places it is sent to with them', async () => {
    for (const url of ['file:///C:/x.txt', 'ftp://example.com/x', 'data:text/plain,x', 'javascript:1', 'nothing', `http://me:pw@localhost:${port}/text`, '/file', '/user']) expect([url, await failure(web(url))]).toEqual([url, 'refused'])
  })
  it('stops at too much, too long, too often, and on errors', async () => {
    expect(await failure(web('/bomb'))).toBe('tooBig')
    expect(await failure(web('/loop'))).toBe('failed')
    expect(await failure(web('/slow', { timeoutMs: 100 }))).toBe('timeout')
    expect(await failure(web('/drop'))).toBe('failed')
    expect(await failure(web('/none'))).toBe('status')
    await expect(web('/private')).rejects.toThrow(/sign-in/)
    const c = new AbortController()
    setTimeout(() => c.abort(), 30)
    expect(await failure(web('/slow', { signal: c.signal }))).toBe('cancelled')
  })
  it('needs a grant, and one of its own for this computer and the local network', async () => {
    seen.length = 0
    expect(await failure(web('/text', { granted: () => 'no' }))).toBe('refused')
    expect(await failure(web('/text', { granted: () => 'web' }))).toBe('local') // by name
    expect(await failure(web(`http://127.0.0.1:${port}/text`, { granted: () => 'web' }))).toBe('local') // by address
    expect(await failure(web(`http://[::1]:${port}/text`, { granted: () => 'web' }))).toBe('local')
    expect(await failure(web(`http://2130706433:${port}/text`, { granted: () => 'web' }))).toBe('local') // 127.0.0.1 as one number
    expect(seen).toEqual([])
    // Sent on to another local address: that one was not allowed.
    expect(await failure(web('/away', { granted: (h) => (h.startsWith('localhost') ? 'local' : 'no') }))).toBe('local')
    expect(['10.1.2.3', '192.168.0.1', '172.20.0.1', '169.254.169.254', '100.64.0.1', '0.0.0.0', '::1', 'fd00::1', 'fe80::1', '::ffff:10.0.0.1', '::ffff:0a00:0001', '64:ff9b::a00:1'].filter((a) => !isLocalAddress(a))).toEqual([])
    expect(['8.8.8.8', '1.1.1.1', '2606:4700::1111', '172.32.0.1'].filter(isLocalAddress)).toEqual([])
  })
})

describe('what a document may read', () => {
  it('covers files below a folder and web addresses of a local grant', () => {
    expect(covered([folderSource('C:\\data\\')], fileSource('c:/Data/months/jan.csv'))).toBe(true)
    expect(covered([folderSource('C:\\data')], fileSource('C:\\data2\\x.csv'))).toBe(false)
    expect(covered([folderSource('C:\\data')], fileSource('C:\\data\\..\\x.csv'))).toBe(false)
    expect(covered([fileSource('C:\\data')], fileSource('C:\\data\\x.csv'))).toBe(false)
    expect(covered(['local:host:80'], 'web:host:80')).toBe(true)
    expect(covered(['web:host'], 'local:host')).toBe(false)
    expect(covered(['web:example.com'], 'web:evil.example.com')).toBe(false)
    expect(webSource('https://Example.com:443/a?b')).toBe('web:example.com')
    expect(webSource('file:///x')).toBeNull()
    expect(sourceText('file:\\\\server\\share\\a.xlsx')).toMatch(/another computer/)
  })
  it('is kept per document, and remembered for the file it was given to', async () => {
    const made = new Map([['C:\\a.xlsx', 1], ['C:\\b.xlsx', 2]])
    const store = join(dir, 'trusted.json'), fresh = () => new Grants(() => store, async (p) => made.get(p) ?? null)
    const g = fresh()
    expect(await g.document(1, 'doc1', 'C:\\a.xlsx')).toEqual([])
    await expect(g.allow(1, 'other', null, ['web:x'])).rejects.toThrow()
    await g.allow(1, 'doc1', 'C:\\a.xlsx', ['web:x.com', 'nonsense', 5, 'file:C:\\p.csv'])
    expect(g.has(1, 'web:x.com')).toBe(true)
    expect(g.has(2, 'web:x.com')).toBe(false)
    // another document in the same window starts with nothing
    expect(await g.document(1, 'doc2', 'C:\\b.xlsx')).toEqual([])
    expect(g.has(1, 'web:x.com')).toBe(false)
    const later = fresh()
    expect(await later.document(1, 'd', 'C:\\a.xlsx')).toEqual(['web:x.com', 'file:C:\\p.csv'])
    expect(later.web(1, 'https://x.com/y')).toBe('web')
    // another file took its place
    made.set('C:\\a.xlsx', 9)
    expect(await fresh().document(1, 'd', 'C:\\a.xlsx')).toEqual([])
    made.set('C:\\a.xlsx', 1)
    await later.clear()
    expect(await fresh().document(1, 'd', 'C:\\a.xlsx')).toEqual([])
  })
})

describe('files', () => {
  it('reads data files only, and lists folders', async () => {
    const at = join(dir, 'months')
    await mkdir(join(at, 'old'), { recursive: true })
    await writeFile(join(at, 'jan10.csv'), 'a'); await writeFile(join(at, 'jan2.csv'), 'b'); await writeFile(join(at, 'old', 'x.csv'), 'c'); await writeFile(join(at, '~$jan.xlsx'), 'd')
    await utimes(join(at, 'jan2.csv'), 1000, 1000)
    expect(text((await readData(join(at, 'jan2.csv'))).bytes)).toBe('b')
    expect(await failure(readData(join(at, 'none.csv')))).toBe('missing')
    expect(await failure(readData(at))).not.toBe('none')
    expect(await failure(readData(join(at, 'jan2.csv'), undefined, 0))).toBe('tooBig')
    expect((await listFolder(at)).files.map((f) => f.name)).toEqual(['jan2.csv', 'jan10.csv', 'x.csv'])
    expect(await failure(listFolder(join(dir, 'gone')))).toBe('missing')
    for (const bad of ['relative.csv', join(at, 'key.pem'), join(at, 'x.csv\0.txt'), 5]) expect(() => dataPath(bad)).toThrow(DataError)
  })
  it('reads SQLite tables and views, and nothing but them', async () => {
    const path = join(dir, 'shop.db'), db = new DatabaseSync(path)
    db.exec(`CREATE TABLE "a ""b" (id INTEGER, name TEXT, big INTEGER, raw BLOB); INSERT INTO "a ""b" VALUES (1,'x',9007199254740993,x'00'),(2,NULL,3,NULL); CREATE VIEW v AS SELECT id*2 AS twice FROM "a ""b"; CREATE VIEW endless AS WITH RECURSIVE c(n) AS (SELECT 1 UNION ALL SELECT n+1 FROM c) SELECT max(n) FROM c`)
    db.close()
    expect(await databaseTables(path)).toEqual([{ name: 'a "b', view: false }, { name: 'endless', view: true }, { name: 'v', view: true }])
    expect(await databaseRows(path, 'a "b')).toEqual({ columns: ['id', 'name', 'big', 'raw'], rows: [[1, 'x', '9007199254740993', null], [2, null, 3, null]], more: false })
    expect((await databaseRows(path, 'v', 1))).toEqual({ columns: ['twice'], rows: [[2]], more: true })
    await expect(databaseRows(path, 'v"; DROP TABLE x; --')).rejects.toThrow(DataError)
    const c = new AbortController()
    setTimeout(() => c.abort(), 300)
    expect(await failure(databaseRows(path, 'endless', 5, c.signal))).toBe('cancelled')
    await writeFile(join(dir, 'no.db'), 'this is not a database, but long enough to look at'.repeat(20))
    await expect(databaseTables(join(dir, 'no.db'))).rejects.toThrow(/not a SQLite database/)
  })
})
