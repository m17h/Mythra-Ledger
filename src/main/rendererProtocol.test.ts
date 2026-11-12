import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { mkdtemp, mkdir, readFile, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRendererHandler, rendererFilePath } from './rendererProtocol'
import { ISOLATION_HEADERS, RENDERER_CSP, RENDERER_META_CSP } from '../shared/rendererPolicy'

let temp: string, root: string, handler: ReturnType<typeof createRendererHandler>
beforeAll(async () => {
  temp = await mkdtemp(join(tmpdir(), 'cellar-protocol-')); root = join(temp, 'renderer')
  await mkdir(join(root, 'assets'), { recursive: true })
  await mkdir(join(temp, 'private'))
  await writeFile(join(temp, 'private', 'secret.txt'), 'secret')
  await writeFile(join(root, 'index.html'), '<h1>Cellar</h1>')
  await writeFile(join(root, 'assets', 'test.worker.js'), 'postMessage(42)')
  await writeFile(join(root, 'assets', 'test.woff2'), 'font')
  await symlink(join(temp, 'private'), join(root, 'escape'), process.platform === 'win32' ? 'junction' : 'dir')
  handler = createRendererHandler(root)
})
afterAll(async () => { await rm(temp, { recursive: true, force: true }) })
const request = (path: string, method = 'GET') => handler({ url: 'app://cellar/' + path, method })

describe('isolated app:// renderer protocol', () => {
  it('serves documents, worker JS and fonts with isolation, CSP and MIME headers', async () => {
    for (const [path, mime] of [['index.html', 'text/html'], ['assets/test.worker.js', 'text/javascript'], ['assets/test.woff2', 'font/woff2']]) {
      const response = await request(path)
      expect(response.status).toBe(200)
      expect(response.headers.get('content-type')).toContain(mime)
      expect(response.headers.get('content-security-policy')).toBe(RENDERER_CSP)
      for (const [key, value] of Object.entries(ISOLATION_HEADERS)) expect(response.headers.get(key)).toBe(value)
      expect(response.headers.get('x-content-type-options')).toBe('nosniff')
      expect(await response.text()).not.toBe('')
    }
    expect(rendererFilePath('app://cellar/index.html?q=1#x', root)).toBe(resolve(root, 'index.html'))
    expect(await (await request('index.html', 'HEAD')).text()).toBe('')
  })
  it('keeps the HTML and response CSP in sync and permits only same-origin workers', async () => {
    const html = await readFile(new URL('../renderer/index.html', import.meta.url), 'utf8')
    expect(html).toContain('content="' + RENDERER_META_CSP + '"')
    expect(RENDERER_CSP).toContain("frame-ancestors 'none'")
    expect(RENDERER_CSP).toContain("worker-src 'self';")
  })
  it.each(['app://evil/index.html', 'other://cellar/index.html', 'app://cellar:12/index.html', 'app://user@cellar/index.html',
    'app://cellar/%2e%2e%2fprivate/secret.txt', 'app://cellar/%5c..%5cprivate/secret.txt',
    'app://cellar/index.html%00.js', 'app://cellar/C%3a/secret', 'app://cellar/index.html%3asecret', 'app://cellar/%zz'])('rejects unsafe URLs: %s', async url => {
    expect(rendererFilePath(url, root)).toBeNull()
    expect((await handler({ url, method: 'GET' })).status).toBe(403)
  })
  it('rejects missing files, directories, unsupported methods, traversal and symlink escapes', async () => {
    expect((await request('missing')).status).toBe(404)
    expect((await request('assets')).status).toBe(404)
    expect((await request('index.html', 'POST')).status).toBe(405)
    expect((await request('../private/secret.txt')).status).not.toBe(200)
    expect((await request('escape/secret.txt')).status).toBe(403)
  })
})
