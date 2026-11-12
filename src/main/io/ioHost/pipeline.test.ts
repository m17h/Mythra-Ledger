import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { Workbook } from '../../../core/model/workbook'
import { SaveMirror } from '../../../core/io/save/mirror'
import { beginHostSave } from '../../../core/io/save/prepare'
import { streamSheet, HostCache, inlineRenderer } from '../../../core/io/save/assemble'
import { toFileFormula } from '../../../core/engine/fileformat'
import { importXlsxFast } from '../../../core/io/fastImport'
import { HostState, runHostSave } from './hostCore'

let dir: string
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-pipeline-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })
async function fixture() {
  const wb = new Workbook(), sheet = wb.sheets[0]
  sheet.loadCells(Array.from({ length: 60000 }, (_, r) => r * 16384), Array.from({ length: 60000 }, (_, r) => ({ value: r })))
  const job = beginHostSave(wb, new SaveMirror(wb)), request = await job.request()
  return { wb, job, request, path: join(dir, 'café-😀.xlsx') }
}
it('renders no more than eight row blocks per batch and starts only when pulled', async () => {
  const { request } = await fixture(), render = vi.fn(inlineRenderer(toFileFormula)), hs = request.hostSheets[0]
  const sheet = await streamSheet(hs, request.blocks[hs.sheetId], new HostCache(), render, () => undefined)
  expect(render).not.toHaveBeenCalled()
  let chunks = 0
  for await (const _ of sheet.chunks) chunks++
  expect(chunks).toBe(17)
  expect(render.mock.calls.length).toBe(2)
  for (const [jobs] of render.mock.calls) expect(jobs.length).toBeLessThanOrEqual(8)
})
it('rebuilds after a compressed placeholder is evicted mid-stream and writes a valid workbook', async () => {
  const { request, path } = await fixture(), state = new HostState()
  await runHostSave({ ...request, path }, state)
  const get = state.zipCache.getKey.bind(state.zipCache)
  const spy = vi.spyOn(state.zipCache, 'getKey').mockImplementation(get).mockImplementationOnce(() => { state.zipCache.clear(); return undefined })
  try {
    await runHostSave({ ...request, path }, state)
    const back = await importXlsxFast(new Uint8Array(await readFile(path)))
    expect(back.sheets[0].getValue(59999, 0)).toBe(59999)
    expect(await readdir(dir)).toEqual(['café-😀.xlsx'])
  } finally { spy.mockRestore() }
})
it('does not replace an existing file when XML rendering fails after the stream started', async () => {
  const { request, path } = await fixture()
  await writeFile(path, 'old file')
  const state = new HostState(async () => { throw new Error('Injected renderer failure') })
  await expect(runHostSave({ ...request, path }, state)).rejects.toThrow('Injected renderer failure')
  expect(await readFile(path, 'utf8')).toBe('old file')
  expect(await readdir(dir)).toEqual(['café-😀.xlsx'])
})
