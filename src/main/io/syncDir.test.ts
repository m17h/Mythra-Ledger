import { afterEach, beforeEach, expect, it, vi } from 'vitest'
const mocks = vi.hoisted(() => ({ open: vi.fn(), sync: vi.fn(), close: vi.fn() }))
vi.mock('node:fs/promises', async original => ({ ...await original<typeof import('node:fs/promises')>(), open: mocks.open }))
import { syncDir } from './atomicFile'
const platform = Object.getOwnPropertyDescriptor(process, 'platform')!
beforeEach(() => {
  Object.defineProperty(process, 'platform', { value: 'darwin' })
  mocks.open.mockReset().mockResolvedValue({ sync: mocks.sync, close: mocks.close })
  mocks.sync.mockReset().mockResolvedValue(undefined); mocks.close.mockReset().mockResolvedValue(undefined)
})
afterEach(() => Object.defineProperty(process, 'platform', platform))
for (const code of ['EIO', 'ENOSPC', 'EACCES']) it(`propagates real directory sync error ${code}`, async () => {
  mocks.sync.mockRejectedValue(Object.assign(new Error(code), { code }))
  await expect(syncDir('/directory')).rejects.toMatchObject({ code })
  expect(mocks.close).toHaveBeenCalledOnce()
})
for (const code of ['EINVAL', 'ENOTSUP', 'EOPNOTSUPP', 'ENOSYS']) it(`tolerates documented unsupported directory sync ${code}`, async () => {
  mocks.sync.mockRejectedValue(Object.assign(new Error(code), { code }))
  await expect(syncDir('/directory')).resolves.toBeUndefined()
  expect(mocks.close).toHaveBeenCalledOnce()
})
it('does not attempt unsupported Windows directory handles', async () => {
  Object.defineProperty(process, 'platform', { value: 'win32' })
  await syncDir('C:\\directory')
  expect(mocks.open).not.toHaveBeenCalled()
})
