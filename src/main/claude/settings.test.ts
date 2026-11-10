import { afterEach, describe, expect, it, vi } from 'vitest'
import { CLAUDE_EFFORTS, CLAUDE_MODELS } from '../../core/api/protocol'
const mock = vi.hoisted(() => ({ write: vi.fn(), rename: vi.fn(), secure: false }))
vi.mock('electron', () => ({ app: { getPath: () => '/settings' }, safeStorage: { isEncryptionAvailable: () => mock.secure, encryptString: (value: string) => Buffer.from(value), decryptString: (value: Buffer) => value.toString() } }))
vi.mock('node:fs', () => ({ mkdirSync: vi.fn(), readFileSync: () => '{}', writeFileSync: mock.write, renameSync: mock.rename, unlinkSync: vi.fn() }))
afterEach(() => { vi.resetModules(); mock.write.mockReset(); mock.rename.mockReset(); mock.secure = false })
describe('Claude settings persistence', () => {
  it('keeps memory and the active-agent configuration unchanged after a failed save', async () => {
    const { getSettings, getApiKey, updateSettings } = await import('./settings')
    const original = getSettings()
    mock.rename.mockImplementation(() => { throw new Error('Permission denied') })
    expect(() => updateSettings({ model: 'haiku', effort: 'max', apiKey: 'test-only-key' })).toThrow('Permission denied')
    expect(getSettings()).toEqual(original); expect(getApiKey()).toBeUndefined()
  })
  it('saves every supported model/effort, and never writes memory-only API keys in plaintext', async () => {
    const { getApiKey, updateSettings } = await import('./settings')
    for (const { id: model } of CLAUDE_MODELS) {
      for (const { id: effort } of CLAUDE_EFFORTS) expect(updateSettings({ model, effort })).toMatchObject({ model, effort })
    }
    expect(updateSettings({ apiKey: 'test-only-key' }).hasApiKey).toBe(true)
    expect(getApiKey()).toBe('test-only-key')
    expect(mock.write.mock.calls.at(-1)![1]).not.toContain('test-only-key')
    expect(updateSettings({ apiKey: '' }).hasApiKey).toBe(false)
  })
})
