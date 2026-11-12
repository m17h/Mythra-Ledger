import { expect, it, vi } from 'vitest'
import { copyLegacyStorage } from './storageMigration'
it('acknowledges copied/existing keys but retries quota failures independently', () => {
  const map = new Map([['cellar.existing', 'new']])
  const storage = { getItem: (key: string) => map.get(key) ?? null, setItem: vi.fn((key: string, value: string) => { if (key === 'cellar.quota') throw Error('quota'); map.set(key, value) }) }
  expect(copyLegacyStorage({ id: 'id', values: { 'cellar.existing': 'old', 'cellar.quota': 'x', 'cellar.ok': 'ok' } }, storage)).toEqual({ id: 'id', keys: ['cellar.existing', 'cellar.ok'] })
  expect(map.get('cellar.existing')).toBe('new'); expect(map.get('cellar.ok')).toBe('ok')
})
