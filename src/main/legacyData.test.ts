import { afterEach, describe, expect, it } from 'vitest'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { migrateLegacyUserData } from './legacyData'

const roots: string[] = []
function appData(): string { const root = mkdtempSync(join(tmpdir(), 'ml-migrate-')); roots.push(root); return root }
function write(path: string, text: string): void { mkdirSync(join(path, '..'), { recursive: true }); writeFileSync(path, text) }
afterEach(() => { for (const r of roots.splice(0)) rmSync(r, { recursive: true, force: true }) })

describe('migrateLegacyUserData', () => {
  it('copies the old Cellar profile once, skipping Chromium caches', () => {
    const root = appData(), legacy = join(root, 'Cellar'), next = join(root, 'Mythra Ledger')
    write(join(legacy, 'recent-files.json'), '["a.xlsx"]')
    write(join(legacy, 'Local Storage', 'leveldb', '000003.log'), 'prefs')
    write(join(legacy, 'Code Cache', 'js', 'x'), 'cache')
    expect(migrateLegacyUserData(next, 'Mythra Ledger')).toBe(true)
    expect(readFileSync(join(next, 'recent-files.json'), 'utf8')).toBe('["a.xlsx"]')
    expect(existsSync(join(next, 'Local Storage', 'leveldb', '000003.log'))).toBe(true)
    expect(existsSync(join(next, 'Code Cache'))).toBe(false)
    expect(existsSync(join(legacy, 'recent-files.json'))).toBe(true)
    write(join(legacy, 'recent-files.json'), '["b.xlsx"]')
    expect(migrateLegacyUserData(next, 'Mythra Ledger')).toBe(false)
    expect(readFileSync(join(next, 'recent-files.json'), 'utf8')).toBe('["a.xlsx"]')
  })

  it('never merges into an existing profile or a redirected userData path', () => {
    const root = appData(), legacy = join(root, 'Cellar'), next = join(root, 'Mythra Ledger')
    write(join(legacy, 'recent-files.json'), '["old"]')
    write(join(next, 'Local Storage', 'leveldb', 'CURRENT'), 'x')
    expect(migrateLegacyUserData(next, 'Mythra Ledger')).toBe(false)
    expect(existsSync(join(next, 'recent-files.json'))).toBe(false)
    expect(migrateLegacyUserData(join(root, 'smoke-profile'), 'Mythra Ledger')).toBe(false)
  })

  it('does nothing without a legacy profile', () => {
    const root = appData()
    expect(migrateLegacyUserData(join(root, 'Mythra Ledger'), 'Mythra Ledger')).toBe(false)
  })
})
