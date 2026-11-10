import { app, safeStorage } from 'electron'
import { mkdirSync, readFileSync, writeFileSync, renameSync } from 'node:fs'
import { join } from 'node:path'
import { z } from 'zod'
import type { ClaudeSettings } from '../../core/api/protocol'
export const settingsSchema = z.object({ model: z.string().max(150).default(''), allowWeb: z.boolean().default(false), allowLocalTools: z.boolean().default(false), cliPath: z.string().max(4096).default('') })
export const updateSettingsSchema = settingsSchema.partial().extend({ apiKey: z.string().max(1000).optional() })
type Settings = z.infer<typeof settingsSchema>
let settings: Settings | undefined
let encryptedKey: string | undefined
let memoryKey: string | undefined
const file = () => join(app.getPath('userData'), 'claude-settings.json')
function load(): void {
  if (settings) return
  try { const saved = JSON.parse(readFileSync(file(), 'utf8')); settings = settingsSchema.parse(saved); encryptedKey = typeof saved.encryptedKey === 'string' ? saved.encryptedKey : undefined } catch { settings = settingsSchema.parse({}) }
}
export function getApiKey(): string | undefined {
  load(); if (memoryKey !== undefined) return memoryKey || undefined
  if (encryptedKey && safeStorage.isEncryptionAvailable()) { try { return safeStorage.decryptString(Buffer.from(encryptedKey, 'base64')) } catch { /* moved to another OS/user: re-enter key */ } }
  return undefined // env keys are not copied: Claude Code reads its own environment unchanged
}
export function getSettings(): ClaudeSettings { load(); return { ...settings!, hasApiKey: Boolean(getApiKey()) } }
export function updateSettings(raw: unknown): ClaudeSettings {
  const patch = updateSettingsSchema.parse(raw); load()
  if (patch.apiKey !== undefined) {
    memoryKey = patch.apiKey.trim() || undefined
    encryptedKey = memoryKey && safeStorage.isEncryptionAvailable() ? safeStorage.encryptString(memoryKey).toString('base64') : undefined
  }
  const { apiKey: _secret, ...plain } = patch
  settings = { ...settings!, ...plain }
  mkdirSync(app.getPath('userData'), { recursive: true })
  const temp = file() + '.tmp'
  writeFileSync(temp, JSON.stringify({ ...settings, encryptedKey }), { mode: 0o600 })
  renameSync(temp, file())
  return getSettings()
}
