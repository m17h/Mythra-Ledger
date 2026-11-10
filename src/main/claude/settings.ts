import { app, safeStorage } from 'electron'
import { mkdirSync, readFileSync, writeFileSync, renameSync, unlinkSync } from 'node:fs'
import { join } from 'node:path'
import { z } from 'zod'
import { CLAUDE_EFFORTS, CLAUDE_MODELS, DEFAULT_CLAUDE_EFFORT, DEFAULT_CLAUDE_MODEL, type ClaudeEffort, type ClaudeModel, type ClaudeSettings } from '../../core/api/protocol'
const modelIds = CLAUDE_MODELS.map(m => m.id) as [ClaudeModel, ...ClaudeModel[]]
const effortIds = CLAUDE_EFFORTS.map(e => e.id) as [ClaudeEffort, ...ClaudeEffort[]]
// Unknown/legacy values (e.g. the old empty "Claude Code default") fall back to Sonnet / High.
export const settingsSchema = z.object({ model: z.enum(modelIds).catch(DEFAULT_CLAUDE_MODEL).default(DEFAULT_CLAUDE_MODEL), effort: z.enum(effortIds).catch(DEFAULT_CLAUDE_EFFORT).default(DEFAULT_CLAUDE_EFFORT), allowWeb: z.boolean().default(false), allowLocalTools: z.boolean().default(false), cliPath: z.string().max(4096).default('') })
export const updateSettingsSchema = z.object({ model: z.enum(modelIds), effort: z.enum(effortIds), allowWeb: z.boolean(), allowLocalTools: z.boolean(), cliPath: z.string().max(4096) }).partial().extend({ apiKey: z.string().max(1000).optional() })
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
  let nextMemoryKey = memoryKey, nextEncryptedKey = encryptedKey
  if (patch.apiKey !== undefined) {
    nextMemoryKey = patch.apiKey.trim() || undefined
    nextEncryptedKey = nextMemoryKey && safeStorage.isEncryptionAvailable() ? safeStorage.encryptString(nextMemoryKey).toString('base64') : undefined
  }
  const { apiKey: _secret, ...plain } = patch
  const next = { ...settings!, ...plain }
  mkdirSync(app.getPath('userData'), { recursive: true })
  const temp = file() + '.tmp'
  try {
    writeFileSync(temp, JSON.stringify({ ...next, encryptedKey: nextEncryptedKey }), { mode: 0o600 })
    renameSync(temp, file())
  } finally { try { unlinkSync(temp) } catch { /* already renamed, or unavailable */ } }
  // Commit memory only after persistence succeeds. Otherwise a failed Save
  // silently changes credentials/settings without restarting the active agent.
  settings = next; memoryKey = nextMemoryKey; encryptedKey = nextEncryptedKey
  return getSettings()
}
