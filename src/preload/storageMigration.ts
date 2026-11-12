/** Quota/storage failures leave only the failed keys pending. */
export function copyLegacyStorage(raw: unknown, storage: { getItem(key: string): string | null; setItem(key: string, value: string): void }): { id: string; keys: string[] } | null {
  if (!raw || typeof raw !== 'object') return null
  const handoff = raw as { id?: unknown; values?: unknown }
  if (typeof handoff.id !== 'string' || !handoff.values || typeof handoff.values !== 'object') return null
  const keys: string[] = []
  for (const [key, value] of Object.entries(handoff.values)) {
    if (!key.startsWith('cellar.') || typeof value !== 'string') continue
    try {
      if (storage.getItem(key) === null) storage.setItem(key, value)
      keys.push(key) // an existing destination is intentionally authoritative
    } catch { /* leave pending; continue with the other keys */ }
  }
  return { id: handoff.id, keys }
}
