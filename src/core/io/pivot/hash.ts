/** Same text, same PivotTable: tells whether another program saved the file since we did. */
export function pivotHash(table: string, cache: string): string {
  let a = 2166136261, b = 5381
  for (const s of [table, cache]) for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); a = Math.imul(a ^ c, 16777619); b = (Math.imul(b, 33) + c) | 0 }
  return `${table.length + cache.length}:${(a >>> 0).toString(36)}${(b >>> 0).toString(36)}`
}
