/** SpreadsheetML ST_Xstring encoding. Decode exactly once (escaped underscores are literals). */
export function decodeXString(s: string): string {
  return s.replace(/_x([0-9a-f]{4})_/gi, (_, hex: string) => String.fromCharCode(parseInt(hex, 16)))
}
export function encodeXString(s: string): string {
  s = s.replace(/_(?=x[0-9a-f]{4}_)/gi, '_x005F_')
  return s.replace(/[\u0000-\u0008\u000B-\u000D\u000E-\u001F\uFFFE\uFFFF\uD800-\uDFFF]/g, (ch, i: number, all: string) => {
    const n = ch.charCodeAt(0)
    if (n >= 0xd800 && n <= 0xdbff && all.charCodeAt(i + 1) >= 0xdc00 && all.charCodeAt(i + 1) <= 0xdfff) return ch
    if (n >= 0xdc00 && n <= 0xdfff && all.charCodeAt(i - 1) >= 0xd800 && all.charCodeAt(i - 1) <= 0xdbff) return ch
    return `_x${n.toString(16).toUpperCase().padStart(4, '0')}_`
  })
}
/** Chunk on code-point boundaries before TextEncoder sees either half of a surrogate pair. */
export function splitString(s: string, size = 30000): string[] {
  if (size < 2) throw new Error('String chunk size must be at least 2')
  const chunks: string[] = []
  for (let from = 0; from < s.length;) {
    let to = Math.min(s.length, from + size)
    if (to < s.length && s.charCodeAt(to - 1) >= 0xd800 && s.charCodeAt(to - 1) <= 0xdbff && s.charCodeAt(to) >= 0xdc00 && s.charCodeAt(to) <= 0xdfff) to--
    chunks.push(s.slice(from, to)); from = to
  }
  return chunks
}
