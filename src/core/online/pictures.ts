/** Picture bytes: which formats a cell shows, told by the bytes themselves and not by what a server claims. */
import { imageSize, MAX_IMAGE_PIXELS } from '../io/imageInfo'

/** Largest picture taken into a cell, in bytes. */
export const MAX_PICTURE = 20 * 2 ** 20

const starts = (b: Uint8Array, at: number, ...bytes: number[]): boolean => bytes.every((x, i) => b[at + i] === x)
/** File extension of a picture, or null for anything else (SVG and HTML included: they can hold scripts). */
export function pictureType(b: Uint8Array): 'png' | 'jpeg' | 'gif' | 'bmp' | 'webp' | 'ico' | null {
  if (starts(b, 0, 0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a)) return 'png'
  if (starts(b, 0, 0xff, 0xd8, 0xff)) return 'jpeg'
  if (starts(b, 0, 0x47, 0x49, 0x46, 0x38)) return 'gif'
  if (starts(b, 0, 0x52, 0x49, 0x46, 0x46) && starts(b, 8, 0x57, 0x45, 0x42, 0x50)) return 'webp'
  if (starts(b, 0, 0x42, 0x4d) && b.length > 26) return 'bmp'
  if (starts(b, 0, 0, 0, 1, 0) && b[4] + b[5] > 0) return 'ico'
  return null
}
const MIME = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', ico: 'image/x-icon' }

/** The picture as a data URL, or null when it is none a cell can show. */
export function pictureUrl(b: Uint8Array): string | null {
  const type = pictureType(b)
  if (!type || b.length > MAX_PICTURE) return null
  const size = type === 'ico' ? null : imageSize(b, MIME[type])
  if (type !== 'ico' && (!size || !size.width || !size.height || size.width * size.height > MAX_IMAGE_PIXELS)) return null
  let s = ''
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000))
  return `data:${MIME[type]};base64,${btoa(s)}`
}

/** Bytes and file extension of a data URL made here. */
export function pictureBytes(url: string): { ext: string; data: Uint8Array } | null {
  const m = /^data:([^;,]+);base64,(.*)$/s.exec(url), ext = m && Object.entries(MIME).find(([, mime]) => mime === m[1])?.[0]
  if (!m || !ext) return null
  const text = atob(m[2]), data = new Uint8Array(text.length)
  for (let i = 0; i < text.length; i++) data[i] = text.charCodeAt(i)
  return { ext, data }
}

/** Address of a picture that came with a file and not from the web (Place in Cell). */
export function localAddress(url: string): string {
  let a = 2166136261, b = 5381
  for (let i = 0; i < url.length; i++) { const c = url.charCodeAt(i); a = Math.imul(a ^ c, 16777619); b = (Math.imul(b, 33) + c) | 0 }
  return `cell:${(a >>> 0).toString(36)}${(b >>> 0).toString(36)}`
}
export const isLocal = (src: string): boolean => src.startsWith('cell:')
