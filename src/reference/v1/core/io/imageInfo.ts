/**
 * Picture dimensions read from file headers, without decoding (PNG, JPEG, GIF, WebP, BMP, SVG).
 * A small file can decode to a huge bitmap (a 12000×12000 PNG is ~0.5 MB on disk, 576 MB decoded),
 * so limits must be applied to width × height, not bytes. Pure TS — unit tested.
 */

export interface ImageSize {
  width: number
  height: number
}

/** Refused outright: decoding would need more than ~256 MB. */
export const MAX_IMAGE_PIXELS = 64_000_000
/** Pictures are downsampled to at most this many pixels / this long side when inserted. */
export const TARGET_IMAGE_PIXELS = 16_000_000
export const TARGET_IMAGE_SIDE = 4096

const u16be = (b: Uint8Array, i: number) => (b[i] << 8) | b[i + 1]
const u16le = (b: Uint8Array, i: number) => b[i] | (b[i + 1] << 8)
const u24le = (b: Uint8Array, i: number) => b[i] | (b[i + 1] << 8) | (b[i + 2] << 16)
const u32be = (b: Uint8Array, i: number) => ((b[i] << 24) >>> 0) + (b[i + 1] << 16) + (b[i + 2] << 8) + b[i + 3]
const i32le = (b: Uint8Array, i: number) => b[i] | (b[i + 1] << 8) | (b[i + 2] << 16) | (b[i + 3] << 24)

export function imageSize(bytes: Uint8Array, mime: string): ImageSize | null {
  const b = bytes
  switch (mime) {
    case 'image/png':
      // signature (8) + IHDR length (4) + "IHDR" (4) + width + height
      if (b.length < 24 || b[12] !== 0x49 || b[13] !== 0x48 || b[14] !== 0x44 || b[15] !== 0x52) return null
      return { width: u32be(b, 16), height: u32be(b, 20) }
    case 'image/gif':
      if (b.length < 10) return null
      return { width: u16le(b, 6), height: u16le(b, 8) }
    case 'image/bmp': {
      if (b.length < 26) return null
      const header = b[14] | (b[15] << 8)
      if (header === 12) return { width: u16le(b, 18), height: u16le(b, 20) }
      return { width: Math.abs(i32le(b, 18)), height: Math.abs(i32le(b, 22)) }
    }
    case 'image/webp': {
      if (b.length < 30) return null
      const chunk = String.fromCharCode(b[12], b[13], b[14], b[15])
      if (chunk === 'VP8X') return { width: u24le(b, 24) + 1, height: u24le(b, 27) + 1 }
      if (chunk === 'VP8L') {
        const bits = b[21] | (b[22] << 8) | (b[23] << 16) | (b[24] << 24)
        return { width: (bits & 0x3fff) + 1, height: ((bits >>> 14) & 0x3fff) + 1 }
      }
      if (chunk === 'VP8 ') return { width: u16le(b, 26) & 0x3fff, height: u16le(b, 28) & 0x3fff }
      return null
    }
    case 'image/jpeg': {
      let i = 2
      while (i + 9 < b.length) {
        if (b[i] !== 0xff) {
          i++
          continue
        }
        const marker = b[i + 1]
        if (marker === 0xff) {
          i++
          continue
        }
        if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
          i += 2
          continue
        }
        const len = u16be(b, i + 2)
        // SOF0..SOF15 except DHT (C4), JPG (C8), DAC (CC)
        if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) return { width: u16be(b, i + 7), height: u16be(b, i + 5) }
        if (len < 2) return null
        i += 2 + len
      }
      return null
    }
    case 'image/svg+xml': {
      const head = new TextDecoder().decode(b.subarray(0, 4096))
      const tag = /<svg\b[^>]*>/i.exec(head)?.[0] ?? ''
      const num = (name: string) => {
        const m = new RegExp(`\\b${name}\\s*=\\s*["']\\s*([\\d.]+)\\s*(px)?\\s*["']`, 'i').exec(tag)
        return m ? Number(m[1]) : NaN
      }
      let width = num('width')
      let height = num('height')
      const vb = /\bviewBox\s*=\s*["']\s*[-\d.]+[\s,]+[-\d.]+[\s,]+([\d.]+)[\s,]+([\d.]+)/i.exec(tag)
      if (!(width > 0) && vb) width = Number(vb[1])
      if (!(height > 0) && vb) height = Number(vb[2])
      return { width: width > 0 ? Math.round(width) : 300, height: height > 0 ? Math.round(height) : 150 }
    }
    default:
      return null
  }
}

/** Error text when a picture must be refused, else null. */
export function imageSizeProblem(size: ImageSize | null): string | null {
  if (!size || !(size.width > 0) || !(size.height > 0)) return 'The picture is damaged or its size could not be read.'
  if (size.width * size.height > MAX_IMAGE_PIXELS || size.width > 30000 || size.height > 30000)
    return `The picture is too large (${size.width} × ${size.height} pixels). The limit is ${MAX_IMAGE_PIXELS / 1e6} megapixels.`
  return null
}

/** Size to store the picture at: within TARGET_IMAGE_SIDE and TARGET_IMAGE_PIXELS, never upscaled. */
export function targetImageSize(size: ImageSize): ImageSize {
  const k = Math.min(1, TARGET_IMAGE_SIDE / Math.max(size.width, size.height), Math.sqrt(TARGET_IMAGE_PIXELS / (size.width * size.height)))
  return { width: Math.max(1, Math.round(size.width * k)), height: Math.max(1, Math.round(size.height * k)) }
}
