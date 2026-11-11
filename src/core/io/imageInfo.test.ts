import { describe, expect, it } from 'vitest'
import { imageSize, imageSizeProblem, targetImageSize, MAX_IMAGE_PIXELS, TARGET_IMAGE_SIDE } from './imageInfo'

const png = (w: number, h: number) => {
  const b = new Uint8Array(33)
  b.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52])
  new DataView(b.buffer).setUint32(16, w)
  new DataView(b.buffer).setUint32(20, h)
  return b
}
const jpeg = (w: number, h: number) =>
  new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0, 16, ...new Array(14).fill(0), 0xff, 0xdb, 0, 4, 0, 0, 0xff, 0xc0, 0, 17, 8, h >> 8, h & 255, w >> 8, w & 255, 3, 0, 0, 0, 0, 0, 0, 0, 0, 0])
const gif = (w: number, h: number) => new Uint8Array([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, w & 255, w >> 8, h & 255, h >> 8, 0, 0])
const bmp = (w: number, h: number) => {
  const b = new Uint8Array(30)
  b.set([0x42, 0x4d])
  const v = new DataView(b.buffer)
  v.setUint32(14, 40, true)
  v.setInt32(18, w, true)
  v.setInt32(22, -h, true)
  return b
}
const webpX = (w: number, h: number) => {
  const b = new Uint8Array(30)
  b.set([0x52, 0x49, 0x46, 0x46, 0, 0, 0, 0, 0x57, 0x45, 0x42, 0x50, 0x56, 0x50, 0x38, 0x58])
  const W = w - 1, H = h - 1
  b.set([W & 255, (W >> 8) & 255, W >> 16, H & 255, (H >> 8) & 255, H >> 16], 24)
  return b
}

describe('picture header sizes', () => {
  it('reads dimensions without decoding', () => {
    expect(imageSize(png(12000, 12000), 'image/png')).toEqual({ width: 12000, height: 12000 })
    expect(imageSize(jpeg(640, 480), 'image/jpeg')).toEqual({ width: 640, height: 480 })
    expect(imageSize(gif(300, 200), 'image/gif')).toEqual({ width: 300, height: 200 })
    expect(imageSize(bmp(50, 70), 'image/bmp')).toEqual({ width: 50, height: 70 })
    expect(imageSize(webpX(5000, 3000), 'image/webp')).toEqual({ width: 5000, height: 3000 })
    expect(imageSize(new TextEncoder().encode('<svg xmlns="x" viewBox="0 0 800 600">'), 'image/svg+xml')).toEqual({ width: 800, height: 600 })
  })
  it('refuses decompression bombs, downsamples big pictures, keeps small ones', () => {
    // 12000x12000 is ~0.5 MB as PNG but 576 MB decoded
    expect(imageSizeProblem(imageSize(png(12000, 12000), 'image/png'))).toMatch(/too large/)
    expect(imageSizeProblem({ width: 8000, height: 8000 })).toBeNull()
    expect(imageSizeProblem(null)).toMatch(/damaged/)
    expect(8000 * 8000).toBeLessThanOrEqual(MAX_IMAGE_PIXELS)
    const t = targetImageSize({ width: 8000, height: 6000 })
    expect(Math.max(t.width, t.height)).toBeLessThanOrEqual(TARGET_IMAGE_SIDE)
    expect(t.width * t.height).toBeLessThanOrEqual(16_000_000)
    expect(t.width / t.height).toBeCloseTo(8000 / 6000, 2)
    expect(targetImageSize({ width: 640, height: 480 })).toEqual({ width: 640, height: 480 })
  })
})
