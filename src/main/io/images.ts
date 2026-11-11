/**
 * Insert › Pictures: native open dialog returning validated image bytes to the renderer.
 * The renderer never sees a path it could re-use; only the chosen file's bytes come back.
 */
import { dialog, ipcMain } from 'electron'
import { basename, extname } from 'node:path'
import { readFile, stat } from 'node:fs/promises'
import { ipcOwner as owner } from '../security'
import { imageSize, imageSizeProblem } from '../../core/io/imageInfo'

/** Pictures larger than this are refused (they would bloat the workbook and the undo history). */
export const MAX_IMAGE_BYTES = 20 * 1024 * 1024

const MIME: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.bmp': 'image/bmp',
  '.svg': 'image/svg+xml'
}

/** Check the file's signature matches its claimed type (not just the extension). */
export function sniffImage(bytes: Uint8Array, mime: string): boolean {
  const at = (i: number, ...b: number[]) => b.every((v, k) => bytes[i + k] === v)
  switch (mime) {
    case 'image/png': return at(0, 0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a)
    case 'image/jpeg': return at(0, 0xff, 0xd8, 0xff)
    case 'image/gif': return at(0, 0x47, 0x49, 0x46, 0x38)
    case 'image/webp': return at(0, 0x52, 0x49, 0x46, 0x46) && at(8, 0x57, 0x45, 0x42, 0x50)
    case 'image/bmp': return at(0, 0x42, 0x4d)
    case 'image/svg+xml': {
      const head = new TextDecoder().decode(bytes.subarray(0, 2048)).replace(/^﻿/, '').trimStart()
      return /^(<\?xml[^>]*>\s*)?(<!--[\s\S]*?-->\s*)*(<!DOCTYPE svg[^>]*>\s*)?<svg[\s>]/i.test(head)
    }
    default: return false
  }
}

export function registerImageIpc(): void {
  ipcMain.handle('files:pick-image', async (event) => {
    const win = owner(event)
    const result = await dialog.showOpenDialog(win, {
      title: 'Insert Picture',
      properties: ['openFile'],
      filters: [
        { name: 'Pictures', extensions: ['png', 'jpg', 'jpeg', 'gif', 'webp', 'bmp', 'svg'] },
        { name: 'All Files', extensions: ['*'] }
      ]
    })
    const path = result.canceled ? null : result.filePaths[0]
    if (!path) return null
    const mime = MIME[extname(path).toLowerCase()]
    if (!mime) throw new Error('This file type is not supported. Choose a PNG, JPEG, GIF, WebP, BMP or SVG picture.')
    const info = await stat(path)
    if (!info.isFile()) throw new Error('Choose a picture file.')
    if (info.size > MAX_IMAGE_BYTES) throw new Error(`The picture is too large (${(info.size / 1048576).toFixed(1)} MB). The limit is ${MAX_IMAGE_BYTES / 1048576} MB.`)
    const data = new Uint8Array(await readFile(path))
    if (!sniffImage(data, mime)) throw new Error('The file is not a valid picture or is damaged.')
    // Bound the DECODED size too: a tiny file can be a gigapixel bitmap.
    const problem = imageSizeProblem(imageSize(data, mime))
    if (problem) throw new Error(problem)
    return { name: basename(path), mime, data }
  })
}
