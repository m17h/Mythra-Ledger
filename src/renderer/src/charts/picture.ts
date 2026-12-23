/** Charts as pictures: Copy as Picture and Save as Picture, in the light colours they print with. */
import { chartSvg } from '@core/charts/svg'
import { shownChart } from './state'

/** SVG of a chart that is on screen. */
export function chartPicture(id: string): { svg: string; width: number; height: number } | null {
  const s = shownChart(id)
  return s ? { svg: chartSvg(s.scene), width: s.scene.width, height: s.scene.height } : null
}

/** The picture as PNG at twice its size, sharp in documents and on dense screens. */
export function chartPng(id: string, scale = 2): Promise<Blob> {
  const pic = chartPicture(id)
  if (!pic) return Promise.reject(new Error('The chart is not on screen.'))
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(new Blob([pic.svg], { type: 'image/svg+xml' })), img = new Image()
    const done = () => URL.revokeObjectURL(url)
    img.onerror = () => { done(); reject(new Error('The picture could not be made.')) }
    img.onload = () => {
      const canvas = document.createElement('canvas')
      canvas.width = Math.round(pic.width * scale); canvas.height = Math.round(pic.height * scale)
      canvas.getContext('2d')!.drawImage(img, 0, 0, canvas.width, canvas.height)
      done()
      canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('The picture could not be made.'))), 'image/png')
    }
    img.src = url
  })
}

export async function copyChartPicture(id: string): Promise<void> {
  if (!navigator.clipboard?.write || typeof ClipboardItem === 'undefined') throw new Error('Copying pictures is not available here.')
  await navigator.clipboard.write([new ClipboardItem({ 'image/png': chartPng(id) })])
}

export async function saveChartPicture(id: string, name: string): Promise<void> {
  const blob = await chartPng(id), url = URL.createObjectURL(blob), a = document.createElement('a')
  a.href = url
  a.download = `${name.replace(/[\\/:*?"<>|]/g, ' ').trim() || 'Chart'}.png`
  a.click()
  setTimeout(() => URL.revokeObjectURL(url), 10_000)
}
