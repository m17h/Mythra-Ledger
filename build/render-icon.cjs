/* Renders the master logo build/icon.svg to PNGs with a transparent background:
 *   build/icon.png        1024px app icon (electron-builder converts it to the Windows .ico and macOS .icns)
 *   build/window-icon.png  256px window/taskbar icon used in development
 * Run: npm run icon
 * Uses a hidden Electron window with a throwaway profile; never touches the app's user data. */
const { app, BrowserWindow } = require('electron')
const { mkdtempSync, readFileSync, rmSync, writeFileSync } = require('node:fs')
const { tmpdir } = require('node:os')
const { join } = require('node:path')

const OUTPUTS = [['icon.png', 1024], ['window-icon.png', 256]]
const profile = mkdtempSync(join(tmpdir(), 'mythra-ledger-icon-'))
app.setPath('userData', profile)
const finish = code => { try { rmSync(profile, { recursive: true, force: true }) } catch { /* best effort */ } app.exit(code) }
setTimeout(() => { console.error('Timed out rendering the icon.'); finish(2) }, 30000)

app.whenReady().then(async () => {
  const win = new BrowserWindow({ show: false })
  await win.loadURL('about:blank')
  const svg = 'data:image/svg+xml;base64,' + readFileSync(join(__dirname, 'icon.svg')).toString('base64')
  for (const [file, size] of OUTPUTS) {
    const png = await win.webContents.executeJavaScript(`(async () => {
      const img = new Image(); img.src = ${JSON.stringify(svg)}; await img.decode()
      const canvas = document.createElement('canvas'); canvas.width = canvas.height = ${size}
      const g = canvas.getContext('2d'); g.imageSmoothingQuality = 'high'; g.drawImage(img, 0, 0, ${size}, ${size})
      return canvas.toDataURL('image/png')
    })()`)
    writeFileSync(join(__dirname, file), Buffer.from(png.split(',')[1], 'base64'))
    console.log(`Wrote build/${file} (${size}x${size}).`)
  }
  finish(0)
}).catch(e => { console.error(e); finish(1) })
