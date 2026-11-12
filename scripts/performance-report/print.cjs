// Renders .tmp/report/report.html (from build.mjs) to docs/Cellar-Performance-Report.pdf.
// Run with: node scripts/performance-report/build.mjs && npx electron scripts/performance-report/print.cjs
const { app, BrowserWindow } = require('electron')
const { writeFileSync } = require('node:fs')
const { resolve } = require('node:path')

const root = resolve(__dirname, '../..')
app.whenReady().then(async () => {
  const win = new BrowserWindow({ show: false, width: 816, height: 1056, webPreferences: { offscreen: true } })
  await win.loadFile(resolve(root, '.tmp/report/report.html'))
  const pdf = await win.webContents.printToPDF({ printBackground: true, preferCSSPageSize: true, displayHeaderFooter: true, headerTemplate: '<span></span>', footerTemplate: '<div style="width:100%;font-size:8px;color:#9aa5b1;text-align:center;font-family:Segoe UI">Cellar performance report · page <span class="pageNumber"></span> of <span class="totalPages"></span></div>' })
  writeFileSync(resolve(root, 'docs/Cellar-Performance-Report.pdf'), pdf)
  console.log('wrote docs/Cellar-Performance-Report.pdf', pdf.length, 'bytes')
  app.quit()
})
