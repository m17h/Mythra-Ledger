import { expect, it } from 'vitest'
import { Workbook } from '../../model/workbook'
import { Sheet } from '../../model/sheet'
import { exportLeanParts } from './leanPackage'

it('allocates pictures and charts in one drawing namespace beyond 100 drawings', async () => {
  const wb = new Workbook()
  const anchor = { from: { row: 0, col: 0 }, to: { row: 5, col: 5 } }
  wb.loadWithoutRollback(() => {
    wb.sheets[0].props.charts = [{ id: 'chart', type: 'line', title: 'Keep me', anchor, series: [{ values: 'Sheet1!A1:A2' }] }]
    for (let i = 1; i <= 102; i++) {
      const sheet = new Sheet(`sheet${i}`, `Pictures ${i}`)
      wb.insertSheet(sheet)
      sheet.props.images = [{ id: 'image', anchor, src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aN1sAAAAASUVORK5CYII=' }]
    }
  })
  const { parts } = await exportLeanParts(wb, () => ({ dynamic: [], ranges: {}, hasDynamic: false }))
  const text = new Map(parts.filter(p => p.data instanceof Uint8Array).map(p => [p.name, new TextDecoder().decode(p.data as Uint8Array)]))
  const targets = wb.sheets.map((_, i) => /Target="\.\.\/drawings\/([^\"]+)"/.exec(text.get(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`)!)![1])
  expect(new Set(targets).size).toBe(103)
  expect(text.get(`xl/drawings/${targets[0]}`)).toContain('graphicFrame')
  expect(text.get(`xl/drawings/_rels/${targets[0]}.rels`)).toContain('../charts/chart1.xml')
  for (const name of targets.slice(1)) expect(text.get(`xl/drawings/${name}`)).toContain('xdr:pic')
})
