import { expect, it } from 'vitest'
import { Workbook } from '../../core/model/workbook'
import { exportXlsx, exportXlsxParts } from '../../core/io/xlsx'
import { importXlsxFast } from '../../core/io/fastImport'
import { beginHostSave } from '../../core/io/save/prepare'
import { SaveMirror } from '../../core/io/save/mirror'
import { buildHostZip, HostState } from './ioHost/hostCore'
import { noticeForParts, noticeForBytes } from './longStrings'

it('warns with cell coordinates but never truncates oversized text, including cached resaves', async () => {
  const wb = new Workbook(), sheet = wb.sheets[0], value = '😀'.repeat(20000)
  wb.setCell(sheet.id, 2, 3, { value })
  const mirror = new SaveMirror(wb), state = new HostState()
  for (let i = 0; i < 2; i++) {
    const job = beginHostSave(wb, mirror)
    const zip = await buildHostZip({ ...await job.request(), path: 'unused' }, state)
    job.commit()
    expect(zip.notice).toContain("'Sheet1'!D3")
    expect(zip.notice).toContain('40,000 characters')
    const back = await importXlsxFast(new Uint8Array(Buffer.concat(zip.chunks)))
    expect(back.sheets[0].getValue(2, 3)).toBe(value)
    if (i) expect(zip.reused).toBe(1)
  }
  expect(await noticeForParts(await exportXlsxParts(wb))).toContain("'Sheet1'!D3")
  expect(await noticeForBytes(await exportXlsx(wb))).toContain("'Sheet1'!D3")
})
