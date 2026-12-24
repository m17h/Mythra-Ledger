/** Files mean the same in every region: what is written does not depend on it, and what is read calculates the same. */
import { afterEach, describe, expect, it, vi } from 'vitest'
import JSZip from 'jszip'
import * as cmd from '../commands'
import { createEngine } from '../engine'
import { exportXlsx, exportXlsxParts, importXlsx } from '../io/xlsx'
import { exportLeanPackage } from '../io/save/prepare'
import { featureWorkbook } from '../io/save/featureCorpus'
import { firstDifference, workbookSnapshot } from '../io/fast/snapshot'
import { parseRange } from '../model/address'
import { Workbook } from '../model/workbook'
import { storedList, storedValue } from '../commands/boxText'
import { regionOf, setUserRegion, US } from './region'

const DE = regionOf('de-DE')
afterEach(() => { setUserRegion(US); vi.useRealTimers() })

const text = (parts: Awaited<ReturnType<typeof exportXlsxParts>>) => {
  const read = (d: unknown): string => (typeof d === 'string' ? d : d instanceof Uint8Array ? new TextDecoder().decode(d) : Array.isArray(d) ? d.map(read).join('') : JSON.stringify(d))
  return Object.fromEntries(parts.map((p) => [p.name, read(p.data).replace(/<dcterms:[^>]*>[^<]*<\/dcterms:[^>]*>/g, '')]))
}

describe('files and regions', () => {
  it.each([[1, true], [2, true], [3, false]])('both writers write the same package in Germany as in the US (corpus %i)', async (seed, all) => {
    vi.useFakeTimers({ toFake: ['Date'], now: Date.UTC(2024, 5, 1) }) // files hold when they were written
    const wb = featureWorkbook(seed, { charts: all, pivots: all })
    for (const write of [exportXlsxParts, exportLeanPackage] as ((w: Workbook) => ReturnType<typeof exportXlsxParts>)[]) {
      setUserRegion(US)
      const us = text(await write(wb))
      setUserRegion(DE)
      const de = text(await write(wb))
      expect(Object.keys(us).length).toBeGreaterThan(5)
      for (const [path, xml] of Object.entries(us)) expect(de[path] === xml, path).toBe(true)
    }
  })

  it('a workbook reads the same in both', async () => {
    const bytes = await exportXlsx(featureWorkbook(5))
    const us = workbookSnapshot(await importXlsx(bytes))
    setUserRegion(DE)
    expect(firstDifference(us, workbookSnapshot(await importXlsx(bytes)))).toBeNull()
  })

  it('what is typed in Germany is stored in the invariant form', async () => {
    setUserRegion(DE)
    const wb = new Workbook(), id = wb.sheets[0].id
    createEngine(wb)
    cmd.setRangeInputs(wb, id, { row: 0, col: 0 }, [['1,5', '03.04.2024', '=ROUND(A1*1.25,1)', '9,99 €']])
    const range = [parseRange('A1:A9')!], list = storedList('Ja;Nein;1,5')
    cmd.setSheetProps(wb, id, {
      dataValidations: [
        { id: 'a', ranges: range, type: 'decimal', operator: 'between', formulas: [storedValue('0,5'), storedValue('=MAX(B1;2,5)')] },
        { id: 'b', ranges: [parseRange('B1:B9')!], type: 'date', operator: 'greaterThan', formulas: [storedValue('01.02.2024')] },
        { id: 'c', ranges: [parseRange('C1:C9')!], type: 'list', formulas: ['list' in list ? list.list : ''] }
      ],
      conditionalFormats: [{ id: 'd', ranges: range, priority: 1, rules: [{ type: 'cellIs', operator: 'greaterThan', values: [storedValue('1,25')], style: { font: { bold: true } } }] }]
    })
    const zip = await JSZip.loadAsync(await exportXlsx(wb)), xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    for (const part of ['<v>1.5</v>', '<v>45385</v>', 'ROUND(A1*1.25,1)</f><v>1.9</v>', '<formula1>0.5</formula1><formula2>MAX(B1,2.5)</formula2>', '<formula1>45323</formula1>', '"Ja,Nein,1.5"', '<formula>1.25</formula>']) expect(xml.replace(/&quot;/g, '"').replace(/<f>=/g, '<f>')).toContain(part)
    const styles = await zip.file('xl/styles.xml')!.async('string')
    expect(styles).toContain('€')
    expect(styles).not.toContain('0,00 &quot;€')
  })
})
