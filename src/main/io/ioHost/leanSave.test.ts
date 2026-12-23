/**
 * D5: the hand-written package (no ExcelJS) must mean exactly what the classic exporter's does —
 * both files are imported (classic importer, which the setup also cross-checks against the fast
 * importer) and compared in full.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { Workbook } from '../../../core/model/workbook'
import { createEngine } from '../../../core/engine'
import * as cmd from '../../../core/commands'
import { exportXlsx, importXlsx } from '../../../core/io/xlsx'
import { SaveMirror } from '../../../core/io/save/mirror'
import { beginHostSave } from '../../../core/io/save/prepare'
import { leanUnsupported } from '../../../core/io/save/leanPackage'
import { firstDifference, workbookSnapshot } from '../../../core/io/fast/snapshot'
import { parseXml } from '../../../core/io/xmlTree'
import { HostState, runHostSave } from './hostCore'
import { featureWorkbook } from '../../../core/io/save/featureCorpus'

let dir = ''
beforeEach(async () => { dir = await mkdtemp(join(tmpdir(), 'cellar-lean-')) })
afterEach(async () => { await rm(dir, { recursive: true, force: true }) })

function rng(seed: number) { let s = seed >>> 0; return () => ((s = (s * 1664525 + 1013904223) >>> 0) / 2 ** 32) }

function leanBook(seed: number): Workbook {
  const rand = rng(seed)
  const pick = <T>(xs: T[]) => xs[Math.floor(rand() * xs.length)]
  const wb = new Workbook()
  createEngine(wb)
  cmd.addSheet(wb, 'Data & More')
  cmd.addSheet(wb, 'Hidden')
  const styles = [
    {}, { font: { bold: true, italic: true, underline: 'double' as const, color: '#C00000', size: 13, name: 'Arial', strike: true, vertAlign: 'superscript' as const } },
    { fill: { color: '#FFFF00', pattern: 'solid' } }, { fill: { color: '#00FF00', pattern: 'lightGray', patternColor: '#0000FF' } },
    { border: { top: { style: 'thin' as const, color: '#000000' }, bottom: { style: 'double' as const }, left: { style: 'dashed' as const }, diagonal: { style: 'thin' as const } } },
    { numberFormat: '0.00%' }, { numberFormat: 'yyyy-mm-dd hh:mm' }, { numberFormat: '#,##0.00 "kr"' }, { numberFormat: 'm/d/yyyy' }, { numberFormat: '@' },
    { alignment: { horizontal: 'center' as const, vertical: 'middle' as const, wrapText: true, indent: 2, textRotation: 45 } },
    { alignment: { textRotation: -30, shrinkToFit: true, horizontal: 'right' as const } }, { alignment: { textRotation: 255 } },
    { protection: { locked: false, hidden: true } }
  ]
  wb.transact('fill', () => {
    for (const s of wb.sheets) {
      for (let i = 0; i < 300; i++) {
        const r = Math.floor(rand() * 120), c = Math.floor(rand() * 12)
        const kind = rand()
        const styleId = rand() < 0.4 ? wb.styles.intern(pick(styles)) : undefined
        if (kind < 0.4) wb.setCell(s.id, r, c, { value: Math.round(rand() * 1e6) / 100, styleId })
        else if (kind < 0.6) wb.setCell(s.id, r, c, { value: pick(['text', ' padded ', 'a & b < "c"', 'line\nbreak', 'ünïcødé 😀']), styleId })
        else if (kind < 0.7) wb.setCell(s.id, r, c, { value: rand() < 0.5, styleId })
        else if (kind < 0.75) wb.setCell(s.id, r, c, { value: { type: 'error', code: '#N/A' }, styleId })
        else if (kind < 0.9) wb.setCell(s.id, r, c, { value: null, formula: pick(['A1*2', 'SUM(A1:B5)', 'XLOOKUP(1,A:A,B:B)', '"x"&B2', 'IFERROR(1/0,"")']), styleId })
        else wb.setCell(s.id, r, c, { value: null, styleId: wb.styles.intern(pick(styles.slice(1))) })
      }
      wb.setColWidth(s.id, 1, 120); wb.setColHidden(s.id, 3, true); wb.setColStyle(s.id, 5, wb.styles.intern(styles[2]))
      wb.setRowHeight(s.id, 2, 40); wb.setRowHidden(s.id, 7, true); wb.setRowStyle(s.id, 9, wb.styles.intern(styles[1]))
    }
    const [a, b, h] = wb.sheets
    wb.setSheetProp(a.id, 'merges', [{ start: { row: 130, col: 0 }, end: { row: 131, col: 2 } }])
    wb.setSheetProp(a.id, 'freeze', { rows: 1, cols: 2 })
    wb.setSheetProp(b.id, 'zoom', 1.25)
    wb.setSheetProp(b.id, 'showGridlines', false)
    wb.setSheetProp(b.id, 'rightToLeft', true)
    wb.setSheetProp(b.id, 'tabColor', '#FF8800')
    wb.setSheetProp(h.id, 'hidden', true)
    wb.setNames([{ name: 'Prices', formula: "'Data & More'!$A$1:$B$9" }, { name: 'Rate', formula: '0.07', scopeSheetId: a.id, comment: 'tax' }])
    wb.setWorkbookProps({ ...wb.props, title: 'Lean book', defaultFont: { name: 'Aptos', size: 12 }, calcMode: 'manual' })
  })
  wb.engine!.recalculate(true)
  return wb
}

async function leanFile(wb: Workbook): Promise<Uint8Array> {
  const path = join(dir, `lean-${Math.random().toString(36).slice(2)}.xlsx`)
  const job = beginHostSave(wb, new SaveMirror(wb), { yieldFn: async () => {} })
  await runHostSave({ ...(await job.request()), path }, new HostState())
  job.commit()
  return new Uint8Array(await readFile(path))
}

describe('lean package writer: every feature (corpus)', { timeout: 60_000 }, () => {
  for (const seed of [1, 2, 3, 4, 5, 6]) {
    it(`imports exactly like the classic exporter's file (feature corpus, seed ${seed})`, async () => {
      const wb = featureWorkbook(seed)
      const lean = await importXlsx(await leanFile(wb))
      const classic = await importXlsx(await exportXlsx(wb))
      expect(firstDifference(withoutTotalsRows(workbookSnapshot(lean), wb), withoutTotalsRows(workbookSnapshot(classic), wb), 'workbook')).toBeNull()
    })
  }
})

/**
 * Classic-exporter bug, not reproduced by the lean writer: for a table with a totals row, ExcelJS
 * writes its own "Total" label and SUBTOTAL formulas into that row, overwriting the user's cells.
 */
function withoutTotalsRows(snap: any, wb: Workbook): any {
  wb.sheets.forEach((s, i) => {
    for (const t of s.props.tables) if (t.totalsRow) for (let c = t.range.start.col; c <= t.range.end.col; c++) delete snap.sheets[i].cells[`${t.range.end.row},${c}`]
  })
  return snap
}

describe('lean package writer (no ExcelJS on the save path)', () => {
  for (const seed of [1, 2, 3, 4, 5]) {
    it(`imports exactly like the classic exporter's file (seed ${seed})`, async () => {
      const wb = leanBook(seed)
      expect(leanUnsupported(wb)).toBeNull()
      const lean = await importXlsx(await leanFile(wb))
      const classic = await importXlsx(await exportXlsx(wb))
      expect(firstDifference(workbookSnapshot(lean), workbookSnapshot(classic), 'workbook')).toBeNull()
    })
  }

  it('writes well-formed parts and never loads ExcelJS output', async () => {
    const zip = await JSZip.loadAsync(await leanFile(featureWorkbook(2)))
    const texts = new Map(await Promise.all(Object.keys(zip.files).map(async n => [n, await zip.file(n)!.async('string')] as const)))
    for (const [name, t] of texts) if (/\.(xml|rels|vml)$/.test(name)) expect(() => parseXml(t), name).not.toThrow()
    // Every feature part is present.
    for (const re of [/^xl\/comments\d+\.xml$/, /^xl\/drawings\/vmlDrawing\d+\.vml$/, /^xl\/drawings\/drawing\d+\.xml$/, /^xl\/charts\/chart\d+\.xml$/, /^xl\/tables\/table\d+\.xml$/, /^xl\/media\/image\d+\.png$/]) expect([...texts.keys()].some(n => re.test(n)), String(re)).toBe(true)
    // Every relationship target exists.
    for (const [name, t] of texts) if (name.endsWith('.rels')) for (const m of t.matchAll(/Target="([^"]+)"(?! TargetMode="External")/g)) {
      const base = name.replace(/_rels\/([^/]*)\.rels$/, '$1').split('/').slice(0, -1)
      const target = m[1].startsWith('/') ? m[1].slice(1) : [...base, ...m[1].split('/')].reduce<string[]>((acc, seg) => (seg === '..' ? acc.slice(0, -1) : [...acc, seg]), []).join('/')
      expect(texts.has(target), `${name} -> ${target}`).toBe(true)
    }
    expect(texts.get('docProps/app.xml')).toContain('<Application>Mythra Ledger</Application>')
    expect([...texts.keys()].some(n => n.includes('sharedStrings'))).toBe(false)
  })

  it('writes notes natively (no classic fallback any more)', async () => {
    const wb = leanBook(1)
    wb.setComment(wb.sheets[0].id, 0, 0, { text: 'note', author: 'Ada' })
    expect(leanUnsupported(wb)).toBeNull()
    const back = await importXlsx(await leanFile(wb))
    expect([...back.sheets[0].comments.values()][0]).toEqual({ text: 'note', author: 'Ada' })
  })

  it('keeps the explicit-default style (Normal inside a formatted column), including empty cells', async () => {
    const wb = new Workbook()
    const s = wb.sheets[0]
    cmd.setRangeInputs(wb, s.id, { row: 0, col: 0 }, [['1', 'a'], ['2', 'b'], ['3', 'c']])
    cmd.formatRange(wb, s.id, { start: { row: 0, col: 1 }, end: { row: 1048575, col: 1 } }, { font: { bold: true } })
    cmd.formatRange(wb, s.id, { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }, { font: { bold: undefined } })
    cmd.clearRange(wb, s.id, { start: { row: 6, col: 1 }, end: { row: 6, col: 1 } }, 'formats')
    const back = await importXlsx(await leanFile(wb))
    const bold = (r: number) => !!back.styles.get(back.sheets[0].styleIdAt(r, 1)).font?.bold
    expect([bold(0), bold(1), bold(6), bold(7)]).toEqual([true, false, false, true])
  })
})


/** The file as Excel (or any reader without Cellar's sidecar) sees it: the metadata sheet disabled. */
async function withoutSidecar(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes)
  for (const name of Object.keys(zip.files)) if (/^xl\/worksheets\/sheet\d+\.xml$/.test(name)) {
    const xml = await zip.file(name)!.async('string')
    if (xml.includes('Cellar metadata v1')) zip.file(name, xml.replace('Cellar metadata v1', 'not a sidecar'))
  }
  return zip.generateAsync({ type: 'uint8array' })
}
const strip = (v: any): any => (v === undefined ? undefined : JSON.parse(JSON.stringify(v, (k, x) => (k === 'id' ? undefined : x))))

describe('lean package writer: native OOXML without the sidecar', { timeout: 60_000 }, () => {
  for (const seed of [1, 2, 3]) {
    it(`reads natively like the classic file (seed ${seed})`, async () => {
      const wb = featureWorkbook(seed)
      const lean = await importXlsx(await withoutSidecar(await leanFile(wb)))
      const classic = await importXlsx(await withoutSidecar(await exportXlsx(wb)))
      const diffs: string[] = []
      lean.sheets.forEach((ls, i) => {
        const cs = classic.sheets[i]
        const model = wb.sheets[i]?.props
        if (!model) return // the disabled metadata sheet itself
        // Where the classic file is lossy natively, the lean file must match the model itself:
        // one validation per rule (classic splits multi-range rules), no "none" totals functions.
        if (!!ls.props.hidden !== !!model.hidden) diffs.push(`${ls.name}.hidden`)
        // (the importer reads an absent allowBlank as false)
        const norm = (key: string, v: any) => (key === 'dataValidations' ? v.map((x: any) => ({ ...x, allowBlank: !!x.allowBlank })) : v)
        for (const key of ['merges', 'dataValidations', 'autoFilter', 'tables', 'freeze'] as const) {
          const d = firstDifference(strip(norm(key, ls.props[key])), strip(norm(key, model[key])), `${ls.name}.${key} (vs model)`)
          if (d) diffs.push(d)
        }
        // ExcelJS cannot write alternative text: the lean file has the model's.
        cs.props.images = cs.props.images.map((im, k) => ({ ...im, alt: model.images[k]?.alt }))
        for (const key of ['conditionalFormats', 'protection', 'print', 'images', 'sparklines', 'charts'] as const) {
          const d = firstDifference(strip(ls.props[key]), strip(cs.props[key]), `${ls.name}.${key}`)
          if (d) diffs.push(d)
        }
        // Outline levels natively; the collapsed flag is exact through the sidecar only (both
        // importers derive it ExcelJS-style from outlineLevelRow/Col).
        for (const key of ['rowGroups', 'colGroups'] as const) {
          const levels = (g: typeof model.rowGroups) => g.map(x => [x.start, x.end, x.level])
          const d = firstDifference(levels(ls.props[key]), levels(cs.props[key]), `${ls.name}.${key}`)
          if (d) diffs.push(d)
        }
        const d = firstDifference([...ls.hyperlinks], [...cs.hyperlinks], `${ls.name}.hyperlinks`)
        if (d) diffs.push(d)
        const notes = firstDifference([...ls.comments].map(([k, c]) => [k, c.text]), [...cs.comments].map(([k, c]) => [k, c.text]), `${ls.name}.comments`)
        if (notes) diffs.push(notes)
      })
      expect(diffs).toEqual([])
    })
  }
})

describe('lean fallback save (no io-host)', () => {
  it('builds the same file in-thread', async () => {
    const { exportLeanPackage } = await import('../../../core/io/save/prepare')
    const { buildZip } = await import('../zipWriter')
    const wb = featureWorkbook(4)
    const zip = await buildZip(await exportLeanPackage(wb))
    const viaFallback = await importXlsx(Buffer.concat(zip.chunks.map(c => Buffer.from(c))))
    const viaHost = await importXlsx(await leanFile(wb))
    expect(firstDifference(workbookSnapshot(viaFallback), workbookSnapshot(viaHost), 'workbook')).toBeNull()
  }, 60_000)
})
