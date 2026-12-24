/** Opening, warning and saving files with content the app only preserves, through the real commands. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
const hooks = vi.hoisted(() => ({ cleanup: undefined as (() => void) | undefined }))
vi.mock('react', async (original) => ({ ...(await original<object>()), useRef: (value: unknown) => ({ current: value }), useEffect: (effect: () => (() => void) | void) => { hooks.cleanup = effect() || undefined } }))
import { THEME1_XML } from '@core/io/save/theme1'
import { exportXlsx } from '@core/io/xlsx'
import { Workbook } from '@core/model/workbook'
import { everythingFile, Package, VBA_BYTES, zipFiles, type FixtureOptions } from '@core/io/preserve/fixture'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { cmd, objectsCmd } from '../host/cmd'
import { hostFor } from '../host/current'
import { useFileCommands } from './useFileCommands'

let api: any, command: (c: string) => void, openPath: (p: string) => void
const files = new Map<string, Uint8Array>()
const concat = (d: Uint8Array | Uint8Array[]) => (Array.isArray(d) ? new Uint8Array(Buffer.concat(d)) : d)
const until = async (test: () => unknown, what: string) => {
  for (let i = 0; i < 600; i++) { if (test()) return; await new Promise((r) => setTimeout(r, 10)) }
  throw new Error(`Timed out: ${what}`)
}
const settle = async () => { for (let i = 0; i < 25; i++) await new Promise((r) => setTimeout(r, 10)) }
const dialog = () => { const d = useUi.getState().dialog; return d?.type === 'message' ? d : null }
const answer = async (button: string) => {
  await until(dialog, `dialog for ${button}`)
  const d = dialog()!
  expect(d.buttons).toContain(button)
  useUi.getState().closeDialog()
  d.onResult!(button)
  return d
}
let written = 0
const saves = () => written
const store = (path: string, bytes: Uint8Array) => { files.set(path, bytes); written++; return Promise.resolve(path) }

async function open(path: string, bytes: Uint8Array) {
  files.set(path, bytes)
  const before = useDoc.getState().workbook
  openPath(path)
  await until(() => useDoc.getState().workbook !== before && useDoc.getState().workbook.getSheet(useDoc.getState().activeSheetId) && !useUi.getState().status?.startsWith('Opening') && useDoc.getState().workbook.sheets.length > 0, 'open')
  await settle()
}
const fixture = (o: FixtureOptions = {}) => everythingFile(THEME1_XML, o)
const sheetId = (name: string) => useDoc.getState().workbook.getSheetByName(name)!.id
const change = async (work: () => unknown) => {
  const v = useDoc.getState().version
  await work()
  await until(() => useDoc.getState().version !== v, 'change')
}
const signed = (f: Record<string, string | Uint8Array>) => {
  f['_rels/.rels'] = (f['_rels/.rels'] as string).replace('</Relationships>', '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/></Relationships>')
  f['_xmlsignatures/origin.sigs'] = ''
}

const in3d = (f: Record<string, string | Uint8Array>) => {
  f['xl/charts/chart1.xml'] = (f['xl/charts/chart1.xml'] as string).replace('<c:plotArea>', '<c:view3D><c:rotX val="15"/><c:rotY val="20"/></c:view3D><c:plotArea>').replaceAll('c:barChart>', 'c:bar3DChart>')
}

beforeEach(() => {
  files.clear()
  written = 0
  useUi.getState().set({ dialog: null, notice: null, status: null })
  api = {
    files: {
      read: vi.fn(async (p: string) => files.get(p)!.slice()),
      save: vi.fn((bytes: Uint8Array, path: string) => store(path, bytes)),
      savePackage: vi.fn(async (parts: { name: string; data: Uint8Array | Uint8Array[] }[], path: string) => store(path, await zipFiles(Object.fromEntries(parts.map((p) => [p.name, concat(p.data)]))))),
      saveAsDialog: vi.fn(async () => null), openDialog: vi.fn(), exportCsv: vi.fn(async () => null), pathForFile: vi.fn()
    },
    app: {
      onCommand: (cb: never) => { command = cb; return vi.fn() }, onDirtyQuery: () => vi.fn(), onOpenFile: (cb: never) => { openPath = cb; return vi.fn() },
      setTitle: vi.fn(), respondDirtyQuery: vi.fn(), showError: vi.fn(async () => {}), confirmReplace: vi.fn(async () => true), close: vi.fn(), newWindow: vi.fn()
    }
  }
  vi.stubGlobal('window', Object.assign(new EventTarget(), { api }))
  useFileCommands()
})
afterEach(() => { hooks.cleanup?.(); vi.unstubAllGlobals() })

describe('files with preserved content', { timeout: 60_000 }, () => {
  it('opens and saves untouched and plain files without a word', async () => {
    const plain = new Workbook()
    await open('/x/Plain.xlsx', await exportXlsx(plain))
    await open('/x/Book.xlsx', await fixture())
    expect(useUi.getState().notice).toBeNull()
    await change(() => cmd.setCellInput(useDoc.getState().workbook, sheetId('Lists'), 5, 5, 'new'))
    command('file.save')
    await until(() => saves() === 1, 'save')
    await settle()
    expect(dialog()).toBeNull()
    expect(useDoc.getState().dirty).toBe(false)
    const p = await Package.open(files.get('/x/Book.xlsx')!)
    expect(p.problems()).toEqual([])
    expect(p.names(/pivotTables\/pivot|slicers\/slicer|vbaProject/)).toHaveLength(2)
  })

  it('asks before the first save that removes something, and not again', async () => {
    await open('/x/Book.xlsx', await fixture({ edit: in3d }))
    await change(() => cmd.unprotectWorkbook(useDoc.getState().workbook))
    await change(() => cmd.deleteSheet(useDoc.getState().workbook, sheetId('Report')))
    command('file.save')
    const d = await answer('Cancel')
    expect(d.message).toContain('Slicers and timelines whose PivotTable was deleted (they filter nothing any more) (on “Data”)')
    await settle()
    expect(saves()).toBe(0)
    expect(useDoc.getState().dirty).toBe(true)

    // A copy: the original is not written, the document continues as the copy.
    api.files.saveAsDialog.mockResolvedValueOnce('/x/Book - Copy.xlsx')
    command('file.save')
    await answer('Save a Copy…')
    await until(() => saves() === 1, 'copy')
    await settle()
    expect(api.files.saveAsDialog).toHaveBeenCalledWith('/x/Book - Copy.xlsx')
    expect(useDoc.getState().filePath).toBe('/x/Book - Copy.xlsx')

    await change(() => cmd.setCellInput(useDoc.getState().workbook, sheetId('Lists'), 5, 5, 'new'))
    command('file.save')
    await until(() => saves() === 2, 'second save')
    expect(dialog()).toBeNull()

    // An edited chart keeps its details, the 3-D view included: no question.
    await change(() => cmd.unprotectSheet(useDoc.getState().workbook, sheetId('Data')))
    const wb = useDoc.getState().workbook, chart = wb.getSheetByName('Data')!.props.charts[0]
    await change(() => objectsCmd.updateChart(wb, sheetId('Data'), chart.id, { title: 'Changed' }))
    command('file.save')
    await until(() => saves() === 3, 'third save')
    expect(dialog()).toBeNull()
    expect([...(await Package.open(files.get('/x/Book - Copy.xlsx')!)).text.values()].filter((x) => /Changed.*view3D.*bar3DChart/s.test(x))).toHaveLength(1)

    // Another kind of loss is news.
    await change(() => objectsCmd.updateChart(wb, sheetId('Data'), chart.id, { type: 'doughnut' }))
    command('file.save')
    const lost = (await answer('Save Anyway')).message
    expect(lost).toContain('3-D view')
    expect(lost).not.toContain('Slicers')
    await until(() => saves() === 4, 'fourth save')
  })

  it('shows a notice for a file that cannot be kept whole', async () => {
    await open('/x/Signed.xlsx', await fixture({ edit: signed }))
    expect(useUi.getState().notice?.details).toContain('digital signature')
    await open('/x/Book.xlsx', await fixture())
    expect(useUi.getState().notice).toBeNull()
  })

  it('keeps macros in .xlsm files and asks before removing them', async () => {
    await open('/x/Tool.xlsm', await fixture({ macros: true }))
    expect(useUi.getState().status).toContain('contains macros')
    expect(useUi.getState().notice).toBeNull()
    await change(() => cmd.setCellInput(useDoc.getState().workbook, sheetId('Lists'), 5, 5, 'new'))
    command('file.save')
    await until(() => saves() === 1, 'save')
    let p = await Package.open(files.get('/x/Tool.xlsm')!)
    expect(p.bytes.get('xl/vbaProject.bin')).toEqual(VBA_BYTES)
    expect(p.text.get('[Content_Types].xml')).toContain('sheet.macroEnabled.main+xml')

    api.files.saveAsDialog.mockResolvedValueOnce('/x/Tool.xlsx').mockResolvedValueOnce('/x/Tool2.xlsm')
    command('file.saveAs')
    await answer('Save as .xlsm…')
    await until(() => saves() === 2, 'save as xlsm')
    expect(api.files.saveAsDialog).toHaveBeenLastCalledWith('/x/Tool.xlsm')
    expect(files.has('/x/Tool.xlsx')).toBe(false)

    api.files.saveAsDialog.mockResolvedValueOnce('/x/Tool.xlsx')
    command('file.saveAs')
    await answer('Save Without Macros')
    await until(() => saves() === 3, 'save as xlsx')
    p = await Package.open(files.get('/x/Tool.xlsx')!)
    expect(p.names(/vba/)).toEqual([])
    expect(p.text.get('[Content_Types].xml')).toContain('spreadsheetml.sheet.main+xml')
  })

  it('saves a plain workbook as .xlsm with the right type', async () => {
    await open('/x/Plain.xlsx', await exportXlsx(new Workbook()))
    api.files.saveAsDialog.mockResolvedValueOnce('/x/Plain.xlsm')
    command('file.saveAs')
    await until(() => saves() === 1, 'save')
    expect((await Package.open(files.get('/x/Plain.xlsm')!)).text.get('[Content_Types].xml')).toContain('sheet.macroEnabled.main+xml')
  })

  it.each([['Invoice.xltx', false, 'xlsx'], ['Invoice.xltm', true, 'xlsm']])('opens %s as a new workbook', async (name, macros, ext) => {
    await open(`/x/${name}`, await fixture({ template: true, macros }))
    expect(useDoc.getState().filePath).toBeNull()
    expect(useDoc.getState().dirty).toBe(false)
    expect(api.app.setTitle.mock.lastCall[0]).toMatchObject({ path: null, title: 'Invoice1' })
    api.files.saveAsDialog.mockResolvedValueOnce(`/x/Mine.${ext}`)
    command('file.save')
    await until(() => saves() === 1, 'save')
    expect(api.files.saveAsDialog).toHaveBeenCalledWith(`Invoice1.${ext}`)
    expect((await Package.open(files.get(`/x/Mine.${ext}`)!)).text.get('[Content_Types].xml')).toContain(macros ? 'sheet.macroEnabled.main+xml' : 'spreadsheetml.sheet.main+xml')
    expect(!!hostFor(useDoc.getState().workbook)).toBe(process.env.CELLAR_DOCHOST === '1')
  })
})
