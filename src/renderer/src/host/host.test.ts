import { describe, expect, it } from 'vitest'
import { cellKey, parseRange } from '@core/model/address'
import { HostCore } from './hostCore'
import { DocClient, type ClientHooks, type Transport } from './client'
import { cmd, fillCmd } from './cmd'
import { ViewWorkbook, HostRoutingError } from './viewWorkbook'
import type { HostPush, HostReply, HostRequest, DocContext } from './protocol'
import { tileKey } from './protocol'
import type { ChangeSet } from '@core/model/workbook'
import { journalGenOf, journalTextOf } from './current'

/** HostCore and DocClient connected in-process, with structured cloning like a real worker. */
function connect() {
  const pushes: ((p: HostPush) => void)[] = []
  const core = new HostCore({
    post: (message, transfer) => {
      const data = structuredClone(message, { transfer })
      queueMicrotask(() => pushes.forEach((fn) => fn(data)))
    }
  })
  let chain = Promise.resolve()
  const transport: Transport = {
    request: (value: HostRequest, transfer?: Transferable[]) => {
      const req = structuredClone(value, { transfer: transfer ?? [] })
      // Requests are handled in arrival order, replies posted after the pushes they caused.
      const p = new Promise<HostReply>((resolve, reject) => {
        chain = chain.then(async () => {
          try {
            const r = await core.handle(req)
            const data = structuredClone(r.value, { transfer: r.transfer ?? [] })
            queueMicrotask(() => queueMicrotask(() => resolve(data)))
          } catch (e) {
            queueMicrotask(() => queueMicrotask(() => reject(e)))
          }
        })
      })
      return p
    },
    onPush: (fn) => pushes.push(fn),
    dispose: () => {}
  }
  const state = { ctx: null as DocContext | null, changes: [] as (ChangeSet | null)[], errors: [] as string[], resets: [] as ViewWorkbook[] }
  const hooks: ClientHooks = {
    reset: (view) => state.resets.push(view),
    changed: (cs) => state.changes.push(cs),
    status: () => {},
    error: (m) => state.errors.push(m),
    context: () => state.ctx ?? { sheetId: client.view.sheets[0].id, selection: { active: { row: 0, col: 0 }, ranges: [parseRange('A1')!] } }
  }
  const client = new DocClient(transport, hooks, 'sheet-test')
  return { core, client, state }
}

const flush = async (n = 20) => {
  for (let i = 0; i < n; i++) await new Promise((r) => setImmediate(r))
}

describe('DocumentHost', () => {
  it('boots a new document whose first sheet matches the placeholder', async () => {
    const { client, core } = connect()
    const savePoint = client.view.historyToken
    await client.ready
    await flush()
    // The fresh document stays clean once the host's real history state arrives.
    expect(client.view.historyToken).toBe(savePoint)
    expect(client.view.sheets.map((s) => s.id)).toEqual(['sheet-test'])
    expect(core.wb.sheets[0].id).toBe('sheet-test')
    expect(client.view.canUndo).toBe(false)
  })

  it('records commands on the replica, runs them on the host and installs the results', async () => {
    const { client, core } = connect()
    await client.ready
    const view = client.view
    const id = view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    await flush()
    cmd.setCellInput(view, id, 0, 0, '5')
    // Optimistic echo: visible before the host answered.
    expect(view.getSheet(id)!.getValue(0, 0)).toBe(5)
    expect(core.wb.sheets[0].getValue(0, 0)).toBe(null)
    await flush()
    expect(core.wb.sheets[0].getValue(0, 0)).toBe(5)
    view.transact('Typing', () => cmd.setCellInput(view, id, 0, 1, '=A1*2'))
    await flush()
    const b1 = view.getSheet(id)!.getCell(0, 1)
    expect(b1?.formula).toBe('A1*2')
    expect(b1?.value).toBe(10)
    expect(view.canUndo).toBe(true)
    expect(view.undoLabel).toBe('Typing')
    // Editing A1 recalculates B1 on the host and pushes the visible tile.
    cmd.setCellInput(view, id, 0, 0, '21')
    await flush()
    expect(view.getSheet(id)!.getValue(0, 1)).toBe(42)
    view.undo()
    await flush()
    expect(view.getSheet(id)!.getValue(0, 1)).toBe(10)
    view.redo()
    await flush()
    expect(view.getSheet(id)!.getValue(0, 1)).toBe(42)
  })

  it('runs structural edits and multi-command transactions as one undo step', async () => {
    const { client, core } = connect()
    await client.ready
    const view = client.view
    const id = view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    cmd.setRangeInputs(view, id, { row: 0, col: 0 }, [['1', '=A1+1'], ['2', '=A2+1']])
    await flush()
    view.transact('Insert rows', () => {
      cmd.insertRows(view, id, 0, 2)
      cmd.setCellInput(view, id, 0, 0, 'top')
    })
    await flush()
    const s = view.getSheet(id)!
    expect(s.getValue(0, 0)).toBe('top')
    expect(s.getValue(2, 0)).toBe(1)
    expect(s.getCell(2, 1)?.formula).toBe('A3+1')
    expect(s.getValue(3, 1)).toBe(3)
    expect(s.usedRange()).toEqual(parseRange('A1:B4')!)
    expect(core.wb.undoLabel).toBe('Insert rows')
    view.undo()
    await flush()
    expect(s.getValue(0, 0)).toBe(1)
    expect(s.getCell(0, 1)?.formula).toBe('A1+1')
  })

  it('mirrors styles with identical ids, line sizes and sheet props', async () => {
    const { client, core } = connect()
    await client.ready
    const view = client.view
    const id = view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    view.transact('Bold', () => cmd.formatRange(view, id, parseRange('A1:B2')!, { font: { bold: true } }))
    cmd.setColWidths(view, id, 2, 3, 120)
    view.withoutHistory(() => view.setSheetProp(id, 'zoom', 1.5), 'system')
    await flush()
    const s = view.getSheet(id)!
    const hs = core.wb.sheets[0]
    expect(s.styleIdAt(0, 0)).toBe(hs.styleIdAt(0, 0))
    expect(view.styles.get(s.styleIdAt(1, 1)).font?.bold).toBe(true)
    expect(s.colWidth(3)).toBe(120)
    expect(s.props.zoom).toBe(1.5)
    // View props changed without history.
    expect(view.undoLabel).toBe('Column width')
  })

  it('fills, sorts and queries on the host against the whole sheet', async () => {
    const { client, core, state } = connect()
    await client.ready
    const view = client.view
    const id = view.sheets[0].id
    // Data far below the viewport: the replica never holds it.
    const hs = core.wb.sheets[0]
    core.wb.transact('seed', () => {
      for (let r = 0; r < 3000; r++) core.wb.setCell(id, r, 0, { value: 3000 - r })
    })
    client.setViewport(id, 0, 40, 0, 10)
    await flush()
    expect(view.getSheet(id)!.cells.size).toBeLessThan(400)
    state.ctx = { sheetId: id, selection: { active: { row: 0, col: 0 }, ranges: [parseRange('A1')!] } }
    expect(await client.query('edge', { from: { row: 0, col: 0 }, dRow: 1, dCol: 0 })).toEqual({ row: 2999, col: 0 })
    const stats = await client.query<{ sum: number; count: number }>('stats', [parseRange('A1:A3000')!])
    expect(stats.count).toBe(3000)
    expect(stats.sum).toBe((3000 * 3001) / 2)
    await client.op('sortBy', false)
    await flush()
    expect(hs.getValue(0, 0)).toBe(1)
    expect(hs.getValue(2999, 0)).toBe(3000)
    expect(view.getSheet(id)!.getValue(0, 0)).toBe(1)
    cmd.setCellInput(view, id, 0, 1, 'x')
    fillCmd.fillDown(view, id, parseRange('B1:B3')!)
    await flush()
    expect(core.wb.undoLabel).toBe('Fill Down')
  })

  it('keeps read-only command calls local and routes unknown mutations loudly', async () => {
    const { client } = connect()
    await client.ready
    const view = client.view
    const id = view.sheets[0].id
    // A read: runs against the replica and returns its result.
    expect(cmd.editText(undefined)).toBe('')
    expect(cmd.snapshotRange(view, id, parseRange('A1:B2')!)).toBeTruthy()
    expect(() => view.loadWithoutRollback(() => 1)).toThrow(HostRoutingError)
  })

  it('evicts far tiles and refetches stale ones', async () => {
    const { client, core } = connect()
    await client.ready
    const view = client.view
    const id = view.sheets[0].id
    core.wb.transact('seed', () => {
      for (let r = 0; r < 20000; r += 50) core.wb.setCell(id, r, 0, { value: r })
    })
    for (let r = 0; r < 20000; r += 200) {
      client.setViewport(id, r, r + 40, 0, 10)
      await flush(2)
    }
    await flush()
    expect(client.tileCount).toBeLessThanOrEqual(192)
    client.setViewport(id, 0, 40, 0, 10)
    await flush()
    expect(view.getSheet(id)!.getValue(0, 0)).toBe(0)
    expect(client.tileCells(id, 0, 0)).toContain(cellKey(0, 0))
    void tileKey
  })

  it('takes save snapshots on the host and tracks the saved history token', async () => {
    const { client } = connect()
    await client.ready
    const view = client.view
    const id = view.sheets[0].id
    cmd.setCellInput(view, id, 0, 0, '9')
    await flush()
    const snap = await client.saveSnapshot()
    expect(snap.token).toBe(view.historyToken)
    const req = snap.request as { blocks: Record<string, unknown[]>; parts: unknown }
    expect(Object.keys(req.blocks).length + (req.parts ? 1 : 0)).toBeGreaterThan(0)
    await client.saveDone(snap.jobId, true, { epoch: snap.epoch })
    cmd.setCellInput(view, id, 0, 0, '10')
    await flush()
    expect(view.historyToken).not.toBe(snap.token)
    view.undo()
    await flush()
    expect(view.historyToken).toBe(snap.token)
  })

  it('stamps journal text with the generation a snapshot starts', async () => {
    const { client } = connect()
    await client.ready
    const view = client.view
    const id = view.sheets[0].id
    const seen: ChangeSet[] = []
    view.on((cs) => { seen.push(cs) })
    client.journal('enable')
    cmd.setCellInput(view, id, 0, 0, '1')
    await flush()
    const before = seen.at(-1)!
    expect(journalTextOf(before)).toBeTruthy()
    const snap = await client.saveSnapshot({ journalReset: true })
    await client.saveDone(snap.jobId, true, { epoch: snap.epoch })
    // Text encoded before the snapshot is older than it (already in it); text after starts its journal.
    expect(journalGenOf(before)).toBeLessThan(snap.journalGen)
    cmd.setCellInput(view, id, 0, 0, '2')
    await flush()
    expect(journalGenOf(seen.at(-1)!)).toBe(snap.journalGen)
  })

  it('saves from the host over a transferred io-host port with the given token', async () => {
    const { client } = connect()
    await client.ready
    const view = client.view
    cmd.setCellInput(view, view.sheets[0].id, 0, 0, '7')
    await flush()
    const { port1, port2 } = new MessageChannel()
    const got: { type: string; id: number; token: string; request: { blocks: Record<string, unknown[]> } }[] = []
    // A stand-in io-host: receipt first, then the result.
    port2.onmessage = (e: MessageEvent) => {
      const m = e.data as (typeof got)[number]
      got.push(m)
      port2.postMessage({ type: 'ack', id: m.id })
      port2.postMessage({ type: 'saved', id: m.id, path: 'C:/AutoRecover/x.xlsx', result: { bytes: 1, ms: 1, blocks: 1, reusedBlocks: 0 } })
    }
    expect(await client.attachIoPort(port1)).toBe(true)
    const r = await client.saveToIo('tok-1', { journalReset: true })
    expect(r.kind).toBe('saved')
    expect(got).toHaveLength(1)
    expect(got[0].type).toBe('save')
    expect(got[0].token).toBe('tok-1')
    expect(Object.keys(got[0].request.blocks).length).toBeGreaterThan(0)
    if (r.kind === 'saved') {
      expect(r.path).toBe('C:/AutoRecover/x.xlsx')
      expect(r.token).toBe(view.historyToken)
    }
    await client.attachIoPort(null)
    port2.close()
  })

  it('runs Claude tools on the host with selection results', async () => {
    const { client, core } = connect()
    await client.ready
    const id = client.view.sheets[0].id
    client.setViewport(id, 0, 40, 0, 10)
    const r = await client.tool('write_range', { range: 'A1:B1', values: [[1, 2]] }, false)
    expect(r.value).toBeTruthy()
    expect(core.wb.sheets[0].getValue(0, 1)).toBe(2)
    const sel = await client.tool('select_range', { range: 'C3' }, false)
    expect(sel.selection?.active).toEqual({ row: 2, col: 2 })
    await flush()
    expect(client.view.getSheet(id)!.getValue(0, 0)).toBe(1)
  })
})
