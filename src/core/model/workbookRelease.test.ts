/**
 * A dropped workbook (with its engine) must free everything, even when many are created and dropped
 * inside one synchronous job. Regression: CellMap kept a WeakRef to every column a column delete
 * detached; creating (or dereferencing) a WeakRef pins its target until the current MACROTASK
 * ends, and a synchronous loop or a microtask chain (a vitest file, a bench) never gets there, so
 * every such workbook stayed alive (the long differential tier grew to 14 GB).
 */
import { describe, expect, it } from 'vitest'
import { setFlagsFromString } from 'node:v8'
import { runInNewContext } from 'node:vm'
import { Workbook } from './workbook'
import { createEngine } from '../engine'
import * as cmd from '../commands'

setFlagsFromString('--expose-gc')
const gc = runInNewContext('gc') as () => void

const used = () => {
  gc()
  gc()
  const m = process.memoryUsage()
  return { heap: m.heapUsed / 2 ** 20, buffers: m.arrayBuffers / 2 ** 20 }
}

function useAndDrop(): void {
  const wb = new Workbook()
  createEngine(wb)
  const s = wb.sheets[0]
  for (let r = 0; r < 30; r++) {
    cmd.setCellInput(wb, s.id, r, 0, String(r))
    cmd.setCellInput(wb, s.id, r, 1, `text ${r}`)
    cmd.setCellInput(wb, s.id, r, 2, `=A${r + 1}*2`)
  }
  cmd.deleteCols(wb, s.id, 1, 1) // detaches column B into the undo entry
  cmd.insertRows(wb, s.id, 5, 2)
  wb.undo()
  wb.undo()
  wb.redo()
}

describe('workbook release', () => {
  it('200 workbooks with engines created and dropped in one job leave memory flat', () => {
    for (let i = 0; i < 20; i++) useAndDrop() // warm up caches and code
    const before = used()
    for (let i = 0; i < 200; i++) useAndDrop()
    const after = used()
    // A leaked workbook holds its sheets' row / column orders (megabytes each): 200 of them would be
    // well over a gigabyte. Allow for caches and allocator noise only.
    expect(after.buffers - before.buffers, `ArrayBuffers ${before.buffers.toFixed(0)} -> ${after.buffers.toFixed(0)} MB`).toBeLessThan(64)
    expect(after.heap - before.heap, `heap ${before.heap.toFixed(0)} -> ${after.heap.toFixed(0)} MB`).toBeLessThan(64)
  })
})
