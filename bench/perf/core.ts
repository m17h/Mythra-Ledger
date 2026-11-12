/**
 * The core implementation under test: the live `src/core` (default) or, with BENCH_CORE=ref, the
 * frozen pre-rewrite copy in `src/reference/v1/core` (the "v1 baseline" the plan's "Today" column
 * describes). Both are used through the same public API.
 */
import type * as Cmd from '../../src/core/commands'
import type * as Fill from '../../src/core/commands/fill'
import type * as Engine from '../../src/core/engine'
import type * as Io from '../../src/core/io'
import type * as Model from '../../src/core/model/workbook'

export type CoreName = 'live' | 'ref'

export interface Core {
  name: CoreName
  Workbook: typeof Model.Workbook
  cmd: typeof Cmd
  fillDown: typeof Fill.fillDown
  createEngine: typeof Engine.createEngine
  exportXlsx: typeof Io.exportXlsx
  importXlsx: typeof Io.importXlsx
}

export async function loadCore(name: CoreName): Promise<Core> {
  if (name === 'ref') {
    const [m, cmd, fill, engine, io] = await Promise.all([
      import('../../src/reference/v1/core/model/workbook'),
      import('../../src/reference/v1/core/commands'),
      import('../../src/reference/v1/core/commands/fill'),
      import('../../src/reference/v1/core/engine'),
      import('../../src/reference/v1/core/io')
    ])
    return { name, Workbook: m.Workbook, cmd, fillDown: fill.fillDown, createEngine: engine.createEngine, exportXlsx: io.exportXlsx, importXlsx: io.importXlsx } as unknown as Core
  }
  const [m, cmd, fill, engine, io] = await Promise.all([
    import('../../src/core/model/workbook'),
    import('../../src/core/commands'),
    import('../../src/core/commands/fill'),
    import('../../src/core/engine'),
    import('../../src/core/io')
  ])
  return { name, Workbook: m.Workbook, cmd, fillDown: fill.fillDown, createEngine: engine.createEngine, exportXlsx: io.exportXlsx, importXlsx: io.importXlsx }
}
