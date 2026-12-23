/**
 * What happened to rows, columns and sheets since a file was opened, in order. Only kept for
 * workbooks holding preserved file content (`Workbook.preserved`, see io/preserve): that content is
 * never touched while editing; a save replays this log over it to find where everything is now.
 * Undo takes entries off again, so the log always describes the current state.
 */
import type { StructuralChange } from './types'

export type StructuralLogEntry =
  | { t: 'change'; change: StructuralChange }
  | { t: 'insert'; id: string; name: string; index: number }
  | { t: 'remove'; id: string; name: string }
  | { t: 'move'; id: string; to: number }
  /** Sheet `to` was just inserted as a copy of `from`. */
  | { t: 'copy'; from: string; to: string }
