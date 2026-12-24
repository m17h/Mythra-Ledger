/** Version history: what main keeps of saved workbooks (src/main/versions) and the window shows (File > Version History). */

/** save: after a save. original: the file as it was before the first change here. current: what the window showed, kept before a restore or because the user named it. */
export type VersionKind = 'save' | 'original' | 'current'
export type SheetChange = 'added' | 'removed' | 'changed'
/** What changed since the version before it (`against`; null: the oldest one, so everything is new). */
export interface VersionSummary {
  against: string | null; cells: number; sheets: { name: string; change: SheetChange; cells: number }[]; more?: number
  /** Rows and columns that came or went, and how many other things (charts, sizes, settings) are different. */
  inserted?: LineCount; deleted?: LineCount; other?: number
}
export interface LineCount { rows: number; cols: number }
export interface VersionInfo {
  id: string
  savedAt: number
  size: number
  hash: string
  kind: VersionKind
  name?: string
  /** Never removed by the limits. Versions with a name are kept too. */
  kept?: boolean
  /** Stored as the file was: encrypted with the password it had then. */
  encrypted?: boolean
  summary?: VersionSummary
}
export interface VersionLimits {
  on: boolean
  /** Automatic versions of one workbook. */
  perWorkbook: number
  /** Automatic versions older than this go; 0: no limit. */
  days: number
  /** All versions together. */
  totalMB: number
}
export const DEFAULT_LIMITS: VersionLimits = { on: true, perWorkbook: 50, days: 90, totalMB: 1024 }
/** One file may take this share of the space. */
export const FILE_SHARE = 0.2
export const maxFileBytes = (l: VersionLimits): number => Math.floor(l.totalMB * 1024 * 1024 * FILE_SHARE)

export interface VersionList {
  /** Newest first. */
  versions: VersionInfo[]
  /** The user wants no versions of this workbook. */
  off: boolean
  limits: VersionLimits
  /** Why no new versions are stored now. */
  problem?: string
}
export interface VersionUsage { bytes: number; workbooks: number; versions: number }
export const MAX_VERSION_NAME = 100

export function readLimits(v: unknown): VersionLimits {
  const o = (v && typeof v === 'object' ? v : {}) as Partial<Record<keyof VersionLimits, unknown>>
  const whole = (x: unknown, min: number, max: number, or: number): number => (typeof x === 'number' && Number.isFinite(x) ? Math.min(max, Math.max(min, Math.round(x))) : or)
  return { on: typeof o.on === 'boolean' ? o.on : DEFAULT_LIMITS.on, perWorkbook: whole(o.perWorkbook, 1, 1000, DEFAULT_LIMITS.perWorkbook), days: whole(o.days, 0, 3650, DEFAULT_LIMITS.days), totalMB: whole(o.totalMB, 10, 1024 * 1024, DEFAULT_LIMITS.totalMB) }
}
/** A summary comes from the window and from disk: bounded, and nothing in it is trusted. */
export function readSummary(v: unknown): VersionSummary | undefined {
  const o = v as Partial<VersionSummary> | null
  const count = (n: unknown): n is number => Number.isSafeInteger(n) && (n as number) >= 0
  if (!o || typeof o !== 'object' || !(o.against === null || typeof o.against === 'string') || !count(o.cells) || !Array.isArray(o.sheets)) return undefined
  const sheets = o.sheets.filter((s) => s && typeof s === 'object' && typeof s.name === 'string' && ['added', 'removed', 'changed'].includes(s.change) && count(s.cells)).slice(0, 12).map((s) => ({ name: s.name.slice(0, 31), change: s.change, cells: s.cells }))
  const lines = (l: unknown): LineCount | undefined => { const { rows, cols } = (l ?? {}) as Partial<LineCount>; return count(rows) && count(cols) && rows + cols ? { rows, cols } : undefined }
  const inserted = lines(o.inserted), deleted = lines(o.deleted)
  return { against: o.against?.slice(0, 64) ?? null, cells: o.cells, sheets, ...(count(o.more) && o.more ? { more: o.more } : {}), ...(inserted ? { inserted } : {}), ...(deleted ? { deleted } : {}), ...(count(o.other) && o.other ? { other: o.other } : {}) }
}
