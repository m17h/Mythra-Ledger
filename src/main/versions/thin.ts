/** Which versions go when there are too many: old ones get sparser, then the limits of the user apply. */
import type { VersionInfo, VersionLimits } from '../../shared/versions'

const MINUTE = 60_000, HOUR = 60 * MINUTE, DAY = 24 * HOUR
/** The newest of a workbook stay whatever their age apart. */
const RECENT = 10
/** Beyond those: the last version of every ten minutes for a day, of every hour for a week, of every day for two months, then of every week. */
const STEPS: [age: number, step: number][] = [[DAY, 10 * MINUTE], [7 * DAY, HOUR], [60 * DAY, DAY], [Infinity, 7 * DAY]]

/** When it was stored. `savedAt` can be long before: the file as it was before the first change. */
export const storedAt = (v: VersionInfo): number => Number(v.id.split('-')[0]) || v.savedAt
export const isKept = (v: VersionInfo): boolean => !!v.kept || !!v.name

/** Of one workbook (newest first), the ids that go. */
export function thin(versions: readonly VersionInfo[], limits: VersionLimits, now: number): Set<string> {
  const gone = new Set<string>(), seen = new Set<string>()
  let left = 0
  for (const v of versions) {
    if (isKept(v)) continue
    const at = storedAt(v), age = now - at
    if (limits.days && age > limits.days * DAY) { gone.add(v.id); continue }
    // Fixed marks on the clock: applying it again changes nothing.
    const step = STEPS.find(([max]) => age < max)![1], mark = `${step}:${Math.floor(at / step)}`
    if (left >= RECENT && seen.has(mark)) { gone.add(v.id); continue }
    seen.add(mark)
    if (++left > limits.perWorkbook) gone.add(v.id)
  }
  return gone
}

/** Of all workbooks, what goes until they fit: the oldest, but the last version of a workbook only when nothing else is left. */
export function fit<T extends { versions: readonly VersionInfo[] }>(books: Iterable<T>, maxBytes: number): [T, VersionInfo][] {
  let total = 0
  const rows: { book: T; v: VersionInfo; last: boolean }[] = []
  for (const book of books) book.versions.forEach((v, i) => { total += v.size; if (!isKept(v)) rows.push({ book, v, last: i === 0 }) })
  rows.sort((a, b) => Number(a.last) - Number(b.last) || storedAt(a.v) - storedAt(b.v))
  const gone: [T, VersionInfo][] = []
  for (const r of rows) {
    if (total <= maxBytes) break
    gone.push([r.book, r.v])
    total -= r.v.size
  }
  return gone
}
