/** Dates and times of OpenDocument files as the numbers cells hold. */
const DAY = 86_400_000
/** Days since the workbook's day 0. */
export function serial(iso: string, from1904: boolean): number | undefined {
  const m = /^(-?\d{1,5})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d(?:[.,]\d+)?))?)?/.exec(iso)
  if (!m) return undefined
  const date = new Date(0)
  date.setUTCFullYear(Number(m[1]), Number(m[2]) - 1, Number(m[3]))
  const day = Math.round(date.getTime() / DAY), time = (Number(m[4] ?? 0) * 3600 + Number(m[5] ?? 0) * 60 + Number((m[6] ?? '0').replace(',', '.'))) / 86400
  if (from1904) return day + 24107 + time
  // Excel counts a day 60 (29 February 1900) that never was.
  const n = day + 25569
  return (n < 61 ? n - 1 : n) + time
}
export function duration(s: string): number | undefined {
  const m = /^(-?)P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:[.,]\d+)?)S)?)?$/.exec(s)
  return m ? ((m[1] ? -1 : 1) * (Number(m[2] ?? 0) * 86400 + Number(m[3] ?? 0) * 3600 + Number(m[4] ?? 0) * 60 + Number((m[5] ?? '0').replace(',', '.')))) / 86400 : undefined
}
