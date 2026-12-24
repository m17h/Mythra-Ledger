/**
 * The series of `src/core/engine/ets-excel.test.ts` with Excel's answers.
 *
 *   node scripts/excel/ets-cases.mjs ask ask.txt [new.json]
 *       writes the questions for oracle.ps1. With new.json, {"full": [{y}], "given": [{m, y}],
 *       "season": [[0, y]]}, those series are taken instead of the stored ones.
 *   powershell -File scripts/excel/oracle.ps1 ask.txt answers.txt
 *   node scripts/excel/ets-cases.mjs store answers.txt [new.json]
 *
 * `full`: the season Excel finds and what follows from it, then the same without a season; `given`:
 * with a season of m; `season`: only the season it finds.
 */
import fs from 'node:fs'

const FILE = new URL('../../src/core/engine/fixtures/ets.json', import.meta.url)
const [mode, file, other] = process.argv.slice(2)
const sets = JSON.parse(fs.readFileSync(other ?? FILE, 'utf8'))

const range = (from, to) => Array.from({ length: to - from + 1 }, (_, i) => from + i)

/** The questions of a series; the test (`ets-excel.test.ts`) asks the same ones in the same order. */
function questions(y, m) {
  const n = y.length
  const s = `{${y}},{${range(1, n)}}`
  const stat = (last) => range(1, 7).map((k) => `FORECAST.ETS.STAT(${s},${k}${last})`)
  const at = (hs, last) => hs.map((h) => `FORECAST.ETS(${n + h},${s}${last})`)
  const half = (hs, last) => hs.map((h) => `FORECAST.ETS.CONFINT(${n + h},${s}${last})`)
  if (m) return [...stat(`,${m}`), ...at([1, 2, m + 1], `,${m}`), ...half([1, 2, m, m + 1, 2 * m + 1], `,0.95,${m}`)]
  return [
    `FORECAST.ETS.SEASONALITY(${s})`,
    ...stat(''), ...at([1, 2, 5], ''), ...half([1, 3], ''),
    ...stat(',0'), ...at([1, 2], ',0'), ...half([1, 3], ',0.95,0')
  ]
}

const all = [
  ...sets.full.map((c) => [questions(c.y), (a) => (c.a = a)]),
  ...sets.given.map((c) => [questions(c.y, c.m), (a) => (c.a = a)]),
  ...sets.season.map((c) => [questions(c[1]).slice(0, 1), (a) => (c[0] = a[0])])
]

if (mode === 'ask') {
  fs.writeFileSync(file, '\ufeff' + all.flatMap(([q]) => q.map((f) => 'new\tAsk!C5\t=' + f)).join('\r\n'))
} else if (mode === 'store') {
  const answers = fs.readFileSync(file, 'utf8').trim().split('\n').map((l) => JSON.parse(l).v)
  if (answers.length !== all.reduce((n, [q]) => n + q.length, 0)) throw new Error('the answers belong to other questions')
  const short = (v) => (typeof v === 'number' ? Number(v.toPrecision(13)) : (v?.e ?? v))
  let i = 0
  for (const [q, put] of all) put(answers.slice(i, (i += q.length)).map(short))
  const lines = (k) => `${JSON.stringify(k)}: [\n${sets[k].map((c) => JSON.stringify(c)).join(',\n')}\n]`
  fs.writeFileSync(FILE, `{\n${['full', 'given', 'season'].map(lines).join(',\n')}\n}\n`)
} else {
  console.error('ask or store')
  process.exit(1)
}
