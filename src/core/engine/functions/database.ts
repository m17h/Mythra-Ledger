/** Database functions (DSUM, DCOUNT, DGET, ...). */
import type { Ctx } from '../evaluator'
import { compareText, wildcardRegex } from '../values'
import { define } from './registry'
import { ERR, isErr, compileCriteria, ksum, variance, type Predicate, type Scalar, type Value } from './helpers'
import * as S from './stats'

const C = 'Database'

/** Database-criteria predicate: plain text means "begins with" (wildcards allowed). */
function dbPredicate(crit: Scalar): Predicate {
  if (typeof crit === 'string' && !/^(<=|>=|<>|<|>|=)/.test(crit) && crit !== '') {
    const pattern = crit + '*'
    const re = wildcardRegex(pattern)!
    const nump = compileCriteria(crit)
    return (v) => (typeof v === 'string' ? re.test(v) : nump(v))
  }
  return compileCriteria(crit)
}

interface Db {
  header: string[]
  rows: Scalar[][]
}

function table(v: Value, ctx: Ctx): Db {
  const m = ctx.matrix(v)
  if (m.rows < 1) throw ERR.VALUE
  const header = m.rowAt(0).map((h) => (h === null ? '' : String(typeof h === 'object' ? h.code : h)))
  const rows: Scalar[][] = []
  for (let r = 1; r < m.rows; r++) rows.push(m.rowAt(r))
  return { header, rows }
}

function fieldIndex(db: Db, field: Scalar | undefined): number {
  if (field === undefined || field === null) throw ERR.VALUE
  if (typeof field === 'number' || typeof field === 'boolean') {
    const i = Math.trunc(Number(field)) - 1
    if (i < 0 || i >= db.header.length) throw ERR.VALUE
    return i
  }
  if (isErr(field)) throw field
  const name = String(field)
  const i = db.header.findIndex((h) => compareText(h, name) === 0)
  if (i < 0) throw ERR.VALUE
  return i
}

/** Rows (indices) that satisfy the criteria range: rows are OR'ed, columns AND'ed. */
function matchingRows(db: Db, criteria: Value, ctx: Ctx): number[] {
  const crit = table(criteria, ctx)
  if (!crit.rows.length || !db.rows.length) throw ERR.VALUE
  const condRows: { col: number; p: Predicate }[][] = []
  for (const row of crit.rows) {
    const conds: { col: number; p: Predicate }[] = []
    row.forEach((v, j) => {
      if (v === null || v === '') return
      const label = crit.header[j]
      const col = db.header.findIndex((h) => compareText(h, label) === 0)
      if (col < 0) {
        // Not a column of the database: a condition by itself, whose result counts.
        if (!(v === true || (typeof v === 'number' && v !== 0))) conds.push({ col: -1, p: () => false })
        return
      }
      conds.push({ col, p: dbPredicate(v) })
    })
    condRows.push(conds)
  }
  const out: number[] = []
  db.rows.forEach((r, i) => {
    if (condRows.some((conds) => conds.every((c) => c.col >= 0 && c.p(r[c.col])))) out.push(i)
  })
  return out
}

function fieldNumbers(args: Value[], ctx: Ctx): number[] {
  const [d, f, c] = args
  const db = table(d, ctx)
  const fi = fieldIndex(db, f as Scalar)
  const xs: number[] = []
  for (const i of matchingRows(db, c, ctx)) {
    const v = db.rows[i][fi]
    if (isErr(v)) throw v
    if (typeof v === 'number') xs.push(v)
  }
  return xs
}

const SIG = (n: string) => `${n}(database, field, criteria)`

define(C, [
  { name: 'DSUM', sig: SIG('DSUM'), desc: 'Adds the numbers in the field (column) of records in the database that match the conditions you specify.', kinds: 'ror', fn: (a, ctx) => ksum(fieldNumbers(a, ctx)) },
  { name: 'DAVERAGE', sig: SIG('DAVERAGE'), desc: 'Averages the values in a column in a list or database that match conditions you specify.', kinds: 'ror', fn: (a, ctx) => S.average(fieldNumbers(a, ctx)) },
  {
    name: 'DCOUNT',
    sig: 'DCOUNT(database, [field], criteria)',
    desc: 'Counts the cells containing numbers in the field (column) of records in the database that match the conditions you specify.',
    kinds: 'ror',
    min: 3,
    max: 3,
    fn: ([d, f, c], ctx) => {
      const db = table(d, ctx)
      const fi = f === undefined ? -1 : fieldIndex(db, f)
      const rows = matchingRows(db, c, ctx)
      if (fi < 0) return rows.length
      return rows.filter((i) => typeof db.rows[i][fi] === 'number').length
    }
  },
  {
    name: 'DCOUNTA',
    sig: 'DCOUNTA(database, [field], criteria)',
    desc: 'Counts nonblank cells in the field (column) of records in the database that match the conditions you specify.',
    kinds: 'ror',
    min: 3,
    max: 3,
    fn: ([d, f, c], ctx) => {
      const db = table(d, ctx)
      const fi = f === undefined ? -1 : fieldIndex(db, f)
      const rows = matchingRows(db, c, ctx)
      if (fi < 0) return rows.length
      return rows.filter((i) => db.rows[i][fi] !== null && db.rows[i][fi] !== '').length
    }
  },
  { name: 'DMAX', sig: SIG('DMAX'), desc: 'Returns the largest number in the field (column) of records in the database that match the conditions you specify.', kinds: 'ror', fn: (a, ctx) => S.maxOf(fieldNumbers(a, ctx)) },
  { name: 'DMIN', sig: SIG('DMIN'), desc: 'Returns the smallest number in the field (column) of records in the database that match the conditions you specify.', kinds: 'ror', fn: (a, ctx) => S.minOf(fieldNumbers(a, ctx)) },
  { name: 'DPRODUCT', sig: SIG('DPRODUCT'), desc: 'Multiplies the values in the field (column) of records in the database that match the conditions you specify.', kinds: 'ror', fn: (a, ctx) => S.product(fieldNumbers(a, ctx)) },
  { name: 'DSTDEV', sig: SIG('DSTDEV'), desc: 'Estimates the standard deviation based on a sample from selected database entries.', kinds: 'ror', fn: (a, ctx) => Math.sqrt(variance(fieldNumbers(a, ctx), true)) },
  { name: 'DSTDEVP', sig: SIG('DSTDEVP'), desc: 'Calculates the standard deviation based on the entire population of selected database entries.', kinds: 'ror', fn: (a, ctx) => Math.sqrt(variance(fieldNumbers(a, ctx), false)) },
  { name: 'DVAR', sig: SIG('DVAR'), desc: 'Estimates variance based on a sample from selected database entries.', kinds: 'ror', fn: (a, ctx) => variance(fieldNumbers(a, ctx), true) },
  { name: 'DVARP', sig: SIG('DVARP'), desc: 'Calculates variance based on the entire population of selected database entries.', kinds: 'ror', fn: (a, ctx) => variance(fieldNumbers(a, ctx), false) },
  {
    name: 'DGET',
    sig: SIG('DGET'),
    desc: 'Extracts from a database a single record that matches the conditions you specify.',
    kinds: 'ror',
    fn: ([d, f, c], ctx) => {
      const db = table(d, ctx)
      const fi = fieldIndex(db, f)
      const rows = matchingRows(db, c, ctx)
      if (!rows.length) throw ERR.VALUE
      if (rows.length > 1) throw ERR.NUM
      return db.rows[rows[0]][fi]
    }
  }
])
