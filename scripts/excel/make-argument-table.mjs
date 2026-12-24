// Writes src/core/engine/functionArgs.ts: for every function we and Excel know, whether each argument takes one value,
// a range or an array, and whether the result can be more than one value. Excel itself is asked (oracle.ps1): a
// formula entered the old way (Range.Formula) shows where Excel puts "@". Windows with Excel only, about three minutes.
//   node scripts/excel/make-argument-table.mjs [workFolder]
// See src/core/engine/intersect.ts for what the letters mean and how they are used.
import { execFileSync } from 'node:child_process'
import { mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url)), root = resolve(here, '../..')
const work = resolve(process.argv[2] ?? join(root, '.tmp', 'argument-table'))
mkdirSync(work, { recursive: true })

const setup = [1, 2, 3].map((n) => `set\tAsk!A${n}\t${n}`)
/** Answers of Excel to formulas entered the old way. */
function ask(formulas) {
  const q = join(work, 'ask.txt'), a = join(work, 'answers.txt')
  writeFileSync(q, [...setup, ...formulas.map((f) => `old\tAsk!C2\t=${f}`)].join('\n'))
  rmSync(a, { force: true })
  execFileSync('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', join(here, 'oracle.ps1'), q, a], { stdio: ['ignore', 'inherit', 'inherit'], timeout: 420_000 })
  return readFileSync(a, 'utf8').trim().split('\n').map((l) => JSON.parse(l)).map((x) => (x.bad ? null : x.f2.slice(1)))
}

// Names: the signatures in our function files, and the numbered functions of old workbooks.
const names = new Set()
const dir = join(root, 'src/core/engine/functions')
for (const f of readdirSync(dir)) if (f.endsWith('.ts')) for (const m of readFileSync(join(dir, f), 'utf8').matchAll(/['"`]([A-Z][A-Z0-9.]*)(?=['"`(])/g)) names.add(m[1])
for (const e of readFileSync(join(root, 'src/core/io/foreign/functions.ts'), 'utf8').match(/LIST = `([^`]*)`/)[1].split('|')) names.add(e.split(' ')[1])
// Not asked: online services (their first argument would leave this computer), and what intersect.ts knows by itself.
for (const n of 'TRANSLATE DETECTLANGUAGE COPILOT PY STOCKHISTORY IMAGE WEBSERVICE TABLE LET LAMBDA ANCHORARRAY SINGLE'.split(' ')) names.delete(n)

const MAX = 9
const list = [...names].sort()
const one = '$A$1'
const arityAsk = list.flatMap((n) => Array.from({ length: MAX + 1 }, (_, k) => [n, k]))
const arityAnswers = ask(arityAsk.map(([n, k]) => `${n}(${Array(k).fill(one).join(',')})`))
const arity = new Map()
arityAsk.forEach(([n, k], i) => { if (arityAnswers[i] !== null) arity.set(n, k) })
// Excel takes any name for a function of an add-in, with any number of arguments, and marks it with "@".
arityAsk.forEach(([n, k], i) => { if (k === 0 && arityAnswers[i]?.startsWith('@') && n !== 'RANDARRAY') arity.delete(n) })
for (const n of ['C', 'R']) arity.delete(n)

// Each argument in turn is a range, a calculation with a range, or an array constant, at four places.
const PROBE = { range: '$A$1:$A$3', calc: '$A$1:$A$3*2', array: '{1,2,3}' }
const PLACE = { v: (f) => f, r: (f) => `SUM(${f})`, m: (f) => `SUM(${f}*1)`, a: (f) => `SUMPRODUCT(${f})`, q: (f) => `SQRTPI(${f})` }
const asks = []
for (const [n, k] of arity) {
  for (let i = 0; i < k; i++) for (const p in PROBE) for (const w in PLACE) { const a = Array(k).fill(one); a[i] = PROBE[p]; asks.push([n, i, p, w, PLACE[w](`${n}(${a.join(',')})`)]) }
  for (const w in PLACE) asks.push([n, -1, '', w, PLACE[w](`${n}(${Array(k).fill(one).join(',')})`)])
}
const got = ask(asks.map((x) => x[4]))

/** What Excel put where: "." nothing, "@" before the argument, "o" before the function. */
const table = new Map()
asks.forEach(([n, i, p, w], j) => {
  const f = got[j], t = table.get(n) ?? { args: [], top: {} }
  table.set(n, t)
  const at = f === null ? -1 : f.indexOf(n + '(')
  if (i < 0) { t.top[w] = f?.[at - 1] === '@' ? '@' : '.'; return }
  ;((t.args[i] ??= {})[p] ??= {})[w] = f === null ? '!' : f.slice(at).includes('@') ? '@' : '.'
})
const row = (a, p) => ['v', 'r', 'm', 'a'].map((w) => a[p]?.[w] ?? '!').join('')
/** Letters of intersect.ts by what the three probes show at the places v, r, m, a. */
const CLASS = {
  '@@@. @@@. @...': 'V', '.... @@@. ....': 'R', '.... @@@. @...': 'X', '.... .... ....': 'A', '@@@@ @@@@ @@@@': 'S', '@@@@ @@@@ ....': 'M', '.... @@@@ ....': 'F',
  '@@@. @@@. @@..': 'O', '.... @@@@ @@@@': 'Q', '@@@. @@@. ....': 'T', '@@@. @@@@ @@@.': 'L', '.... !!!! !!!!': 'R'
}
/** Results by where Excel puts "@" before the function itself, at the places v, r, m, a, q. */
const RESULT = { '.....': '', '@...@': 'a', '@....': 'x', '@.@..': 'r', '@@@.@': 'e' }
/** "VVVV" -> "V", "RVRVR" -> "(RV)", "RRVRV" -> "R(RV)". */
function squeeze(s) {
  for (let p = 0; p <= s.length; p++) for (let n = 1; n <= 2 && p + n <= s.length; n++) {
    const g = s.slice(p, p + n)
    if ([...s.slice(p)].every((c, i) => c === g[i % n])) return s.slice(0, p) + (n === 1 ? g : `(${g})`)
  }
  return s
}
const bySignature = new Map()
for (const [n, t] of table) {
  const letters = t.args.map((a, i) => { const k = [row(a, 'range'), row(a, 'calc'), row(a, 'array')].join(' '), c = CLASS[k]; if (!c) console.log(`? ${n} argument ${i + 1}: ${k}`); return c ?? 'R' }).join('')
  const top = ['v', 'r', 'm', 'a', 'q'].map((w) => t.top[w]).join(''), r = RESULT[top]
  if (r === undefined) console.log(`? ${n} result: ${top}`)
  const sig = `${squeeze(letters) || '-'} ${r || '-'}`
  bySignature.set(sig, [...(bySignature.get(sig) ?? []), n])
}
const lines = [...bySignature].sort((a, b) => b[1].length - a[1].length || (a[0] < b[0] ? -1 : 1)).map(([sig, l]) => `  '${sig}': '${l.join(' ')}'`)
writeFileSync(join(root, 'src/core/engine/functionArgs.ts'), `/**
 * What Excel's functions take and give, as far as one value, range or array matters. Made by
 * scripts/excel/make-argument-table.mjs from the answers of Excel itself; do not edit by hand.
 * Key: one letter per argument (the last one, or the group in parentheses, repeats), then the
 * result. intersect.ts explains the letters.
 */
export const FUNCTION_ARGS: Record<string, string> = {
${lines.join(',\n')}
}
`)
console.log(`${table.size} functions, ${bySignature.size} kinds`)
