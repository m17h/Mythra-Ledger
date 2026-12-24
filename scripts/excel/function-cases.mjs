/**
 * The function cases of `src/core/engine/functions-excel.test.ts` with Excel's answers.
 *
 *   node scripts/excel/function-cases.mjs ask ask.txt [more.txt]
 *       writes the questions for oracle.ps1: every stored formula and those of more.txt (one per line,
 *       without "="; the cells of the sheet D that the fixture describes can be used)
 *   powershell -File scripts/excel/oracle.ps1 ask.txt answers.txt
 *   node scripts/excel/function-cases.mjs store ask.txt answers.txt
 *       writes the fixture again from Excel's answers
 *
 * The list of known differences in the fixture (`known`) is kept. Formulas that Excel refuses to take
 * are left out. Do not ask for functions that depend on the time, chance or the computer.
 */
import fs from 'node:fs'

const FILE = new URL('../../src/core/engine/fixtures/functions.json', import.meta.url)
const [mode, askFile, other] = process.argv.slice(2)
const fixture = JSON.parse(fs.readFileSync(FILE, 'utf8'))

const text = (v) => (typeof v === 'string' ? (v.startsWith('=') ? v : JSON.stringify("'" + v)) : JSON.stringify(v))

if (mode === 'ask') {
  const formulas = new Set()
  for (const fn in fixture.cases) for (const [args] of fixture.cases[fn]) formulas.add(fn + args)
  for (const line of other ? fs.readFileSync(other, 'utf8').split(/\r?\n/) : []) if (line) formulas.add(line)
  const lines = []
  for (const col in fixture.data) fixture.data[col].forEach((v, i) => v !== null && lines.push(`set\tD!${col}${i + 1}\t${text(v)}`))
  for (const f of formulas) lines.push('new\tAsk!C5\t=' + f)
  fs.writeFileSync(askFile, '\ufeff' + lines.join('\r\n'))
} else if (mode === 'store') {
  const asked = fs.readFileSync(askFile, 'utf8').split('\r\n').filter((l) => l.startsWith('new\t')).map((l) => l.split('\t')[2].slice(1))
  const answers = fs.readFileSync(other, 'utf8').trim().split('\n').map((l) => JSON.parse(l))
  if (asked.length !== answers.length) throw new Error(`${asked.length} questions, ${answers.length} answers`)
  const cases = {}
  asked.forEach((f, i) => {
    if (answers[i].bad) return
    const fn = /^[A-Z][A-Z0-9.]*(?=\()/.exec(f)?.[0] ?? ''
    ;(cases[fn] ??= []).push([f.slice(fn.length), answers[i].v ?? null])
  })
  write({ ...fixture, cases })
} else {
  console.error('ask or store')
  process.exit(1)
}

/** One line for each function. */
function write({ data, known, cases }) {
  const lines = (o) => Object.keys(o).sort().map((k) => `${JSON.stringify(k)}:${JSON.stringify(o[k])}`).join(',\n')
  fs.writeFileSync(FILE, `{"data":{\n${lines(data)}\n},"known":{\n${lines(known)}\n},"cases":{\n${lines(cases)}\n}}\n`)
}
