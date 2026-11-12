// Builds the performance report (HTML) from the benchmark result files in bench/results.
//   node scripts/performance-report/build.mjs && npx electron scripts/performance-report/print.cjs
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs'
import { resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '../..')
const R = (f) => readFileSync(resolve(root, 'bench/results', f), 'utf8')

// ---- data -------------------------------------------------------------------------------------
const parse = (md) => {
  const m = new Map()
  for (const line of md.split('\n')) {
    const c = line.split('|').map((s) => s.trim())
    if (c[1] !== 'perf' && c[1] !== 'mixed') continue
    m.set(c[1] + '|' + c[2], { now: c[3], mem: c[7], target: c[8], v1: c[10] })
  }
  return m
}
const full = parse(R('2026-11-12T13-09-08-433Z-200000-live-groups64.md')) // every row incl. file save/open (has the v1 column)
const latest = parse(R('2026-11-12T13-50-22-010Z-200000-live-groups64.md')) // editing rows after the last fix
const row = (sc, op) => {
  const f = [...full].find(([k]) => k.startsWith(sc + '|' + op))?.[1]
  const l = [...latest].find(([k]) => k.startsWith(sc + '|' + op))?.[1]
  if (!f && !l) throw new Error('missing ' + sc + ' ' + op)
  const r = { ...(f ?? l), ...(l ?? {}) }
  r.v1 = f?.v1 || l?.v1
  r.target = f?.target ?? l?.target
  return r
}
const heap = (s) => Number((s.match(/heap (\d+)/) || [])[1])

const fmt = (ms) => {
  const n = Number(ms)
  if (!isFinite(n)) return '—'
  if (n >= 1000) return (n / 1000).toFixed(n >= 10000 ? 1 : 2).replace(/\.?0+$/, (z) => (z.startsWith('.') ? '' : z)) + ' s'
  if (n < 1) return '< 1 ms'
  return (n < 10 ? n.toFixed(1) : Math.round(n)) + ' ms'
}
const factor = (a, b) => {
  const x = Number(a) / Number(b)
  if (!isFinite(x) || !Number(a)) return null
  return x
}
const fx = (x) => (x === null ? '—' : x >= 1.05 ? (x >= 100 ? Math.round(x).toLocaleString('en-US') : x >= 10 ? Math.round(x) : x.toFixed(1)) + '×' : x <= 0.95 ? (1 / x).toFixed(1) + '× slower' : 'same')
const targetMet = (r) => {
  const m = r.target && r.target.match(/≤ ([\d.]+) (ms|MB)/)
  if (!m) return ''
  const v = m[2] === 'MB' ? heap(r.mem) : Number(r.now)
  return v <= Number(m[1]) ? 'met' : 'missed'
}

// table sections: [label, op prefix, note]
const sections = [
  ['Everyday editing', [
    ['Type a value and press Enter', 'type value + Enter (mid-sheet'],
    ['Edit a cell that feeds a long formula chain', 'edit feeding the chain'],
    ['Edit the lookup table', 'edit lookup table', '', 'mixed'],
    ['Recalculate every formula', 'full recalc'],
    ['Select all and show Sum / Average / Count', 'select-all stats']
  ]],
  ['Rows and columns', [
    ['Insert a row at the top', 'insert row top'],
    ['… undo it', 'insert row top: undo'],
    ['Insert a row in the middle', 'insert row middle'],
    ['Delete the top row', 'delete row top'],
    ['… undo it', 'delete row top: undo'],
    ['Delete a row in the middle', 'delete row middle'],
    ['Insert a column', 'insert column'],
    ['… undo it', 'insert column: undo']
  ]],
  ['Bigger operations', [
    ['Cut and paste a 1,000 × 20 block', 'cut/paste 1000x20'],
    ['… undo it', 'cut/paste 1000x20: undo'],
    ['Fill a formula down a whole column', 'fill down 1 col'],
    ['Sort all 200,000 rows', 'sort all rows'],
    ['… undo it', 'sort all rows: undo']
  ]],
  ['Opening and saving files', [
    ['Open an .xlsx file (ready to edit)', 'xlsx import + engine'],
    ['Save as .xlsx', 'xlsx export (io-host'],
    ['Save again, nothing changed', 'unchanged resave'],
    ['Save again after a small edit*', 'save after a one-block edit']
  ]],
  ['Startup and memory', [
    ['Load the sheet into memory', 'build model'],
    ['Start the formula engine', 'engine rebuild'],
    ['Memory used (data + formulas)', 'memory model+engine']
  ]]
]

const cell = (sc, op) => {
  const r = row(sc, op)
  if (op.startsWith('memory')) {
    const n = heap(r.mem), o = Number(r.v1)
    return { old: o ? o.toLocaleString('en-US') + ' MB' : '—', now: n + ' MB', x: o ? o / n : null, met: targetMet(r), mem: true }
  }
  return { old: r.v1 ? fmt(r.v1) : 'new', now: fmt(r.now), x: factor(r.v1, r.now), met: targetMet(r) }
}

const tableRows = sections.map(([title, items]) => {
  const body = items.map(([label, op, note, only]) => {
    const sub = label.startsWith('…')
    const tds = ['perf', 'mixed'].map((sc) => {
      if (only && only !== sc) return '<td class="n dim" colspan="3">not in this sheet</td>'
      const c = cell(sc, op)
      const badge = c.x === null ? '' : c.x >= 1.05 ? `<span class="x ${c.x >= 100 ? 'x3' : c.x >= 10 ? 'x2' : 'x1'}">${fx(c.x)}${c.mem ? ' less' : ' faster'}</span>` : `<span class="x x0">${fx(c.x)}</span>`
      return `<td class="n old">${c.old}</td><td class="n new">${c.now}${c.met ? ` <i class="t ${c.met}" title="target ${c.met}"></i>` : ''}</td><td class="n">${badge}</td>`
    }).join('')
    return `<tr class="${sub ? 'sub' : ''}"><td class="op">${label}${note ? `<div class="note">${note}</div>` : ''}</td>${tds}</tr>`
  }).join('')
  return `<tr class="sec"><td colspan="7">${title}</td></tr>${body}`
}).join('')

// headline chart: Sheet B (mixed), old vs new on a log scale
const chartItems = [
  ['Insert a row', 'mixed', 'insert row top'],
  ['Delete a row', 'mixed', 'delete row top'],
  ['Edit the lookup table', 'mixed', 'edit lookup table'],
  ['Recalculate everything', 'mixed', 'full recalc'],
  ['Cut & paste 1,000 × 20', 'mixed', 'cut/paste 1000x20'],
  ['Sort 200,000 rows', 'mixed', 'sort all rows'],
  ['Open an .xlsx file', 'mixed', 'xlsx import + engine'],
  ['Save as .xlsx', 'mixed', 'xlsx export (io-host']
]
const chart = (() => {
  const W = 640, rowH = 46, left = 150, right = 70, top = 26
  const lo = Math.log10(0.5), hi = Math.log10(120000)
  const X = (ms) => left + ((Math.log10(Math.max(ms, 0.5)) - lo) / (hi - lo)) * (W - left - right)
  const ticks = [[1, '1 ms'], [10, '10 ms'], [100, '0.1 s'], [1000, '1 s'], [10000, '10 s'], [100000, '100 s']]
  let s = `<svg viewBox="0 0 ${W} ${top + chartItems.length * rowH + 24}" class="chart">`
  for (const [v, t] of ticks) s += `<line x1="${X(v)}" x2="${X(v)}" y1="${top - 6}" y2="${top + chartItems.length * rowH}" class="grid"/><text x="${X(v)}" y="${top - 10}" class="tick">${t}</text>`
  chartItems.forEach(([label, sc, op], i) => {
    const r = row(sc, op)
    const o = Number(r.v1), n = Number(r.now)
    const y = top + i * rowH + 8
    s += `<text x="${left - 10}" y="${y + 15}" class="lbl">${label}</text>`
    s += `<rect x="${left}" y="${y}" width="${X(o) - left}" height="12" rx="3" class="bo"/><text x="${X(o) + 5}" y="${y + 10}" class="v vo">${fmt(o)}</text>`
    s += `<rect x="${left}" y="${y + 15}" width="${Math.max(3, X(n) - left)}" height="12" rx="3" class="bn"/><text x="${Math.max(left + 3, X(n)) + 5}" y="${y + 25}" class="v vn">${fmt(n)} · ${fx(o / n)} faster</text>`
  })
  s += `</svg>`
  return s
})()

const k = (sc, op) => cell(sc, op)
const ins = k('mixed', 'insert row top'), lookup = k('mixed', 'edit lookup table'), open = k('mixed', 'xlsx import + engine'), mem = k('mixed', 'memory model+engine')

// ---- html ------------------------------------------------------------------------------------
const html = `<!doctype html><html><head><meta charset="utf-8"><title>Cellar performance report</title><style>
@page { size: Letter; margin: 0.55in 0.6in 0.6in; }
* { box-sizing: border-box; }
body { font-family: "Segoe UI", system-ui, sans-serif; color: #1f2933; font-size: 10pt; line-height: 1.45; margin: 0; }
h1 { font-size: 22pt; margin: 0; letter-spacing: -0.5px; color: #12372a; }
h2 { font-size: 13.5pt; color: #12372a; margin: 14px 0 7px; break-after: avoid; padding-bottom: 5px; border-bottom: 2px solid #d9eadf; }
h3 { font-size: 11pt; margin: 0 0 4px; color: #12372a; }
p { margin: 0 0 9px; }
.cover { background: linear-gradient(135deg, #1d6f42, #12372a); color: #fff; border-radius: 14px; padding: 16px 22px; margin-bottom: 10px; }
section { break-inside: avoid; }
.cover h1 { color: #fff; }
.cover .sub { font-size: 12pt; opacity: 0.9; margin-top: 4px; }
.cover .meta { font-size: 8pt; opacity: 0.75; margin-top: 8px; }
.cards { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin: 0 0 4px; }
.card { border: 1px solid #d9eadf; border-radius: 10px; padding: 9px 11px; background: #f6fbf8; }
.card .big { font-size: 19pt; font-weight: 700; color: #1d6f42; line-height: 1.1; }
.card .what { font-size: 8.8pt; color: #52606d; margin-top: 3px; }
.card .ba { font-size: 8.5pt; margin-top: 5px; }
.ba .o { color: #b42318; text-decoration: line-through; }
.ba .n { color: #1d6f42; font-weight: 600; }
.cols { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
.box { border-radius: 10px; padding: 11px 13px; break-inside: avoid; font-size: 8.9pt; line-height: 1.38; }
.box.old { background: #fdf3f2; border: 1px solid #f3d0cc; }
.box.new { background: #f1f8f4; border: 1px solid #cfe5d8; }
.box h3 .tag { font-size: 8pt; font-weight: 600; padding: 1px 7px; border-radius: 9px; margin-left: 6px; vertical-align: 2px; }
.old .tag { background: #f3d0cc; color: #912018; } .new .tag { background: #cfe5d8; color: #12372a; }
.box ul { margin: 5px 0 0; padding-left: 16px; } .box li { margin-bottom: 4px; }
.why { break-inside: avoid; }
.why .item { display: grid; grid-template-columns: 26px 1fr; gap: 8px; margin-bottom: 7px; }
.why .num { width: 24px; height: 24px; border-radius: 50%; background: #1d6f42; color: #fff; font-weight: 700; font-size: 10pt; display: flex; align-items: center; justify-content: center; }
.chart { width: 100%; margin: 4px 0 2px; }
.chart .grid { stroke: #e4e7eb; stroke-width: 1; } .chart .tick { font-size: 9px; fill: #7b8794; text-anchor: middle; }
.chart .lbl { font-size: 11px; fill: #1f2933; text-anchor: end; font-weight: 600; }
.chart .bo { fill: #e8a59d; } .chart .bn { fill: #1d6f42; }
.chart .v { font-size: 9.5px; } .chart .vo { fill: #912018; } .chart .vn { fill: #12372a; font-weight: 600; }
.legend { font-size: 8.8pt; color: #52606d; } .legend b { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin: 0 4px -1px 10px; }
table { width: 100%; border-collapse: collapse; font-size: 8.7pt; }
thead th { background: #12372a; color: #fff; font-weight: 600; padding: 5px 6px; text-align: right; }
thead th.op { text-align: left; } thead tr.top th { background: #1d6f42; text-align: center; font-size: 9.5pt; }
td { padding: 2.9px 6px; border-bottom: 1px solid #eef0f2; vertical-align: top; }
tr { break-inside: avoid; }
td.n { text-align: right; white-space: nowrap; }
td.old { color: #8a4b45; } td.new { font-weight: 600; color: #12372a; }
td.dim { color: #9aa5b1; font-style: italic; text-align: center; }
tr.sec { break-after: avoid; }
tr.sec td { background: #eaf4ee; font-weight: 700; color: #12372a; padding-top: 7px; border-bottom: none; }
tr.sub td { font-size: 8.4pt; color: #52606d; } tr.sub td.op { padding-left: 18px; } tr.sub td.new { color: #2f4d3d; }
.note { font-size: 7.8pt; color: #7b8794; font-weight: 400; }
.x { display: inline-block; padding: 0 6px; border-radius: 8px; font-size: 8pt; font-weight: 700; }
.x1 { background: #e4f2ea; color: #1d6f42; } .x2 { background: #c7e6d3; color: #12532f; } .x3 { background: #1d6f42; color: #fff; } .x0 { background: #f1f2f4; color: #52606d; }
i.t { display: inline-block; width: 7px; height: 7px; border-radius: 50%; margin-left: 2px; vertical-align: 1px; }
i.t.met { background: #2f9e5b; } i.t.missed { background: #e0a030; }
.keyline { font-size: 8.3pt; color: #52606d; margin: 6px 0 0; }
.keyline i.t { margin: 0 3px 0 8px; }
.pb { break-before: page; }
.callout { background: #fff8e6; border: 1px solid #f3dfa8; border-radius: 10px; padding: 11px 14px; break-inside: avoid; }
.small { font-size: 9pt; color: #52606d; }
.foot { margin-top: 18px; font-size: 8pt; color: #9aa5b1; border-top: 1px solid #eef0f2; padding-top: 6px; }
</style></head><body>

<div class="cover">
  <h1>Cellar performance report</h1>
  <div class="sub">How the rewrite made a 200,000-row spreadsheet feel like a blank one</div>
  <div class="meta">Measured November 12, 2026 · 200,000 rows × 20 columns · Intel Core i9-14900KF, 64 GB RAM, Windows 11 · every result checked for correctness</div>
</div>

<div class="cards">
  <div class="card"><div class="big">${fx(ins.x)}</div><div class="what">faster to insert a row</div><div class="ba"><span class="o">${ins.old}</span> → <span class="n">${ins.now}</span></div></div>
  <div class="card"><div class="big">${fx(lookup.x)}</div><div class="what">faster to edit a lookup table</div><div class="ba"><span class="o">${lookup.old}</span> → <span class="n">${lookup.now}</span></div></div>
  <div class="card"><div class="big">${fx(open.x)}</div><div class="what">faster to open an .xlsx file</div><div class="ba"><span class="o">${open.old}</span> → <span class="n">${open.now}</span></div></div>
  <div class="card"><div class="big">${Math.round(mem.x)}×</div><div class="what">less memory</div><div class="ba"><span class="o">${mem.old}</span> → <span class="n">${mem.now}</span></div></div>
</div>

<h2>In one paragraph</h2>
<p>The old Cellar stored every cell as its own little object filed under its row and column number, and kept its formulas in a list that had to be rebuilt whenever rows moved. That works for small sheets, but at 200,000 rows a single inserted row meant renumbering millions of cells and rewriting every formula, which took several seconds and left the app frozen. The new Cellar gives every row and column a permanent ID, so cells never need renumbering. It packs cells into compact blocks, treats a formula filled down a column as one unit, and does file work in the background. Everyday actions on a 200,000-row sheet now take a few milliseconds, which is faster than a person can notice.</p>

<section><h2>Old engine vs new engine</h2>
<div class="cols">
  <div class="box old"><h3>Before <span class="tag">old engine</span></h3><ul>
    <li><b>Cells filed by position.</b> Each cell was a separate object stored under its row and column number (for example, "row 5, column C").</li>
    <li><b>Formulas tracked one by one.</b> Every formula cell was its own node in the calculation graph, so a formula filled down 200,000 rows meant 200,000 separate nodes.</li>
    <li><b>Structural edits rebuilt everything.</b> Inserting, deleting or sorting rows renumbered the cells, rewrote formula text and rebuilt the whole calculation graph.</li>
    <li><b>Big calculations started from scratch.</b> A SUM over 200,000 cells re-added all of them, and a lookup scanned the table on every change.</li>
    <li><b>Files handled on the main thread.</b> Opening and saving ran through a general-purpose library in the same thread as the interface, so the window froze until it finished.</li>
  </ul></div>
  <div class="box new"><h3>After <span class="tag">new engine</span></h3><ul>
    <li><b>Permanent row and column IDs.</b> A cell is filed under IDs that never change. Inserting or sorting rows just reorders a short list of IDs.</li>
    <li><b>Compact column blocks.</b> Cells live in blocks of 4,096 rows of tightly packed numbers, text references and style codes, instead of millions of objects.</li>
    <li><b>Formula groups.</b> A formula filled down a column is stored and calculated as one unit, processed in a tight loop.</li>
    <li><b>Incremental math and indexes.</b> SUMs keep running totals per block, lookups use an index, and SUMIFS-style results are remembered, so a change only redoes what it touches.</li>
    <li><b>Files in the background.</b> Saving runs in a separate process that streams the file and reuses unchanged parts. Opening streams too, and shows the first screen in about 36 ms.</li>
  </ul></div>
</div></section>

<h2>Why the old one was slow, and why the new one is fast</h2>
<div class="why">
  <div class="item"><div class="num">1</div><div><h3>Work grew with the size of the sheet, not the size of the change</h3><p>In the old engine, inserting one row at the top touched every cell below it, all 200,000 rows of them. In the new engine the same insert adds one ID to a list, so the cost doesn't depend on how big the sheet is: 1–3 ms instead of 3.5–12 seconds.</p></div></div>
  <div class="item"><div class="num">2</div><div><h3>Millions of small objects are expensive</h3><p>Each separate cell object costs memory and keeps the JavaScript garbage collector busy. Packing cells into typed blocks cut memory from about 1.4 GB to under 140 MB. Because the data is now laid out sequentially, the processor reads it much faster too.</p></div></div>
  <div class="item"><div class="num">3</div><div><h3>Repeated formulas were treated as unrelated</h3><p>A column of <i>=A2*2</i>, <i>=A3*2</i>, and so on is really one formula repeated. The new engine recognizes this and computes the whole run in one pass, which is why recalculating everything dropped from 20 seconds to under 60 ms.</p></div></div>
  <div class="item"><div class="num">4</div><div><h3>Answers were recomputed instead of remembered</h3><p>Totals, lookups and conditional sums are now kept up to date incrementally. Editing a lookup table no longer forces every VLOOKUP to rescan 200,000 rows: 17 seconds became about 40 ms.</p></div></div>
  <div class="item"><div class="num">5</div><div><h3>Heavy work blocked the window</h3><p>Opening, saving and very large recalculations now run in the background or in small time slices, so the window stays responsive while they work.</p></div></div>
</div>

<section><h2>How we made sure nothing broke</h2>
<p>Speed only counts if the answers stay right. Every change was checked by a <b>differential fuzzer</b>: thousands of random sequences of edits (typing, inserts, deletes, sorts, cut and paste, fills, undo and redo) run on the old and new engines side by side, comparing every cell after every step. It runs 1,200 sequences on every test run and 10,000 longer sequences before a release. Where the two engines disagree, the difference must be explained by a known bug in the old engine where the new one matches Excel. Otherwise it is fixed. This process found and fixed a memory leak and dozens of Excel-compatibility bugs along the way. The project has 1,637 automated tests, and they all pass.</p></section>

<div class="pb"></div>
<section><h2>The headline numbers</h2>
<p class="small">Time for common actions on the 200,000-row mixed sheet (text, lookups and summaries). The scale is logarithmic: each gridline is 10× the one before.</p>
<div class="legend"><b style="background:#e8a59d"></b>Old engine <b style="background:#1d6f42"></b>New engine</div>
${chart}</section>



<section><h2>What's still on the list</h2>
<div class="callout">
<p>Most actions beat their targets. A few are much faster than before but not yet at their goal:</p>
<ul style="margin:4px 0 0; padding-left:17px">
  <li><b>Sorting all 200,000 rows:</b> 0.56–1.4 s (was 11–36 s); the goal is 0.3 s.</li>
  <li><b>Deleting a row:</b> 6–28 ms (was 4–12 s); the goal is 10 ms.</li>
  <li><b>Saving a very large file:</b> about 3 s (was 14 s); the goal is 2 s. Saving again with nothing changed already takes about 30 ms.</li>
  <li><b>Opening the mixed sheet:</b> 4.6 s (was 100 s); the goal is 4 s.</li>
</ul>
</div></section>

<div class="pb"></div>
<h2>Every measurement</h2>
<p class="small"><b>Sheet A:</b> 200,000 × 20 numbers and formulas. <b>Sheet B:</b> 200,000 × 20 with text, lookups and a summary row. Times are medians of repeated runs; "new" means the old app had no equivalent.</p>
<table>
  <thead>
    <tr class="top"><th class="op"></th><th colspan="3">Sheet A · numbers and formulas</th><th colspan="3">Sheet B · text, lookups and summaries</th></tr>
    <tr><th class="op">Action</th><th>Old</th><th>New</th><th>Change</th><th>Old</th><th>New</th><th>Change</th></tr>
  </thead>
  <tbody>${tableRows}</tbody>
</table>
<p class="keyline">Targets from the performance plan:<i class="t met"></i>met <i class="t missed"></i>not met yet. Rows without a dot have no target. * On Sheet B the small edit changes a lookup value, so every row recalculates and is rewritten.<br>Source: bench/results (Cellar benchmark suite v2); the old engine is the frozen pre-rewrite code (src/reference/v1), measured on the same machine and sheets.</p>




</body></html>`

mkdirSync(resolve(root, '.tmp/report'), { recursive: true })
writeFileSync(resolve(root, '.tmp/report/report.html'), html)
console.log('wrote .tmp/report/report.html')
