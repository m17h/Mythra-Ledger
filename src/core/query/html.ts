/**
 * The tables of a web page, read as text only: no script runs, no style applies, nothing the page
 * names is loaded. Tolerant like browsers are: end tags may be missing, tables may be nested.
 */

export interface HtmlTable { title: string; /** The first row is made of headings. */ headers: boolean; rows: string[][] }

const NAMED: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', ndash: '–', mdash: '—', lsquo: '‘', rsquo: '’', ldquo: '“', rdquo: '”', bull: '•', middot: '·', hellip: '…', euro: '€', pound: '£', yen: '¥', cent: '¢', copy: '©', reg: '®', trade: '™', deg: '°', plusmn: '±', times: '×', divide: '÷', minus: '−', frac12: '½', frac14: '¼', frac34: '¾', sup2: '²', sup3: '³', micro: 'µ', szlig: 'ß', auml: 'ä', ouml: 'ö', uuml: 'ü', Auml: 'Ä', Ouml: 'Ö', Uuml: 'Ü', eacute: 'é', egrave: 'è', ecirc: 'ê', agrave: 'à', aacute: 'á', acirc: 'â', ccedil: 'ç', ntilde: 'ñ', iacute: 'í', oacute: 'ó', uacute: 'ú', aring: 'å', oslash: 'ø', aelig: 'æ', shy: '', zwnj: '', thinsp: ' ', ensp: ' ', emsp: ' ' }
export const decodeEntities = (s: string): string =>
  s.replace(/&(?:#(\d{1,7})|#[xX]([\da-fA-F]{1,6})|([A-Za-z][A-Za-z\d]{1,30}));?/g, (all, dec?: string, hex?: string, name?: string) => {
    if (name) return Object.hasOwn(NAMED, name) ? NAMED[name] : all
    const n = dec ? Number(dec) : parseInt(hex!, 16)
    return n > 0 && n <= 0x10ffff && !(n >= 0xd800 && n < 0xe000) ? String.fromCodePoint(n) : '\ufffd'
  })

const squeeze = (s: string): string => decodeEntities(s).replace(/[\s\u00a0]+/g, ' ').trim()
/** Elements whose contents are no text of the page. */
const SKIP = new Set(['script', 'style', 'noscript', 'template', 'svg', 'textarea', 'select', 'iframe', 'object', 'head'])
const BREAKS = new Set(['br', 'p', 'div', 'li', 'tr', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6'])
const MAX_SPAN = 1000, MAX_CELLS = 5_000_000

interface Open { rows: { text: string; head: boolean; colspan: number; rowspan: number }[][]; cell: { text: string; head: boolean; colspan: number; rowspan: number } | null; caption: string | null; inCaption: boolean; before: string; id: string }

export function htmlTables(html: string): HtmlTable[] {
  const done: { table: Open; at: number }[] = [], stack: Open[] = []
  let heading = '', inHeading = false, order = 0
  const places = new Map<Open, number>()
  const say = (text: string) => {
    const t = stack[stack.length - 1]
    if (t?.inCaption) t.caption = (t.caption ?? '') + text
    else if (t?.cell) t.cell.text += text
    else if (!t && inHeading) heading += text
  }
  const tag = /<!--[\s\S]*?(?:-->|$)|<![^>]*>|<\?[^>]*>|<(\/?)([a-zA-Z][^\s/>]*)((?:[^>"']|"[^"]*"|'[^']*')*)>/g
  let from = 0
  for (let m = tag.exec(html); m; m = tag.exec(html)) {
    if (m.index > from) say(html.slice(from, m.index))
    from = tag.lastIndex
    if (!m[2]) continue
    const name = m[2].toLowerCase(), close = m[1] === '/', attrs = m[3]
    const get = (a: string) => { const x = new RegExp(`\\s${a}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+))`, 'i').exec(attrs); return x ? decodeEntities(x[1] ?? x[2] ?? x[3]) : '' }
    if (!close && SKIP.has(name) && !/\/\s*$/.test(attrs)) {
      const end = new RegExp(`</${name}\\s*>`, 'gi')
      end.lastIndex = from
      const e = end.exec(html)
      // A page without <head> end is still read.
      if (e) from = tag.lastIndex = end.lastIndex
      else if (name !== 'head') break
      continue
    }
    if (/^h[1-6]$/.test(name) && !stack.length) { if (!close) heading = ''; inHeading = !close }
    const t = stack[stack.length - 1]
    if (name === 'table') {
      if (close) { if (t) { stack.pop(); done.push({ table: t, at: places.get(t)! }); const outer = stack[stack.length - 1]; if (outer?.cell) outer.cell.text += ' ' } }
      else { const open: Open = { rows: [], cell: null, caption: null, inCaption: false, before: squeeze(heading), id: get('aria-label') || get('id') }; places.set(open, order++); stack.push(open) }
      continue
    }
    if (!t) continue
    if (name === 'caption') t.inCaption = !close
    else if (name === 'tr') { t.cell = null; if (!close) t.rows.push([]) }
    else if (name === 'td' || name === 'th') {
      if (close) { t.cell = null; continue }
      if (!t.rows.length) t.rows.push([])
      const span = (a: string) => Math.min(MAX_SPAN, Math.max(1, Math.floor(Number(get(a))) || 1))
      t.cell = { text: '', head: name === 'th', colspan: span('colspan'), rowspan: span('rowspan') }
      t.rows[t.rows.length - 1].push(t.cell)
    } else if (BREAKS.has(name)) say(' ')
  }
  for (const t of stack) done.push({ table: t, at: places.get(t)! })
  let cells = 0
  return done.sort((a, b) => a.at - b.at).flatMap(({ table: t }): HtmlTable[] => {
    const grid: string[][] = [], heads: boolean[] = []
    t.rows.filter((r) => r.length).forEach((r, y) => {
      grid[y] ??= []
      heads[y] = r.every((c) => c.head)
      let x = 0
      for (const c of r) {
        while (grid[y][x] !== undefined) x++
        const text = squeeze(c.text)
        if ((cells += c.colspan * c.rowspan) > MAX_CELLS) return
        for (let dy = 0; dy < c.rowspan; dy++) for (let dx = 0; dx < c.colspan; dx++) (grid[y + dy] ??= [])[x + dx] = text
        x += c.colspan
      }
    })
    const rows = grid.slice(0, Math.max(heads.length, 0)), width = rows.reduce((n, r) => Math.max(n, r.length), 0)
    if (!width) return []
    return [{ title: squeeze(t.caption ?? '') || t.id || t.before, headers: heads[0] === true && rows.length > 1, rows: rows.map((r) => Array.from({ length: width }, (_, i) => r[i] ?? '')) }]
  })
}
