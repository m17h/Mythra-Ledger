/** Finds the runs of formatted texts while cells are written (also runs in the io-host: keep it small). */
import { kidsNamed, local, mergeFormat, parseEl, serialize, type El } from './xml'

/** What the block writer needs to put runs back (plain data, sent to the io-host). */
export interface RichTexts {
  /** [text, mark, content of <is>, font at import] */
  texts: [string, number, string, string][]
  /** [style id, mark, font now] */
  styles: [number, number, string][]
}

/** Looks up the runs of a cell; undefined when its text is no longer the formatted one. */
export function richLookup(r: RichTexts | undefined): ((styleId: number, text: string) => string | undefined) | undefined {
  if (!r) return undefined
  const styles = new Map(r.styles.map(([id, mark, font]) => [id, { mark, font }]))
  const texts = new Map(r.texts.map(([text, mark, xml, font]) => [`${mark} ${text}`, { xml, font }]))
  return (styleId, text) => {
    const s = styles.get(styleId)
    const t = s && texts.get(`${s.mark} ${text}`)
    return t && (t.font === s.font ? t.xml : applyFont(t.xml, t.font, s.font))
  }
}

/** Formatting the whole cell afterwards formats every run, as in Excel. */
function applyFont(xml: string, was: string, now: string): string {
  try {
    const run = (x: string) => parseEl(x.replace(/<name\b/, '<rFont').replace(/^<font/, '<rPr').replace(/<\/font>$/, '</rPr>'))
    const w = run(was), n = run(now)
    const root = parseEl(`<is>${xml}</is>`)
    for (const r of kidsNamed(root, 'r')) {
      const at = r.kids.findIndex((k) => typeof k === 'object' && local(k.name) === 'rPr')
      if (at >= 0) r.kids[at] = mergeFormat(r.kids[at] as El, w, n) // a run without one uses the cell font
    }
    return root.kids.map((k) => (typeof k === 'object' ? serialize(k) : k)).join('')
  } catch {
    return xml
  }
}
