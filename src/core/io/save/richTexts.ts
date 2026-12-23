/** Finds the runs of formatted texts while cells are written (also runs in the io-host: keep it small). */
import { textPrint } from '../../model/richText'
import { escapeXml } from '../ooxml'
import { encodeXString } from '../strings'

export interface RichTexts {
  /** [style id, fingerprint of the text, [start, <rPr> or empty] per run, phonetic XML] */
  styles: [number, string, [number, string][], string][]
}

const piece = (t: string) => `<t xml:space="preserve">${escapeXml(encodeXString(t))}</t>`

/** The content of <is> for a formatted text; undefined when the cell's text is another one. */
export function richLookup(r: RichTexts | undefined): ((styleId: number, text: string) => string | undefined) | undefined {
  if (!r) return undefined
  const styles = new Map(r.styles.map((s) => [s[0], s]))
  return (styleId, text) => {
    const s = styles.get(styleId)
    if (!s || s[1] !== textPrint(text)) return undefined
    const runs = s[2]
    return (runs.length ? runs.map(([at, pr], i) => `<r>${pr}${piece(text.slice(at, runs[i + 1]?.[0] ?? text.length))}</r>`).join('') : piece(text)) + s[3]
  }
}
