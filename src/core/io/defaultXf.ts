import { elements } from './ooxml'

/** ExcelJS ignores style index zero. Materialize a nontrivial Normal XF at a nonzero index. */
export function materializeDefaultXf(styles: string): { styles: string; index?: number } {
  const list = elements(styles, 'cellXfs')[0], xfs = elements(list?.body ?? '', 'xf'), zero = xfs[0]
  if (!list || !zero) return { styles }
  const nonzero = ['fontId', 'fillId', 'borderId', 'numFmtId'].some(k => Number(zero.attrs[k] ?? 0) !== 0)
  const font = elements(elements(styles, 'fonts')[0]?.body ?? '', 'font')[0]?.body ?? ''
  if (!nonzero && !zero.body.trim() && !/<(?:[\w.-]+:)?(?:b|i|strike|u|vertAlign)\b/.test(font)) return { styles }
  const prefix = /^<([\w.-]+:)?cellXfs/.exec(list.source)?.[1] ?? ''
  return { styles: styles.replace(list.source, () => `<${prefix}cellXfs count="${xfs.length + 1}">${list.body}${zero.source}</${prefix}cellXfs>`), index: xfs.length }
}
/** Only for ExcelJS's private load package; preserve original XML for signatures and raw caches. */
export function materializeDefaultReferences(xml: string, index: number): string {
  return xml.replace(/<(?:[\w.-]+:)?(?:c|row|col)\b[^>]*>/g, tag => {
    const col = /^<(?:[\w.-]+:)?col\b/.test(tag), attr = col ? 'style' : 's'
    const re = new RegExp(`\\s${attr}="0"`)
    if (re.test(tag)) return tag.replace(re, ` ${attr}="${index}"`)
    if (/^<(?:[\w.-]+:)?c\b/.test(tag) && !/\ss=/.test(tag)) return tag.replace(/\s*\/?>$/, end => ` s="${index}"${end}`)
    return tag
  })
}
