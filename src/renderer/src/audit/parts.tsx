/** Small pieces the auditing, sort and filter dialogs share. */
import { useEffect, useRef } from 'react'
import { parseSheetRange, type RangeAddress } from '@core/model/address'
import { absoluteRef } from '@core/commands'
import { ICON_SET_SIZES } from '@core/format/conditional'
import type { IconRef } from '@core/model/types'
import { coloredRefs } from '../formula/tokens'
import { drawIcon } from '../grid/render'
import { useDoc } from '../state/doc'
import './audit.css'

export const errorText = (e: unknown): string => (e instanceof Error ? e.message : String(e))
export const activeSheetId = (): string => useDoc.getState().activeSheetId

/** "=Sheet2!$A$1:$B$9" for a range, without the sheet when it is the active one. */
export function rangeText(range: RangeAddress, sheetId = activeSheetId()): string {
  const full = absoluteRef(useDoc.getState().workbook, sheetId, range)
  return sheetId === activeSheetId() ? full.slice(full.lastIndexOf('!') + 1) : full
}

/** A typed range or the name of one. */
export function parsePlace(text: string): { sheetId: string; range: RangeAddress } | null {
  const { workbook: wb, activeSheetId: here } = useDoc.getState()
  let t = text.trim().replace(/^=/, '')
  const name = wb.names.find((n) => n.name.toLowerCase() === t.toLowerCase() && (!n.scopeSheetId || n.scopeSheetId === here))
  if (name) t = name.formula.replace(/^=/, '')
  const p = parseSheetRange(t.replace(/\$/g, ''))
  if (!p) return null
  const sheet = p.sheet ? wb.getSheetByName(p.sheet) : wb.getSheet(here)
  return sheet ? { sheetId: sheet.id, range: p.range } : null
}

/** A formula for a name: references without a sheet mean the active one, as Excel fills them in. */
export function qualifyRefs(text: string): string {
  if (!text.trim().startsWith('=')) return text
  const { workbook: wb, activeSheetId: here } = useDoc.getState()
  let out = text
  for (const { token } of [...coloredRefs(text)].sort((a, b) => b.token.start - a.token.start)) {
    if (token.sheet || !token.range) continue
    const full = absoluteRef(wb, here, token.range)
    out = out.slice(0, token.start) + full.slice(0, full.lastIndexOf('!') + 1) + out.slice(token.start)
  }
  return out
}

/**
 * Range boxes of a modeless dialog: what is selected on the grid goes into the box used last.
 * `const pick = useRangePicker(); <input {...pick(value, setValue)} />`
 */
export function useRangePicker(): (value: string, set: (v: string) => void) => React.InputHTMLAttributes<HTMLInputElement> {
  const target = useRef<((v: string) => void) | null>(null)
  useEffect(() => useDoc.subscribe((s, prev) => {
    if (s.selection === prev.selection || s.activeSheetId !== prev.activeSheetId || !target.current) return
    target.current(rangeText(s.selection.ranges[s.selection.ranges.length - 1]))
  }), [])
  return (value, set) => ({
    value, spellCheck: false, className: 'mono',
    onFocus: () => { target.current = set },
    onChange: (e) => set((e.target as HTMLInputElement).value)
  })
}

/** An icon of an icon set, as the grid draws it. */
export function IconGlyph({ icon, size = 14 }: { icon: IconRef; size?: number }): React.JSX.Element {
  const ref = useRef<HTMLCanvasElement>(null)
  useEffect(() => {
    const c = ref.current
    const ctx = c?.getContext('2d')
    if (!c || !ctx || icon.id === undefined) return
    const dpr = window.devicePixelRatio || 1
    c.width = c.height = size * dpr
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
    ctx.clearRect(0, 0, size, size)
    drawIcon(ctx, icon.set, icon.id, ICON_SET_SIZES[icon.set] ?? 3, 0, 0, size)
  }, [icon.set, icon.id, size])
  return <canvas ref={ref} className="icon-glyph" style={{ width: size, height: size }} aria-hidden="true" />
}
export const iconName = (i: IconRef): string => (i.id === undefined ? 'No Icon' : `Icon ${i.id + 1} of ${ICON_SET_SIZES[i.set] ?? 3}`)

/** Pick one look: a fill or font colour, or an icon. */
export function LookChip({ by, value, active, onClick }: { by: 'cell' | 'font' | 'icon'; value: string | IconRef | null; active?: boolean; onClick: () => void }): React.JSX.Element {
  const none = by === 'cell' ? 'No Fill' : by === 'font' ? 'Automatic' : 'No Icon'
  const label = value === null ? none : typeof value === 'string' ? value : iconName(value)
  return (
    <button type="button" className={`look-chip ${active ? 'active' : ''}`} aria-pressed={!!active} title={label} aria-label={label} onClick={onClick}>
      {value === null ? <span className="look-none">{none}</span>
        : typeof value === 'string' ? (by === 'cell' ? <span className="look-fill" style={{ background: value }} /> : <span className="look-font" style={{ color: value }}>A</span>)
          : <IconGlyph icon={value} />}
    </button>
  )
}
