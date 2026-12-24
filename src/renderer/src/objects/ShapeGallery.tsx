/** The gallery of Insert › Shapes (and Change Shape), and the smaller ones of the Shape Format tab. */
import { useRef, useState } from 'react'
import { ChevronDown, CaseUpper, Shapes } from 'lucide-react'
import { chartColor } from '@core/charts/colors'
import { outline, pathData } from '@core/shapes/geometry'
import { newShape, SHAPE_GALLERY, shapeLabel, WORDART } from '@core/shapes/make'
import { lookCss } from '@core/shapes/render'
import type { ShapeLine, TextLook } from '@core/shapes/types'
import { useDoc } from '../state/doc'
import { useMemo } from 'react'
import { usePresence } from '../motion/presence'
import { FloatingLayer } from '../toolbar/controls'
import { insertWordArt, startTool, toolFor } from './insert'
import { cssObject } from './TextEditor'

const FREE: Record<string, string> = { freeform: 'M1 14L4 3L10 7L16 2L14 13L8 10Z', scribble: 'M1 11C4 0 7 3 6 8C5 14 10 14 11 7C12 2 15 3 17 6' }
const icons = new Map<string, React.JSX.Element>()
/** A preset as a small drawing. */
export function ShapeIcon({ id }: { id: string }): React.JSX.Element {
  let el = icons.get(id)
  if (!el) {
    const W = 18, H = id === 'textBox' ? 14 : 15
    let body: React.ReactNode
    if (FREE[id]) body = <path d={FREE[id]} />
    else {
      const s = newShape(id), geom = s?.geom ?? { preset: id }, callout = /[Cc]allout/.test(id) && !/ArrowCallout/.test(id), w = callout ? W - 3 : W, h = callout ? H - 4 : H, line = s?.line as ShapeLine | undefined, two = /[Cc]onnector|^line$/.test(geom.preset ?? '')
      body = <>{outline(geom, w, h).paths.filter((p) => p.stroke || p.fill !== 'none').map((p, i) => <path key={i} d={pathData(p.segs)} />)}{two && line?.end && <path d={`M${w - 4} ${h - 1}L${w} ${h}L${w - 1} ${h - 4}`} />}{two && line?.start && <path d="M4 1L0 0L1 4" />}{id === 'textBox' && <path d="M6 4.5H12M9 4.5V10" />}</>
    }
    icons.set(id, (el = <svg width={W} height={H} fill="none" stroke="currentColor" strokeWidth={1} strokeLinejoin="round" aria-hidden="true">{body}</svg>))
  }
  return el
}

export function ShapeGallery({ onPick, only }: { onPick: (id: string) => void; /** Without lines and tools (Change Shape). */ only?: boolean }): React.JSX.Element {
  return (
    <div className="shape-gallery" role="dialog" aria-label="Shapes">
      {SHAPE_GALLERY.filter(([name]) => !only || name !== 'Lines').map(([name, list]) => (
        <div key={name}>
          <h4>{name}</h4>
          <div className="tiles">{list.filter((id) => !only || id !== 'textBox').map((id) => <button key={id} title={shapeLabel(id)} aria-label={shapeLabel(id)} onMouseDown={(e) => e.preventDefault()} onClick={() => onPick(id)}><ShapeIcon id={id} /></button>)}</div>
        </div>
      ))}
    </div>
  )
}

type Icon = React.ComponentType<{ size?: number; strokeWidth?: number }>
/** A ribbon button that opens something of its own. */
export function RPopup({ icon: I, label, large, showLabel, disabled, title, bar, children }: { icon: Icon; label: string; large?: boolean; showLabel?: boolean; disabled?: boolean; title?: string; /** Colour shown under the icon. */ bar?: string | null; children: (close: () => void) => React.ReactNode }): React.JSX.Element {
  const [open, setOpen] = useState(false), shown = usePresence(open), ref = useRef<HTMLButtonElement>(null)
  return (
    <>
      <button ref={ref} className={`rb-btn rb-dropdown ${large ? 'rb-large' : ''}`} disabled={disabled} aria-label={label} aria-haspopup="dialog" aria-expanded={open} title={title ?? label} onMouseDown={(e) => e.preventDefault()} onClick={() => setOpen(!open)}>
        {bar === undefined ? <I size={large ? 22 : 16} strokeWidth={1.75} /> : <span className="rb-icon-wrap"><I size={14} strokeWidth={1.75} /><span className="rb-color-bar" style={{ background: bar ?? 'transparent' }} /></span>}
        {(large || showLabel) && <span className="rb-label">{label}</span>}
        <ChevronDown size={10} className="rb-caret" />
      </button>
      {shown.mounted && <FloatingLayer anchor={ref} onClose={() => setOpen(false)} closing={shown.closing} maxHeight={580}>{children(() => setOpen(false))}</FloatingLayer>}
    </>
  )
}
export const ShapesButton = (): React.JSX.Element => (
  <RPopup icon={Shapes} label="Shapes" large title="Shapes: choose one, then draw it on the sheet by dragging">{(close) => <ShapeGallery onPick={(id) => { close(); startTool(toolFor(id)) }} />}</RPopup>
)
export function WordArtGallery({ onPick }: { onPick: (l: TextLook) => void }): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme.colors)
  const list = useMemo(() => WORDART.map(([name, l]) => ({ name, l, css: cssObject(lookCss(l, theme)) })), [theme])
  return <div className="wordart-gallery" role="dialog" aria-label="WordArt">{list.map(({ name, l, css }) => <button key={name} title={name} aria-label={name} onMouseDown={(e) => e.preventDefault()} onClick={() => onPick(l)}><span style={{ ...css, ...(l.color === 'bg1' && !l.outline ? { color: '#888' } : {}) }}>A</span></button>)}</div>
}
export const WordArtButton = (): React.JSX.Element => <RPopup icon={CaseUpper} label="WordArt" showLabel title="WordArt: large decorative text">{(close) => <WordArtGallery onPick={(l) => { close(); insertWordArt(l) }} />}</RPopup>

export interface QuickLook { name: string; fill: string; line: string; text: string }
const COLORS = ['tx1', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'], NAME = (c: string) => (c === 'tx1' ? 'Black, Dark 1' : `Accent ${c.slice(6)}`)
/** Ready-made looks: outlines, light fills, full colours. */
export const QUICK_LOOKS: QuickLook[] = [
  ...COLORS.map((c) => ({ name: `Colored Outline - ${NAME(c)}`, fill: 'bg1', line: c, text: 'tx1' })),
  ...COLORS.map((c) => ({ name: `Light Fill - ${NAME(c)}`, fill: `${c} lumMod:20000 lumOff:80000`, line: `${c} lumMod:60000 lumOff:40000`, text: 'tx1' })),
  ...COLORS.map((c) => ({ name: `Colored Fill - ${NAME(c)}`, fill: c, line: `${c} shade:15000`, text: 'bg1' }))
]
export function QuickLooks({ onPick }: { onPick: (l: QuickLook) => void }): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme.colors), css = (c: string) => chartColor(c, theme)
  return <div className="shape-looks" role="dialog" aria-label="Shape styles">{QUICK_LOOKS.map((l) => <button key={l.name} title={l.name} aria-label={l.name} style={{ background: css(l.fill), border: `1.5px solid ${css(l.line)}`, color: css(l.text) }} onMouseDown={(e) => e.preventDefault()} onClick={() => onPick(l)}>Abc</button>)}</div>
}
