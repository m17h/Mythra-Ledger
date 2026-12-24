/** One object as the sheet shows it, in the coordinates of its pane. Drawn again only when it changes. */
import { memo, useMemo } from 'react'
import type { Workbook } from '@core/model/workbook'
import { outline, pathData } from '@core/shapes/geometry'
import { objectHtml } from '@core/shapes/controls'
import { NO_LIVE, type LiveData } from '@core/shapes/live'
import type { Place, Placed } from '@core/shapes/place'
import { imageHtml, type CellsPicture, type ShapeContext } from '@core/shapes/render'
import type { ShapeDef, ShapeText } from '@core/shapes/types'
import { ChartObject } from '../charts/ChartObject'
import { SlicerBox } from '../slicers/SlicerBox'
import { TextEditor } from './TextEditor'

export interface ItemProps {
  wb: Workbook
  sheetId: string
  item: Placed
  zoom: number
  /** Where the pane's coordinates start on the sheet. */
  ox: number
  oy: number
  version: number
  ctx: ShapeContext
  /** Only for objects that show something of cells. */
  live?: LiveData
  cells?: CellsPicture
  /** The only selected object. */
  chosen: boolean
  selected: boolean
  dragging: boolean
  /** The sheet is behind it, no other object. */
  open: boolean
  editing: { typed?: string; all?: boolean; at?: { x: number; y: number } } | null
  onText: (s: ShapeDef, text: ShapeText) => void
}
const r2 = (n: number) => Math.round(n * 100) / 100
const samePlace = (a: Place, b: Place) => a.x === b.x && a.y === b.y && a.w === b.w && a.h === b.h && a.rot === b.rot && a.flipH === b.flipH && a.flipV === b.flipV

/** Lines are thin and frames are empty: where the pointer finds them. */
function hitPath(s: ShapeDef, w: number, h: number, zoom: number): React.JSX.Element | null {
  if (s.kind === 'other' || s.kind === 'slicer' || (s.kind === 'control' && s.control?.type !== 'groupBox')) return null
  const o = outline(s.geom ?? { preset: 'rect' }, w, h), d = o.paths.filter((p) => p.stroke).map((p) => pathData(p.segs)).join('')
  const flip = s.flipH || s.flipV ? `translate(${s.flipH ? r2(w) : 0} ${s.flipV ? r2(h) : 0}) scale(${s.flipH ? -1 : 1} ${s.flipV ? -1 : 1})` : undefined
  return <svg className="obj-hit" width={r2(w)} height={r2(h)}><path d={d} transform={flip} strokeWidth={r2((s.kind === 'line' ? 12 : 8) / zoom)} /></svg>
}

export const ObjectItem = memo(function ObjectItem(p: ItemProps): React.JSX.Element {
  const { ref, place } = p.item, { zoom } = p, w = place.w / zoom, h = place.h / zoom, o = ref.obj
  const shape = ref.kind === 'shape' ? ref.obj : null, edited = p.editing && shape ? { ...shape, flipH: place.flipH, flipV: place.flipV } : null
  const html = useMemo(() => {
    if (ref.kind === 'chart' || shape?.slicer) return ''
    if (ref.kind === 'image') return imageHtml(ref.obj, w, h, p.ctx.theme, place, p.cells)
    return objectHtml(p.editing ? { ...ref.obj, text: undefined, textLink: undefined } : ref.obj, { w, h, flipH: place.flipH, flipV: place.flipV }, p.ctx, p.live ?? NO_LIVE)
  }, [ref.obj, w, h, place.flipH, place.flipV, p.ctx, p.live, p.cells, !!p.editing]) // eslint-disable-line react-hooks/exhaustive-deps
  const link = 'link' in o ? o.link : undefined
  return (
    <div
      className={`obj obj-${ref.kind}${shape ? ` obj-${shape.kind}` : ''}${shape?.control ? ` ctl-${shape.control.type}` : ''}${p.selected ? ' selected' : ''}${p.dragging ? ' dragging' : ''}${p.open ? ' open' : ''}${link && !p.selected ? ' linked' : ''}`}
      data-oid={o.id} role={shape?.slicer ? 'group' : 'img'} aria-label={o.alt || o.name || undefined} title={link && !p.selected ? link.tooltip || link.target.replace(/^#/, '') : undefined}
      style={{ left: r2(place.x - p.ox), top: r2(place.y - p.oy), width: r2(place.w), height: r2(place.h), transform: place.rot ? `rotate(${r2(place.rot)}deg)` : undefined }}
    >
      {ref.kind === 'chart' ? (
        <ChartObject wb={p.wb} sheetId={p.sheetId} chart={ref.obj} pxWidth={place.w} pxHeight={place.h} zoom={zoom} version={p.version} selected={p.chosen} />
      ) : shape?.slicer ? (
        <div className="obj-body" style={{ width: r2(w), height: r2(h), transform: zoom === 1 ? undefined : `scale(${zoom})` }}>
          <SlicerBox sheetId={p.sheetId} shape={shape} view={shape.slicer} data={p.live?.slicers?.[shape.slicer.cache]} w={w} h={h} zoom={zoom} ctx={p.ctx} selected={p.selected} />
        </div>
      ) : (
        <div className="obj-body" style={{ width: r2(w), height: r2(h), transform: zoom === 1 ? undefined : `scale(${zoom})` }}>
          <div className="obj-drawn" dangerouslySetInnerHTML={{ __html: html }} />
          {shape && hitPath({ ...shape, flipH: place.flipH, flipV: place.flipV }, w, h, zoom)}
          {edited && <TextEditor shape={forEditor(edited)} w={w} h={h} ctx={p.ctx} typed={p.editing!.typed} all={p.editing!.all} at={p.editing!.at} onDone={(text) => p.onText(shape!, text)} />}
        </div>
      )}
    </div>
  )
}, (a, b) => a.wb === b.wb && a.sheetId === b.sheetId && a.item.ref.obj === b.item.ref.obj && samePlace(a.item.place, b.item.place) && a.zoom === b.zoom && a.ox === b.ox && a.oy === b.oy &&
  (a.item.ref.kind !== 'chart' || a.version === b.version) && a.ctx === b.ctx && a.live === b.live && a.cells === b.cells && a.chosen === b.chosen && a.selected === b.selected && a.dragging === b.dragging && a.open === b.open && a.editing === b.editing && a.onText === b.onText)

/** Captions of controls stand beside their marks. */
function forEditor(s: ShapeDef): ShapeDef {
  const t = s.control?.type
  if (!t) return s
  const text: ShapeText = { ...(s.text ?? { paras: [{ runs: [] }] }), look: { size: 8, font: 'Segoe UI', color: '#000000', ...s.text?.look } }
  return { ...s, geom: undefined, text: { ...text, insets: t === 'checkBox' || t === 'optionButton' ? [20, 0, 3, 0] : t === 'groupBox' ? [11, 0, 11, 0] : t === 'button' ? [3, 3, 3, 3] : [3, 2, 3, 2], anchor: t === 'label' || t === 'groupBox' ? undefined : 'middle' } }
}
