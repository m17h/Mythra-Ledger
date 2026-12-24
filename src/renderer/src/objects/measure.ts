/** How much room the text of a shape needs, measured in the window. */
import { DEFAULT_INSETS, parasHtml, textBoxOf, textStyle, type ShapeContext } from '@core/shapes/render'
import type { Place } from '@core/shapes/place'
import type { ShapeDef, ShapeText } from '@core/shapes/types'

function sizeOf(s: ShapeDef, t: ShapeText, w: number, h: number, ctx: ShapeContext): { w: number; h: number } {
  const st = textStyle(s, t, w, h, ctx), box = document.createElement('div'), hold = document.createElement('div')
  hold.style.cssText = 'position:fixed;left:-20000px;top:0;visibility:hidden;contain:layout'
  box.style.cssText = st.box
  box.innerHTML = `<div style="${st.block.replace(/"/g, '&quot;')}">${parasHtml(t, ctx)}</div>`
  hold.append(box)
  document.body.append(hold)
  const e = box.firstElementChild as HTMLElement, out = { w: e.offsetWidth, h: e.offsetHeight }
  hold.remove()
  return out
}

/** After its text changed: the size of a shape that grows with it, or the scale of text that shrinks into its shape. */
export function fitText(s: ShapeDef, text: ShapeText, place: Place, ctx: ShapeContext): { text: ShapeText; size?: { w: number; h: number } } {
  const [l, t, r, b] = text.insets ?? DEFAULT_INSETS, side = text.turn === 'left' || text.turn === 'right'
  const box = textBoxOf(s, place.w, place.h)
  if (text.fit === 'text') {
    const room = (side ? box.w : box.h) - (side ? l + r : t + b)
    let scale = 1
    for (; scale > 0.25; scale -= 0.075) if (sizeOf(s, { ...text, scale }, place.w, place.h, ctx).h <= room + 1) break
    const { scale: _was, ...rest } = text
    return { text: scale < 1 ? { ...rest, scale: Math.round(scale * 1000) / 1000 } : rest }
  }
  if (text.fit !== 'shape') return { text }
  const need = sizeOf(s, text, place.w, place.h, ctx), high = need.h + (side ? l + r : t + b), wide = need.w + (side ? t + b : l + r)
  // What the outline keeps for itself grows in proportion.
  const kx = box.w ? place.w / box.w : 1, ky = box.h ? place.h / box.h : 1
  const size = side ? { w: high * kx, h: text.wrap === false ? wide * ky : place.h } : { w: text.wrap === false ? wide * kx : place.w, h: high * ky }
  return { text, size: { w: Math.ceil(size.w), h: Math.ceil(size.h) } }
}
