/** Format pane for shapes, pictures and several objects at once, and the Selection Pane: docked at the right. */
import { useEffect, useRef } from 'react'
import { X } from 'lucide-react'
import type { ImageDef } from '@core/model/types'
import { parseSheetRange } from '@core/model/address'
import { boundsOf, type ObjectRef } from '@core/shapes/place'
import { DEFAULT_INSETS } from '@core/shapes/render'
import { PATTERNS } from '@core/shapes/patterns'
import { WARPS } from '@core/shapes/warp'
import type { ArrowSize, ArrowType, Placement, ShapeDef, ShapeEffects, ShapeFill, ShapeGlow, ShapeLine, ShapeReflection, ShapeShadow, ShapeText } from '@core/shapes/types'
import { MOTION, motionState, usePresentValue } from '../motion/presence'
import { focusGrid } from '../grid/controller'
import { Check, Choice, ColorField, NumberField, Section, Slider, TextField } from '../charts/fields'
import { useCharts } from '../charts/state'
import { canTurn, changeParts, changePlaces, changeShapes, formatTextBox, hasText, placementNow, selectedParts, selectedPlaces, setPlacement } from './objectEdit'
import { SelectionPaneBody } from './SelectionPane'
import { changeEffects, changeLine, DASHES, SHADOWS } from './ShapeTabs'
import { useObjects, useSelectedObjects } from './state'
import '../charts/charts.css'

/** Both panes of this file; the chart's own Format pane takes the place while it is open. */
export function ObjectPane(): React.JSX.Element | null {
  const pane = useObjects((s) => s.pane), sel = useSelectedObjects(), chartPane = useCharts((s) => s.pane), onlyChart = sel?.refs.length === 1 && sel.refs[0].kind === 'chart'
  const want = pane === 'selection' ? 'selection' : pane === 'format' && sel && !(onlyChart && chartPane) ? 'format' : null
  const shown = usePresentValue(want, MOTION.base)
  if (!shown.value) return null
  return (
    <aside className="pv-pane chart-pane" data-motion="slide-right" data-state={motionState(shown.closing)} inert={shown.closing} aria-label={shown.value === 'selection' ? 'Selection pane' : 'Format object'} onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape') { e.preventDefault(); focusGrid() } }}>
      {shown.value === 'selection' ? <SelectionPaneBody /> : sel ? <FormatBody refs={sel.refs} /> : null}
    </aside>
  )
}

const percent = (v: number | undefined) => Math.round((v ?? 0) * 100), part = (v: number) => (v ? v / 100 : undefined)
const cm = (px: number) => Math.round((px / 96) * 2.54 * 100) / 100, px = (c: number) => (c / 2.54) * 96

function FormatBody({ refs }: { refs: ObjectRef[] }): React.JSX.Element {
  const lead = refs[refs.length - 1], parts = selectedParts(), body = useRef<HTMLDivElement>(null), section = useObjects((s) => s.section)
  const drawn = parts.filter((r) => r.kind === 'shape' && (r.obj.kind === 'shape' || r.obj.kind === 'line')) as { obj: ShapeDef }[], shape = drawn.at(-1)?.obj, area = drawn.filter((r) => r.obj.kind === 'shape').at(-1)?.obj
  const image = parts.filter((r) => r.kind === 'image').at(-1)?.obj as ImageDef | undefined, control = parts.find((r) => r.kind === 'shape' && r.obj.kind === 'control')?.obj as ShapeDef | undefined
  const lined = shape ?? image, text = parts.filter(hasText).at(-1)?.obj as ShapeDef | undefined
  useEffect(() => {
    if (!section) return
    body.current?.querySelector(`[data-section="${section}"]`)?.scrollIntoView({ block: 'start' })
    body.current?.querySelector<HTMLElement>(`[data-section="${section}"] textarea`)?.focus()
    useObjects.setState({ section: undefined })
  }, [section])
  const title = refs.length > 1 ? `Format ${refs.length} Objects` : lead.kind === 'image' ? 'Format Picture' : lead.kind === 'chart' ? 'Format Chart Object' : lead.obj.kind === 'group' ? 'Format Group' : lead.obj.kind === 'control' ? 'Format Control' : lead.obj.slicer ? (lead.obj.slicer.level ? 'Format Timeline' : 'Format Slicer') : lead.obj.kind === 'other' ? 'Format Object' : 'Format Shape'
  return (
    <>
      <div className="pv-pane-head"><span>{title}</span><button className="icon-btn" aria-label="Close" title="Close" onClick={() => { useObjects.setState({ pane: null }); focusGrid() }}><X size={15} /></button></div>
      <div className="pv-pane-body chart-pane-body" ref={body} key={lead.obj.id}>
        {lead.kind === 'shape' && lead.obj.kind === 'other' && <p className="cf-note">{lead.obj.other?.what ?? 'This object'} is shown as far as this app can draw it. The file keeps it as it is.</p>}
        {area && <FillPart fill={area.fill} />}
        {!area && control && ['checkBox', 'optionButton', 'label'].includes(control.control!.type) && <FillPart fill={control.fill} plain />}
        {lined && <LinePart line={lined.line} ends={shape?.kind === 'line' || (!!shape && !shape.fill)} />}
        {lined && <ShadowPart shadow={lined.shadow} />}
        {lined && <EffectsPart now={lined} />}
        {image && <PicturePart im={image} />}
        {text && (text.kind === 'shape' || control) && <TextPart s={text} />}
        <SizePart refs={refs} />
        <PropertiesPart refs={refs} />
        {refs.length === 1 && <div data-section="alt"><Section title="Alt Text">
          <textarea key={lead.obj.alt ?? ''} className="dlg-textarea" rows={3} aria-label="Description" placeholder="Describe the object for people who cannot see it" defaultValue={lead.obj.alt ?? ''} onBlur={(e) => { const t = e.target.value.trim(); if (t !== (lead.obj.alt ?? '')) changeParts('Alt text', () => ({ alt: t || undefined }), [lead]) }} />
        </Section></div>}
      </div>
    </>
  )
}

const SHORT: Record<string, string> = { lt: 'Light ', dk: 'Dark ', nar: 'Narrow ', wd: 'Wide ', sm: 'Small ', lg: 'Large ', dash: 'Dashed ' }
const patternLabel = (id: string): string => (id.startsWith('pct') ? `${id.slice(3)}%` : id.replace(/^(lt|dk|nar|wd|sm|lg|dash)(?=[A-Z])/, (m) => SHORT[m]).replace(/Horz|horz/, 'horizontal').replace(/Vert|vert/, 'vertical').replace(/DnDiag|dnDiag/, 'downward diagonal').replace(/UpDiag|upDiag/, 'upward diagonal').replace(/Dmnd/, ' diamond').replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().replace(/^./, (c) => c.toUpperCase()))
const AUTO_FILL: ShapeFill = { color: 'accent1' }
function FillPart({ fill, plain }: { fill: ShapeFill | undefined; plain?: boolean }): React.JSX.Element {
  const f = fill && !fill.none ? fill : undefined, mode = !f ? 'none' : f.gradient ? 'gradient' : f.pattern ? 'pattern' : f.picture ? 'picture' : 'solid', color = f?.color ?? f?.gradient?.stops[0]?.color ?? AUTO_FILL.color!
  const set = (to: ShapeFill | undefined, label = 'Fill') => changeShapes(label, (s) => (s.kind === 'line' ? null : { fill: to && Object.fromEntries(Object.entries(to).filter(([, v]) => v !== undefined)) }))
  const stops = f?.gradient ? [...f.gradient.stops].sort((a, b) => a.at - b.at) : []
  const grad = (g: Partial<NonNullable<ShapeFill['gradient']>>) => set({ ...f, gradient: { ...f!.gradient!, ...g } })
  const stop = (i: number, p: Partial<(typeof stops)[number]>) => grad({ stops: stops.map((s, k) => (k === i ? { ...s, ...p } : s)) })
  return (
    <Section title="Fill">
      <Choice label="Fill" value={mode} options={[['none', 'No fill'], ['solid', 'Solid fill'], ...(plain ? [] : [['gradient', 'Gradient fill'], ['pattern', 'Pattern fill']] as const), ...(mode === 'picture' ? [['picture', 'Picture fill']] as const : [])]} onPick={(v) =>
        set(v === 'none' ? undefined : v === 'solid' ? { color } : v === 'gradient' ? { gradient: { stops: [{ at: 0, color: `${color.split(' ')[0]} lumMod:5000 lumOff:95000` }, { at: 1, color }], angle: 90 } } : v === 'pattern' ? { color, pattern: { name: 'pct50', back: 'bg1' } } : f)} />
      {mode === 'solid' && <ColorField label="Color" value={f!.color} auto={false} onPick={(c) => c && set({ ...f, color: c })} />}
      {(mode === 'solid' || mode === 'picture') && !plain && <Slider label="Transparency" min={0} max={100} value={percent(f!.transparency)} onCommit={(v) => set({ ...f, transparency: part(v) })} />}
      {mode === 'pattern' && <>
        <Choice label="Pattern" value={f!.pattern!.name} options={PATTERNS.map((id) => [id, patternLabel(id)] as const)} onPick={(name) => set({ ...f, pattern: { ...f!.pattern!, name } })} />
        <ColorField label="Foreground" value={f!.color} auto={false} onPick={(c) => c && set({ ...f, color: c })} />
        <ColorField label="Background" value={f!.pattern!.back} auto={false} onPick={(c) => c && set({ ...f, pattern: { ...f!.pattern!, back: c } })} />
      </>}
      {f?.gradient && <>
        <Choice label="Type" value={f.gradient.path ?? 'linear'} options={[['linear', 'Linear'], ['circle', 'Radial'], ['rect', 'Rectangular'], ['shape', 'Path']]} onPick={(v) => grad(v === 'linear' ? { path: undefined, center: undefined, angle: 90 } : { path: v, angle: undefined })} />
        {!f.gradient.path && <NumberField label="Angle" unit="°" min={0} max={359.9} value={f.gradient.angle ?? 0} onCommit={(angle) => grad({ angle: angle ?? 0 })} />}
        {stops.map((s, i) => (
          <div key={i} className="cf-stop">
            <ColorField label={`Stop ${i + 1}`} value={s.color} auto={false} onPick={(c) => c && stop(i, { color: c })} />
            <NumberField label="Position" unit="%" min={0} max={100} value={percent(s.at)} onCommit={(v) => v !== undefined && stop(i, { at: v / 100 })} />
            <Slider label="Transparency" min={0} max={100} value={percent(s.transparency)} onCommit={(v) => stop(i, { transparency: part(v) })} />
          </div>
        ))}
        <div className="cf-buttons">
          <button className="btn" disabled={stops.length >= 10} onClick={() => { const a = stops[stops.length - 2] ?? stops[0], b = stops[stops.length - 1]; grad({ stops: [...stops, { ...b, at: Math.round(((a.at + b.at) / 2) * 100) / 100 }] }) }}>Add Stop</button>
          <button className="btn" disabled={stops.length <= 2} onClick={() => grad({ stops: stops.slice(0, -1) })}>Remove Stop</button>
        </div>
      </>}
    </Section>
  )
}

const HEADS: [ArrowType | 'none', string][] = [['none', 'None'], ['triangle', 'Arrow'], ['arrow', 'Open arrow'], ['stealth', 'Stealth arrow'], ['diamond', 'Diamond'], ['oval', 'Oval']]
const SIZES: [string, string][] = (['sm', 'med', 'lg'] as const).flatMap((w) => (['sm', 'med', 'lg'] as const).map((l): [string, string] => [`${w} ${l}`, `${{ sm: 'Narrow', med: 'Medium', lg: 'Wide' }[w]}, ${{ sm: 'short', med: 'medium', lg: 'long' }[l]}`]))
function LinePart({ line, ends }: { line: ShapeLine | undefined; ends: boolean }): React.JSX.Element {
  const l = line && !line.none ? line : undefined
  const head = (which: 'start' | 'end', name: string) => {
    const h = l?.[which]
    return <>
      <Choice label={`${name} arrow`} value={h?.type ?? 'none'} options={HEADS} onPick={(v) => changeLine('Arrows', { [which]: v === 'none' ? undefined : { ...h, type: v } })} />
      {h && <Choice label={`${name} size`} value={`${h.width ?? 'med'} ${h.length ?? 'med'}`} options={SIZES} onPick={(v) => { const [width, length] = v.split(' ') as ArrowSize[]; changeLine('Arrows', { [which]: { ...h, width, length } }) }} />}
    </>
  }
  return (
    <Section title="Line">
      <Choice label="Line" value={l ? 'solid' : 'none'} options={[['none', 'No line'], ['solid', 'Solid line']]} onPick={(v) => changeLine('Outline', v === 'none' ? null : {})} />
      {l && <>
        <ColorField label="Color" value={l.color} auto={false} onPick={(c) => c && changeLine('Outline', { color: c })} />
        <Slider label="Transparency" min={0} max={100} value={percent(l.transparency)} onCommit={(v) => changeLine('Outline transparency', { transparency: part(v) })} />
        <NumberField label="Width" unit="pt" min={0} max={100} value={l.width ?? 0.75} onCommit={(width) => width !== undefined && changeLine('Outline weight', { width })} />
        <Choice label="Dashes" value={l.dash ?? 'solid'} options={DASHES} onPick={(v) => changeLine('Outline dashes', { dash: v === 'solid' ? undefined : v })} />
        <Choice label="Ends" value={l.cap ?? 'flat'} options={[['flat', 'Flat'], ['sq', 'Square'], ['rnd', 'Round']]} onPick={(v) => changeLine('Line ends', { cap: v === 'flat' ? undefined : v })} />
        {ends && <>{head('start', 'Begin')}{head('end', 'End')}</>}
      </>}
    </Section>
  )
}

function ShadowPart({ shadow: s }: { shadow: ShapeShadow | undefined }): React.JSX.Element {
  const set = (to: ShapeShadow | undefined) => changeEffects('Shadow', { shadow: to }), change = (p: Partial<ShapeShadow>) => set({ ...s!, ...p })
  return (
    <Section title="Shadow">
      <Choice label="Shadow" value={s ? (s.inner ? 'inner' : 'outer') : 'none'} options={[['none', 'None'], ['outer', 'Outside'], ['inner', 'Inside']]} onPick={(v) => set(v === 'none' ? undefined : { ...SHADOWS[1][1]!, ...(v === 'inner' ? { transparency: 0.5, inner: true } : {}) })} />
      {s && <>
        <ColorField label="Color" value={s.color} auto={false} onPick={(c) => c && change({ color: c })} />
        <Slider label="Transparency" min={0} max={100} value={percent(s.transparency)} onCommit={(v) => change({ transparency: part(v) })} />
        <NumberField label="Blur" unit="pt" min={0} max={100} value={s.blur ?? 0} onCommit={(blur) => change({ blur: blur ?? 0 })} />
        <NumberField label="Angle" unit="°" min={0} max={359.9} value={s.angle ?? 0} onCommit={(angle) => change({ angle: angle ?? 0 })} />
        <NumberField label="Distance" unit="pt" min={0} max={200} value={s.distance ?? 0} onCommit={(distance) => change({ distance: distance ?? 0 })} />
      </>}
    </Section>
  )
}

const without = <T extends object>(o: T): T => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined)) as T
function EffectsPart({ now }: { now: ShapeEffects }): React.JSX.Element {
  const { glow: g, softEdge, reflection: r } = now
  const glow = (p: Partial<ShapeGlow>) => changeEffects('Glow', { glow: without({ ...g!, ...p }) }), mirror = (p: Partial<ShapeReflection>) => changeEffects('Reflection', { reflection: without({ ...r!, ...p }) })
  return (
    <>
      <Section title="Reflection">
        <Check label="Reflection" checked={!!r} onChange={(v) => changeEffects('Reflection', { reflection: v ? { transparency: 0.5, size: 0.35 } : undefined })} />
        {r && <>
          <Slider label="Transparency" min={0} max={100} value={percent(r.transparency)} onCommit={(v) => mirror({ transparency: part(v) })} />
          <Slider label="Size" min={1} max={100} value={percent(r.size ?? 1)} onCommit={(v) => mirror({ size: v >= 100 ? undefined : v / 100 })} />
          <NumberField label="Distance" unit="pt" min={0} max={100} value={r.distance ?? 0} onCommit={(distance) => mirror({ distance: distance || undefined })} />
        </>}
      </Section>
      <Section title="Glow and Soft Edges">
        <Check label="Glow" checked={!!g} onChange={(v) => changeEffects('Glow', { glow: v ? { color: 'accent1', transparency: 0.6, size: 8 } : undefined })} />
        {g && <>
          <ColorField label="Color" value={g.color} auto={false} onPick={(c) => c && glow({ color: c })} />
          <Slider label="Transparency" min={0} max={100} value={percent(g.transparency)} onCommit={(v) => glow({ transparency: part(v) })} />
          <NumberField label="Size" unit="pt" min={0.5} max={150} value={g.size} onCommit={(size) => size && glow({ size })} />
        </>}
        <NumberField label="Soft edges" unit="pt" min={0} max={100} value={softEdge ?? 0} onCommit={(v) => changeEffects('Soft edges', { softEdge: v || undefined })} />
      </Section>
    </>
  )
}

function PicturePart({ im }: { im: ImageDef }): React.JSX.Element {
  const set = (label: string, p: Partial<ImageDef>) => changeParts(label, (r) => (r.kind === 'image' ? p : null)), crop = im.crop ?? [0, 0, 0, 0]
  const side = (label: string, i: number) => <NumberField label={label} unit="%" min={0} max={95} value={Math.round(crop[i] * 1000) / 10} onCommit={(v) => { const c = crop.map((x, k) => (k === i ? (v ?? 0) / 100 : x)) as [number, number, number, number]; if (c[0] + c[2] < 0.96 && c[1] + c[3] < 0.96) set('Crop', { crop: c.some(Boolean) ? c : undefined }) }} />
  return (
    <Section title="Picture">
      <Slider label="Transparency" min={0} max={100} value={percent(im.transparency)} onCommit={(v) => set('Picture transparency', { transparency: part(v) })} />
      {side('Crop left', 0)}{side('Crop top', 1)}{side('Crop right', 2)}{side('Crop bottom', 3)}
      {im.source !== undefined && <TextField label="Shows cells" mono value={`=${im.source}`} onCommit={(t) => { const r = t.replace(/^=/, '').trim(); if (r && !parseSheetRange(r)) return 'Type a reference such as Sheet1!A1:C5.'; set('Linked cells', { source: r || undefined }) }} />}
    </Section>
  )
}

function TextPart({ s }: { s: ShapeDef }): React.JSX.Element {
  const t: ShapeText = s.text ?? { paras: [] }, insets = t.insets ?? DEFAULT_INSETS
  const inset = (label: string, i: number) => <NumberField label={label} unit="cm" min={0} max={10} value={cm(insets[i])} onCommit={(v) => formatTextBox('Text margins', { insets: insets.map((x, k) => (k === i ? Math.round(px(v ?? 0) * 100) / 100 : x)) as ShapeText['insets'] })} />
  return (
    <Section title="Text Box">
      <TextField label="Linked cell" mono placeholder="None" value={s.textLink ? `=${s.textLink}` : ''} onCommit={(v) => {
        const r = v.replace(/^=/, '').trim(), p = r ? parseSheetRange(r) : null
        if (r && !p) return 'Type a cell such as Sheet1!A1.'
        changeShapes('Link text to a cell', (x) => (hasText({ kind: 'shape', obj: x }) ? { textLink: r || undefined } : null))
      }} />
      {s.kind === 'shape' && <>
        <Choice label="Vertical alignment" value={t.anchor ?? 'top'} options={[['top', 'Top'], ['middle', 'Middle'], ['bottom', 'Bottom']]} onPick={(v) => formatTextBox('Align', { anchor: v === 'top' ? undefined : v })} />
        <Choice label="Text direction" value={t.turn ?? 'none'} options={[['none', 'Horizontal'], ['right', 'Rotated 90°'], ['left', 'Rotated 270°'], ['stacked', 'Stacked']]} onPick={(v) => formatTextBox('Text direction', { turn: v === 'none' ? undefined : v })} />
        <Choice label="Size" value={t.fit ?? 'none'} options={[['none', 'Do not autofit'], ['text', 'Shrink text on overflow'], ['shape', 'Resize shape to fit text']]} onPick={(v) => formatTextBox('Autofit', { fit: v === 'none' ? undefined : v, scale: undefined })} />
        <Choice label="Transform" value={t.warp?.preset ?? 'none'} options={[['none', 'None'], ...WARPS, ...(t.warp && !WARPS.some(([id]) => id === t.warp!.preset) ? [[t.warp.preset, 'Other form (text drawn straight)'] as const] : [])]} onPick={(v) => formatTextBox('Transform text', { warp: v === 'none' ? undefined : { preset: v } })} />
        <Check label="Wrap text in shape" checked={t.wrap !== false} onChange={(v) => formatTextBox('Wrap text', { wrap: v ? undefined : false })} />
        <Check label="Center the text block" checked={!!t.center} onChange={(v) => formatTextBox('Align', { center: v || undefined })} />
        {inset('Left margin', 0)}{inset('Top margin', 1)}{inset('Right margin', 2)}{inset('Bottom margin', 3)}
      </>}
    </Section>
  )
}

function SizePart({ refs }: { refs: ObjectRef[] }): React.JSX.Element | null {
  const at = selectedPlaces().at(-1)
  if (!at) return null
  const p = at.place, one = refs.length === 1, b = boundsOf(p)
  return (
    <Section title="Size and Position">
      <NumberField label="Height" unit="cm" min={0} max={500} value={cm(p.h)} onCommit={(v) => v !== undefined && changePlaces('Size', () => ({ h: Math.max(1, px(v)) }))} />
      <NumberField label="Width" unit="cm" min={0} max={500} value={cm(p.w)} onCommit={(v) => v !== undefined && changePlaces('Size', () => ({ w: Math.max(1, px(v)) }))} />
      {refs.some(canTurn) && <NumberField label="Rotation" unit="°" min={-360} max={360} value={Math.round(p.rot * 10) / 10} onCommit={(v) => changePlaces('Rotate', (_, id) => (canTurn(refs.find((r) => r.obj.id === id)!) ? { rot: v ?? 0 } : {}))} />}
      {one && <NumberField label="From the left" unit="cm" min={0} max={5000} value={cm(b.x)} onCommit={(v) => changePlaces('Move object', (q) => ({ x: q.x + px(v ?? 0) - b.x }))} />}
      {one && <NumberField label="From the top" unit="cm" min={0} max={50000} value={cm(b.y)} onCommit={(v) => changePlaces('Move object', (q) => ({ y: q.y + px(v ?? 0) - b.y }))} />}
    </Section>
  )
}

function PropertiesPart({ refs }: { refs: ObjectRef[] }): React.JSX.Element {
  const o = refs[refs.length - 1].obj, member = o.group !== undefined, set = (label: string, p: { name?: string; noPrint?: boolean; locked?: false; hidden?: boolean }) => changeParts(label, () => p, refs)
  return (
    <Section title="Properties">
      {refs.length === 1 && <TextField label="Name" value={o.name ?? ''} onCommit={(t) => { const n = t.trim(); if (!n) return 'Type a name.'; set('Rename object', { name: n }) }} />}
      {!member && <Choice<Placement> label="Positioning" value={placementNow() ?? 'moveAndSize'} options={[['moveAndSize', 'Move and size with cells'], ['move', "Move but don't size"], ['free', "Don't move or size"]]} onPick={setPlacement} />}
      <Check label="Print object" checked={!o.noPrint} onChange={(v) => set('Print object', { noPrint: v ? undefined : true })} />
      <Check label="Locked on a protected sheet" checked={o.locked !== false} onChange={(v) => set('Lock object', { locked: v ? undefined : false })} />
    </Section>
  )
}
