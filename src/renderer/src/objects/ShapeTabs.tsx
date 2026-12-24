/** The Shape Format and Picture Format tabs, and the parts they share with the chart's Format tab. */
import { boxNumber } from '@core/commands/boxText'
import { useEffect, useState } from 'react'
import {
  Accessibility, AlignHorizontalJustifyCenter, Blend, BringToFront, CaseUpper, Group, ImageDown, Layers, Link, PaintBucket, PanelRight, PenLine, RotateCcw, RotateCw, Ruler, SendToBack, Shapes, Square, Sparkles, TextCursorInput, Trash2, Type, Waves
} from 'lucide-react'
import { chartColor } from '@core/charts/colors'
import type { ImageDef } from '@core/model/types'
import { newShape } from '@core/shapes/make'
import { setLook } from '@core/shapes/text'
import { GLOWS, REFLECTIONS, SOFT_EDGES } from '@core/shapes/effects'
import { WARPS } from '@core/shapes/warp'
import type { ArrowHead, ShapeDef, ShapeEffects, ShapeLine, ShapeShadow } from '@core/shapes/types'
import { useDoc } from '../state/doc'
import type { MenuItem } from '../state/ui'
import { focusGrid } from '../grid/controller'
import { ChartPalette } from '../charts/fields'
import { AdaptiveGroup as RGroup } from '../toolbar/AdaptiveRibbon'
import { RButton, RDropdown, RSplit, RStack } from '../toolbar/controls'
import { alignItems, changePlaces, changeParts, changeShapes, formatText, formatTextBox, groupItems, hasText, orderItems, selectedParts, selectedPlaces, turnItems } from './objectEdit'
import { QuickLooks, RPopup, ShapeGallery, ShapesButton, WordArtGallery } from './ShapeGallery'
import { useObjects, useSelectedObjects } from './state'

export const WEIGHTS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6]
export const DASHES = [['solid', 'Solid'], ['sysDot', 'Round Dot'], ['sysDash', 'Square Dot'], ['dash', 'Dash'], ['dashDot', 'Dash Dot'], ['lgDash', 'Long Dash'], ['lgDashDot', 'Long Dash Dot'], ['lgDashDotDot', 'Long Dash Dot Dot']] as const
export const SHADOWS: [string, ShapeShadow | undefined][] = [
  ['No Shadow', undefined], ['Offset: Bottom Right', { color: '#000000', transparency: 0.6, blur: 4, distance: 3, angle: 45 }], ['Offset: Bottom', { color: '#000000', transparency: 0.6, blur: 4, distance: 3, angle: 90 }], ['Offset: Bottom Left', { color: '#000000', transparency: 0.6, blur: 4, distance: 3, angle: 135 }],
  ['Offset: Right', { color: '#000000', transparency: 0.6, blur: 4, distance: 3 }], ['Offset: Center', { color: '#000000', transparency: 0.6, blur: 5 }], ['Offset: Left', { color: '#000000', transparency: 0.6, blur: 4, distance: 3, angle: 180 }], ['Offset: Top', { color: '#000000', transparency: 0.6, blur: 4, distance: 3, angle: 270 }]
]
/** Change what shapes, lines and pictures have around them. */
export function changeEffects(label: string, patch: ShapeEffects): void {
  changeParts(label, (r) => (r.kind === 'chart' || (r.kind === 'shape' && !['shape', 'line'].includes(r.obj.kind)) ? null : patch))
}
const ACCENTS = [['accent1', 'Accent 1'], ['accent2', 'Accent 2'], ['accent3', 'Accent 3'], ['accent4', 'Accent 4'], ['accent5', 'Accent 5'], ['accent6', 'Accent 6']] as const
const effectItems = (now: ShapeEffects | undefined): MenuItem[] => {
  const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b)
  return [
    { label: 'Shadow', submenu: SHADOWS.map(([label, shadow]) => ({ label, checked: same(shadow, now?.shadow), action: () => changeEffects('Shadow', { shadow }) })) },
    { label: 'Reflection', submenu: [{ label: 'No Reflection', checked: !now?.reflection, action: () => changeEffects('Reflection', { reflection: undefined }) }, ...REFLECTIONS.map(([label, reflection]) => ({ label, checked: same(reflection, now?.reflection), action: () => changeEffects('Reflection', { reflection }) }))] },
    { label: 'Glow', submenu: [{ label: 'No Glow', checked: !now?.glow, action: () => changeEffects('Glow', { glow: undefined }) }, ...GLOWS.map((size) => ({ label: `${size} pt`, submenu: ACCENTS.map(([color, name]) => ({ label: name, checked: now?.glow?.size === size && now.glow.color === color, action: () => changeEffects('Glow', { glow: { color, transparency: 0.6, size } }) })) }))] },
    { label: 'Soft Edges', submenu: [{ label: 'No Soft Edges', checked: !now?.softEdge, action: () => changeEffects('Soft edges', { softEdge: undefined }) }, ...SOFT_EDGES.map((softEdge) => ({ label: `${softEdge} pt`, checked: now?.softEdge === softEdge, action: () => changeEffects('Soft edges', { softEdge }) }))] }
  ]
}
const BLACK: ShapeLine = { color: 'tx1', width: 1 }
type Lined = { line?: ShapeLine }
/** Change the outline of shapes and pictures; one that had none starts in black. */
export function changeLine(label: string, patch: Partial<ShapeLine> | null): void {
  changeParts(label, (r) => {
    if (r.kind === 'chart' || (r.kind === 'shape' && ['group', 'other', 'slicer'].includes(r.obj.kind))) return null
    const was = (r.obj as Lined).line, base = !was || was.none ? BLACK : was
    if (!patch) return { line: undefined }
    const next = { ...base, ...patch } as Record<string, unknown>
    for (const k of Object.keys(next)) if (next[k] === undefined) delete next[k]
    return { line: next as ShapeLine }
  })
}
const HEAD: ArrowHead = { type: 'triangle' }
const arrows = (l: ShapeLine | undefined): MenuItem[] => {
  const now = `${l?.start ? 1 : 0}${l?.end ? 1 : 0}`, one = (label: string, key: string): MenuItem => ({ label, checked: now === key, action: () => changeLine('Arrows', { start: key[0] === '1' ? l?.start ?? HEAD : undefined, end: key[1] === '1' ? l?.end ?? HEAD : undefined }) })
  return [one('No Arrowheads', '00'), one('Arrow at the End', '01'), one('Arrow at the Beginning', '10'), one('Arrows at Both Ends', '11')]
}
export const outlineItems = (l: ShapeLine | undefined, line: boolean): MenuItem[] => [
  { label: 'Weight', submenu: WEIGHTS.map((w) => ({ label: `${w} pt`, checked: l?.width === w, action: () => changeLine('Outline weight', { width: w }) })) },
  { label: 'Dashes', submenu: DASHES.map(([d, label]) => ({ label, checked: (l?.dash ?? 'solid') === d, action: () => changeLine('Outline dashes', { dash: d === 'solid' ? undefined : d }) })) },
  ...(line ? [{ label: 'Arrows', submenu: arrows(l) }] : [])
]

const cmOf = (px: number) => Math.round((px / 96) * 2.54 * 100) / 100
/** Height and width in cm, as in Excel; one change for all selected objects. */
export function SizeGroup(): React.JSX.Element {
  useSelectedObjects()
  const p = selectedPlaces().at(-1)?.place
  const field = (label: string, key: 'w' | 'h') => <SizeField key={key} label={label} value={p ? cmOf(p[key]) : undefined} onCommit={(cm) => changePlaces('Size', () => ({ [key]: Math.max(1, (cm / 2.54) * 96) }))} />
  return <RGroup label="Size" icon={Ruler} compact><div className="shape-size">{field('Height', 'h')}{field('Width', 'w')}</div></RGroup>
}
function SizeField({ label, value, onCommit }: { label: string; value: number | undefined; onCommit: (cm: number) => void }): React.JSX.Element {
  const shown = value === undefined ? '' : `${boxNumber(value)} cm`, [text, setText] = useState(shown)
  useEffect(() => setText(shown), [shown])
  const commit = () => { const n = Number(text.replace(/cm/i, '').replace(',', '.').trim()); if (n > 0 && n < 500 && n !== value) onCommit(n); else setText(shown) }
  return <><label>{label}</label><input aria-label={label} value={text} disabled={value === undefined} onChange={(e) => setText(e.target.value)} onBlur={commit} onKeyDown={(e) => { if (e.key === 'Enter') { commit(); focusGrid() } else if (e.key === 'Escape') { setText(shown); focusGrid() } }} /></>
}

export function ArrangeGroup({ chart }: { /** Charts cannot be turned. */ chart?: boolean }): React.JSX.Element {
  const pane = useObjects((s) => s.pane)
  return (
    <RGroup label="Arrange" icon={BringToFront} compact>
      <RStack>
        <RSplit icon={BringToFront} label="Bring Forward" command="object.order" arg="forward" showLabel items={() => orderItems().slice(0, 2)} />
        <RSplit icon={SendToBack} label="Send Backward" command="object.order" arg="backward" showLabel items={() => orderItems().slice(3)} />
        <RButton icon={Layers} label="Selection Pane" command="object.selectionPane" active={pane === 'selection'} showLabel />
      </RStack>
      <RStack>
        <RDropdown icon={AlignHorizontalJustifyCenter} label="Align" showLabel items={alignItems} />
        <RDropdown icon={Group} label="Group" showLabel items={groupItems} />
        {!chart && <RDropdown icon={RotateCw} label="Rotate" showLabel items={turnItems} />}
      </RStack>
      <RButton icon={Trash2} label="Delete" command="object.delete" large />
    </RGroup>
  )
}
const Accessible = (): React.JSX.Element => {
  const pane = useObjects((s) => s.pane)
  return (
    <RGroup label="Object" icon={Accessibility} compact>
      <RStack>
        <RButton icon={PanelRight} label="Format Pane" command="object.format" active={pane === 'format'} showLabel title="Format Pane (Ctrl+1): all options, at the side" />
        <RButton icon={Accessibility} label="Alt Text" command="object.altText" showLabel title="Alt Text: describe the object for people who cannot see it" />
        <RButton icon={Link} label="Link" command="object.link" showLabel />
      </RStack>
    </RGroup>
  )
}

/** Fill, outline and effects of the selected objects. */
function Look({ fill }: { fill: boolean }): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme.colors), parts = selectedParts(), lead = parts.filter((r) => r.kind !== 'chart').at(-1)?.obj as ShapeDef | ImageDef | undefined
  const f = (lead as ShapeDef | undefined)?.fill, l = lead?.line, line = (lead as ShapeDef | undefined)?.kind === 'line', bar = (c: string | undefined) => (c ? chartColor(c, theme) : null)
  return (
    <RStack>
      {fill && <RPopup icon={PaintBucket} label="Shape Fill" showLabel bar={bar(f?.none ? undefined : f?.color ?? f?.gradient?.stops[0]?.color)}>{(close) => <ChartPalette none onPick={(c) => { close(); changeShapes('Shape fill', (s) => (s.kind === 'line' ? null : { fill: c ? { color: c, ...(s.fill?.transparency ? { transparency: s.fill.transparency } : {}) } : undefined })); focusGrid() }} />}</RPopup>}
      <div className="rb-row">
        <RPopup icon={PenLine} label={fill ? 'Shape Outline' : 'Picture Border'} showLabel bar={bar(l?.none ? undefined : l?.color)}>{(close) => <ChartPalette none noneLabel="No Outline" onPick={(c) => { close(); changeLine('Outline', c ? { color: c } : null); focusGrid() }} />}</RPopup>
        <RDropdown label="Outline weight, dashes and arrows" items={() => outlineItems(l, line)} />
      </div>
      <RDropdown icon={Blend} label={fill ? 'Shape Effects' : 'Picture Effects'} title="Shadow, reflection, glow and soft edges" showLabel items={() => effectItems(lead)} />
    </RStack>
  )
}

export function ShapeFormatTab(): React.JSX.Element {
  useSelectedObjects()
  const parts = selectedParts(), text = parts.some(hasText), control = parts.length > 0 && parts.every((r) => r.kind === 'shape' && r.obj.kind === 'control'), theme = useDoc((s) => s.workbook.theme.colors)
  const change = (id: string) => { const n = newShape(id); if (n) changeParts('Change shape', (r) => (r.kind === 'image' ? { geom: n.geom } : r.kind === 'shape' && r.obj.kind === 'shape' ? { geom: n.geom } : null)) }
  const lead = parts.at(-1)?.obj as ShapeDef | undefined, look = lead?.text?.paras[0]?.runs[0]?.color ?? lead?.text?.look?.color
  return (
    <>
      <RGroup label="Insert Shapes" icon={Shapes}>
        <ShapesButton />
        <RStack>
          <RPopup icon={Square} label="Change Shape" showLabel disabled={!parts.some((r) => r.kind === 'image' || (r.kind === 'shape' && r.obj.kind === 'shape'))}>{(close) => <ShapeGallery only onPick={(id) => { close(); change(id); focusGrid() }} />}</RPopup>
          <RButton icon={TextCursorInput} label="Text Box" command="insert.textBox" showLabel />
        </RStack>
      </RGroup>
      {control ? (
        <RGroup label="Control" icon={Sparkles}><RButton icon={Sparkles} label="Format Control" command="control.format" large /></RGroup>
      ) : <>
        <RGroup label="Shape Styles" icon={PaintBucket}>
          <RPopup icon={Sparkles} label="Shape Styles" large>{(close) => <QuickLooks onPick={(q) => { close(); changeShapes('Shape style', (s) => (s.kind === 'line' ? { line: { ...s.line, none: undefined, color: q.line } } : { fill: { color: q.fill }, line: { ...s.line, none: undefined, color: q.line, width: s.line?.width ?? 1 }, text: setLook(s.text ?? { paras: [{ runs: [] }] }, { color: q.text }) })); focusGrid() }} />}</RPopup>
          <Look fill />
        </RGroup>
        <RGroup label="Text" icon={Type}>
          <RPopup icon={CaseUpper} label="WordArt Styles" large disabled={!text}>{(close) => <WordArtGallery onPick={(l) => { close(); formatText('WordArt style', { color: undefined, outline: undefined, noFill: undefined, shadow: undefined, glow: undefined, ...l }); focusGrid() }} />}</RPopup>
          <RStack>
            <RPopup icon={Type} label="Text Fill" showLabel disabled={!text} bar={look ? chartColor(look, theme) : null}>{(close) => <ChartPalette auto none onPick={(c) => { close(); formatText('Text fill', c === null ? { noFill: true } : { noFill: undefined, color: c }); focusGrid() }} />}</RPopup>
            <RPopup icon={PenLine} label="Text Outline" showLabel disabled={!text}>{(close) => <ChartPalette none noneLabel="No Outline" onPick={(c) => { close(); formatText('Text outline', (l) => ({ outline: c ? { color: c, width: l.outline?.width ?? 0.75 } : undefined })); focusGrid() }} />}</RPopup>
            <RDropdown icon={Waves} label="Transform" title="Transform: bend the text into a form" showLabel items={() => [{ label: 'No Transform', checked: !lead?.text?.warp, action: () => formatTextBox('Transform text', { warp: undefined }) }, ...WARPS.map(([preset, label]) => ({ label, checked: lead?.text?.warp?.preset === preset, action: () => formatTextBox('Transform text', { warp: { preset } }) }))]} />
          </RStack>
        </RGroup>
      </>}
      <Accessible />
      <ArrangeGroup />
      <SizeGroup />
    </>
  )
}

export function PictureFormatTab(): React.JSX.Element {
  useSelectedObjects()
  return (
    <>
      <RGroup label="Adjust" icon={RotateCcw}>
        <RButton icon={ImageDown} label="Place in Cell" command="picture.placeInCell" large title="Place in Cell: the picture becomes what the cell under its corner holds" />
        <RButton icon={RotateCcw} label="Reset Picture Size" command="picture.resetSize" large />
        <RPopup icon={Shapes} label="Crop to Shape" large title="Crop to Shape: show the picture inside the outline of a shape">{(close) => <ShapeGallery only onPick={(id) => { close(); const n = newShape(id); if (n) changeParts('Crop to shape', (r) => (r.kind === 'image' ? { geom: id === 'rect' ? undefined : n.geom } : null)); focusGrid() }} />}</RPopup>
      </RGroup>
      <RGroup label="Picture Styles" icon={PenLine}><Look fill={false} /></RGroup>
      <Accessible />
      <ArrangeGroup />
      <SizeGroup />
    </>
  )
}
