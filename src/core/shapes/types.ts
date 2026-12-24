/**
 * Drawing objects of a sheet beside charts and pictures: shapes, text boxes, lines, groups, form
 * controls, slicers and timelines, and objects of a file that can only be shown (SmartArt …). Kept in
 * SheetProps.shapes. Colours are chart colours ("#RRGGBB", "accent1 lumMod:75000"), see
 * charts/colors.ts; the app's "theme:accent1:-0.25" is understood too.
 */
import type { CellAddress } from '../model/address'
import type { ChartColor, FillFormat, LineFormat } from '../charts/types'
import type { SlicerView } from '../slicers/types'

/**
 * Corners of an object: cells plus px at zoom 1 inside them. What the object does when the cells
 * change is part of it: with only the corners it moves and sizes with the cells, with `ext` it keeps
 * that size, with `at` (and `ext`) it also stays at that place of the sheet. `to` (and for `at` also
 * `from`) are then where the corners were when the object was last placed; see shapes/place.ts.
 */
export interface ObjectAnchor {
  from: CellAddress & { dx?: number; dy?: number }
  to: CellAddress & { dx?: number; dy?: number }
  ext?: { w: number; h: number }
  at?: { x: number; y: number }
}
export type Placement = 'moveAndSize' | 'move' | 'free'

export interface Box { x: number; y: number; w: number; h: number }

/** What every drawing object has: shapes, charts and pictures alike. */
export interface ObjectProps {
  name?: string
  alt?: string
  altTitle?: string
  /** Stacking order among the objects of the sheet, or of its group (higher = in front). */
  z?: number
  hidden?: boolean
  /** On a protected sheet an object can only be changed when this is false; stored only then. */
  locked?: false
  /** Not printed with the sheet. */
  noPrint?: boolean
  /** Web address, or "#Sheet2!A1". */
  link?: { target: string; tooltip?: string }
  /** Name of the macro the file assigns. Kept, never run. */
  macro?: string
  /** Id of the group it belongs to, and its place there (in the coordinates of the group's `space`). Its anchor is the group's. */
  group?: string
  inGroup?: Box
}
/** Turned clockwise by `rot` degrees after mirroring. */
export interface Turned { rot?: number; flipH?: boolean; flipV?: boolean }

export interface ShapeGeom {
  /** Name of a preset (geometry.ts); absent = `path`. */
  preset?: string
  adj?: Record<string, number>
  /** Own geometry as text, see geometry.ts. */
  path?: string
}

export interface GradientStop { at: number; color: ChartColor; transparency?: number }
export interface ShapeFill extends FillFormat {
  gradient?: { stops: GradientStop[]; /** Degrees clockwise, 0 = left to right. */ angle?: number; path?: 'circle' | 'rect' | 'shape'; /** Centre of a path gradient, 0..1. */ center?: [number, number] }
  /** Preset pattern of DrawingML; `color` is the foreground. */
  pattern?: { name: string; back: ChartColor }
  /** data URL */
  picture?: { src: string; tile?: boolean }
}
export type ArrowType = 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow'
export type ArrowSize = 'sm' | 'med' | 'lg'
export interface ArrowHead { type: ArrowType; width?: ArrowSize; length?: ArrowSize }
export interface ShapeLine extends LineFormat {
  start?: ArrowHead
  end?: ArrowHead
  /** Compound lines are drawn as one. */
  cap?: 'rnd' | 'sq'
}
export interface ShapeShadow { color: ChartColor; transparency?: number; /** Points. */ blur?: number; distance?: number; /** Degrees clockwise. */ angle?: number; inner?: boolean }
export interface ShapeGlow { color: ChartColor; transparency?: number; /** Points. */ size: number }
export interface ShapeReflection { transparency?: number; /** How much of the height shows, 0..1 (all of it when absent). */ size?: number; /** Points; blur is kept, not drawn. */ distance?: number; blur?: number }
/** What a shape or picture has around it. Bevels and 3-D formats of a file are kept, not drawn. */
export interface ShapeEffects {
  shadow?: ShapeShadow
  glow?: ShapeGlow
  /** Points over which the edge fades. */
  softEdge?: number
  reflection?: ShapeReflection
}
/** A form text is bent into, by its DrawingML name (shapes/warp.ts). */
export interface TextWarp { preset: string; /** Share, where it is not the usual one. */ adj?: number }

export interface TextLook {
  font?: string
  /** Points. */
  size?: number
  color?: ChartColor
  bold?: boolean
  italic?: boolean
  underline?: 'single' | 'double'
  strike?: boolean
  raise?: 'super' | 'sub'
  /** Outline of the letters (WordArt). */
  outline?: { color: ChartColor; width: number }
  noFill?: boolean
  shadow?: ShapeShadow
  glow?: ShapeGlow
}
/** A line break is a run with the text "\n". */
export interface TextRun extends TextLook { text: string }
export interface TextPara {
  runs: TextRun[]
  align?: 'left' | 'center' | 'right' | 'justify'
  /** Bullet or number shown before the paragraph. */
  bullet?: string
  /** Indents in px: of the paragraph, and of its first line against it. */
  indent?: number
  first?: number
  /** Line spacing (1 = single), space before and after in points. */
  line?: number
  before?: number
  after?: number
  /** Look of an empty paragraph. */
  end?: TextLook
}
export interface ShapeText {
  paras: TextPara[]
  /** What the runs do not say. */
  look?: TextLook
  anchor?: 'middle' | 'bottom'
  /** The text block is centred as a whole. */
  center?: boolean
  /** Left, top, right, bottom in px; default 9.6 / 4.8 (0.1 and 0.05 inch). */
  insets?: [number, number, number, number]
  /** false = one line per paragraph, however wide. */
  wrap?: false
  /** The shape grows with the text, or the text shrinks into the shape. */
  fit?: 'shape' | 'text'
  /** Size of the shrunk text, 0..1. */
  scale?: number
  turn?: 'right' | 'left' | 'stacked'
  /** What does not fit is cut off (new shapes); otherwise it hangs out. */
  clip?: boolean
  warp?: TextWarp
}

export type ControlType = 'checkBox' | 'optionButton' | 'groupBox' | 'listBox' | 'comboBox' | 'scrollBar' | 'spinner' | 'label' | 'button'
export interface ControlDef {
  type: ControlType
  /** Cell the value goes to, e.g. "$C$1" or "Data!$C$1". */
  cell?: string
  /** Cells a list shows. */
  range?: string
  /** Check boxes and option buttons. */
  checked?: boolean | 'mixed'
  /** Chosen entry (1-based) of a list; several with `multi`. */
  selected?: number
  selection?: number[]
  multi?: 'multi' | 'extended'
  /** Lines of an open combo box. */
  lines?: number
  value?: number
  min?: number
  max?: number
  step?: number
  page?: number
  horizontal?: boolean
  /** First option button of its group. */
  first?: boolean
  flat?: boolean
}

export interface ShapeDef extends ObjectProps, Turned, ShapeEffects {
  id: string
  /** Object of the file it was copied from on this sheet: what of that is not modelled is saved with it. */
  copyOf?: string
  anchor: ObjectAnchor
  kind: 'shape' | 'line' | 'group' | 'control' | 'slicer' | 'other'
  /** Not for groups and controls. */
  geom?: ShapeGeom
  /** Absent = none. */
  fill?: ShapeFill
  line?: ShapeLine
  text?: ShapeText
  /** Inserted as a text box (Excel treats an empty one differently). */
  textBox?: boolean
  /** The text is that of a cell, e.g. "Sheet1!$A$1". */
  textLink?: string
  /** Shapes the ends of a connector are glued to, and the connection site there. */
  ends?: { start?: { id: string; site: number }; end?: { id: string; site: number } }
  /** Size of the coordinates its members' boxes are in. */
  space?: { w: number; h: number }
  control?: ControlDef
  slicer?: SlicerView
  /** An object that is only shown: what it is, and what there is of it to draw. */
  other?: { what: string; parts?: ShapeDef[]; space?: { w: number; h: number } }
}
