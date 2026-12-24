/** New objects as Excel makes them: the gallery of shapes, and what a new one looks like. Pure TS. */
import { isPreset } from './geometry'
import type { ShapeDef, ShapeText, TextLook } from './types'

/** Categories of Insert › Shapes with the presets in them, in Excel's order. */
export const SHAPE_GALLERY: readonly (readonly [string, readonly string[]])[] = [
  ['Lines', ['line', 'arrow', 'doubleArrow', 'elbow', 'elbowArrow', 'elbowDoubleArrow', 'curved', 'curvedArrow', 'curvedDoubleArrow', 'freeform', 'scribble']],
  ['Rectangles', ['rect', 'roundRect', 'snip1Rect', 'snip2SameRect', 'snip2DiagRect', 'snipRoundRect', 'round1Rect', 'round2SameRect', 'round2DiagRect']],
  ['Basic Shapes', ['textBox', 'ellipse', 'triangle', 'rtTriangle', 'parallelogram', 'trapezoid', 'diamond', 'pentagon', 'hexagon', 'heptagon', 'octagon', 'decagon', 'dodecagon', 'pie', 'chord', 'teardrop', 'frame', 'halfFrame', 'corner', 'diagStripe', 'plus', 'plaque', 'can', 'cube', 'bevel', 'donut', 'noSmoking', 'blockArc', 'foldedCorner', 'smileyFace', 'heart', 'lightningBolt', 'sun', 'moon', 'cloud', 'arc', 'bracketPair', 'bracePair', 'leftBracket', 'rightBracket', 'leftBrace', 'rightBrace']],
  ['Block Arrows', ['rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'leftRightArrow', 'upDownArrow', 'quadArrow', 'leftRightUpArrow', 'bentArrow', 'uturnArrow', 'leftUpArrow', 'bentUpArrow', 'curvedRightArrow', 'curvedLeftArrow', 'curvedUpArrow', 'curvedDownArrow', 'stripedRightArrow', 'notchedRightArrow', 'homePlate', 'chevron', 'rightArrowCallout', 'downArrowCallout', 'leftArrowCallout', 'upArrowCallout', 'leftRightArrowCallout', 'quadArrowCallout', 'circularArrow']],
  ['Equation Shapes', ['mathPlus', 'mathMinus', 'mathMultiply', 'mathDivide', 'mathEqual', 'mathNotEqual']],
  ['Flowchart', ['flowChartProcess', 'flowChartAlternateProcess', 'flowChartDecision', 'flowChartInputOutput', 'flowChartPredefinedProcess', 'flowChartInternalStorage', 'flowChartDocument', 'flowChartMultidocument', 'flowChartTerminator', 'flowChartPreparation', 'flowChartManualInput', 'flowChartManualOperation', 'flowChartConnector', 'flowChartOffpageConnector', 'flowChartPunchedCard', 'flowChartPunchedTape', 'flowChartSummingJunction', 'flowChartOr', 'flowChartCollate', 'flowChartSort', 'flowChartExtract', 'flowChartMerge', 'flowChartOnlineStorage', 'flowChartDelay', 'flowChartMagneticTape', 'flowChartMagneticDisk', 'flowChartMagneticDrum', 'flowChartDisplay']],
  ['Stars and Banners', ['irregularSeal1', 'irregularSeal2', 'star4', 'star5', 'star6', 'star7', 'star8', 'star10', 'star12', 'star16', 'star24', 'star32', 'ribbon2', 'ribbon', 'ellipseRibbon2', 'ellipseRibbon', 'verticalScroll', 'horizontalScroll', 'wave', 'doubleWave']],
  ['Callouts', ['wedgeRectCallout', 'wedgeRoundRectCallout', 'wedgeEllipseCallout', 'cloudCallout', 'borderCallout1', 'borderCallout2', 'borderCallout3', 'accentCallout1', 'accentCallout2', 'accentCallout3', 'callout1', 'callout2', 'callout3', 'accentBorderCallout1', 'accentBorderCallout2', 'accentBorderCallout3']]
]

const NAMES: Record<string, string> = {
  line: 'Line', arrow: 'Line Arrow', doubleArrow: 'Line Arrow: Double', elbow: 'Connector: Elbow', elbowArrow: 'Connector: Elbow Arrow', elbowDoubleArrow: 'Connector: Elbow Double-Arrow', curved: 'Connector: Curved', curvedArrow: 'Connector: Curved Arrow', curvedDoubleArrow: 'Connector: Curved Double-Arrow',
  freeform: 'Freeform: Shape', scribble: 'Freeform: Scribble', textBox: 'Text Box', rect: 'Rectangle', roundRect: 'Rectangle: Rounded Corners', snip1Rect: 'Rectangle: Single Corner Snipped', snip2SameRect: 'Rectangle: Top Corners Snipped', snip2DiagRect: 'Rectangle: Diagonal Corners Snipped', snipRoundRect: 'Rectangle: Top Corners, One Rounded and One Snipped',
  round1Rect: 'Rectangle: Single Corner Rounded', round2SameRect: 'Rectangle: Top Corners Rounded', round2DiagRect: 'Rectangle: Diagonal Corners Rounded', ellipse: 'Oval', triangle: 'Isosceles Triangle', rtTriangle: 'Right Triangle', pentagon: 'Regular Pentagon', pie: 'Partial Circle', corner: 'L-Shape', diagStripe: 'Diagonal Stripe', plus: 'Cross', can: 'Cylinder',
  bevel: 'Rectangle: Beveled', donut: 'Circle: Hollow', noSmoking: '"Not Allowed" Symbol', foldedCorner: 'Rectangle: Folded Corner', bracketPair: 'Double Bracket', bracePair: 'Double Brace', uturnArrow: 'Arrow: U-Turn', homePlate: 'Arrow: Pentagon', chevron: 'Arrow: Chevron', circularArrow: 'Arrow: Circular',
  mathPlus: 'Plus Sign', mathMinus: 'Minus Sign', mathMultiply: 'Multiplication Sign', mathDivide: 'Division Sign', mathEqual: 'Equals', mathNotEqual: 'Not Equal', flowChartInputOutput: 'Flowchart: Data', flowChartOffpageConnector: 'Flowchart: Off-page Connector', flowChartPunchedCard: 'Flowchart: Card', flowChartOnlineStorage: 'Flowchart: Stored Data', flowChartMagneticTape: 'Flowchart: Sequential Access Storage', flowChartMagneticDrum: 'Flowchart: Direct Access Storage',
  irregularSeal1: 'Explosion: 8 Points', irregularSeal2: 'Explosion: 14 Points', ribbon2: 'Ribbon: Tilted Up', ribbon: 'Ribbon: Tilted Down', ellipseRibbon2: 'Ribbon: Curved and Tilted Up', ellipseRibbon: 'Ribbon: Curved and Tilted Down', verticalScroll: 'Scroll: Vertical', horizontalScroll: 'Scroll: Horizontal', doubleWave: 'Double Wave',
  wedgeRectCallout: 'Speech Bubble: Rectangle', wedgeRoundRectCallout: 'Speech Bubble: Rectangle with Corners Rounded', wedgeEllipseCallout: 'Speech Bubble: Oval', cloudCallout: 'Thought Bubble: Cloud'
}
const words = (s: string) => s.replace(/([a-z])([A-Z0-9])/g, '$1 $2').replace(/^./, (c) => c.toUpperCase())
/** What the gallery calls a preset or tool. */
export function shapeLabel(id: string): string {
  if (NAMES[id]) return NAMES[id]
  let m = /^flowChart(.+)$/.exec(id)
  if (m) return `Flowchart: ${words(m[1])}`
  if ((m = /^star(\d+)$/.exec(id))) return `Star: ${m[1]} Points`
  if ((m = /^(accentBorder|accent|border|)callout(\d)$/i.exec(id))) return `Callout: ${['Line', 'Bent Line', 'Double Bent Line'][Number(m[2]) - 1]}${{ accentborder: ' with Border and Accent Bar', accent: ' with Accent Bar', border: '', '': ' with No Border' }[m[1].toLowerCase()]}`
  if ((m = /^(.+)ArrowCallout$/.exec(id))) return `Callout: ${words(m[1])} Arrow`
  if ((m = /^(.+)Arrow$/.exec(id))) return `Arrow: ${words(m[1])}`
  return words(id)
}

const LINES: Record<string, [string, number]> = { line: ['line', 0], arrow: ['straightConnector1', 1], doubleArrow: ['straightConnector1', 2], elbow: ['bentConnector3', 0], elbowArrow: ['bentConnector3', 1], elbowDoubleArrow: ['bentConnector3', 2], curved: ['curvedConnector3', 0], curvedArrow: ['curvedConnector3', 1], curvedDoubleArrow: ['curvedConnector3', 2] }
/** Presets that are only lines: they start without a fill. */
const OPEN = new Set(['arc', 'bracketPair', 'bracePair', 'leftBracket', 'rightBracket', 'leftBrace', 'rightBrace'])

export type NewShape = Pick<ShapeDef, 'kind'> & Partial<Omit<ShapeDef, 'id' | 'anchor'>>
const OUTLINE = { color: 'accent1 shade:15000', width: 1.5 }
const textFor = (color: string): ShapeText => ({ paras: [{ runs: [] }], look: { size: 11, color }, clip: true })

/** What a drag with a tool of the gallery makes; null for tools that are drawn point by point, and names nobody knows. */
export function newShape(id: string): NewShape | null {
  if (id === 'textBox') return { kind: 'shape', geom: { preset: 'rect' }, textBox: true, fill: { color: 'bg1' }, line: { color: 'bg1 shade:50000', width: 0.75 }, text: textFor('tx1') }
  const l = LINES[id]
  if (l) return { kind: 'line', geom: { preset: l[0] }, line: { color: 'accent1', width: 1, ...(l[1] ? { end: { type: 'triangle' } } : {}), ...(l[1] > 1 ? { start: { type: 'triangle' } } : {}) } }
  if (!isPreset(id)) return null
  if (OPEN.has(id)) return { kind: 'shape', geom: { preset: id }, line: { color: 'accent1', width: 1 }, text: textFor('tx1') }
  return { kind: 'shape', geom: { preset: id }, fill: { color: 'accent1' }, line: OUTLINE, text: textFor('bg1') }
}
export const newFreeform = (path: string, closed: boolean): NewShape => ({ kind: 'shape', geom: { path }, ...(closed ? { fill: { color: 'accent1' } } : {}), line: closed ? OUTLINE : { color: 'accent1', width: 1 }, text: textFor(closed ? 'bg1' : 'tx1') })

/** Looks of Insert › WordArt: name, look of the letters. */
export const WORDART: readonly (readonly [string, TextLook])[] = [
  ['Fill: Black, Text color 1', { color: 'tx1' }], ['Fill: Blue, Accent color 1', { color: 'accent1' }], ['Fill: Orange, Accent color 2', { color: 'accent2' }], ['Fill: White; Outline: Accent color 1', { color: 'bg1', outline: { color: 'accent1', width: 1 } }], ['Fill: Accent color 1; Outline: Text color 1', { color: 'accent1', outline: { color: 'tx1', width: 0.75 } }],
  ['Outline: Accent color 2', { color: 'bg1', outline: { color: 'accent2', width: 1.5 }, bold: true }], ['Fill: Gray, Accent color 3', { color: 'accent3', bold: true }], ['Fill: Gold, Accent color 4', { color: 'accent4', bold: true }], ['Outline: Accent color 5', { noFill: true, outline: { color: 'accent5', width: 1 }, bold: true }], ['Fill: Green, Accent color 6', { color: 'accent6', bold: true }]
]
export const newWordArt = (look: TextLook, text = 'Your text here'): NewShape => ({ kind: 'shape', geom: { preset: 'rect' }, textBox: true, text: { paras: [{ align: 'center', runs: [{ text, size: 54, ...look }] }], wrap: false, fit: 'shape' } })

/** Size of a shape that is clicked into the sheet instead of drawn. */
export const DEFAULT_SIZE = 96
