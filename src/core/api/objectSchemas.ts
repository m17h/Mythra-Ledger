/** Schemas of Claude's tools for drawing objects, checkboxes in cells, and comments (spread into the registry in schemas.ts). */
import { z } from 'zod'
import { SHAPE_GALLERY, WORDART } from '../shapes/make'
import { isPreset } from '../shapes/geometry'
import { WARPS } from '../shapes/warp'
import { chartColor as color, chartFill, chartLine } from './chartSchemas'
import { SLICER_HELP, slicerPatch } from './slicerSchemas'

const text = z.string().max(32767)
const share = z.number().min(0).max(1)
const cellRef = z.string().min(1).max(300)
const arrow = z.strictObject({ type: z.enum(['triangle', 'stealth', 'diamond', 'oval', 'arrow']), width: z.enum(['sm', 'med', 'lg']).optional(), length: z.enum(['sm', 'med', 'lg']).optional() })
const fill = chartFill.extend({
  gradient: z.strictObject({ stops: z.array(z.strictObject({ at: share, color, transparency: share.optional() })).min(2).max(10), angle: z.number().min(0).max(360).optional(), path: z.enum(['circle', 'rect', 'shape']).optional() }).optional(),
  pattern: z.strictObject({ name: z.string().max(30), back: color }).optional()
})
const line = z.strictObject({ ...chartLine.shape, start: arrow.nullable().optional(), end: arrow.nullable().optional() })
const hex = z.string().regex(/^#[0-9a-f]{6}$/i)
const shadow = z.strictObject({ color, transparency: share.optional(), blur: z.number().min(0).max(100).optional(), distance: z.number().min(0).max(200).optional(), angle: z.number().min(0).max(360).optional(), inner: z.boolean().optional() })
const glow = z.strictObject({ color, transparency: share.optional(), size: z.number().min(0.5).max(150) })
const reflection = z.strictObject({ transparency: share.optional(), size: z.number().min(0.01).max(1).optional(), distance: z.number().min(0).max(100).optional() })
const look = { font: z.string().min(1).max(100), size: z.number().min(1).max(400), color, bold: z.boolean(), italic: z.boolean(), underline: z.enum(['single', 'double']), strike: z.boolean(), raise: z.enum(['super', 'sub']) }
const optional = <T extends z.ZodRawShape>(shape: T) => z.strictObject(shape).partial().shape
const align = z.enum(['left', 'center', 'right', 'justify'])
const words = z.strictObject({
  text, paras: z.array(z.strictObject({ runs: z.array(z.strictObject({ text, ...optional(look) })).max(500), align: align.optional(), bullet: z.string().max(5).optional() })).max(500),
  font: look.font.nullable(), size: look.size.nullable(), color: color.nullable(), bold: z.boolean(), italic: z.boolean(), underline: look.underline.nullable(), strike: z.boolean(),
  align, vertical: z.enum(['top', 'middle', 'bottom']), insets: z.tuple([z.number().min(0), z.number().min(0), z.number().min(0), z.number().min(0)]).nullable(), wrap: z.boolean(),
  form: z.enum(WARPS.map(([id]) => id) as [string, ...string[]]).nullable()
}).partial()

const lines = new Set<string>(SHAPE_GALLERY[0][1].filter((id) => id !== 'freeform' && id !== 'scribble'))
export const isLinePreset = (id: string): boolean => lines.has(id)
const preset = z.string().refine((p) => p === 'textBox' || lines.has(p) || isPreset(p), 'Unknown preset. Use action help for the list.')
const controlType = z.enum(['checkBox', 'optionButton', 'groupBox', 'listBox', 'comboBox', 'scrollBar', 'spinner', 'label', 'button'])
const whole = z.number().int().min(0).max(30000)
const control = z.strictObject({
  cell: cellRef.nullable(), range: cellRef.nullable(), checked: z.union([z.boolean(), z.literal('mixed')]), selected: z.number().int().min(0), selection: z.array(z.number().int().min(1)).max(5000), multi: z.enum(['multi', 'extended']).nullable(), lines: z.number().int().min(1).max(100),
  value: whole, min: whole, max: whole, step: whole, page: whole
}).partial()

/** `data` of the shape tool. Unknown fields are refused, so a misspelt one is not lost silently; null takes a field away. */
export const shapeData = z.strictObject({
  name: z.string().min(1).max(255), alt: text.nullable(), altTitle: text.nullable(), hidden: z.boolean(), locked: z.boolean(), print: z.boolean(), runs: z.string().max(60).nullable(), link: z.strictObject({ target: z.string().min(1).max(2083), tooltip: z.string().max(255).optional() }).nullable(),
  placement: z.enum(['moveAndSize', 'move', 'free']), rotation: z.number().min(-360).max(360), flipH: z.boolean(), flipV: z.boolean(),
  adjust: z.record(z.string(), z.number()), fill: fill.nullable(), line: line.nullable(), shadow: shadow.nullable(), glow: glow.nullable(), softEdge: z.number().min(0.5).max(100).nullable(), reflection: reflection.nullable(), text: z.union([text, words]), textLink: cellRef.nullable(), control, slicer: slicerPatch
}).partial()
export type ShapeData = z.infer<typeof shapeData>

export const SHAPE_HELP = {
  presets: Object.fromEntries(SHAPE_GALLERY.map(([name, ids]) => [name, ids.filter((id) => id !== 'freeform' && id !== 'scribble')])),
  wordArt: WORDART.map(([name], i) => `${i}: ${name}`),
  data: {
    general: 'name, alt, altTitle, hidden, locked, print, runs (name of a saved action of the workbook that a click runs), link {target: https/mailto or "#Sheet2!A1", tooltip}, placement moveAndSize|move|free (with the cells), rotation (degrees clockwise), flipH, flipV. null removes a field',
    look: 'fill {color,transparency 0-1} or {gradient:{stops:[{at 0-1,color,transparency}],angle,path circle|rect|shape}} or {color,pattern:{name:"pct20",back}} (replaces the old fill; null = none); line {color,width in points,dash solid|sysDot|sysDash|dash|dashDot|lgDash|lgDashDot|lgDashDotDot,transparency,start/end arrowhead {type triangle|stealth|diamond|oval|arrow,width,length sm|med|lg}} (merges; null = none); shadow {color,transparency,blur,distance,angle,inner}; glow {color,transparency,size}; softEdge (points); reflection {transparency,size 0-1,distance}; adjust {adj1: 25000} (yellow handles). Colors: "#RRGGBB" or theme colors "accent1", "tx1 lumMod:65000 lumOff:35000"',
    text: 'text: "words" or {text, font,size,color,bold,italic,underline,strike,align left|center|right|justify (for the whole text), vertical top|middle|bottom, insets [left,top,right,bottom px], wrap, form (bends the text: textWave1, textArchUp, textCircle, textInflate, textTriangle ...; null = straight), paras:[{align,bullet,runs:[{text,font,size,color,bold,italic,underline,strike,raise}]}] for mixed formatting}. textLink "Sheet1!$A$1": the text is that of a cell',
    control: 'control {cell: linked cell, range: entries of a listBox or comboBox, checked true|false|"mixed", selected (1-based), multi + selection, lines, value/min/max/step/page (scrollBar, spinner)}. The caption is data.text',
    slicer: SLICER_HELP
  }
}

const sheet = z.string().optional().describe('Sheet name or id; omitted means active sheet')
const id = z.string().min(1)
const glue = z.strictObject({ id, site: z.number().int().min(0).optional() })
export const objectRegistry = {
  shape: {
    description: `Drawing objects on a sheet, saved as real Excel objects: shapes, text boxes, lines and connectors, WordArt, form controls, slicers and timelines, groups. Pictures and charts can be listed, moved, renamed, aligned, grouped, ordered and deleted here too (chart contents: chart tool). Actions: list (all, or everything about one id; a name works as id too); add; update; delete (asks the user); duplicate; group; ungroup; order; align; help (all presets and every field of data; call it once before detailed formatting).
add: preset ("rect", "roundRect", "ellipse", "rightArrow", "flowChartDecision", "textBox", "arrow", "elbowArrow", ...), or wordArt = number of the style, or control = a form control, or data.slicer {table or pivot, field, timeline?}. at = cell (top-left) or range to cover ("B2:D6"), width/height in pixels, dx/dy = pixels inside that cell. from/to {id, site?} glue the ends of a line to shapes; it then follows them.
update: id + any of preset, at, width, height, from, to (null lets go), data. data:{text:{text:"Total",bold:true,align:"center",vertical:"middle"},fill:{color:"accent2"},line:null}.
order: front|back|forward|backward. align: left|center|right|top|middle|bottom|distributeH|distributeV with ids. For checkboxes in cells use the checkbox tool. Slicers and timelines: data.slicer {choose:["West"]} or {from,to} filters, connect:[PivotTables], style, columns, caption, ... (see help); the filter is the one of their table or PivotTable.`,
    schema: z.strictObject({
      sheet, action: z.enum(['list', 'add', 'update', 'delete', 'duplicate', 'group', 'ungroup', 'order', 'align', 'help']), id: id.optional(), ids: z.array(id).min(1).max(1000).optional(),
      preset: preset.optional(), wordArt: z.number().int().min(0).max(WORDART.length - 1).optional(), control: controlType.optional(), at: z.string().optional(), width: z.number().min(0).max(20000).optional(), height: z.number().min(0).max(20000).optional(), dx: z.number().min(0).max(4096).optional(), dy: z.number().min(0).max(4096).optional(),
      from: glue.nullable().optional(), to: glue.nullable().optional(), order: z.enum(['front', 'back', 'forward', 'backward']).optional(), align: z.enum(['left', 'center', 'right', 'top', 'middle', 'bottom', 'distributeH', 'distributeV']).optional(), data: z.record(z.string(), z.unknown()).optional()
    })
  },
  checkbox: {
    description: 'Checkboxes in cells (cells with TRUE/FALSE shown as a box to tick; formulas read them as TRUE/FALSE). Actions: insert (empty cells become FALSE; checked sets all), set (checked true/false for the boxes in range), remove (the cells keep TRUE/FALSE, use clear_range to empty them), list (paginated).',
    schema: z.strictObject({ sheet, action: z.enum(['insert', 'set', 'remove', 'list']), range: z.string().optional().describe('A1 reference; required except for list'), checked: z.boolean().optional(), offset: z.number().int().min(0).default(0), limit: z.number().int().min(1).max(2000).default(500) })
  },
  comment: {
    description: `Comments (threads with replies) and notes (yellow boxes) on cells; a cell holds one or the other. Actions: list (sheet, or range; kind comment|note; paginated); add (new comment on range top-left); reply; edit (text; id of a reply, default the first comment); delete (whole comment, or the reply id; asks the user); resolve; reopen; note (write the note of a cell; no text removes it, which asks the user; the default action); show_note / hide_note (keep in view; without range all of the sheet); format_note (style: font of all its text, fill #RRGGBB or null); convert_note (to a comment; formatting is lost, asks the user). "@Name" of someone who writes in the workbook mentions them. What you write is signed Claude.`,
    schema: z.strictObject({
      sheet, action: z.enum(['list', 'add', 'reply', 'edit', 'delete', 'resolve', 'reopen', 'note', 'format_note', 'show_note', 'hide_note', 'convert_note']).default('note'), range: z.string().optional().describe('Cell of the comment; required except for list, show_note and hide_note'), id: z.string().optional(), text: text.optional(),
      style: z.strictObject({ font: z.string().max(100), size: z.number().min(1).max(409), bold: z.boolean(), italic: z.boolean(), underline: z.boolean(), color: hex, fill: hex.nullable() }).partial().optional(),
      author: z.string().max(100).optional().describe('Only for a new note; default Claude'), kind: z.enum(['comment', 'note']).optional(), offset: z.number().int().min(0).default(0), limit: z.number().int().min(1).max(500).default(100)
    })
  }
}
