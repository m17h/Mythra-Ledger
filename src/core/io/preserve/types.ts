/**
 * What is kept of an opened file. Plain data, filled once by capture.ts and never changed
 * afterwards: edits live in the model and in Workbook.structuralLog, and save.ts combines the
 * three. See README.md in this folder for how a later feature takes ("claims") something over.
 */
import type { CellValue } from '../../model/types'
import type { Workbook } from '../../model/workbook'
import type { FeatureBag } from '../featureBag'
import type { Person } from '../commentsXml'
import type { RawControl } from '../shapes/controls'

/** A relationship of a preserved part (or of the workbook / a sheet / a drawing). */
export interface PreservedRel {
  id: string
  type: string
  /** Target as written (external relationships only). */
  target?: string
  /** Package part it points at (internal relationships). */
  part?: string
}

/** One package part kept byte for byte, still compressed as it was in the file. */
export interface PreservedPart {
  name: string
  contentType: string
  /** 0 = stored, 8 = deflate. */
  method: number
  size: number
  crc: number
  data: Uint8Array
  rels: PreservedRel[]
}

/** An object of a sheet's drawing, by the id its model object has (io/shapes/read.ts). */
export interface PreservedObject {
  id: string
  type: 'shape' | 'image' | 'chart'
  /** Its element, a group's without the members. Empty: a chart of our own writer, made afresh. */
  xml: string
  /** The model object at import (`objectKey`); of a chart only what the drawing says (`objectProps`). */
  was: string
  /** Charts: relationship of the part, and the definition read from it. */
  rel?: string
  chart?: string
  /** Form controls: what the worksheet, the properties part and the legacy drawing say. */
  control?: RawControl
}
/** The anchor of an object that is in no group; <object/> stands where the object goes. */
export interface PreservedFrame { id: string; xml: string; anchor: string; locked: boolean; print: boolean }

export interface PreservedNote {
  row: number
  col: number
  /** Its text and formatting at import, the <text> element they came from, and the rest (`noteLookKey`). */
  text: string
  author?: string
  rich?: string
  xml: string
  look: string
  /** The VML shape drawn for it. */
  shape?: string
}

export interface PreservedSheet {
  /** Prefix declarations + mc:Ignorable of <worksheet>, for the elements below. */
  root: Record<string, string>
  /** Relationships of the sheet that something below may use. */
  rels: PreservedRel[]
  /** Elements the model knows in part: file version + what our writer made of it at import. */
  merge: { tag: string; raw: string; was: string }[]
  /** Elements the model does not know, in document order. */
  opaque: { tag: string; xml: string }[]
  /** <ext> elements of the worksheet's extLst (sparklines and data validations are in the model). */
  ext: { uri: string; xml: string }[]
  /** Conditional formats whose file version says more than the model does. */
  cf: { id: string; xml: string; was: string; rules: number[] }[]
  tables: { id: string; xml: string; was: string; rels: PreservedRel[] }[]
  drawing?: { root: Record<string, string>; objects: PreservedObject[]; frames: PreservedFrame[]; rels: PreservedRel[] }
  /** Legacy (VML) drawing: everything in it that is not a cell note. */
  vml?: { root: string; shapes: string[]; idmaps: number[]; rels: PreservedRel[] }
  notes: PreservedNote[]
}

/** A chart / dialog / macro sheet: a tab that is no worksheet. */
export interface PreservedForeignSheet {
  name: string
  state?: string
  sheetId: string
  rel: PreservedRel
  /** Model sheet it stood behind (undefined: it was first). */
  after?: string
  /** A chart sheet the model has: its id there, the chart part and what was read from the two. */
  model?: { id: string; part: string; was: string; props: string }
}

export interface PreservedBook {
  root: Record<string, string>
  rels: PreservedRel[]
  /** Children of <workbook> the model does not own, plus those it owns in part. */
  elements: { tag: string; xml: string }[]
  /** sheetId attribute per model sheet: slicers and custom views refer to it. */
  sheetIds: Record<string, string>
  foreign: PreservedForeignSheet[]
  activeSheet?: string
  /** What the file's other windows on the workbook showed (second <workbookView> on): sheet ids. */
  windowSheets?: (string | undefined)[]
  /** Custom views as they were read, by GUID: name and one key per sheet (customViewKey). A view that still says that is written with the file's own text. */
  customViews?: Record<string, { name: string; sheets: Record<string, string> }>
  /** Attributes of defined names the model has no field for (hidden, function, …) by `scope|name`. */
  nameAttrs: Record<string, Record<string, string>>
  /** Hidden names newer charts refer to their cells by (they are written directly instead). */
  chartNames?: Record<string, string>
  /** Built-in names other than print area / titles: [name, scope sheet id, formula, attributes]. */
  builtinNames: { name: string; scope?: string; formula: string; attrs: Record<string, string> }[]
}

export interface PreservedStyles {
  /** The feature property bag of the file, when it is kept: its complements of cell formats. */
  bag?: FeatureBag
  root: Record<string, string>
  /** Font 0 (what "Normal" text uses), and what our writer makes of it. */
  font?: { raw: string; was: string }
  dxfs: string[]
  tableStyles?: string
  colors?: string
  ext?: string
}

export interface PreservedLoss {
  kind: string
  message: string
  count?: number
  sheets?: string[]
}

export interface PreservedPackage {
  /** Opaque parts by their name in the opened file. */
  parts: Map<string, PreservedPart>
  /** Relationships of the package itself (docProps/custom.xml, customUI, …). */
  rootRels: PreservedRel[]
  /** Model sheets at import, in order. */
  order: { id: string; name: string }[]
  book: PreservedBook
  sheets: Map<string, PreservedSheet>
  styles?: PreservedStyles
  /** Children of docProps/core.xml and app.xml the model has no field for. */
  core: string[]
  app: string[]
  theme?: string
  /** The file has a VBA project (or Excel 4 macro sheets). */
  macros: boolean
  /** The people of the workbook's comments, when there are others than their authors. */
  persons?: Person[]
  /** PivotTable parts the model has definitions for (SheetProps.pivots): io/pivot/save.ts writes those. */
  livePivots?: Set<string>
  /**
   * Slicers and timelines the model has: caches by part, as they were at import; views by the id of their object.
   * io/slicers/save.ts writes those.
   */
  slicers?: { caches: Map<string, string>; views: Map<string, { part: string; attrs: string }> }
  /**
   * Rich values of a kind the model only shows (linked data types), with everything around them:
   * relationships of the workbook to their parts and to the metadata; `known`: the numbers pictures in
   * cells have there (with the picture they had); `fields`: what `A1.Price` gives, by number.
   */
  rich?: { rels: PreservedRel[]; known: Map<string, { vm: number; image?: string }>; fields: Map<number, Map<string, CellValue>> }
  /** Things that cannot be written back at all. */
  lost: PreservedLoss[]
}

/** A package with nothing in it: what is only in the model is written the same way as what came from a file. */
export const emptyPackage = (wb: Workbook): PreservedPackage => ({
  parts: new Map(), rootRels: [], order: wb.sheets.map((s) => ({ id: s.id, name: s.name })), sheets: new Map(), core: [], app: [], macros: false, lost: [],
  book: { root: {}, rels: [], elements: [], sheetIds: {}, foreign: [], nameAttrs: {}, builtinNames: [] }
})
