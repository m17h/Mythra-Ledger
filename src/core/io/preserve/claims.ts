/**
 * Who owns what. Everything NOT listed here is kept as it was in the file and written back.
 *
 * To take something over ("claim" it) once the app has a real model for it:
 *  1. read it in the importer (buildImportedWorkbook, `ctx.source.zip`) into the model,
 *  2. write it in save/leanPackage.ts,
 *  3. add its relationship type / element / ext uri to the lists below.
 * If the model only covers part of the files (say, PivotTables but not OLAP ones), leave the lists
 * alone and call claimPart / claimExt / claimElement / claimDrawingObjects (index.ts) at the end of
 * the import for each one that was read; the rest keeps being preserved.
 */

const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const REL = {
  office: OFFICE,
  drawing: `${OFFICE}/drawing`,
  chart: `${OFFICE}/chart`,
  image: `${OFFICE}/image`,
  vml: `${OFFICE}/vmlDrawing`,
  comments: `${OFFICE}/comments`,
  table: `${OFFICE}/table`,
  pivotTable: `${OFFICE}/pivotTable`,
  pivotCache: `${OFFICE}/pivotCacheDefinition`,
  threaded: 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment',
  slicer: 'http://schemas.microsoft.com/office/2007/relationships/slicer',
  slicerCache: 'http://schemas.microsoft.com/office/2007/relationships/slicerCache',
  timeline: 'http://schemas.microsoft.com/office/2011/relationships/timeline',
  timelineCache: 'http://schemas.microsoft.com/office/2011/relationships/timelineCache',
  vba: 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'
} as const

/** Compare relationship types by their last segment: writers differ in the base URL. */
export const relKind = (type: string): string => type.slice(type.lastIndexOf('/') + 1)

export const CLAIMED = {
  /** Relationship kinds of the package root. */
  root: new Set(['officeDocument', 'core-properties', 'extended-properties', 'origin']),
  /** Relationship kinds of the workbook: in the model, or derived data that Excel rebuilds. */
  workbook: new Set(['worksheet', 'styles', 'sharedStrings', 'calcChain', 'sheetMetadata', 'volatileDependencies', 'revisionHeaders', 'usernames', 'theme']),
  /** Children of <workbook>. Those marked in PARTIAL below are merged. */
  workbookElements: new Set(['fileVersion', 'sheets', 'definedNames', 'fileSharing', 'workbookProtection', 'fileRecoveryPr', 'revisionPtr', 'AlternateContent']),
  /** Relationship kinds of a worksheet (`drawing` and `vmlDrawing` contents are handled one by one). */
  sheet: new Set(['hyperlink', 'drawing', 'comments', 'table']),
  /** Children of <worksheet> that always come from the model. */
  sheetElements: new Set(['dimension', 'cols', 'sheetData', 'sheetProtection', 'protectedRanges', 'scenarios', 'sortState', 'mergeCells', 'dataValidations', 'hyperlinks', 'rowBreaks', 'colBreaks', 'cellWatches', 'ignoredErrors', 'drawing', 'legacyDrawing', 'tableParts']),
  /** Worksheet extensions in the model: sparklines, data validations with references to other sheets. */
  sheetExt: new Set(['{05C60535-1F16-4FD2-B633-F4F36F0B64E0}', '{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}'])
}

/** Children of <worksheet> the model has in part: merged attribute by attribute (xml.ts merge3). */
export const MERGED_SHEET_ELEMENTS = new Set(['sheetPr', 'sheetViews', 'sheetFormatPr', 'autoFilter', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter'])

/** CT_Worksheet and CT_Workbook child order (Excel repairs files that break it). */
export const SHEET_ORDER = ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst']
export const WORKBOOK_ORDER = ['fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets', 'functionGroups', 'externalReferences', 'definedNames', 'calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst']
