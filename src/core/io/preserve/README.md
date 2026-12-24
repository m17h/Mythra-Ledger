# Preserved file content

Opening a file and saving it must not cost the user anything the app has no feature for. This
folder keeps such content at import (`Workbook.preserved`) and writes it back on save. The rest of
the app only uses `index.ts`.

| File | Does |
| --- | --- |
| `claims.ts` | The lists of what the **model** owns. Everything not listed is preserved |
| `capture.ts` | Import side. Fills `Workbook.preserved` (`types.ts`); leaves it undefined for plain files |
| `styles.ts` | Reads the file's styles for the model (`StyleSource`), and keeps what the model has no field for in `CellStyle.native` (character sets, indexed colours, reading order) |
| `richSst.ts` | Runs of the shared strings, for the model (`CellStyle.rich`, `model/richText.ts`) |
| `changes.ts` | Replays `Workbook.structuralLog` over references (`Adjuster`) |
| `parts.ts` | Writes kept parts under names that cannot collide with generated ones |
| `save.ts` | Export side (`Keeper`, `SheetKeeper`), driven by `save/leanPackage.ts` |
| `losses.ts` | `saveLosses` / `fileFacts`: what a save would lose, found by doing a save without cells |
| `xml.ts` | A small XML tree that keeps prefixes and order; `merge3` |
| `fixture.ts` | Tests: a file with everything in it, and `Package.problems()`, the validity checks |

## How it works

- **Nothing kept is ever edited.** `preserved` stays as it was at import (parts still compressed).
  A save combines three things: what the file said, what the model said at import (`was`), and what
  the model says now. Where the model still says `was`, the file's own XML is written; where the
  user changed something, the model wins, attribute by attribute (`merge3`).
- **Positions.** Structural commands append to `Workbook.structuralLog` (undo removes the entry).
  On save every reference in preserved XML goes through the same adjustment as cell formulas.
  Sheets are identified by id, so renames, moves, duplicates and deletions are covered too.
- **Formatting** has a model (theme colours, gradients, cell styles, runs; docs/ARCHITECTURE.md,
  "Formatting"). What is left here are single attributes: `CellStyle.native` is written for every part
  of a style that is as it was at import, `RichRun.extra` for its run, and the theme part is kept whole
  (`preserved.theme`) with only the colours and fonts exchanged when the user switches them.
- **Losses.** Whatever `save.ts` has to leave out it reports with `lose(kind, message, sheet)`. The
  dialogs in `renderer/src/files/fidelity.ts` show those messages, so write them for users.
- With any preserved content every save goes through the lean writer; ExcelJS's exporter is only used
  for workbooks without it. `forExcelJS` (`../ooxml.ts`) keeps unknown parts away from ExcelJS on import.

## Taking something over ("claiming")

When the app gets a real model for something that is preserved today:

1. Read it into the model at the end of the import (`buildImportedWorkbook` in `../xlsx.ts`, after
   the capture ran; both importers use it).
2. Write it in `../save/leanPackage.ts`.
3. Stop preserving it, in one of two ways:
   - The model covers **all** of it: add the relationship kind, element name or ext uri to the lists
     in `claims.ts`.
   - The model covers **some** of it (say, PivotTables but not OLAP ones): call the functions below
     for each one that was read. The others keep being preserved.

```ts
import { keptParts, keptRels, keptText, claimPart, claimElement, claimExt } from '@core/io/preserve'

for (const part of keptParts(wb, sheet.id, 'pivotTable')) {   // sheet id, or null for the workbook
  const xml = await keptText(wb, part)                        // keptRels(wb, part): what it points at
  if (!readPivot(sheet, xml)) continue                        // not one we can model: stays preserved
  claimPart(wb, part)                                         // it, and what only it used, is gone
}
claimElement(wb, sheet.id, 'customSheetViews')                // null instead of the id: <workbook>
claimExt(wb, sheet.id, '{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}')
```

Drawing objects do neither: `../shapes/read.ts` gives every object of a drawing to the model (what it cannot
hold as a shape of kind `other`) and keeps the XML it came from in `PreservedSheet.drawing.objects`. On save
an untouched object is written as it was, a changed one is merged into its XML (`mergeObject`), one that is
gone from the model is left out, and a copy (`copyOf`) starts from the XML of its original. `keptObject`
returns that XML.

PivotTables do neither: the model reads them and their raw parts stay as well, listed in
`preserved.livePivots`. `../pivot/save.ts` writes all of them, from the raw parts while a definition
is unchanged, so that `save.ts` here skips the listed ones.

Claim **while importing**. Preserved XML has the positions of the opened file: once the user has
edited, they no longer match the sheet.

What later work replaces:

| Feature | Preserved as | Replace |
| --- | --- | --- |
| Slicers of cubes, of read-only PivotTables or without a source | parts below sheets and the workbook, `extLst`, a shape of kind `other`; `syncSlicer` in `save.ts` keeps them connected to live PivotTables. All others are in the model (`../slicers/read.ts`, `save.ts`) | nothing planned |
| PivotTables of an outside source or the Data Model | the raw parts; `SheetProps.pivots` has a `readOnly` definition with the reason | nothing planned |
| SmartArt, ink, OLE objects, ActiveX controls | a shape of kind `other` with their XML and parts; shown from the fallback drawing or as a frame | nothing planned |
| Effects, 3-D, text warps and extensions of shapes | the XML of the object, see above | extend `ShapeDef`, `../shapes/read.ts` and `write.ts` |
| Charts: what `ChartDef` does not say (effects, gradients, 3-D rotation, shapes inside) | the chart part; an edited chart is merged into it (`../chartMerge.ts`) | extend `ChartDef`, `chartRead.ts` and `chartWrite.ts`; shorten `chartDetails` |
| What `<sheetView>` and `<workbookView>` say besides `WorkbookProps.windows` (page layout, tab bar) | their attributes; `putViews` / `putBookViews` in `../viewXml.ts` change only what moved | extend `BookWindow` |
| Map charts | the `chartex` part with projection, region and cached outlines; shown as title and data | nothing planned |
| Notes: what `Comment` does not say (font tables, shape style) | `PreservedNote`: the XML of the note and of its box | nothing planned |
| Links to programs (DDE, OLE) | `externalLink` parts; links to workbooks are in the model (`../linksXml.ts`) | nothing planned |
| Queries in M that cannot be translated, connections of other kinds | the DataMashup part, `connections.xml`, `queryTables`; `../queriesXml.ts` merges into them | extend `query/m/read.ts` |

## What is not kept

Each of these produces a line in the warning before the save, which says what to do about it:

- macros when saving as .xlsx; digital signatures; the change history of legacy shared workbooks;
- what a chart part cannot keep when the type of the chart changes (3-D view, effects);
- slicers and timelines the user connected to nothing;
- PivotTables whose data nobody has any more. That takes a file saved without its source data whose
  source is gone too, and a change of the report: otherwise the cache is written from the source as it is
  (columns renamed since under their old names), from the data that was kept when it was deleted
  (`src/core/pivot/kept.ts`), or from the cache of the file;
- PivotTables with contradicting parts, when an edit goes through the middle of them;
- number formats that values pasted from a linked data type brought along;
- in files with damaged relationships, what could not be found.

Files in the Strict Open XML format are turned into the usual format before they are read
(`../strict.ts`), so nothing of them is lost; they are saved in the usual one.

Known limits without a warning: the tables of a duplicated sheet have only what the model knows; what an opened file had already lost (its signature, say) is not
remembered in a document recovered by AutoRecover.

## Things Excel does not accept

Found by opening saved files in Excel; `Package.problems()` checks for them. Add to it when you find
another one.

- Lists without entries (`<cellWatches/>`, `<x14:conditionalFormattings/>`), elements out of order,
  a relationship id used twice.
- Error values other than the classic ones in `<v>` (`../fileErrors.ts`): `#SPILL!` and `#CALC!`
  formulas are written without a stored result.
- `#REF!` in the source of a sparkline (the element is left out instead).
- A table filled by a query whose columns, header row or range differ from the fields, `headers` and
  hidden name (`ExternalData_1`) of its query: Excel refuses the whole file. `save.ts` rewrites all
  three from the table (`queryFields`, `queryNames`). The name leaves out the totals row and columns
  added at either side.
- Accepted, but wrong: more than one tab with `tabSelected` (sheets open grouped), and control ids
  used on two sheets (the control appears twice).
