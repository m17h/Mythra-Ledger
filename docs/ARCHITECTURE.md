# Mythra Ledger — Architecture & Team Contract

Mythra Ledger is a desktop spreadsheet app (goal: near feature parity with Microsoft Excel) with one key
difference: users can plug in their existing Claude Code subscription (via the Claude Agent SDK) so
Claude can create and manage their spreadsheets with full access to the app's features.

**Must run on Windows and macOS.** Use `path.join`, `app.getPath()`, `CmdOrCtrl` accelerators,
`e.metaKey || e.ctrlKey` (mac uses Cmd) for shortcuts, no Windows-only/mac-only APIs without a
fallback, no hard-coded path separators.

## Stack
Electron 45 + electron-vite 6 + Vite 8 + React 19 + TypeScript 7 (`tsc` is the native TS 7 compiler) +
zustand + vitest 5. xlsx via `exceljs`. Claude via `@anthropic-ai/claude-agent-sdk` + `zod` 4.
Icons: `lucide-react`. Chat markdown: `react-markdown` + `remark-gfm`.

Scripts: `npm run typecheck`, `npm test` (vitest), `npm run build` (electron-vite build), `npm run verify` (all three).
Path aliases: `@core/*` -> `src/core/*`, `@renderer/*` -> `src/renderer/src/*`.

## Layout
```
src/core/            Pure TypeScript, no DOM, no Node APIs. Runs in renderer AND in tests.
  model/             Data model: addresses, types, styles, Sheet, Workbook (undo/redo, change events)
  commands/          High-level undoable operations (UI and Claude both call these)
  engine/            Formula engine (parser, evaluator, functions, dependency graph)
  format/            Number-format rendering (Excel format codes)
  io/                xlsx / csv import & export (exceljs; works in browser and node)
  io/foreign/        reads .xls, .xlsb and .ods, writes .ods (see io/README.md)
  io/preserve/       keeps what a file has and the model does not, and writes it back (README there)
  io/shapes/         drawing objects and form controls in xlsx files (DrawingML, VML, ctrlProps)
  shapes/            geometry, places, connectors, form controls and HTML/SVG of drawing objects (pure)
  comments/          comments (threads) and notes: boxes, ids, copies (pure)
  pivot/             PivotTable model (types.ts, stored in SheetProps.pivots) + pure report computation
  io/pivot/          PivotTables in xlsx files: read.ts, save.ts (one cache per shared source)
  slicers/           slicers and timelines: types, what they show, looks, drawing (pure)
  io/slicers/        slicers and timelines in xlsx files
  locale/            the user's region: separators, date order, currency, local formula text (pure)
  links/             formulas to other workbooks: links and the values kept of them (pure)
  query/             Get Data: sources, steps, runner, Power Query's language M both ways (pure)
  online/            answers of the web to WEBSERVICE and IMAGE, pictures in cells (pure)
  flashfill/         Flash Fill program inference (pure); commands/flashFill.ts applies it
  actions/           saved actions: steps, inputs, checking, running, plain words (pure)
  versions/          what differs between two workbooks, and taking a sheet or cells back (pure)
  api/               Claude tool implementations (JSON in -> commands -> JSON out)
src/shared/          Types shared by main/preload/renderer (e.g. appCommands.ts menu command ids)
src/main/            Electron main process (window, menus, dialogs, fs, Claude Agent SDK)
  crypto/            Office file encryption, encrypted journal, old .xls ciphers
  data/              reads files, folders, web addresses and SQLite for a document, only what it was granted
  versions/          version history: the store of saved versions and its limits
  claude/            Agent SDK session + in-process MCP server whose tools forward to renderer
src/preload/         contextBridge -> window.api  (one file per namespace)
src/renderer/src/    React UI
  state/doc.ts       Zustand doc store: workbook, activeSheetId, selection (shared contract)
  claude/            Claude chat panel + renderer-side tool executor
  files/             Renderer side of open/save
  data/              links, queries and web answers in the window; what the document may read
  protection/        Protection dialogs and their actions
  automate/          Automate tab: recorder, action editor and gallery, running actions
  versions/          File > Version History and its part of Options
  slicers/           slicers on the sheet, their tab and dialogs
  windows/           several windows on one workbook, custom views
```

## Tables and outlines
- Table formulas are stored with the table name (`Orders[@Qty]`); the editor hides it inside that table
  (`tables/tableModel.ts shownText`). Renaming a column by editing its header is part of that edit's undo
  step. Growth and calculated-column fill (`cmd.autoExpandTables`) are a separate undo step after it.
- `model/tableStyles.ts` holds the built-in table styles; those of a file are in `props.tableStyles`
  (`io/tableStylesXml.ts`). A table's look lies under the cells' own
  formatting, on the grid and in print.
- Filters: `SheetProps.autoFilter` is the sheet's own, `TableDef.filter` one per table (columns relative to
  the table). `model/tables.ts sheetFilters` lists them all.
- Outline groups are nested, one entry per run and level (`model/outline.ts`); `grid/outlineLayout.ts`
  places the gutter symbols. `SheetProps.hiddenFrom` hides every row from there to the end (`zeroHeight` in files).

## Formatting
- **Colours are strings**: `#RRGGBB`, or `theme:<slot>[:<tint>]` (`theme:accent1:0.4`; `themeRef` makes one).
  Store them as they are. Whatever draws, compares or exports a colour resolves it first, and only through
  `model/theme.ts`: `wb.color(c)`, `wb.shownStyle(styleId)`, `resolveColor`, `resolveStyle`. Fonts with a
  `scheme` (`minor` body, `major` headings) go through `fontNameOf`. The theme is `wb.theme`
  (`props.theme`): switching it (`commands/cellStyles.ts setTheme`) changes one property and no cell.
  Pickers: `toolbar/ColorPalette.tsx` (`ColorField` for dialogs). Built-in themes: `model/themes.ts`.
- Dialogs use `dialogs/Modal.tsx`: labels end with a colon, icon buttons have a `title`. The first field gets the focus,
  or what has `data-autofocus` (a list). Inputs and selects have a default look in `app.css`; lists with one choice are
  `whatif/parts.tsx Choices`.
- **Font names in CSS** go through `cssFamily` (`model/theme.ts`), never as they are: Excel's Aptos fonts are not installed
  outside Excel, and Calibri not on a Mac. Calibri has the digits of Aptos Narrow; Carlito (`renderer/src/fonts`, loaded only
  where Calibri is missing, in the page and in the DocumentHost worker) is as wide as Calibri. A wider stand-in shows `####`.
- **Numbers that do not fit** are shortened or hidden by `fitNumber` (`grid/render.ts`), on screen and in print. They may use
  all but `NUMBER_ROOM` of their column; AutoFit leaves `BESIDE_NUMBER` (`grid/measure.ts`). Both were measured in Excel.
- **Runs** (parts of a text with their own font) are in the interned style: `CellStyle.rich`, valid only for
  the text they were made for (a fingerprint), so cells without runs cost nothing and a new value drops them.
  Read them with `cmd.cellRuns` / `runsOf`, never from `style.rich`. A run's `font` is its whole font, not a
  difference; a run without one looks like the cell. Write with `cmd.setCellRich` / `formatCellText`.
- While a text is edited the runs live in `EditState.runs`; every change of the text goes through
  `patchEditing` -> `editing/editState.ts nextEdit`, which keeps them with their characters.
  `editing/RichInput.tsx` is the editor, `grid/richLayout.ts` the layout for canvas, AutoFit and hit tests.
- **Normal**: style 0 is the workbook's Normal style, whatever it looks like (`StyleTable.setNormal`); never take "no style"
  for "no fill". Columns that nobody sized grow for numbers typed into them (`commands/fitColumns.ts`; the grid measures).
- **Cell styles**: `CellStyle.named` plus the formatting it stands for, copied into the cell. Changing a style
  rewrites the interned styles that carry its name, except for parts formatted by hand (`followStyle`).
  `model/cellStyles.ts` knows Excel's built-in ones; `props.cellStyles` only holds changed and own ones.
- **Fills**: `grid/fills.ts` describes patterns and gradients once, for the canvas and as SVG for print and
  dialogs. With a `pattern`, `color` is its lines and `patternColor` what is behind them (`mainColor`).

## Auditing, selection, paste and names
- Core, one file each in `core/commands`: `errorCheck.ts` (green triangles), `trace.ts`, `evaluateSteps.ts`,
  `watches.ts`, `goToSpecial.ts`, `pasteSpecial.ts` (all pastes; `copyRanges` leaves out rows a filter hides; as in Excel,
  drawing objects come along with an ordinary paste, but with no choice of Paste Special, not even All),
  `advancedFilter.ts`, `filterCriteria.ts` (colour, icon, date and dynamic criteria), `sort.ts`, `names.ts`.
- The renderer asks for whole-sheet answers through `host/auditOps.ts` (AUDIT_OPS / AUDIT_QUERIES). Arrows,
  triangles and circular references live in `audit/state.ts`, are session only, and are drawn by `audit/draw.ts`.
- `SheetProps.autoFilter`, `sortState`, `advancedFilter`, `ignoredErrors` and `watches` move with structural
  edits in `commands/sheetState.ts`; a new range-like sheet property belongs there too.
- In files: `io/tableXml.ts` (filters, sorts, their dxf colours, ignored errors, watches) and
  `io/advancedFilterXml.ts` (Excel keeps an advanced filter as `_FilterDatabase` and `Criteria` names).

## Protection and encrypted files
- `core/model/protection.ts` decides what a protected sheet, a protected structure or a workbook marked as final
  allows. `Workbook` asks its `checkMutation` before every change of origin `user` or `claude`, so a new command is
  covered without doing anything. A command that one of Excel's permissions allows as a whole (insert rows, sort,
  filter ...) checks that permission first and then runs in `wb.unguarded`. Undo, recalculation and loading pass.
- Whatever shows a formula asks whether it is hidden there: formula bar, Show Formulas, clipboard, tracing, exports,
  Claude's read tools.
- Passwords are hashed in main (`main/passwords.ts`); core only gets the hash, or a proof that the password was right.
  Claude's tools can neither receive, set nor remove one. Steps that change a password empty the undo history.
- **Encrypted workbooks:** main keeps the password in memory (`main/locks.ts`); the renderer holds the id of a lock and
  sends it with each request that writes the document (`files/lock.ts`). Main refuses to write a locked window's document
  when a request names no lock. Anything new that puts content on disk must take the lock too: saves, AutoRecover
  snapshots (`main/crypto/office.ts`, as in Excel's own files) and the journal (`main/crypto/journal.ts`) do.
- `scripts/excel/check-passwords.ps1` lets Excel open and unprotect what we wrote.

## PivotTables
- `SheetProps.pivots` holds the definitions; the report's cells are ordinary values written by
  `commands/pivotRender.ts`. `pivot/compute.ts computeReport` is pure and returns cells, the map of what
  each cell stands for (`cellIndex`, `report`) and the lines behind it: use it for PivotCharts and slicers
  instead of reading the sheet. A field that only filters (a slicer's) goes in `offReport`.
- A definition with `style` or `native` is *modern* (`isModern`): its look is painted under the cells and
  it follows Excel's rules. Definitions of older documents keep their cells until they are changed.
- Changes go through `cmd.editPivot(wb, sheetId, id, edits)` (one undo step for a list of `PivotEdit`s);
  Claude's `pivot_table` tool and the window use the same edits. In the window call it through
  `analysis/pivotCalls.ts`, which queues changes: with the DocumentHost each has to see the one before.
- `native.edited` is unset for a PivotTable of a file nobody changed: a save then writes the file's own
  XML. `readOnly` holds the reason why one can only be looked at (Data Model, outside sources).
- `pivot/kept.ts` remembers column names and data that are renamed or deleted under a PivotTable, for its cache in the file.
  `slicers/deleted.ts` does so for items slicers go on listing.
- In the model and in files `rowGrandTotals` is the total **row**; Excel's menus call it "for columns".
- Check changes to the files with `scripts/excel/make-pivots.ps1` (makes varied ones in Excel) and
  `check-pivots.ps1` (opens, refreshes and compares).

## Slicers and timelines
- A cache (`WorkbookProps.slicers`, `slicers/types.ts`) says what is filtered: a field of one or more
  PivotTables, or a column of a table. Its views are drawing objects of kind `slicer` (`SheetProps.shapes`), so
  moving, sizing, grouping, copying, protection and printing are those of the other objects.
- What is selected is stored in neither. It is the filter of the PivotTables or of the table:
  `slicers/state.ts` reads it, `commands/slicers.ts` changes it. Never keep a selection of a slicer elsewhere.
- `pivot/fieldFilter.ts` is the one way to read and set the filter of a field, whichever area it is in. The
  filter of a field in no area is in `offReport`.
- Files: `io/slicers/read.ts` and `save.ts`. An unchanged part keeps its bytes, a changed one is the file's own
  XML with the changed attributes. Slicers of cubes, or without anything to filter, stay preserved objects.
- One drawing for screen, print and PDF: `slicers/render.ts`, with the styles of `slicers/looks.ts`.

## Split panes and custom views
- A split (`SheetProps.split`) and frozen panes exclude each other. `grid/panes.ts` shows up to four grids on one
  sheet; neighbours share a scroll position.
- Custom views (`commands/customViews.ts`, `customWorkbookViews` in files) are refused while the workbook has a
  table, as in Excel.

## Page Break Preview and Page Layout view
- `SheetProps.view` names the view, `viewZooms` the zoom of the ones not shown (`commands/view.ts viewModePatch`);
  files keep both in `<sheetView>` (`io/viewXml.ts`). The pages always come from `print/pagination.ts`.
- Page Break Preview: `grid/pagePreview.ts` draws and finds breaks and edges; dropping one is a command
  (`commands/print.ts movePageBreak`, `resizePrintArea`).
- Page Layout view is the same grid: `geom.pages` (`print/pageGrid.ts PageAxis`) places the lines on papers over the
  whole sheet, and each page on screen is a pane with a viewport of its own (`Pane.page`). Whatever draws per pane and
  uses `colX`, `rowY`, `paneRangeRect` or `paneShift` works there; never compute with `scrollX` and axis offsets.
  `geom.zoom` includes the print scale, `geom.pages.zoom` is that of the paper. Nothing is frozen or split: ask
  `commands/view.ts shownSplit`, not `split`, which the sheet keeps for the other views.
- Between px and cells (scroll positions kept, files, custom views) go through `grid/sheetLines.ts linesOf`: it knows
  the papers. Sizes of rows and columns added up are wrong in Page Layout view.
- Headers and footers are edited in `renderer/print/PageHeaders.tsx`; raw codes stay in the file's form.

## Several windows
- A document has one owner, the window that opened it: it holds the workbook, saves it, recovers it and has the
  file lock. Every other window attaches to it (`main/windows/views.ts` hands it a MessagePort) and runs a
  `DocClient` with a replica, whatever the DocumentHost flag says. There are never two independent copies.
- `renderer/host/views.ts` serves such a window from the owner's page, or from its worker with the flag on.
- Sheet, selection, scroll, zoom and gridlines are of the window (`windows/viewState.ts`). Files, Claude and data
  from outside are passed on to the owner (`windows/windows.ts`).
- Closing the owner while others are open closes one of those instead, and the owner takes over its place and
  view. So the save prompt comes once, with the last window.
- While a formula waits for a reference its window says so (`windows/pointing.ts`), and a press on a cell of another
  window goes there through main instead of selecting. On letting go the window with the formula comes to the front.
- What keeps or replaces the whole document first finishes the typing in the other windows (`finishOthers`).
- A covered or minimised window gets no animation frames. Drawing may wait for one; keeping the replica current
  may not (`frame` in `host/client.ts` has a timer for it).
- View > Hide (`views:hide`): main knows which windows are hidden. One window can always be seen: a hidden one comes back
  when the last one closes, when it was the last one of its workbook, and for a question about its document.
- **Where a file was left**: `WorkbookProps.windows` has the sheet, selections, scroll positions (as cells) and place on
  the screen of every window; the first one is the owner. It is read by `io/viewXml.ts`, shown by
  `windows/fileWindows.ts` (`showAsSaved`), and taken down there before every save (`noteWindows`), with what the
  other windows say about themselves. Each window has its own view and zoom per view for each sheet there (`viewList`,
  `putViews`), those of the first window are in `SheetProps`. It is no change of the document: `wb.setWindows`, no undo step, no ChangeSet.
  The grid is there before a file is read to its end: only a position other than the beginning counts as the
  user's (`showAsSaved`). Restoring a version leaves the user where they are (`stayHere`).

## Regional formats
- Everything stored is invariant: values, formulas, number formats, files, the protocol and Claude's tools. Only
  what is typed and shown is local. `core/locale/region.ts` holds the region of the thread: `region()` for text
  typed and shown (US inside `inInvariant`), `userRegion()` for calculation (`VALUE`, `TEXT`, dates in text).
- Text in the editor and in dialog boxes is local and is converted where it leaves them:
  `locale/formulaText.ts` for formulas and format codes, `commands/boxText.ts` for values in boxes. A new
  dialog that takes a value, number or formula must do the same.
- The region is that of the system (`main/region.ts`; on Windows and macOS with what the user
  changed there), or the one chosen in File > Options (`state/region.ts`). A change recalculates like F9.
- Function names stay English. Formats 14 to 17, 22, `[$-F800]` and `[$-F400]` follow the region; a code such as `[$-407]`
  gives the language of month and day names, never the separators.
- Counts and moments in messages: `countText`, `momentText`, `clockText` (`core/format`), never `toLocaleString`.
- Groups of a PivotTable are known by their US name (`label`) and shown with `itemText`.
- `locale/files.test.ts` checks that both writers give the same bytes in every region.

## What-if, Solver and analysis
- `engine/whatif.ts Substitution` answers "what would these cells show if those inputs were ...?" without
  touching the document. Data tables, Solver, scenario reports are built on it; use it for anything of the kind
  instead of writing trial values into cells.
- A **data table** is a legacy array whose formula is `TABLE(row,column)` (`model/dataTable.ts`), so arrays'
  protection, moves and undo apply. The engine treats its input cells and everything its formulas read as
  precedents; `calcMode: 'autoNoTable'` leaves tables until F9.
- `SheetProps.scenarios` holds scenarios. A **Solver** model is hidden names `solver_*` scoped to the sheet, as
  in Excel: read and write them only with `solverModel` / `setSolverModel` (`commands/solver.ts`). Hidden names are
  left out of every list of names.
- `core/solver/` has the methods, pure and without the workbook: generators that yield, so `stepSolver` can work in
  slices and be stopped. `lp.ts` simplex with bounds, `index.ts` branch and bound, `nlp.ts` SQP behind the name
  "GRG Nonlinear", `evolve.ts`. The session lives where the document lives; nothing changes until `finishSolver`.
- `commands/analysisTools.ts` (Analysis ToolPak) and `commands/forecastSheet.ts` write reports through
  `commands/report.ts`. `fixtures/toolpak.excel.json` is Excel's own output, compared cell by cell.
- References typed into these dialogs or given by Claude go through `commands/places.ts parsePlaces`. The window
  (`renderer/src/whatif/`) calls every command through `call()` in `parts.tsx`, in both document modes.
- Claude's tools for these read calculated values, so they make their own undo step (`solo` in `api/index.ts`) and
  cannot be part of `apply_operations`.
- `scripts/excel/make-whatif.ps1` makes a workbook with all of it in Excel.

## Charts
- `SheetProps.charts` holds `ChartDef`s: type, series and place, plus everything of `charts/types.ts`
  (`ChartOptions`, `SeriesOptions`). A missing field means automatic, as in a new Excel chart.
- One way to a picture, for the window, print, PDF and Copy as Picture: `resolveChartData` (cells, names,
  colours; host query `chartData`) -> `buildScene` (shapes, elements, marks for tooltips) -> `svg.ts`.
  New elements belong in the scene, never in a component. `condense.ts` joins the shapes of huge charts.
- Every part has an element id (`title`, `axis:val`, `series:0`, `point:0:3`, `trend:0:0` ...). `charts/edit.ts`
  says what can be done with an element; the Format pane, the + button, the menus and Delete use it.
- Subtypes are in `charts/variants.ts`; layouts, styles and templates in `charts/presets.ts`.
- Colours are "#RRGGBB" or theme colours ("accent1 lumMod:75000"); only `charts/colors.ts` resolves them, and
  `chartTheme(wb)` is the only place that knows a workbook's theme colours.
- A sheet with `props.chartSheet` is a chart sheet: one chart, no cells (`Workbook` refuses them). Commands
  for cells are off there (`allowedOnChartSheet`).
- A PivotChart has `pivot.id`; its series are made from the report's map (`charts/pivotChart.ts`), so it follows
  the PivotTable by itself. Deleting the table leaves an ordinary chart.
- Files: `io/chartWrite.ts` / `chartRead.ts` (classic parts), `chartexXml.ts` (histogram, Pareto, box and whisker,
  waterfall, treemap, sunburst, funnel). A chart of an opened file keeps its part; an edit is merged into it
  (`chartMerge.ts`), so what the model does not know stays. 3-D charts are drawn flat (`from3d`) and stay 3-D
  in the file until their type changes.
- Gradients are part of fills and lines (`FillFormat.gradient`, also of shapes); `charts/gradient.ts` writes them as SVG.
  `color` is then the first stop, for what can have only one colour. Lay the format of a point over that of its
  series with `layered`, not with a spread: a colour of its own ends the gradient below it.
- Map charts (`type: 'map'`) come only from files. There are no outlines of countries here and none are asked for, so
  `charts/mapData.ts` draws the title and the data as a table; the part keeps projection and cached outlines.
- Check changes to the files with `scripts/excel/make-charts.ps1` (makes varied ones in Excel) and
  `check-charts.ps1` (reads back types, series, trendlines and axes; `-Png` saves Excel's own pictures).

## Shapes, pictures and form controls
- Drawing objects of a sheet are `props.shapes` (`shapes/types.ts`: shapes, text boxes, lines, groups, controls
  and `other`, which is only shown), `props.images` and `props.charts`. All share `ObjectProps`: name, alt text,
  `z`, hidden, `locked` (for sheet protection), link, macro (kept, never run), group.
- Groups are flat: a member has `group` (id) and `inGroup` (its box in the group's `space`); its anchor is that of
  the outermost group. Never compute places by hand: `shapes/place.ts` (`placeAll`, `objectTree`) does.
- The anchor says how an object follows cells: corners only = moves and sizes, with `ext` = moves, with `at` = stays.
- Every change goes through `commands/objects.ts`; `planChanges` is also what a drag previews, so both agree.
  Connectors glued to a shape (`ends`) are laid anew there (`shapes/connect.ts`, Excel's way around shapes).
- Objects go with the cells under them when those are cut, copied, filled, sorted, inserted or deleted
  (`commands/cellObjects.ts`): a new command that moves cells calls it. `commands/cellPictures.ts` moves a picture into a cell and out; one in
  a cell is a value, no object: nothing lines up with it or is glued to it.
- Geometry: `shapes/geometry.ts` evaluates the DrawingML preset formulas in `presets.data.ts`; freeforms are the same
  language as text (`geom.path`). `shapes/render.ts` makes the HTML/SVG for the window, print and PDF. With
  `onSheet` dark ink without a fill behind it follows the dark sheet; print leaves that out.
- What objects show of cells (linked text, list entries, linked cells of controls) is `shapes/live.ts`, host query
  `objectData`. The linked cell is the truth for a control; `useControl` says what an action does.
- Checkboxes in cells are a cell format (`CellStyle.checkbox`): TRUE and FALSE show as a box
  (`commands/checkboxes.ts`, `grid/checkbox.ts`); in files the feature property bag (`io/featureBag.ts`).
- Shadow, glow, soft edges and reflection (`shapes/effects.ts`) are SVG filters and CSS; text in a WordArt form
  (`shapes/warp.ts`) is drawn in narrow strips between two curves. Bevels and 3-D stay in the file, not drawn.
- Controls, slicers and the groups they are in never turn (`uprightOf` in `place.ts`).
- Smart guides (`renderer/src/objects/guides.ts`) belong to dragging only; Alt goes to cells instead.
- Files: `io/shapes/read.ts` and `write.ts`; an edited object is merged into the XML it came from. Check with
  `scripts/excel/make-shapes.ps1` and `check-shapes.ps1`.

## Showing a change for a look
`Workbook.tryOut(fn)` makes a change that is calculated, drawn and sent to the replica like any other, but is no undo
step and leaves Undo, Redo, the saved state, AutoRecover and the recorder alone (`ChangeSet.trial`). `endTrial` takes
it back; so does whatever changes the document next. Code that reads the document for keeps (saving, exporting,
Claude's tools, a new window) calls `endTrial` first. Quick Analysis uses it (`quickLook`).

## Comments and notes
- `Sheet.comments` has one `Comment` per cell: with an `id` it is a thread (replies, `done`), without one a note
  (`rich`, `box`, `visible`, `fill`). Use `comments/index.ts` to tell them apart and to copy them: ids are unique
  in a workbook, so a copy needs new ones (`commentCopier`).
- `commands/comments.ts` gets ids and times from its caller, so that both sides of the document host agree. The
  author is the setting "User name" (File > Options), else "Author"; never an email address.
- Files: `io/commentsXml.ts`. A thread is written to `threadedComments` and `persons`, and as the note Excel puts
  in `comments` for older programs. Mentions are the `<mentions>` of the file in `extra`
  (`comments/mentions.ts`): the command that writes a text finds "@Name" of everyone known in the workbook in it, so
  no caller passes them. Persons without an account get an id made from their name.
- Printing: `PrintSettings.comments`. "At end" adds pages behind a sheet's own (`JobSheet.notes`), "as displayed" draws
  the notes that are kept in view and lets the printed area grow around them. Threads print only at the end, as in Excel.

## Links, queries and the web
**What a document may read outside itself.** Opening a file reads nothing. A source (`shared/dataSources.ts`:
`file:`, `folder:`, `web:host`, `local:host`) is granted per document, only by what the user does: choosing a file,
typing the address or link into a cell, Enable Content, or Allow. `data/access.ts` has two verbs: `want` shows
the message bar, `allow` grants; never call `allow` for something a tool, a file or a paste brought in. Main
keeps its own list (`main/data/grants.ts`), checks every read against it, and remembers it per file (path and time
of creation) in `trusted-documents.json`. There is no Claude tool or IPC route for Claude to grant anything.
- `main/data/web.ts`: http and https only, no credentials, cookies or proxy, five redirects and never from https to
  http, limits for size and time. Addresses on this computer or the local network need `local:` as well; that is
  decided from the address connected to, so a name or redirect that leads inside is refused too.

**Links.** `Workbook.links` has one entry per workbook, formulas refer to it by number (`[1]Sheet1!A1`, as in files);
`links/text.ts` turns that into the path people see and type. The engine reads the values kept in the link; the
functions that need references (SUMIF, INDEX, OFFSET) work on them as well. `commands/links.ts` updates, changes and breaks links;
`renderer/data/links.ts` decides when files are read. Files: `io/linksXml.ts`, for .xls and .xlsb `io/foreign/bookLinks.ts`.

**Queries.** `WorkbookProps.queries` holds the definitions (`query/types.ts`): a source and steps. `QueryRunner` runs
them with a reader for bytes; in the window this is a worker (`queryRun.ts`, `queryWorker.ts`). `commands/queries.ts
loadQuery` puts a result into its table, one undo step per table, keeping columns added beside it, formats and
the totals row. Files (`io/queriesXml.ts`): each query is written as M into the DataMashup part with its connection and query
table, so Excel can refresh it; the sidecar has only what M cannot say. A query made in Excel keeps its M text until
its steps are edited; M that `query/m/read.ts` cannot translate is shown and never changed.

**Web functions.** WEBSERVICE and IMAGE look into `wb.online`. An answer that is missing is asked for (`online.want`)
and the cell shows its old value, #BUSY! or #BLOCKED!; `renderer/data/online.ts` fetches and gives answers back with
`onlineAnswers`, which calculates the cells that asked. Answers are no undo steps. On the DocumentHost the asking
goes to the window as the push `wants`; the window gets bytes of pictures when it draws them (`cellPictures`).
A picture in a cell is the error value #VALUE! with a `picture` (as Excel stores it): test with `pictureOf`, and use
`errorText`/`errorFromText` where values become text. Files: `io/richValuesXml.ts`.

Check with `scripts/excel/make-data.ps1`, `check-data.ps1`, `run-queries.ps1`; `serve-data.mjs` is their test server.

## Saved actions
An action (`core/actions/types.ts`) is a list of calls of Claude's tools with fixed arguments and typed inputs written
as `{Name}`. Nothing in it is code: `validate.ts` checks every action wherever it comes from, `describe.ts` says each
step in words, `fill.ts` puts inputs in (escaped in formulas), `refs.ts` moves relative references.
- **Recording** has one place, `renderer/host/tap.ts`: every change of the user passes there in both document modes as
  `[module, name, ...arguments]`. `automate/translate.ts` turns such a call into tool steps. A new command or document
  operation needs an entry there (`def`), a reason why it cannot be recorded (`WHY`), or `SILENT` when it is only a
  consequence; without one the recorder says by its name that it cannot be recorded.
- Steps are in the invariant form: `translate.ts` converts what was typed in the user's region with
  `locale/typedText.ts`, or says that it cannot. The editor shows them so; only its boxes for inputs are local.
- With several windows the recorder hears its own window only, and an action always runs in the first one. Between
  its portions `HostCore` refuses changes of the others: they would become part of its undo step.
- **Running** (`host/actionOps.ts`): each step commits, so the next sees calculated values, inside `wb.beginGroup()`;
  `endGroup` makes it one undo step, `cancelGroup` takes all back when a step fails. Steps that read files or addresses
  go through the window and the consent of the document (`data/sourceSteps.ts`); an action never grants anything.
- **Places** (`automate/library.ts`): the app (localStorage, this computer) or the workbook (`WorkbookProps.actions`, a
  customXml part, `io/actionsXml.ts`, which Excel keeps). An action that came with a workbook asks before its first
  run; the answer is kept for exactly those steps (a hash). Objects run one through their `macro` (`actions/button.ts`).

## Version history
- `main/versions/store.ts` keeps versions under `<userData>/Versions/<workbook>/`: `index.json` and one file each, byte
  for byte as saved, so an encrypted workbook stays encrypted. When a workbook gets a password its older readable
  versions are encrypted with it. `thin.ts` decides what goes (count, age, total size; named and kept ones stay).
- Main copies the file after a save has finished (`io/session.ts writing`), as a stream in the background; the next save
  waits at most 1.5 s for it (`hold`). AutoRecover and its files are not involved. A workbook is known by its path, and
  after a rename or move by the file's identity or contents.
- `renderer/versions/versions.ts` compares and takes back. An older version is opened beside the document, where the
  document lives (`host/versionOps.ts`). Restoring keeps the current state as a version first, writes no file, and calls
  `needsFreshCopy`: the recovery copy must start from a snapshot, since the contents are not those of the file.
- Cells are compared by what was entered, not by results (`core/versions/compare.ts`). `lines.ts` first works out which rows
  and columns came or went, from the contents alone, and only uses that when it leaves fewer differences than comparing by
  address; formulas of the older state are then read as Excel would have moved them (`adjustFormulaLines`). `settings.ts`
  lists what else is different. A new property is compared without being named there; ids and the like go into `SILENT`.
  Windows, scroll positions and zooms are no difference. What only has a number in its file (pictures in cells, stocks
  and places) is compared by its contents, and `restore.ts valueHere` finds or makes it in the document.
- With several windows only the first one shows the history: it acts on the document they share. Restoring the whole
  workbook closes the others. A version opened from the list is a document of its own, read-only and without a file.

## Claude's tools
`core/api/schemas.ts` spreads the registries of the `*Schemas.ts` files. Their descriptions go along with every request:
keep them short, extend a tool before adding one, put long help behind an action `help`, and describe nested options
once (`likeRows` in `pivotSchemas.ts` checks fully and tells the model less). Tools that need the user's consent, the app's own store or main run
in the window (`windowSchemas.ts`, `renderer/claude/windowTools.ts`): they can only make a question appear, never answer it.
`overview.ts` tells Claude what a workbook has; a new kind of object gets a line there. Slicers and timelines are
`data.slicer` of the `shape` tool (`slicerTools.ts`), split panes `freeze_panes`, custom views `sheet_operation`.

## Core rules
1. **The Workbook is the single source of truth, in the renderer process.** Main never holds a copy.
   Where it lives inside the renderer depends on the DocumentHost flag (docs/PERFORMANCE_PLAN.md,
   "DocumentHost"):
   - flag off: on the UI thread (`useDoc().workbook` IS the document);
   - flag on: in the DocumentHost worker (`src/renderer/src/host/`). The UI thread holds a
     `ViewWorkbook` — a *partial* replica (visible tiles + mirrored metadata) that must never be
     saved, exported or used to decide anything from whole-sheet data. UI code reaches the document
     through `host/cmd.ts` (recorded commands), `runDocOp`/`docQuery`/`docCall` (host/route.ts) and
     `hostFor(wb)` (null for a replaced document's replica: `isStaleReplica`). Saves and AutoRecover
     snapshots are taken on the host and sent over its io-host port; a failed or hung host is handed
     to AutoRecover recovery (host/failure.ts), never saved from the replica.
2. **Mutate only through `src/core/commands` (or Workbook mutation methods inside `wb.transact`).**
   One command = one undo step. Claude edits pass `{ origin: 'claude' }` so they're undoable and visible.
3. Computed formula values are written by the engine into `cell.value` and are not in history.
   `wb.engine.onChange(changeSet)` runs after every commit, before listeners.
4. Indices are 0-based internally; A1 notation only at boundaries (UI text, formulas, Claude tools).
5. Formulas are stored WITHOUT the leading `=`, as Excel shows them and as dynamic arrays: `@` is written out. In files an
   ordinary formula means something else (implicit intersection); only `io/fileFormulas.ts` and `engine/intersect.ts` translate.
   Never pass the text of a file's formula to the model, or the other way round, without them. "Strict Open XML" files are
   turned into the usual form before anything reads them (`io/strict.ts`).
6. Dates are Excel serial numbers (1900 system, with the 1900-02-29 bug) — see `model/dates.ts`.
7. Sizes are CSS px at zoom 1: default col width 64px, default row height 20px. Whether a row's height is automatic is
   part of the number (`model/rowHeight.ts`): read heights with `sheet.rowHeight()`, write a height someone chose as it is
   and any other with `autoHeight()`. `commands/autoHeight.ts` lets automatic rows follow their contents at the end of each
   step (after columns that grew for a typed number, `commands/fitColumns.ts`), and changed results of formulas right after it
   (`settledHooks`, `transactInto`). When the Normal style or the theme's font changes, `refitSheets` (`commands/cellStyles.ts`)
   fits all of them in that step. A larger font of whole columns raises `defaultRowHeight`, as in Excel. Texts are drawn with the
   line height the rows allow for (`textLine`, `lineAt`).
   A grid keeps its first row and column in place when sizes before them change (`grid/layout.ts keepFirst`).

## Functions
What Excel answers is the specification. `engine/fixtures/functions.json` and `ets.json` hold its answers to about 17,000
calls; `scripts/excel/oracle.ps1` asks the installed Excel for more (its header explains the question file). A new or changed
function gets cases there (`scripts/excel/function-cases.mjs`), and its arguments an entry in `engine/functionArgs.ts`.

## Seams between modules (contracts)
- `createEngine(wb)` / `listFunctions()` — `src/core/engine/index.ts` (engine)
- `formatCellValue(value, numberFormat)` — `src/core/format/index.ts` (engine)
- `useDoc` store — `src/renderer/src/state/doc.ts` (UI; Claude panel reads it)
- `<ClaudePanel />` — `src/renderer/src/claude/ClaudePanel.tsx` (Claude integration; UI mounts it in right dock)
- `registerClaudeIpc()` — `src/main/claude/index.ts`, called from `src/main/index.ts`
- `window.api.<namespace>` — `src/preload/index.ts` aggregates `src/preload/<namespace>.ts`
- Menu -> renderer: IPC channel `app:command` with an `AppCommand` id from `src/shared/appCommands.ts`

## Ownership
| Area | Owner |
|---|---|
| `src/core/model/*`, `src/core/commands/index.ts`, `src/core/commands/input.ts` | lead (additive changes OK if needed; report them) |
| `src/core/engine/**`, `src/core/format/**` | engine agent |
| `src/renderer/src/**` except `claude/` and `files/`; `src/renderer/index.html` | UI agent |
| `src/main/index.ts`, `src/main/io/**`, `src/main/menu*`, `src/core/io/**`, `src/preload/index.ts`, `src/preload/files.ts`, `src/renderer/src/files/**`, `electron-builder.yml`, `build/**` | shell/IO agent |
| `src/main/claude/**`, `src/core/api/**`, `src/preload/claude.ts`, `src/renderer/src/claude/**` | Claude-integration agent |
| `src/renderer/src/host/**` (DocumentHost worker, protocol, replica, real-worker test harness) | DocumentHost agent |
