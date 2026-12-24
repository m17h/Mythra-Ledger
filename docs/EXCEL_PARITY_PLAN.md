# Excel parity plan

Goal: people can move real Excel workbooks to Mythra Ledger without losing anything, and find the
tools they expect. Integration branch: `excel-parity`. The lead merges; agents work in worktrees.

Out of scope for now (user decision, 2026-12-23): running VBA macros (they must still be *preserved*
in files), OLAP/CUBE connections, real-time co-editing, cloud sharing, web and mobile versions.

## Rules for every agent
1. Read `docs/ARCHITECTURE.md` first. Mutate only through `src/core/commands` / `wb.transact`; one
   command = one undo step. Core stays pure TS (no DOM, no Node). Works on Windows and macOS.
2. **Two document modes.** Every feature must work with the DocumentHost flag off AND on (the UI
   thread then has only a partial replica). Follow `host/cmd.ts`, `runDocOp`, `docQuery`, `docCall`.
   New SheetProps / WorkbookProps / cell data must reach the replica, undo, AutoRecover, sheet
   duplicate, structural edits (insert/delete rows and columns, sheet rename/delete) and both xlsx
   import paths (`xlsx.ts` classic, `fastImport.ts`) and both export paths (`xlsx.ts`,
   `save/leanPackage.ts`).
3. **Native first.** Anything Excel can represent is written as real OOXML, not only in the
   `_Cellar_Metadata` sidecar. Where the app cannot model something from a file, it is preserved
   (see "Preservation"), never silently dropped.
4. `src/reference/v1` is a frozen reference: never edit it.
5. Every feature is usable: ribbon/menu entry, keyboard shortcut where Excel has one, dialog that
   matches the existing ones (`dialogs/Modal.tsx`), dark mode, disabled/error states. No stubs, no
   dead buttons, no "coming soon".
6. Tests for behaviour: commands + undo/redo, xlsx round trip, error cases. Do not weaken, skip or
   delete existing tests to get green. If one is truly wrong, say so in your report.
7. No new npm dependency without a strong reason; report any you add (licence, size). Dependencies
   live in the main checkout: `node_modules` in a worktree is a junction to it. Never delete or
   reinstall it.
8. Commit to your own branch in small commits. Never push, never touch another branch or worktree.
9. Record gaps honestly in your final report: what is done, what is not, how you verified it.

## Resource limits (this is the user's daily PC; it froze once)
- vitest: at most 4 workers in total per agent. No sub-agents of your own. No 1M-row benchmarks, no
  long differential tier, no Electron runs unless your brief says so.
- Make slow commands finish sooner without skipping any check. Iterate on the touched test files.
  Run independent checks at the same time in one tool call (typecheck, touched tests). For the full
  suite, start shards together within the worker limit, for example two parallel commands
  `CELLAR_TEST_WORKERS=2 npx vitest run --shard=1/2` and `--shard=2/2`. Scripts you write to check
  or measure something should finish in about a minute unless a reliable answer needs longer.
- Still run every test and check you normally would, slow ones included. Never save time in a way
  that overloads the PC, damages the project or makes results less reliable.
- Before deleting something you did not create, look at what it contains; if it holds anything
  unexpected, leave it and report it. Scratch files go in `.tmp/<your-name>/` in your worktree.

## Preservation (contract, owned by wave 1 "fidelity")
Opening a file keeps every part the model does not represent, with its relationships and content
type, and saving writes it back. Features that later gain a real model take over their part from the
preserved set. The save warning lists only what would still be lost or could go stale, so it
disappears by itself as coverage grows.

## Waves (two agents at a time)
| Wave | Agent A | Agent B |
|---|---|---|
| 1 | fidelity: preservation, save warning, macro-enabled and template files | tables, grouping/outline, Subtotal |
| 2 | native PivotTables in files, calculated fields, date/number grouping | auditing, circular/iterative UI, Go To Special, Paste Special, colour sort/filter, Advanced Filter |
| 3 | rich text in cells, themes, custom cell styles, gradient fills | charts: trendlines, error bars, axis formatting, new chart types, PivotCharts |
| 4 | shapes, text boxes, checkboxes, threaded comments | Solver, scenarios, data tables, Forecast Sheet, Consolidate |
| 5 | Get Data (repeatable import and clean-up steps), workbook links, online functions | protection passwords, encrypted files, .xls/.xlsb/.ods |
| 6 | slicers, timelines, split panes, second window, regional input formats | saved Claude actions, version history, Claude tools for the new features |

After each wave the lead merges, runs typecheck, both test configs and the build, and fixes seams.

## Known gaps, to close before the end
Reported by the agents of finished waves. Whoever closes one removes the line.
- Automatic row heights: a font set for whole columns does not raise rows without cells; a height does not follow the
  changed result of a formula until its row is edited. Lines are drawn a little tighter than the row allows for.
- Saved actions: PivotTable drill-downs, pictures, protection, editing queries and moving by dragging cannot be
  recorded (the recorder says so). In Excel a button that runs an action reports a missing macro. Actions kept in the app stay on this computer.
  Outside the US the recorder refuses Text to Columns with other separators than the region's own, Replace All of a lone
  separator, and filters for a part of a number. A custom view saved by an action or Claude has no scroll positions.
- Version history compares cells by address, so an inserted row shows as many changes; charts, sizes and settings are
  not compared. Restoring a sheet or cells goes by the contents of the file, so what a file cannot say is not in it.
- `FORECAST.ETS*` picks another season than Excel in about 1 of 17 series; the rest agrees (see the engine README).
- 3 Stars, 3 Triangles and 5 Boxes: sorting by icon is stored as a sort by value.
- Colour filters keep the old colour after a change of theme. Custom Sort is not stored in tables.
- Modifying the Normal style changes the font only. Outline symbols on/off is not stored.
- Slicers: "Show items deleted from the data source" is kept but not offered; they cannot be rotated; those without
  a PivotTable or table are placeholders when a file has them, and are not saved (with a warning) when they lose it here.
- Split panes: the file gets the first cell of the lower right pane, not where each pane is scrolled to.
- Several windows: only the first window's view is saved, and a file with several opens one (the others are kept);
  no Hide/Unhide; no pointing at cells in another window while writing a formula. Commands for files, data and Claude
  act in the first window, and so do saved actions and version history; opening another file or restoring a whole
  version there closes its other windows.
- Page Break Preview only draws the breaks (they cannot be dragged); there is no Page Layout view.
- Custom views: chart sheets have no part in views made here; protected sheets skip print settings and hidden rows.
- Regional formats: no Indian digit grouping, AM/PM is always English, formats 15 to 17 keep their order, counts in
  messages and labels of number groups in PivotTables are in the US form. macOS: only language and region are read,
  not separators the user changed.
- A date or number typed into a column too narrow for it shows #### (Excel widens the column).
- Renaming a column of a PivotTable's source and inserting columns there in one session saves the changed PivotTables
  as values (with a warning).
- Pivots: "merge and center labels" and custom styles are not shown.
- Quick Analysis has no preview on hover.
- `.xls` and `.xlsb`: formulas to other workbooks become values when such a file is opened, and when an `.ods` is saved.
- Get Data: no ODBC, SQL Server, Postgres or other database servers (only SQLite files), no sign-in to web sources,
  no pages that build their tables with scripts, no proxy of the system. M beyond the common steps is kept, not run.
- Nothing free and without an account answers STOCKHISTORY, TRANSLATE, DETECTLANGUAGE or data types (stocks, places):
  they show #BLOCKED!, or the value of the file. Linked data types become plain values on save, with a warning.
- Pictures in cells come from IMAGE or a file; there is no Insert > Place in Cell yet. How Excel shows the ones
  saved here could not be seen: under automation it does not show its own either.
- Map charts are kept in files but not shown. Chart gradients show as their first colour.
- Shapes: bevels, glow, 3-D and WordArt warps are kept but not drawn; no smart guides; form controls cannot be
  grouped here. Objects do not go with cut cells or sorted rows. ActiveX controls are only a frame.
- Comments: no typing of @mentions; formatting and colour of notes are shown and kept, but not edited here; no
  print option for comments (the attribute of the file is kept).
- Excel on this PC lost its licence on 2026-12-24: checks still to do once the user signed in: recalculate files of ours
  with newer functions (XLOOKUP, LET, FILTER) and look at the displayed formulas; save files of ours with slicers in Excel
  and open them here (opening, filtering and refreshing there were checked).

## Committing
No git identity is configured on this PC, on purpose: do not change git config. Prefix commits with
the identity the repo already uses, e.g.
`git -c user.name=m17h -c user.email=75085279+m17h@users.noreply.github.com commit -m "..."`, and end
the message with `Co-Authored-By: Claude Opus 5.6 <noreply@anthropic.com>`.

## Checking against real Excel
Microsoft Excel is installed on this PC and works without sign-in. Both scripts start their own hidden
instance and close only that one:
- `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel/make-fixture.ps1 out.xlsx` writes
  a workbook with a table, PivotTable, slicer, rich text, shapes, comments, trendline, waterfall chart...
- `... -File scripts/excel/check.ps1 a.xlsx b.xlsx` opens files and reports errors, repairs and counts.
- `make-charts.ps1 out.xlsx` and `check-charts.ps1 file.xlsx [-Png folder]` do the same for charts, one line per chart.
- `make-shapes.ps1 out.xlsx` and `check-shapes.ps1 file.xlsx [-Sheet name]` do it for shapes, form controls, checkboxes, comments and notes.
- `make-data.ps1 folder [address]` and `check-data.ps1 [-Refresh] file.xlsx` do it for links, connections, queries, IMAGE
  and WEBSERVICE; `run-queries.ps1` runs M in Excel; `node serve-data.mjs 5231` is the test server for them.
- `make-slicers.ps1 folder` and `check-slicers.ps1 [-Try] file.xlsx` do it for slicers and timelines, and the first
  also makes files with split panes, windows, custom views and locale codes; `check-windows.ps1` reads windows and views.
Any change to file output must be checked this way: open a real Excel file, save it with our writer,
and have Excel accept the result. Run one Excel script at a time, with a time limit (Start-Process +
WaitForExit); if it hangs, stop only the EXCEL process the script started. Extend the fixture script
when a feature needs it.
