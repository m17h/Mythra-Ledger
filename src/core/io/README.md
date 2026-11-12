# Spreadsheet file boundary

`importXlsx(ArrayBuffer | Uint8Array): Promise<Workbook>` and
`exportXlsx(Workbook): Promise<Uint8Array>` use ExcelJS's self-contained browser
distribution. Its private Buffer shim is sufficient: do not add a global Buffer
or import the Node ExcelJS entry into the renderer. `ooxml.ts` uses JSZip (already
installed as an ExcelJS dependency) for features ExcelJS's object model discards.
No file API, Node Buffer, DOMParser, or Electron API is used by core IO.

Imports use an empty Workbook, no-history mutations, clear history, and rebuild
an attached engine. Dates normalize to the model's 1900 serials, including serial
60 and 1904-system adjustment. Shared formulas become independent translated
formulas. Legacy arrays use `arrayRange`; dynamic formulas retain native metadata
and are left available for the engine to spill normally.

## Native XLSX mapping

- Scalars/errors, rich text flattened to plain text, formulas and caches.
- Model fonts, pattern fills, every border style, alignment, formats, protection,
  row/column default styles, merges, widths/heights, hidden bands, outline levels.
- Views/freeze/zoom/gridlines/headers/RTL, visibility/tab colors.
- Global/scoped range and formula names, workbook title/author/default font and
  automatic/manual/iterative calculation properties.
- Conditional formats, validation ranges/prompts/errors/dropdowns, notes,
  independent hyperlinks (including formulas/numeric cells/internal references),
  filter criteria/sort, tables, sheet protection, print settings, embedded images.
- OOXML patches preserve native names, calc properties, exact date serials,
  filter predicates, CF stop-if-true, hyperlinks, and dynamic-array metadata.

## Fidelity limits

- Charts and pivot tables from external files are not imported by this adapter;
  ExcelJS cannot provide chart fidelity. Existing model chart definitions survive
  Cellar-to-Cellar saves in the metadata sheet, but are not rendered as Excel charts.
- Rich text formatting is intentionally flattened. Gradient fills, theme-linked
  colors, alpha, font charset/scheme, diagonal direction, threaded comments,
  background images, advanced icon thresholds and other properties without a
  model representation are not fully preserved. Theme/indexed colors resolve to
  RGB, rather than retaining a live theme reference.
- PNG/JPEG/GIF anchored images are native. Other image formats are unsupported.
- Existing SHA-512 protection keeps its salt/hash/algorithm; legacy hashes retain
  their native attribute. A newly supplied standalone `passwordHash` cannot be
  turned into a valid salted password without the missing algorithm/salt.
- Some model-only details (IDs, chart definitions, note authors/replies, grouping
  descriptions, table extras, CF rule identity) live in a versioned `veryHidden`
  `_Cellar_Metadata` sheet. Chunked cells respect Excel's string length limit.
  Signatures prevent supported properties from overriding later edits in Excel;
  deletion of the metadata sheet loses only these extra details. This is not a
  promise to preserve arbitrary external OOXML parts, VBA, signatures, or charts.
- Print invokes Electron's native dialog; the renderer owns print CSS/pagination.

## CSV/TSV

`importCsv(string | ArrayBuffer | Uint8Array, { delimiter?, sheetName? }): Workbook`
uses RFC 4180 quoting with CR/LF tolerance, UTF-8/BOM, separator detection and
`parseInput`. Consequently leading `=` is a formula, as with typed input (do not
treat untrusted CSV as inert strings). `exportCsv(wb, sheetOrId?, { delimiter?,
bom? }): string` emits formatted cached/display values, not formulas, from A1 to
the used rectangle, with CRLF and a final record separator. CSV is inherently
lossy: styles, multiple sheets, notes and formulas do not survive CSV export.

## Performance architecture (2026-11 rewrite)

**Open** (`fastImport.ts`, `fast/*`): `scanPackage` runs in a Web Worker
(`renderer/src/files/importWorker.ts`): zip central directory, native
`DecompressionStream` inflate, indexOf scanner producing typed cell slabs
(shared formulas expanded with the formula tokenizer). The main thread maps
cellXfs through a styles-only ExcelJS probe, writes cells as slabs arrive (first
screen after the first slab; the document is read-only while it streams, see
`renderer/src/files/openWorkbook.ts`), then loads a skeleton package (every
`<sheetData>` emptied) with ExcelJS for the non-cell parts through the same
`buildImportedWorkbook` code as the classic importer. Unsupported features fall back to
`importXlsx`; corruption/resource-limit failures and cancellation do not. `fast/diffSetup.ts` (vitest setupFiles) re-imports every classic
import in the test suite with the fast path and compares them.

**Save** (`save/*`, `src/main/io/ioHost/*`): `SaveMirror` tracks dirty 4096-row
blocks and takes copy-on-write snapshots; `beginHostSave` (sync, O(dirty
blocks)) + `request()` (cooperative) produce skeleton parts
(`exportXlsxParts(..., { host })`) and encoded blocks (typed arrays + one UTF-8
buffer). Main validates (`protocol.ts`) and approves the path; the io-host
utility process (`out/main/ioHost.js`) builds `<row>` XML per block
(byte-identical to `writeSheetData`), deflates in parallel with a
compressed-block cache keyed per block, and replaces the file atomically
(temp + fsync + rename + dir fsync). Unchanged blocks are sent as references.
`runHostSave` renders at most eight XML blocks per batch and feeds one global deflate
scheduler with bounded lookahead (16 jobs / 32 MiB raw data), streaming ordered ZIP data
descriptors directly to the atomic temp file. It never retains all sheet XML or the complete
compressed file. `buildHostZip` remains an in-memory compatibility collector, not the app path.
ZIP64 output is unsupported; ZIP32/count overflow rejects before replacement. Values over
Excel's 32,767-character cell limit are retained verbatim with a non-blocking save notice.

**Durability and recovery generations.** Saves write a short, exclusive sibling temp file, fsync
its contents, rename it, and fsync the parent directory where supported. Windows does not expose
directory fsync through this API. macOS uses ordinary fsync, not F_FULLFSYNC: hardware write-cache
flushes and survival of abrupt power removal are not guaranteed. Unsupported directory-sync
operations are tolerated; real IO/permission/disk-full errors are reported. A failure reported
after rename means the new file may already be visible but its durability is uncertain.

AutoRecover's `<id>.json` is now an atomic manifest selecting `<id>.g-<uuid>.xlsx` and
`<id>.g-<uuid>.journal`. A replacement generation is synced before publishing the manifest; only
then are the previous generation's files removed. Failed/oversized snapshots never delete the
previous journal. Existing `<id>.xlsx/.journal` entries stay readable and migrate by copy on their
next append/snapshot. Newly created journal files are followed by directory sync. Failed or partial
appends require a fresh snapshot and reset speculative style definitions. File-based journals are
bound in main to the digest of the bytes actually opened or successfully saved by that window.

**AutoRecover**: journal of committed cell changes (`journal.ts`, JSON lines,
fsynced per ~1 s batch) onto the saved file (SHA-256 verified on replay) or onto
an incremental io-host snapshot in the AutoRecover folder (taken on structural
changes, compaction, and every N minutes).
