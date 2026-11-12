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
