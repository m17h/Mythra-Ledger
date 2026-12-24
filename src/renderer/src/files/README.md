# UI integration

Mount `useFileCommands()` once in App:

```ts
import { useFileCommands } from '@renderer/files/useFileCommands'
// Mount with the UI editor's commit function to include uncommitted text:
useFileCommands({ beforeFileAction: () => commitEdit(null) })
```

The hook listens to native `app:command` messages for `file.*`, OS opens and file
drop events. Ribbon/registry file actions should use:

```ts
window.dispatchEvent(new CustomEvent('cellar:command', { detail: 'file.open' }))
```

Do not forward native `file.*` to that event as well: the hook already receives
them. File New creates a separate window; `newLocalWorkbook()` is also exported
for browser-only previews. Without `window.api`, the hook is inert.

The hook owns save/discard negotiation, title/dirty synchronization, and saves
with revision checks so edits during an asynchronous write remain dirty. It
always saves a workbook (`.xlsx`, or `.xlsm` by the chosen name), prompting for a new path when the
current document is CSV/TSV or came from a format that is only read (`.xls`, `.xlsb`, `.ods`). Templates (`.xltx`,
`.xltm`, `.xlt`, `.ots`) open as new, unsaved workbooks. The types are listed in `src/shared/fileTypes.ts`.

- `foreign.ts` converts the formats that are only read, in a worker, before the ordinary import.
- `lock.ts` asks for the password of an encrypted file, for every way to open one, and keeps the id of its lock. Pass
  `lockArg(wb)` with each request that writes the document; `confirmPlain` asks before an export drops the encryption.
- `readOnly.ts`: password to modify and "read-only recommended". A read-only file is saved under another name.

`fidelity.ts` compares the document with what a save would write (`fileFacts` in
`core/io/preserve`, on the DocumentHost when it is on). If something cannot be kept, a notice bar
(`FileNotice.tsx`) says so after opening, and the first save over the original asks: Save a Copy,
Save Anyway or Cancel. Each kind of loss is asked about once per document. Files that lose nothing,
which is nearly all of them, never show either.

Native menu edit items never use Electron edit roles. Standard edit accelerators
set `registerAccelerator:false` (Windows/Linux keydowns reach the renderer);
macOS may still consume the native key equivalent and send `app:command` instead.
The UI command dispatcher must check focused input/textarea/contenteditable and
perform native text editing/clipboard/selection rather than operating the grid.
Do not execute the same edit via both a keydown and a consumed menu equivalent.
Non-file app commands remain the UI's responsibility.

`beforeFileAction?: () => void | boolean | Promise<void | boolean>` is awaited
before saving/exporting/closing/printing and answering dirty queries. A false
result cancels the action (e.g. rejected validation); exceptions are reported
without discarding editor content. The no-argument form remains supported.

## Bridge API

```ts
window.api.files = {
  openDialog(): Promise<string | null>,
  read(path: string): Promise<Uint8Array>,
  save(bytes: Uint8Array, path?: string): Promise<string | null>,
  saveAsDialog(suggestedPath?: string): Promise<string | null>,
  exportCsv(text: string, suggestedPath?: string): Promise<string | null>,
  exportOds(bytes: Uint8Array, suggestedPath?: string): Promise<string | null>,
  recent(): Promise<string[]>,
  pathForFile(file: File): string
}
window.api.app = {
  onCommand(cb: (cmd: AppCommand) => void): () => void,
  setTitle(state: {path: string | null; dirty: boolean; title?: string}): void,
  onDirtyQuery(cb: (query: {id: string; action: 'query' | 'save'}) => void): () => void,
  respondDirtyQuery(id: string, response: {dirty: boolean; saved?: boolean}): void,
  onOpenFile(cb: (path: string) => void): () => void,
  confirmReplace(): Promise<boolean>,
  newWindow(): Promise<void>,
  close(): void,
  print(): Promise<void>,
  showError(message: string): Promise<void>
}
```

Dialog cancellation returns null; IO errors reject. A save never silently writes
XLSX over a CSV path. `pathForFile` wraps Electron's supported `webUtils` bridge,
not the removed DOM `File.path` extension. No IPC listener leaks Electron events
into renderer callbacks. `window.api.claude` and `platform` remain exposed.
