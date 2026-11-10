# Cellar

A desktop spreadsheet app (Windows + macOS) aiming for near feature parity with Microsoft Excel,
with a built-in Claude agent that can create and manage your workbooks through the Claude Agent SDK.

## Develop

```bash
npm install
npm run dev        # launch the app with hot reload
npm run verify     # typecheck + tests + production build
npm run dist:win   # Windows installer (NSIS)
npm run dist:mac   # macOS dmg/zip (run on a Mac)
```

## Claude

Open the Claude panel (right dock). Cellar uses the Claude Code CLI bundled with the Agent SDK.
It authenticates the same way Claude Code does on your machine — either your existing `claude`
login or an Anthropic API key entered in the panel's settings (stored with the OS keychain via
Electron safeStorage). Claude only gets Cellar's spreadsheet tools by default; web access and
local tools are opt-in settings.

See `docs/ARCHITECTURE.md` for the codebase layout.
