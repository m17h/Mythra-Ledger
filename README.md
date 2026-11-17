# Mythra Ledger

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

Open the Claude panel (right dock). Mythra Ledger drives **your own installed Claude Code** through the
Claude Agent SDK (falling back to the unmodified Claude Code binary that ships with the SDK if no
install is found), so it uses the same sign-in you already use in your terminal.

How this stays within Anthropic's terms
([legal & compliance](https://code.claude.com/docs/en/legal-and-compliance)):

- Each user signs in **inside Claude Code**, with their own Claude subscription or their own
  Anthropic API key. "Sign in with Claude Code" just opens a terminal running `claude auth login`;
  the sign-in completes through Anthropic's own flow.
- Mythra Ledger never reads, stores, proxies or forwards Claude.ai credentials or session tokens, and it
  doesn't ship any login of its own. It only asks Claude Code for its status (`claude auth status`).
- The Claude Code binary is never modified, and none of its authentication methods are disabled.
- Optional: you can add your own Anthropic API key in the panel settings. It's encrypted with
  the OS keychain via Electron safeStorage and passed to Claude Code as `ANTHROPIC_API_KEY`.

Claude only gets Mythra Ledger's spreadsheet tools by default; web access and local tools are opt-in settings.

See `docs/ARCHITECTURE.md` for the codebase layout.
