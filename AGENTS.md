# Mythra Ledger: notes for agents

Electron desktop spreadsheet app with a built-in Claude agent. Architecture: `docs/ARCHITECTURE.md`.

## Releasing ("release the next version", "ship it", "publish an update")

A release always means **both platforms, published to the public repo `m17h/Mythra-Ledger`**.
Follow `docs/RELEASING.md` step by step. In short:

1. Bump `version` in `package.json`, commit, `git push origin master:main` (plain push only; never
   `--all` / `--mirror`, the repo has private checkpoint refs).
2. **Windows** on this PC: `npm run dist:win` (one NSIS installer for x64 + arm64).
3. **macOS** on Morgan's MacBook over SSH (`ssh macbook-ai`, see the `lan-access` skill):
   `scripts/release/mac.sh` signs, notarizes and staples. **Apple Silicon (arm64) only. Never build
   or ship Intel/x64 or universal Mac builds.** Signing/notary credentials: the `keys` skill.
4. Publish one GitHub release `v<version>` (published + latest, not a draft or prerelease) with
   **every** asset: the Windows `.exe`, `.exe.blockmap`, `latest.yml`, the arm64 `.dmg`, the arm64
   `-mac.zip` + `.blockmap`, and `latest-mac.yml`. Keep electron-builder's file names (no spaces).
   The in-app updater reads `latest.yml` / `latest-mac.yml`; Mythra Work reads the same release to
   install and update the app. A missing file breaks one of them.
5. Check that `https://github.com/m17h/Mythra-Ledger/releases/latest/download/latest.yml` and
   `latest-mac.yml` serve the new version, then clean up build output and the Mac build folders.

Release notes: what changed, downloads per platform, and the SmartScreen note (the Windows
installer is not code-signed).
