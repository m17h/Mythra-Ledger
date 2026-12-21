# Releasing Mythra Ledger

Releases are GitHub releases in the public repo `m17h/Mythra-Ledger`. Two things read them:

- **The app's own updater** (`src/main/updater.ts`, electron-updater): checks 1 second after launch
  and every 6 hours, downloads in the background and asks before restarting. It reads
  `latest.yml` (Windows) and `latest-mac.yml` (macOS) from the latest release.
- **Mythra Work** reads `releases/latest` and picks the installer by name: the `.exe` with `Setup`
  on Windows, the `.dmg` with the matching arch token on macOS (see Work's `docs/RELEASING.md`).

So every release must be **published** (not a draft or prerelease), tagged `v<version>`, and carry
all of these assets, with the names exactly as electron-builder writes them (no spaces):

| Asset | Built on | Used by |
| --- | --- | --- |
| `Mythra-Ledger-Setup-<v>.exe` (x64 + arm64 in one NSIS installer) | Windows PC | Work, new installs, Windows updates |
| `Mythra-Ledger-Setup-<v>.exe.blockmap`, `latest.yml` | Windows PC | Windows in-app updates |
| `Mythra-Ledger-<v>-arm64.dmg` | Mac | Work, new installs |
| `Mythra-Ledger-<v>-arm64-mac.zip` (+ `.blockmap`), `latest-mac.yml` | Mac | macOS in-app updates |

macOS builds are **Apple Silicon only**; Intel Macs are not supported (don't add x64 Mac targets).

Never upload Windows and Mac files under other names: the update manifests name each file.

## Steps

1. Bump `version` in `package.json` (`npm version <v> --no-git-tag-version`), commit, `git push origin master:main`.
2. **Windows** (this PC): `node scripts/release/fetch-claude-binaries.mjs win32` once (adds the arm64
   Claude Code binary next to the x64 one), then `npm run dist:win`. `build/afterPack.cjs` keeps only
   the matching binary in each arch and fails the build if it is missing.
3. **macOS** (`ssh macbook-ai`, see the lan-access guide): send the pushed commit with
   `git -c core.autocrlf=false archive --format=tar.gz HEAD`, unpack it in
   `~/Docs/Projects/mythra-ledger-build`, and run
   `bash scripts/release/mac.sh ~/Docs/Projects/mythra-ledger-release/<v>` under `zsh -lc` with
   `APPLE_ID`, `APPLE_APP_SPECIFIC_PASSWORD`, `APPLE_TEAM_ID` and `KEYCHAIN_PASSWORD_FILE` set
   (credentials: the `keys` skill; keychain password: `~/.t3/projects/mythra-skills/.secrets/mac-login-password`).
   Keep the credentials in a `umask 077` folder on the Mac and delete it afterwards.
   The script signs (Developer ID, hardened runtime), notarizes and staples the apps and DMGs,
   verifies them with `codesign`/`spctl`/`stapler`, and refreshes `latest-mac.yml`.
   `scp` the output folder back to the PC.
4. **Publish** with `gh release create v<v> --repo m17h/Mythra-Ledger --title "Mythra Ledger <v>" --notes-file notes.md`
   plus every asset above. Then check `https://github.com/m17h/Mythra-Ledger/releases/latest/download/latest.yml`
   and `latest-mac.yml` serve the new version.

The Windows installer is not Authenticode-signed (SmartScreen: More info → Run anyway); say so in
the notes. Updates installed by the app or by Work don't show SmartScreen.
