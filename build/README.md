# Packaging resources

Windows NSIS and macOS DMG/ZIP target both x64 and arm64. The Mythra Ledger logo lives in
`icon.svg` (master artwork). `npm run icon` renders it to the 1024px `icon.png`, which
electron-builder converts to the Windows .ico and macOS .icns, and to the 256px `window-icon.png`
used as the window/taskbar icon in development.

The macOS main/helper entitlements permit JIT, unsigned executable memory and
library loading needed by Electron and the Claude CLI's spawned runtime. App
Sandbox is deliberately not enabled. SDK executables/resources are unpacked from
ASAR. Hardened runtime does not replace code signing: a macOS signing identity,
notarization credentials and signed child binaries must be verified on macOS
before distribution. No signing credentials are stored here.

Verified electron-vite output: main `out/main/index.js`, preload
`out/preload/index.mjs`, renderer `out/renderer/index.html`.
