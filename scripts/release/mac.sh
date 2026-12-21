#!/usr/bin/env bash
# Signed + notarized macOS release build (x64 and arm64 DMGs, plus the zips and latest-mac.yml that
# in-app updates use). Run on the Mac from a clean copy of the repo (see docs/RELEASING.md).
#
#   bash scripts/release/mac.sh <output-dir>
#
# Environment:
#   APPLE_ID, APPLE_APP_SPECIFIC_PASSWORD, APPLE_TEAM_ID   notarization (electron-builder + notarytool)
#   KEYCHAIN_PASSWORD_FILE   optional: unlock the login keychain (needed over SSH)
#   CSC_NAME                 optional: signing identity, default "Morgan Germani (Q39WKZ9SP2)"
set -euo pipefail
OUT="${1:?usage: mac.sh <output-dir>}"
cd "$(dirname "$0")/../.."
: "${APPLE_ID:?}" "${APPLE_APP_SPECIFIC_PASSWORD:?}" "${APPLE_TEAM_ID:?}"
export CSC_NAME="${CSC_NAME:-Morgan Germani (Q39WKZ9SP2)}"
KEYCHAIN="${KEYCHAIN:-$HOME/Library/Keychains/login.keychain-db}"
if [[ -n "${KEYCHAIN_PASSWORD_FILE:-}" ]]; then
  security unlock-keychain -p "$(cat "$KEYCHAIN_PASSWORD_FILE")" "$KEYCHAIN"
  security set-keychain-settings -t 7200 "$KEYCHAIN"
fi

npm ci --no-audit --no-fund
node scripts/release/fetch-claude-binaries.mjs darwin
rm -rf dist
npx electron-vite build
# electron-builder signs with hardened runtime and notarizes + staples each .app (APPLE_* env).
npx electron-builder --mac --publish never

VERSION="$(node -p "require('./package.json').version")"
for dmg in dist/Mythra-Ledger-"$VERSION"-*.dmg; do
  echo "Notarizing $dmg"
  xcrun notarytool submit "$dmg" --apple-id "$APPLE_ID" --password "$APPLE_APP_SPECIFIC_PASSWORD" --team-id "$APPLE_TEAM_ID" --wait
  xcrun stapler staple "$dmg"
  xcrun stapler validate "$dmg"
done
# Stapling changed the DMGs: refresh their sha512/size in latest-mac.yml.
node scripts/release/refresh-update-yml.mjs dist/latest-mac.yml

for app in dist/mac*/"Mythra Ledger.app"; do
  codesign --verify --deep --strict --verbose=1 "$app"
  spctl -a -vv -t exec "$app"
  xcrun stapler validate "$app"
  ls "$app/Contents/Resources/app.asar.unpacked/node_modules/@anthropic-ai/"
done

mkdir -p "$OUT"
cp dist/Mythra-Ledger-"$VERSION"-*.dmg dist/Mythra-Ledger-"$VERSION"-*-mac.zip dist/*-mac.zip.blockmap dist/latest-mac.yml "$OUT/"
(cd "$OUT" && shasum -a 256 Mythra-Ledger-"$VERSION"-* > SHA256SUMS-mac.txt)
ls -la "$OUT"
