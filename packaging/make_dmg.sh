#!/bin/bash
# Собирает DMG из готового .app: приложение + ярлык на /Applications.
#   packaging/make_dmg.sh dist/Sheetlight.app dist/Sheetlight.dmg
set -euo pipefail

APP="${1:-dist/Sheetlight.app}"
OUT="${2:-dist/Sheetlight.dmg}"
VOL="${3:-Sheetlight}"

[ -d "$APP" ] || { echo "нет $APP"; exit 1; }

# подпись ad-hoc: без неё macOS ругается сильнее, чем нужно
codesign --force --deep --sign - "$APP" 2>/dev/null || true

STAGE="$(mktemp -d)"
trap 'rm -rf "$STAGE"' EXIT
cp -R "$APP" "$STAGE/"
ln -s /Applications "$STAGE/Applications"

rm -f "$OUT"
hdiutil create -volname "$VOL" -srcfolder "$STAGE" -ov -format UDZO -quiet "$OUT"
echo "готово: $OUT ($(du -h "$OUT" | cut -f1))"
