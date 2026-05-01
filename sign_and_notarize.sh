#!/bin/bash
set -e

APP="${1}"
CERT="Developer ID Application: Claudio Cantieni (7M33666T7S)"
APPLE_ID="claudiocantieni@icloud.com"
TEAM_ID="7M33666T7S"
PASSWORD="xxdo-wcuf-jllo-dhlv"
DMG="/tmp/$(basename "$APP" .app).dmg"

echo "1. Alle Binaries signieren..."
find "$APP" \( -name "*.so" -o -name "*.dylib" -o -name "Python3" \) | while read f; do
    codesign --force --sign "$CERT" --timestamp --options runtime "$f"
done

echo "2. App Bundle signieren..."
codesign --force --deep --sign "$CERT" --timestamp --options runtime "$APP"

echo "3. Signatur prüfen..."
codesign --verify --deep --strict "$APP" && echo "OK"

echo "4. DMG erstellen..."
rm -f "$DMG"
hdiutil create -volname "$(basename "$APP" .app)" -srcfolder "$APP" -ov -format UDZO "$DMG"

echo "5. Notarisierung einreichen..."
xcrun notarytool submit "$DMG" \
    --apple-id "$APPLE_ID" \
    --team-id "$TEAM_ID" \
    --password "$PASSWORD" \
    --wait

echo "6. Staple..."
xcrun stapler staple "$DMG"

echo "Fertig!"
