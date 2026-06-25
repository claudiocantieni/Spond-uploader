#!/bin/bash
set -e

APP="${1}"
CERT="Developer ID Application: Claudio Cantieni (7M33666T7S)"
APPLE_ID="claudiocantieni@icloud.com"
TEAM_ID="7M33666T7S"
PASSWORD="ofjd-ltvs-xuqa-jdso"
APPNAME="$(basename "$APP" .app)"
WORKDIR="/tmp/signing_${APPNAME}"
WORK_APP="${WORKDIR}/${APPNAME}.app"
DMG="/tmp/${APPNAME}.dmg"

echo "0. App nach /tmp kopieren und Extended Attributes entfernen..."
rm -rf "$WORKDIR"
mkdir -p "$WORKDIR"
cp -r "$APP" "$WORK_APP"
xattr -cr "$WORK_APP"
find "$WORK_APP" -name "*.dist-info" -type d -exec rm -rf {} + 2>/dev/null || true
# certifi must stay in Frameworks/ for Python to find cacert.pem at runtime;
# sign its data files individually as generic objects so codesign doesn't reject them
find "$WORK_APP/Contents/Frameworks/certifi" -type f | while read f; do
    codesign --force --sign "$CERT" --timestamp \
        --identifier "org.python.certifi" "$f"
done
# python3.13 has a dot so codesign misreads it as a bundle; replace it in Frameworks/
# with a symlink to python3__dot__13 (identical content PyInstaller already renamed),
# and update the Resources/ entry the same way
rm -rf "$WORK_APP/Contents/Frameworks/python3.13"
rm -rf "$WORK_APP/Contents/Resources/python3.13"
ln -s "python3__dot__13" "$WORK_APP/Contents/Frameworks/python3.13"
ln -s "../Frameworks/python3__dot__13" "$WORK_APP/Contents/Resources/python3.13"

echo "1. Alle Binaries signieren..."
find "$WORK_APP" \( -name "*.so" -o -name "*.dylib" -o -name "Python" \) -type f \
    | grep -v "Python\.framework" \
    | while read f; do
    if file "$f" | grep -q "Mach-O"; then
        codesign --force --sign "$CERT" --timestamp --options runtime "$f"
    fi
done
# base_library.zip must stay in Frameworks/ for PyInstaller's bootloader; sign it
# as a generic code object so codesign doesn't reject the app bundle
codesign --force --sign "$CERT" --timestamp \
    --identifier "org.python.base-library" \
    "$WORK_APP/Contents/Frameworks/base_library.zip"

echo "1b. Python.framework Symlinks wiederherstellen und signieren..."
find "$WORK_APP" -name "Python.framework" -type d | while read fw; do
    # PyInstaller replaces symlinks with real copies; restore proper framework symlinks
    # so codesign can recognise the bundle structure unambiguously
    VER=$(basename "$(find "$fw/Versions" -maxdepth 1 -mindepth 1 -type d ! -name "Current" | head -1)")
    if [ -n "$VER" ]; then
        rm -rf "$fw/Versions/Current"
        ln -s "$VER" "$fw/Versions/Current"
        rm -f "$fw/Python"
        ln -sf "Versions/Current/Python" "$fw/Python"
        if [ -d "$fw/Versions/$VER/Resources" ]; then
            rm -rf "$fw/Resources"
            ln -sf "Versions/Current/Resources" "$fw/Resources"
        fi
    fi
    # Sign the versioned binary first, then the versioned dir, then the framework
    codesign --force --sign "$CERT" --timestamp --options runtime "$fw/Versions/$VER/Python"
    codesign --force --sign "$CERT" --timestamp --options runtime \
        --identifier "org.python.python" "$fw/Versions/$VER"
    codesign --force --sign "$CERT" --timestamp --options runtime \
        --identifier "org.python.python" "$fw"
done

echo "2. App Bundle signieren..."
codesign --force --sign "$CERT" --timestamp --options runtime "$WORK_APP"

echo "3. Signatur prüfen..."
codesign --verify --deep --strict "$WORK_APP" && echo "OK"

echo "4. DMG erstellen..."
rm -f "$DMG"
VOLNAME="${APPNAME// /_}"
hdiutil create -volname "$VOLNAME" -srcfolder "$WORKDIR" -ov -format UDZO "$DMG"

echo "5. Notarisierung einreichen..."
xcrun notarytool submit "$DMG" \
    --apple-id "$APPLE_ID" \
    --team-id "$TEAM_ID" \
    --password "$PASSWORD" \
    --wait

echo "6. Staple..."
xcrun stapler staple "$DMG"

echo "Fertig!"
