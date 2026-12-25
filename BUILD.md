# Spond Uploader — Build & Release Process

## Overview

To ship a new release, only one build is needed: the **Intel (x86_64) macOS DMG**. Because Intel binaries run on both Intel Macs and Apple Silicon via Rosetta 2, there is no need to build a separate Silicon version. The output is `Releases/Spond Uploader V3.dmg`.

Windows is built automatically via GitHub Actions on every push to `main` — no manual steps needed there.

---

## Prerequisites

- Python 3.13 installed (python3)
- PyInstaller: `pip3 install pyinstaller`
- Dependencies: `pip3 install spond openpyxl certifi`
- Apple Developer ID certificate in Keychain: `Developer ID Application: Claudio Cantieni (7M33666T7S)`
- App-specific password for notarization (generate at appleid.apple.com → Sign-In and Security → App-Specific Passwords)

---

## Step 1 — Build the macOS app with PyInstaller

Create a fresh x86_64 virtual environment via Rosetta and install all dependencies (this also picks up the latest `spond` version automatically):

```bash
arch -x86_64 python3 -m venv /tmp/venv_intel
arch -x86_64 /tmp/venv_intel/bin/pip install pyinstaller spond openpyxl certifi
```

Then build from the project root:

```bash
arch -x86_64 /tmp/venv_intel/bin/pyinstaller --windowed --name "Spond Uploader" -y \
  --add-data "/tmp/venv_intel/lib/python3.13/site-packages/certifi:certifi" \
  spond_gui.py
```

> The `--add-data` flag is required because PyInstaller does not auto-detect certifi. Without it, the bundled app can't verify SSL certificates and will fail to connect to api.spond.com.

This produces `dist/Spond Uploader.app` (x86_64 / Intel, runs on both architectures).

Verify the architecture:

```bash
file "dist/Spond Uploader.app/Contents/MacOS/Spond Uploader"
# → Mach-O 64-bit executable x86_64
```

---

## Step 2 — Sign, notarize and create the DMG

Run:

```bash
bash sign_and_notarize.sh "dist/Spond Uploader.app"
```

The script does the following automatically:

1. **Copies the app to `/tmp`** — necessary because the Desktop/iCloud Drive adds extended attributes (`com.apple.FinderInfo`, `com.apple.fileprovider`) that block code signing.

2. **Strips extended attributes** (`xattr -cr`) and removes metadata garbage:
   - `.dist-info` directories (not needed at runtime, confuse codesign)
   - `python3.13/` from `Frameworks/` (the dot in the name makes codesign misidentify it as a bundle; a symlink to the identical `python3__dot__13/` is created in its place)

3. **Signs all native binaries** — every `.so`, `.dylib`, and `Python` binary file (excluding Python.framework, which is handled separately).

4. **Signs `base_library.zip` and `certifi/` data files** as generic code objects — these must stay in `Frameworks/` for PyInstaller's bootloader to find them at runtime, but codesign rejects them unless explicitly signed.

5. **Restores Python.framework symlinks** — PyInstaller replaces the standard framework symlinks with real file copies, which confuses codesign. The script restores `Versions/Current` and the top-level `Python` symlink so codesign can identify the framework structure correctly.

6. **Signs Python.framework** inside out: binary → versioned directory → framework root.

7. **Signs the app bundle** (without `--deep`; all sub-components are pre-signed).

8. **Verifies** the signature.

9. **Creates the DMG** from the signed app in `/tmp`.

10. **Submits for notarization** via `xcrun notarytool` and waits.

11. **Staples** the notarization ticket to the DMG.

The final DMG lands at `/tmp/Spond Uploader.dmg`.

---

## Step 3 — Copy to Releases

```bash
cp "/tmp/Spond Uploader.dmg" "Releases/Spond Uploader V3.dmg"
```

This is the file to ship.

> For V3, the signed app was also renamed to `Spond Uploader V3.app` before creating the DMG, so it installs next to an older version instead of replacing it. Renaming the `.app` keeps the signature valid, but the new DMG must be notarized and stapled again. To get this directly in a new build, rename `dist/Spond Uploader.app` (e.g. to `Spond Uploader V4.app`) before running Step 2; the DMG then takes the same name.

---

## Common errors and fixes

| Error | Cause | Fix |
|---|---|---|
| `resource fork, Finder information … not allowed` | iCloud extended attributes on the app | Script copies to `/tmp` first and runs `xattr -cr` |
| `bundle format is ambiguous (could be app or framework)` | PyInstaller replaced Python.framework symlinks with real files | Script restores proper symlinks before signing |
| `bundle format unrecognized, invalid, or unsuitable` | Directory with a dot in its name inside `Frameworks/` (e.g. `python3.13`) | Script replaces it with a symlink to `python3__dot__13` |
| `code object is not signed at all` | Data files in `Frameworks/` (`base_library.zip`, `certifi/`) | Script signs them as generic code objects with `--identifier` |
| Notarization `401 Invalid credentials` | App-specific password expired | Generate a new one at appleid.apple.com and update `PASSWORD=` in `sign_and_notarize.sh` |
| Notarization `403 Agreement expired` | Apple Developer Program agreement needs re-signing | Log in to appstoreconnect.apple.com and accept the agreement |
| SSL error in DMG version (`certificate verify failed`) | `certifi` not bundled by PyInstaller (x86_64 venv) or removed from `Frameworks/` | Add `--add-data ".../certifi:certifi"` to PyInstaller command; keep `certifi/` in `Frameworks/` and sign its files individually |
| `hdiutil: create failed — Operation not permitted` | Volume name with spaces conflicts when building DMG | Script uses underscores in the volume name |
