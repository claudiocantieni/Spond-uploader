# Spond Uploader — Personal Overview

## What it does

You give it an Excel training schedule (Monatsplanung), it reads every training entry and creates the corresponding events directly in Spond — with the right group, subgroup, date, time, location and description. No copy-pasting.

It runs as a small local app that opens a page in your browser where you log in with your Spond credentials and upload the Excel file.

---

## The files that matter

| File | What it is |
|---|---|
| `spond_gui.py` | The entire app — all logic lives here |
| `sign_and_notarize.sh` | Script that packages and signs the Mac app |
| `BUILD.md` | Step-by-step instructions to rebuild and ship |
| `Releases/Spond Uploader V3.dmg` | The current Mac app ready to distribute |

---

## If you need to change something

**Group or subgroup IDs changed in Spond:**
Open `spond_gui.py`, find `GRUPPE_ID_HAUPT` and `UNTERGRUPPE_IDS` near the top (lines 26–34). Update the ID strings. Then rebuild (see below).

**The logic for which group gets which training changed:**
Open `spond_gui.py`, find the function `wer_zu_spond_gruppen` (around line 42). It reads the "Wer" cell from Excel and decides which Spond subgroup to use. Edit the keywords there.

**The year needs updating:**
The app reads the year automatically from the Excel file — you don't need to change anything.

**Spond changed their API and login stops working:**
This happened before. The fix is to update the `spond` library when rebuilding (Step 1 in BUILD.md always installs the latest version automatically).

---

## How to rebuild and ship (Mac)

Follow the 3 steps in `BUILD.md`. Short version:

1. Create a fresh build environment and install packages (one command)
2. Build the app with PyInstaller (one command)
3. Run `sign_and_notarize.sh` — it signs, notarizes and creates the DMG automatically

The whole process takes about 5–10 minutes, mostly waiting for Apple's notarization.

The result goes to `Releases/Spond Uploader V3.dmg`.

---

## Which version was sent out

- **Colleague (June 2026):** very likely `Spond Uploader V2.dmg`, built 25 June 2026. This is the **Intel** version (x86_64, checked), which also runs on Apple Silicon Macs through Rosetta. Not confirmed against the message it was sent in.
- That version has the date bug: January plans uploaded in December get the wrong year, and winter trainings would be one hour too early. It needs to be replaced with the new build.
- **New build (25 December 2026):** also Intel, with the date fix. Signed and notarized, now in `Releases/Spond Uploader V3.dmg`. The app inside is also named V3, so it installs next to the old one. Not yet sent to the colleague. The old June version is kept in `zz_archive/Spond Uploader V2 (Juni 2026, alt).dmg`.

---

## Things that can expire

- **App-specific password** for notarization — if the build script fails at the notarization step with a 401 error, generate a new one at appleid.apple.com and update the `PASSWORD=` line in `sign_and_notarize.sh`.
- **Apple Developer agreement** — if you get a 403 error, log in to appstoreconnect.apple.com and accept the updated agreement.
