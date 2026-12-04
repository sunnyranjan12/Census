# Census Report 2027 – Offline Android Source Project

Android adaptation of the Windows Census Report 2027 V1.1.8.

## Included
- Offline `.xlsx` import using Android's system document picker.
- Reads source headers and `Refreshed Date` from the first worksheet.
- Preserves 15 Ghazipur charge codes, fixed enumerator counts and approved Total HH figures.
- Calculates EBs Not Started %, EBs Started %, and weighted Total row percentages.
- Sorts charges by EBs Started % descending.
- Generates timestamped Excel and single-page A3 landscape PDF files.
- Percentage-based green/yellow/red colour scale for the EBs Not Started count.

## Build APK
Buildozer packages Android apps on Linux. On Windows, use Ubuntu under WSL2.

1. Install Ubuntu 22.04/24.04 under WSL2.
2. In Ubuntu, install:
   ```bash
   sudo apt update
   sudo apt install -y git zip unzip openjdk-17-jdk python3-pip python3-venv      autoconf libtool pkg-config zlib1g-dev libncurses5-dev libncursesw5-dev      libtinfo6 cmake libffi-dev libssl-dev
   ```
3. Open this project directory in Ubuntu/WSL and run:
   ```bash
   chmod +x build_android_linux.sh
   ./build_android_linux.sh
   ```
4. The debug APK will appear in `bin/`. Copy it to the Android phone and install it.

## Use
1. Open Census Report 2027.
2. Tap SELECT CENSUS EXCEL FILE and choose the daily workbook.
3. Tap GENERATE REPORTS.
4. Review the charge summary. Tap SHARE LATEST to copy both files to `Downloads/Census Report 2027`.

## Important build note
- This workspace does not have the Android SDK/NDK + Buildozer environment, so no compiled APK is included.
- First APK compilation downloads Android build dependencies and needs internet. Once installed, report processing is offline.
- Generated reports are first created in the app's private storage. On Android 10 or newer, SHARE LATEST exports both files to `Downloads/Census Report 2027` using Android MediaStore.

## Status (updated)
- `engine.py` (calculation + XLSX + PDF) is now separate from the Kivy UI and covered by `tests/test_engine.py`
  (synthetic workbook; run `python tests/test_engine.py`). PDF verified as exactly one A3-landscape page.
- **No APK has been compiled.** The authoring environment could not reach the Android SDK/Maven/PyPI hosts.
- To build: push this folder to a GitHub repo and run the "Build Census Report 2027 APK" workflow
  (Actions tab) - the APK is attached as a build artifact - or use `build_android_linux.sh` on Ubuntu.
- Not yet implemented vs. the full brief: report history screen, share-sheet intent, interactive preview/sorting.
- Unverified: the exact format of the Sub-District cell in the real workbook (code is matched as a leading
  number, or any standalone 3-4 digit number in the text).
