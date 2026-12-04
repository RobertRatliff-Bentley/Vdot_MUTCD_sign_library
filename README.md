# VDOT & MUTCD 11th Edition Traffic Sign Library (MicroStation 2026 — Python + VBA)

Modern traffic sign library for **Bentley MicroStation 2026** (and OpenRoads Designer 2025) combining **MUTCD 11th Edition (2024 SHS)** and **VDOT Virginia Work Area Protection Manual (VWAPM Version 11.0, January 2026)** standard signs.

Includes **both** editions plus an **offline one-click installer** bundling all required Python libraries (`PyQt5` wheels for Python 3.12 `win_amd64`):

- **Python Edition (`Vdot_MUTCD_sign_library.py`)**: All-in-one PyQt5 sign palette with interactive `DgnPrimitiveTool` placement, live cursor dynamics, `SignLibrary/TrafficSign` Item Types, Sign Manifest scanner/table, and MUTCD Reference Chart viewer.
- **Native MicroStation VBA Edition (`Vdot_MUTCD_sign_library.mvba` + `SignLibrary_VBA/`)**: 100% native VBA with **zero Python dependencies**, 454 official signs, FHWA Standard Alphabets (Series B, C, D, E, E(M), F) & ClearviewHwy 5-W (IA-5) compliance, `SignLibrary/TrafficSign` 22-property Item Types, live search with clear (`X`) button, and inline Sign Manifest table placement.

## Quick Install (Offline, No Admin Required)
1. Download **`Vdot_MUTCD_sign_library_Installer_v1.4.0.zip`** from the [Latest Release](https://github.com/RobertRatliff-Bentley/Vdot_MUTCD_sign_library/releases/latest) (or clone this repository) and extract it to a folder.
2. Close MicroStation 2026 / OpenRoads Designer 2025 (so `Personal.ucf` can be updated cleanly).
3. Double-click **`Install.cmd`** (or run `powershell -ExecutionPolicy Bypass -File Install.ps1`).
   - Copies the Python script, compiled `.mvba`, VBA source modules, and reference charts to `%LOCALAPPDATA%\Vdot_MUTCD_sign_library`.
   - Installs bundled offline Python libraries (`wheels/PyQt5*.whl`) automatically if not already present in Bentley PowerPlatform Python.
   - Registers **`Vdot_MUTCD_sign_library.py`** in MicroStation's **Utilities → Python** manager (`MS_USERADDEDPYTHONSCRIPTS`).
   - Registers **`Vdot_MUTCD_sign_library.mvba`** in MicroStation's **VBA Project Manager** (`MS_VBASEARCHDIRECTORIES` + `MS_VBAAUTOLOADPROJECTS`) so it auto-loads on startup.
4. To remove later, double-click **`Uninstall.cmd`**.

## Running Inside MicroStation 2026

### Python Edition
- Open **Utilities → Python** (Python Manager), select **`Vdot_MUTCD_sign_library`**, and click **Run**
- Or key-in:
  ```
  PYTHON LOAD "%LOCALAPPDATA%/Vdot_MUTCD_sign_library/Vdot_MUTCD_sign_library.py"
  ```

### Native MicroStation VBA Edition (Zero Python Required)
- Key-in:
  ```
  VBA LOAD "%LOCALAPPDATA%/Vdot_MUTCD_sign_library/Vdot_MUTCD_sign_library.mvba"
  VBA RUN [Vdot_MUTCD_sign_library]modMain.Main
  ```

## Repository Contents
| File / Folder | Description |
| --- | --- |
| `Install.cmd` / `Install.ps1` | One-click per-user offline installer & MicroStation Python Manager registrar |
| `Uninstall.cmd` | Clean per-user uninstaller |
| `Vdot_MUTCD_sign_library.py` | Standalone MicroStation 2026 Python sign library |
| `Vdot_MUTCD_sign_library.mvba` | Compiled native MicroStation 2026 VBA project (454 signs, Item Types, FHWA fonts) |
| `SignLibrary_VBA/` | Full VBA `.bas` / `.cls` source code (`modMain`, `modSignCatalog`, `modSignGeometry`, `modSignPreview`, `modSignManifest`, `clsSignLibraryUI`, `clsPlaceSignTool`, `clsPlaceManifestTool`, `clsCardSlot`) |
| `wheels/` | Offline `PyQt5` + `PyQt5-Qt5` + `PyQt5-sip` wheels for Python 3.12 (`win_amd64`) |
| `requirements.txt` | Python package requirements (`PyQt5>=5.15.0`) |
| `assets/` | MUTCD Sign Chart Left & Right reference PNGs |

---
Created by **Robert Ratliff** | Build Date: 2026-12-04
