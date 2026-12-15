# VDOT & MUTCD 11th Edition Traffic Sign Library (MicroStation 2026 — Python + VBA + 2D/3D Cell Libraries)

Modern traffic sign library for **Bentley MicroStation 2026** (and OpenRoads Designer 2025) combining **640 official signs** from **MUTCD 11th Edition (2024 SHS)** and **VDOT Virginia Work Area Protection Manual (VWAPM Version 11.0, January 2026)**.

Includes **both** interactive apps, **2D & 3D MicroStation Cell Libraries** (with all 22 `SignLibrary / TrafficSign` Item Type properties attached to every cell), a **36-page Vector PDF Contact Sheet**, and an **offline one-click installer** bundling all required Python libraries (`PyQt5` wheels for Python 3.12 `win_amd64`):

- **Python Edition (`Vdot_MUTCD_sign_library.py`)**: Resizable PyQt5 sign palette with persistent window size, interactive `DgnPrimitiveTool` placement, live cursor dynamics, `SignLibrary/TrafficSign` Item Types, Sign Manifest scanner/table, and MUTCD Reference Chart viewer.
- **Native MicroStation VBA Edition (`Vdot_MUTCD_sign_library.mvba` + `SignLibrary_VBA/`)**: 100% native VBA with **zero Python dependencies**, **freely resizable window** with Minimize/Maximize and dynamic card-grid reflow, 640 official signs, FHWA Standard Alphabets (Series B, C, D, E, E(M), F) & ClearviewHwy 5-W (IA-5) compliance, `SignLibrary/TrafficSign` 22-property Item Types, live search with clear (`X`) button, and inline Sign Manifest table placement.
- **2D & 3D MicroStation Cell Libraries (`VDOT_MUTCD_Sign_Library_2D.cel` & `VDOT_MUTCD_Sign_Library_3D.cel`)**: All 640 signs at true 1:1 scale centered at `(0, 0, 0)` with all 22 `SignLibrary / TrafficSign` Item Type properties attached directly to each cell model so metadata automatically propagates on placement.

## Quick Install (Offline, No Admin Required)
1. Download **`Vdot_MUTCD_sign_library_Installer_v1.6.0.zip`** from the [Latest Release](https://github.com/RobertRatliff-Bentley/Vdot_MUTCD_sign_library/releases/latest) (or clone this repository) and extract it to a folder.
2. Close MicroStation 2026 / OpenRoads Designer 2025 (so `Personal.ucf` can be updated cleanly).
3. Double-click **`Install.cmd`** (or run `powershell -ExecutionPolicy Bypass -File Install.ps1`).
   - Copies the Python script, compiled `.mvba`, VBA source modules, **2D & 3D `.cel` cell libraries**, **36-page Vector PDF Contact Sheet**, and reference charts to `%LOCALAPPDATA%\Vdot_MUTCD_sign_library`.
   - Installs bundled offline Python libraries (`wheels/PyQt5*.whl`) automatically if not already present in Bentley PowerPlatform Python.
   - Registers **`Vdot_MUTCD_sign_library.py`** in MicroStation's **Utilities → Python** manager (`MS_USERADDEDPYTHONSCRIPTS`).
   - Registers **`Vdot_MUTCD_sign_library.mvba`** in MicroStation's **VBA Project Manager** (`MS_VBASEARCHDIRECTORIES` + `MS_VBAAUTOLOADPROJECTS`) so it auto-loads on startup.
   - Registers **`VDOT_MUTCD_Sign_Library_2D.cel`** and **`VDOT_MUTCD_Sign_Library_3D.cel`** in MicroStation's **Cell Library** search path (`MS_CELL` + `MS_CELLLIST`).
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

### 2D / 3D Cell Libraries
- Open **Cell Library** (`Drawing → Annotate → Cells`), attach `VDOT_MUTCD_Sign_Library_2D.cel` (for 2D models) or `VDOT_MUTCD_Sign_Library_3D.cel` (for 3D models), and place any of the 640 signs — all 22 `SignLibrary / TrafficSign` Item Type properties attach automatically.

## Repository Contents
| File / Folder | Description |
| --- | --- |
| `Install.cmd` / `Install.ps1` | One-click per-user offline installer & MicroStation Python / VBA / Cell Library registrar |
| `Uninstall.cmd` | Clean per-user uninstaller |
| `Vdot_MUTCD_sign_library.py` | Standalone MicroStation 2026 Python sign library (640 signs, resizable UI) |
| `Vdot_MUTCD_sign_library.mvba` | Compiled native MicroStation 2026 VBA project (640 signs, resizable UI, Item Types, FHWA fonts) |
| `VDOT_MUTCD_Sign_Library_2D.cel` | 640-sign 2D MicroStation cell library with `SignLibrary / TrafficSign` Item Types |
| `VDOT_MUTCD_Sign_Library_3D.cel` | 640-sign 3D MicroStation cell library with `SignLibrary / TrafficSign` Item Types |
| `VDOT_MUTCD_Sign_Library_Contact_Sheet.pdf` | 36-page vector PDF visual contact sheet of all 640 signs |
| `VDOT_MUTCD_Sign_Library_Contact_Sheet.dgn` | 640-sign MicroStation DGN contact sheet |
| `SignLibrary_VBA/` | Full VBA `.bas` / `.cls` source code (`modMain`, `modSignCatalog`, `modSignGeometry`, `modSignPreview`, `modSignManifest`, `clsSignLibraryUI`, `clsPlaceSignTool`, `clsPlaceManifestTool`, `clsCardSlot`) |
| `wheels/` | Offline `PyQt5` + `PyQt5-Qt5` + `PyQt5-sip` wheels for Python 3.12 (`win_amd64`) |
| `requirements.txt` | Python package requirements (`PyQt5>=5.15.0`) |
| `assets/` | MUTCD Sign Chart Left & Right reference PNGs |

---
Created by **Robert Ratliff** | Build Date: 2026-12-15
