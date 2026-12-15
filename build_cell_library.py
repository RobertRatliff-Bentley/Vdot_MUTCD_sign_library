"""
Build the VDOT / MUTCD 11th Ed. MicroStation Cell Libraries:
  - VDOT_MUTCD_Sign_Library_2D.cel (2D Graphic Cells, Is3D=False)
  - VDOT_MUTCD_Sign_Library_3D.cel (3D Graphic Cells, Is3D=True)

Each contains all 640 official traffic signs as 1:1 true-scale Graphic Cells, with the
22-property SignLibrary / TrafficSign Item Type attached directly to each cell model so
that MicroStation automatically propagates full sign metadata whenever a cell is placed.

Usage (from Windows Python with MicroStation 2026 running):
    python build_cell_library.py                # builds both 2D and 3D
    python build_cell_library.py --mode 2d      # builds 2D only
    python build_cell_library.py --mode 3d      # builds 3D only
"""
import argparse
import os
import re
import sys
import json
import time
import shutil
import win32com.client

SCRIPT_DIR = r"C:\Users\Robert.Ratliff\Desktop\SignLibrary"
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

import Vdot_MUTCD_sign_library as sl

SEED_DGN = r"C:\ProgramData\Bentley\MicroStation 2026\Configuration\WorkSpaces\Test\WorkSets\Test\dgn\Test  floor map GIS Data.dgn"
RESTORE_DGN = SEED_DGN
SHEET_DGN = os.path.join(SCRIPT_DIR, "VDOT_MUTCD_Sign_Library_Contact_Sheet.dgn")
OUT_CEL_2D = os.path.join(SCRIPT_DIR, "VDOT_MUTCD_Sign_Library_2D.cel")
OUT_CEL_3D = os.path.join(SCRIPT_DIR, "VDOT_MUTCD_Sign_Library_3D.cel")
STATUS_FILE = os.path.join(SCRIPT_DIR, "_cell_library_status.json")

# MicroStation COM ItemPropertyType constants
ITEM_PROP_BOOLEAN = 0
ITEM_PROP_DOUBLE = 2
ITEM_PROP_STRING = 5

# MicroStation COM MsdModelType.msdModelTypeNormal = 0
MSD_MODEL_TYPE_NORMAL = 0
# MicroStation COM MsdCellType.msdCellTypeGraphic = 0
MSD_CELL_TYPE_GRAPHIC = 0

ITEM_PROPS_SPEC = [
    ("Code", ITEM_PROP_STRING),
    ("Description", ITEM_PROP_STRING),
    ("Standard", ITEM_PROP_STRING),
    ("Edition", ITEM_PROP_STRING),
    ("Category", ITEM_PROP_STRING),
    ("Size", ITEM_PROP_STRING),
    ("WidthIn", ITEM_PROP_DOUBLE),
    ("HeightIn", ITEM_PROP_DOUBLE),
    ("Shape", ITEM_PROP_STRING),
    ("LegendText", ITEM_PROP_STRING),
    ("FontSeries", ITEM_PROP_STRING),
    ("Section", ITEM_PROP_STRING),
    ("CustomName", ITEM_PROP_STRING),
    ("ShowInManifest", ITEM_PROP_BOOLEAN),
    ("ShowInLegend", ITEM_PROP_BOOLEAN),
    ("Scale", ITEM_PROP_DOUBLE),
    ("SheetScale", ITEM_PROP_STRING),
    ("RotationDeg", ITEM_PROP_DOUBLE),
    ("SheetingType", ITEM_PROP_STRING),
    ("MountType", ITEM_PROP_STRING),
    ("SignStatus", ITEM_PROP_STRING),
    ("Notes", ITEM_PROP_STRING),
]


def _ensure_com_item_type(dgn_file):
    """Create or retrieve SignLibrary -> TrafficSign ItemType in dgn_file via COM."""
    libs = dgn_file.ItemTypeLibraries
    lib = None
    try:
        lib = libs.FindByName(sl.ITEM_LIB_NAME)
    except Exception:
        lib = None
    if lib is None:
        lib = libs.CreateLib(sl.ITEM_LIB_NAME, False)

    it = None
    try:
        it = lib.GetItemTypeByName(sl.ITEM_TYPE_NAME)
    except Exception:
        it = None
    if it is None:
        it = lib.AddItemType(sl.ITEM_TYPE_NAME, False)

    for pname, ptype in ITEM_PROPS_SPEC:
        existing = None
        try:
            existing = it.GetPropertyByName(pname)
        except Exception:
            existing = None
        if existing is None:
            prop = it.AddProperty(pname, False)
            if prop is not None:
                prop.SetType(ptype)

    lib.Write()
    return it


def _sign_metadata(s):
    _, fspec, use_mixed, _ = sl.get_sign_font_spec(s, use_clearview=False)
    raw_leg = (s.legend or s.code).strip()
    fmt_leg = sl.format_sign_legend_case(raw_leg, use_mixed).replace("\n", " / ")
    return {
        "Code": s.code,
        "Description": s.name,
        "Standard": s.standard,
        "Edition": s.edition or ("VDOT VWAPM 2026" if "VDOT" in s.standard else "MUTCD 11th Ed."),
        "Category": s.category,
        "Size": s.size_label,
        "WidthIn": float(s.width_in),
        "HeightIn": float(s.height_in),
        "Shape": s.shape,
        "LegendText": fmt_leg,
        "FontSeries": fspec["label"],
        "Section": s.section,
        "CustomName": s.code,
        "ShowInManifest": True,
        "ShowInLegend": False,
        "Scale": 1.0,
        "SheetScale": "1:1 (Full Size)",
        "RotationDeg": 0.0,
        "SheetingType": "Type XI Retroreflective",
        "MountType": "Ground Post",
        "SignStatus": "Proposed",
        "Notes": "",
    }


def _dgn_cell_key(code: str) -> str:
    """Matches build_sign_cell's safe_code sanitization for SIGN_<safe_code> lookup."""
    return "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in code)


def _cel_model_name(code: str) -> str:
    """Clean, collision-free MicroStation cell model name."""
    return re.sub(r"[^A-Za-z0-9_-]+", "_", code).strip("_")


def build_cell_library(is_3d: bool = False):
    t0 = time.time()
    out_cel = OUT_CEL_3D if is_3d else OUT_CEL_2D
    dim_label = "3D" if is_3d else "2D"
    catalog = sl.build_sign_catalog()

    if not os.path.exists(SEED_DGN):
        raise FileNotFoundError(f"Seed DGN not found: {SEED_DGN}")
    if not os.path.exists(SHEET_DGN):
        raise FileNotFoundError(f"Contact Sheet DGN not found: {SHEET_DGN}")

    # Create fresh .cel from WorkSet-branded seed
    if os.path.exists(out_cel):
        os.remove(out_cel)
    shutil.copy2(SEED_DGN, out_cel)

    ms = win32com.client.GetActiveObject("MicroStationDGN.Application")

    # 1. Index all 640 SIGN_* cells from the 1:1 Contact Sheet DGN
    df_src = ms.OpenDesignFileForProgram(SHEET_DGN, True)
    src_model = df_src.DefaultModelReference
    sc = ms.CreateObjectInMicroStation("MicroStationDGN.ElementScanCriteria")
    sc.ExcludeAllTypes()
    sc.IncludeType(2)  # msdElementTypeCellHeader
    ee = src_model.Scan(sc)
    src_cells = {}
    while ee.MoveNext():
        el = ee.Current
        if el.IsCellElement:
            cname = el.AsCellElement.Name
            if cname.startswith("SIGN_"):
                src_cells[cname[5:]] = el.AsCellElement

    print(f"[{dim_label}] Indexed {len(src_cells)} SIGN_* cells from contact sheet.", flush=True)

    # 2. Open fresh .cel as ActiveDesignFile (WorkSet-branded seed -> zero Mismatch Alert)
    ms.OpenDesignFile(out_cel, False)
    time.sleep(1.5)
    df_cel = ms.ActiveDesignFile
    seed_model = df_cel.DefaultModelReference

    # Clear all graphical elements from Default model quickly via key-in
    ms.CadInputQueue.SendKeyin("CHOOSE ALL")
    ms.CadInputQueue.SendKeyin("DELETE ELEMENT")
    ms.CadInputQueue.SendKeyin("CHOOSE NONE")
    time.sleep(1.0)

    # Remove unused non-Default GIS levels from the clean cell library
    for lvl in list(df_cel.Levels):
        try:
            if lvl.Name != "Default" and not lvl.IsInUse:
                df_cel.DeleteLevel(lvl)
        except Exception:
            pass
    df_cel.RewriteLevels()

    seed_model.CanBePlacedAsCell = False

    item_type = _ensure_com_item_type(df_cel)
    cc = ms.CreateObjectInMicroStation("MicroStationDGN.CopyContext")

    created = 0
    item_attached = 0
    missing = []
    failed = []

    for idx, s in enumerate(catalog, 1):
        dgn_key = _dgn_cell_key(s.code)
        cell_name = _cel_model_name(s.code)
        src_cell = src_cells.get(dgn_key)
        if src_cell is None:
            missing.append(s.code)
            continue

        try:
            w_str = f"{int(s.width_in)}" if float(s.width_in).is_integer() else f"{s.width_in:g}"
            h_str = f"{int(s.height_in)}" if float(s.height_in).is_integer() else f"{s.height_in:g}"
            desc = f'{s.code} - {s.name} ({w_str}"x{h_str}")'

            # Add new 2D or 3D cell model copying settings/units from Default seed model
            new_model = df_cel.Models.Add(seed_model, cell_name, desc, MSD_MODEL_TYPE_NORMAL, is_3d)
            new_model.CanBePlacedAsCell = True

            # Copy subelements centered at (0, 0, 0)
            rng = src_cell.Range
            cx = (rng.Low.X + rng.High.X) * 0.5
            cy = (rng.Low.Y + rng.High.Y) * 0.5
            cz = (rng.Low.Z + rng.High.Z) * 0.5 if is_3d else 0.0
            offset = ms.Point3dFromXYZ(-cx, -cy, -cz)

            subs = src_cell.GetSubElements().BuildArrayFromContents()
            for sub_el in subs:
                c_el = new_model.CopyElement(sub_el, cc)
                c_el.Move(offset)
                c_el.Rewrite()

            # Attach SignLibrary / TrafficSign Item Type directly to the cell model
            inst = item_type.AttachItem(new_model)
            if inst is not None:
                meta = _sign_metadata(s)
                for k, v in meta.items():
                    inst.SetPropertyValue(k, v)
                item_attached += 1

            created += 1
            if idx % 100 == 0 or idx == len(catalog):
                print(f"  [{dim_label}] Progress: {idx}/{len(catalog)} ({created} cells, {item_attached} ItemTypes)", flush=True)

        except Exception as ex:
            failed.append({"code": s.code, "cell_name": cell_name, "error": str(ex)})

    df_cel.Save()
    df_src.Close()

    # Restore previous active DGN
    ms.OpenDesignFile(RESTORE_DGN, False)
    time.sleep(1.5)

    elapsed = round(time.time() - t0, 1)
    summary = {
        "status": "ok" if not missing and not failed else "partial",
        "dimension": dim_label,
        "output": out_cel,
        "file_size_mb": round(os.path.getsize(out_cel) / (1024 * 1024), 2),
        "total_catalog": len(catalog),
        "created_cells": created,
        "item_types_attached": item_attached,
        "missing": missing,
        "failed": failed,
        "elapsed_sec": elapsed,
    }
    with open(STATUS_FILE, "w", encoding="utf-8") as f:
        json.dump(summary, f, indent=2)
    print(json.dumps(summary, indent=2), flush=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build VDOT/MUTCD 2D/3D MicroStation cell libraries.")
    parser.add_argument("--mode", choices=["2d", "3d", "both"], default="both")
    args = parser.parse_args()
    if args.mode in ("2d", "both"):
        build_cell_library(is_3d=False)
    if args.mode in ("3d", "both"):
        build_cell_library(is_3d=True)
