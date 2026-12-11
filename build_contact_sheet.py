"""
Build a 500-sign Contact Sheet in the active MicroStation DGN model.
Places all MUTCD 11th Ed. & VDOT VWAPM signs from Vdot_MUTCD_sign_library.py
at 1:1 true Standard size, grouped by category, with section headers and
code + dimension labels under every sign.
"""
import os
import sys
import json
import traceback

SCRIPT_DIR = r"C:\Users\Robert.Ratliff\Desktop\SignLibrary"
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

STATUS_FILE = os.path.join(SCRIPT_DIR, "_contact_sheet_status.json")

try:
    import importlib
    import Vdot_MUTCD_sign_library as sl
    sl = importlib.reload(sl)
    sl._FONTS_INITIALIZED = True
    from MSPyBentley import BentleyStatus
    from MSPyBentleyGeom import DPoint3d, DPoint3dArray
    from MSPyDgnPlatform import (
        EditElementHandle,
        ShapeHandler,
        ElementPropertiesSetter,
        IAreaFillPropertiesEdit,
    )
    from MSPyMstnPlatform import ISessionMgr, PyCadInputQueue

    def _add_rect(x0, y0, x1, y1, fill_hex, stroke_hex, dgn_model, dgn_file, is3d):
        pts = DPoint3dArray()
        pts.append(DPoint3d(x0, y0, 0.0))
        pts.append(DPoint3d(x1, y0, 0.0))
        pts.append(DPoint3d(x1, y1, 0.0))
        pts.append(DPoint3d(x0, y1, 0.0))
        pts.append(DPoint3d(x0, y0, 0.0))
        eeh = EditElementHandle()
        if ShapeHandler.CreateShapeElement(eeh, None, pts, is3d, dgn_model) != BentleyStatus.eSUCCESS:
            return
        ps = ElementPropertiesSetter()
        stroke_c = sl._get_dgn_color(stroke_hex, dgn_file)
        ps.SetColor(stroke_c)
        ps.SetWeight(1)
        ps.Apply(eeh)
        if fill_hex:
            fill_c = sl._get_dgn_color(fill_hex, dgn_file)
            h = eeh.GetHandler()
            if hasattr(h, "AddSolidFill"):
                h.AddSolidFill(eeh, fill_c, True)
        eeh.AddToModel()

    def _add_text(txt, x, y, h_uor, color_hex, dgn_model, dgn_file):
        c_idx = sl._get_dgn_color(color_hex, dgn_file)
        eeh = sl._create_text_child(
            txt, 0.0, 0.0, DPoint3d(x, y, 0.0), 0.0, h_uor, c_idx, dgn_model,
            font_spec=sl.FHWA_SERIES_SPECS.get("FHWA Series D"),
        )
        if eeh is not None:
            eeh.AddToModel()

    def build_contact_sheet():
        model_ref = ISessionMgr.GetActiveDgnModelRef()
        dgn_model = model_ref.GetDgnModel()
        dgn_file = ISessionMgr.GetActiveDgnFile()
        is3d = model_ref.Is3d()
        mi = dgn_model.GetModelInfo()
        uor_per_meter = float(mi.GetUorPerMeter())
        uor_per_in = uor_per_meter * 0.0254
        uor_per_ft = uor_per_in * 12.0

        catalog = sl.build_sign_catalog()

        # Group signs by category in official CATEGORIES_ORDER
        cat_groups = []
        seen_codes = set()
        for cat in sl.CATEGORIES_ORDER:
            if cat == "All":
                continue
            items = [s for s in catalog if s.category == cat and s.code not in seen_codes]
            if items:
                cat_groups.append((cat, items))
                for s in items:
                    seen_codes.add(s.code)
        leftover = [s for s in catalog if s.code not in seen_codes]
        if leftover:
            cat_groups.append(("Other", leftover))

        # Layout parameters (in feet)
        max_row_w_ft = 125.0
        max_per_row = 16
        gap_x_ft = 2.5
        min_slot_w_ft = 5.5
        label_h1_ft = 0.42
        label_h2_ft = 0.28
        label_band_ft = 1.65
        row_gap_ft = 2.2
        header_h_ft = 2.4
        section_gap_ft = 4.0

        # Title Banner at top
        y_cursor_ft = 0.0
        _add_rect(
            -1.0 * uor_per_ft, (y_cursor_ft - 4.8) * uor_per_ft,
            (max_row_w_ft + 1.0) * uor_per_ft, (y_cursor_ft + 0.6) * uor_per_ft,
            "#0F172A", "#38BDF8", dgn_model, dgn_file, is3d,
        )
        _add_text(
            f"VDOT / MUTCD 11th Ed. SIGN LIBRARY  -  {len(catalog)}-SIGN CONTACT SHEET",
            (max_row_w_ft * 0.5) * uor_per_ft,
            (y_cursor_ft - 1.5) * uor_per_ft,
            1.65 * uor_per_ft, "#FFFFFF", dgn_model, dgn_file,
        )
        _add_text(
            "All Signs at 1:1 True Standard Scale  |  FHWA Standard Highway Signs (2004 + 2012 Supplement) & VDOT VWAPM (2026)",
            (max_row_w_ft * 0.5) * uor_per_ft,
            (y_cursor_ft - 3.6) * uor_per_ft,
            0.78 * uor_per_ft, "#94A3B8", dgn_model, dgn_file,
        )
        y_cursor_ft -= 7.2

        placed = 0
        failed = []

        for cat_name, items in cat_groups:
            # Category Header Banner
            _add_rect(
                -1.0 * uor_per_ft, (y_cursor_ft - header_h_ft) * uor_per_ft,
                (max_row_w_ft + 1.0) * uor_per_ft, y_cursor_ft * uor_per_ft,
                "#1E293B", "#475569", dgn_model, dgn_file, is3d,
            )
            _add_text(
                f"{cat_name.upper()}   ({len(items)} SIGNS)",
                (max_row_w_ft * 0.5) * uor_per_ft,
                (y_cursor_ft - header_h_ft * 0.5) * uor_per_ft,
                1.05 * uor_per_ft, "#F8FAFC", dgn_model, dgn_file,
            )
            y_cursor_ft -= (header_h_ft + 1.8)

            # Pack signs into non-overlapping rows
            rows = []
            cur_row = []
            cur_w = 0.0
            for s in items:
                sw_ft = max(float(s.width_in) / 12.0, min_slot_w_ft)
                need_w = sw_ft if not cur_row else (cur_w + gap_x_ft + sw_ft)
                if cur_row and (need_w > max_row_w_ft or len(cur_row) >= max_per_row):
                    rows.append(cur_row)
                    cur_row = [s]
                    cur_w = sw_ft
                else:
                    cur_row.append(s)
                    cur_w = need_w
            if cur_row:
                rows.append(cur_row)

            for row in rows:
                max_h_ft = max(float(s.height_in) / 12.0 for s in row)
                row_bottom_y_ft = y_cursor_ft - max_h_ft
                x_ft = 0.0
                for s in row:
                    sw_actual_ft = float(s.width_in) / 12.0
                    sh_actual_ft = float(s.height_in) / 12.0
                    slot_w_ft = max(sw_actual_ft, min_slot_w_ft)
                    cx_ft = x_ft + slot_w_ft * 0.5
                    # Bottom-align signs along row_bottom_y_ft so labels line up cleanly
                    cy_ft = row_bottom_y_ft + sh_actual_ft * 0.5

                    origin = DPoint3d(cx_ft * uor_per_ft, cy_ft * uor_per_ft, 0.0)
                    eeh = sl.build_sign_cell(
                        sign=s,
                        origin=origin,
                        scale_factor=1.0,
                        rotation_deg=0.0,
                        custom_legend="",
                        unit_mode="feet",
                        dgn_model_ref=model_ref,
                        use_clearview=False,
                    )
                    if eeh is not None and eeh.AddToModel() in (BentleyStatus.eSUCCESS, 0):
                        placed += 1
                    else:
                        failed.append(s.code)

                    # Code & dimension labels underneath the sign
                    _add_text(
                        s.code,
                        cx_ft * uor_per_ft,
                        (row_bottom_y_ft - 0.55) * uor_per_ft,
                        label_h1_ft * uor_per_ft, "#E2E8F0", dgn_model, dgn_file,
                    )
                    w_str = f"{int(s.width_in)}" if float(s.width_in).is_integer() else f"{s.width_in:g}"
                    h_str = f"{int(s.height_in)}" if float(s.height_in).is_integer() else f"{s.height_in:g}"
                    _add_text(
                        f'{w_str}"x{h_str}"',
                        cx_ft * uor_per_ft,
                        (row_bottom_y_ft - 1.15) * uor_per_ft,
                        label_h2_ft * uor_per_ft, "#94A3B8", dgn_model, dgn_file,
                    )
                    x_ft += slot_w_ft + gap_x_ft

                y_cursor_ft = row_bottom_y_ft - label_band_ft - row_gap_ft

            y_cursor_ft -= section_gap_ft

        with open(STATUS_FILE, "w", encoding="utf-8") as f:
            json.dump({
                "status": "ok",
                "total": len(catalog),
                "placed": placed,
                "failed": failed,
                "categories": len(cat_groups),
                "sheet_height_ft": round(abs(y_cursor_ft), 1),
                "sheet_width_ft": max_row_w_ft,
            }, f, indent=2)

    build_contact_sheet()

except Exception as exc:
    with open(STATUS_FILE, "w", encoding="utf-8") as f:
        json.dump({
            "status": "error",
            "error": str(exc),
            "traceback": traceback.format_exc(),
        }, f, indent=2)
