# -*- coding: utf-8 -*-
r"""
Vdot_MUTCD_sign_library.py (All-in-One Single-File Edition)
Modern MUTCD (11th Edition / Rev. 1 / 2024 SHS) & VDOT VWAPM (Version 11.0, Jan 2026)
Traffic Sign Library for Bentley MicroStation 2026 Python.

Created by Robert Ratliff
Build Date: 2026-12-14

Features:
  - 329 standard signs: 229 MUTCD (including 59 new 11th Edition / 2024 SHS signs & plaques)
    + 100 VDOT VWAPM (2026) signs with official dimensions and section references
  - Modern dark/light PyQt5 UI with Standard switcher (All / MUTCD / MUTCD 11th Ed. New / VDOT VWAPM),
    live search, category pills, favorites, and Properties/Manifest inspector
  - Interactive MicroStation DgnPrimitiveTool placement with live cursor dynamics,
    true-color vector cells, rotation/scale, and ItemType metadata (SignLibrary/TrafficSign)
  - Built-in zoomable MUTCD Sign Chart (Left & Right) reference viewer (optional assets/ folder)
  - Active DGN model Sign Manifest scanner, interactive DGN Schedule table placement, and CSV export

Usage inside MicroStation 2026:
  Open Utilities -> Python Manager -> Add/Run this single file:
  C:\Users\Robert.Ratliff\Desktop\SignLibrary\sign_library.py
"""

import base64
import csv
import glob
import json
import math
import os
import sys
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Set, Tuple, cast

APP_AUTHOR = "Robert Ratliff"
APP_BUILD_DATE = "2026-12-14"
APP_CREDIT = f"Created by {APP_AUTHOR}  |  Build Date: {APP_BUILD_DATE}"

# Embedded VDOT logo (base64 PNG) so the script stays 100% self-contained in one file.
VDOT_LOGO_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAAJoAAAAqCAYAAABLNUJiAAAACXBIWXMAAAsTAAALEwEAmpwYAAAAAXNSR0IArs4c6QAAAARn"
    "QU1BAACxjwv8YQUAAA3oSURBVHgB7VwJmBTFFX5VPccue6KiUcgXMF+iAcHIaTziBVGMEsTdFT9YAUUiGPgUWGDxWDfIERBE"
    "o4gccsunKyuayHrLR8SDQ9AvGiNiIKIYjj0HZna6u15ez+zMTl+7PceC8M0Pu91d9erVq6rXVa/eq14GDnGgtO+ZWUE5W7v3"
    "eHlw2wc5h6/ZvFmBNNJwANYaQXVJz5tcLtefGGA/hpALSGUYC1LWPhXVp30ZsLxj+c7jkEYaLcBW0XBO/zxfTd1ixthQaAEC"
    "cVvALw8/+8ndeyCNNGxgqWj+yX27yBK+yxnrDE6AWKcElf75j+/aAWmkYQGTovmm9zsHhbqZAb8Q4sO+A6Kux4Vz/91glfmT"
    "US92OHos+JKK0CGaGFqGARmqpepLI16BJNFu6Przgqr6ugBwh7hroBZ6ANcHXiyeQfm9G1V1LYvkWQGhRYOCeCsk9lEEPMwR"
    "PuFC2Zrrr99dXTWhHpyi8EWPxIPXCQHD6akzVZfPATikCCrAMUT8zs346zk+XFddNTwkm1S07kZKn8/D7UhdhZZg4ELxfOCl"
    "4hnak8uYTYIsTkDJNHTuyLKfo2uhVeYPK4oOu4vWbBPAJhuHmSFbCLc88yG8PPYQJIGAqo6jDuweTQjXowbUxtXajQAlUwV2"
    "gS7fqFTG51ia6H2YsWBQICQX1GSfUcML1iz3CvaEv3L4AWgFHIPPkJKNwvCLRn0e4mWuNyJPK8pvkjNUjvWSEQfVZIl7ofDp"
    "S6HiXp8KwkMZF4omWgEJAluRK5ROjeMsOqnolJpmswGUPxgSBGf85pppPa+1y5excTZjuC8kXORHk4vxzsCyx0ESyPv9ovYC"
    "cIIukWmDisugcvR+y0LxDp49WXvtBfJz/JoXrH4QBq/It6N1Fa66gpTqToSwkkXlQDDPs1aDaT8XW9JQ33aTIPdRE1+nsKqP"
    "Ga52+TGaHFU0LCvjDHEc8T1Gj4fpxw9xgnTYKwGfZEtQMbrahbwcLARjErs/c8jSTpAgGtrlllKv5ujZ4ndCsGgnK/E6Y/QD"
    "bKUK+hTGaFLjM8DlWgHFq7PACgh/sC7b9KNNby0peEvp2CSnQREEsv7aVUIWthrslLUlpWqJzoHyR5fOukOVeTzf+xjn0j2+"
    "oN/Xzp2RQQL2Ik28j6O4gTrR0XtAy+6NNSU9R7af98lKq3y5YthKqWhNsYrsWoOsuY3gmUK3EyBOeG5bfZEsqJxBQsbFDKwY"
    "0byUMQlDr5lhOSSFXIcMtoZpWEy3RV5J6gUmgKvMRfl5ZF50I6JujPGuZGC6mhoeUzEbDAG2hO6GmYRlrh7RkWERcjhCKQ9F"
    "HvT1RuSge5WuUpOFRYZY+F5rA7KQ3NoLi6IIgV8T20a6PQ/6P5unQsM2EFljQWLNvCJlI/Joz+Equ9MSNdYkv8D1RLhFs3dC"
    "5TR63nRtbn/o2cvZ5zLommoPHD/Q68s+Mp24TieJXeAI+K1f1HfrYLMxcBWuGaAgeyNm8WiSj5oRlHvBxlG7IQ7wgrXLteWo"
    "ufqQ8hzGwPHO8Pc/Rn18roI1VyqMOslYXuA4saH4GYgHhQsyJbXDAJXDDBK8hxWJJGCkumH4Kn25tR/Q799E5AwpB8B+rBje"
    "GVKBgtWPU4vui+1ZGnZ/u+Py+cc2jfrBOZ81V1O73tOlhWfMMbBh+FKIE61uPNhfqxpzZm8vIwNybNPy4QDspxmQM9EuV6ko"
    "fosqXmZMp1WDM5drNsRhRbiGrrlMMHaHvnpqmMJKYpVMX5Hhmsj2q2KiX60sfpWshT5cxSUm3gTBYRYMfNKrrxt5lC66xDGH"
    "/eoQJpsOOWa44rHMWuCb2BbCcRfnztm2jGSucEpPnVdSPb1fD7tsIUszSO6DxnQyI25wDVl5JTgBap4RmEM3zTOtNpshfqyK"
    "7ErbckYjPOHtF6GiKCiEMpVm0K+MtpW2ZHly2t8EJxQGpU1GvVKo/nG9y/szfHdR3d85oSWTLsutikdsCV65/Vta5ldYZSnc"
    "9RQMWp4DrcB72/PX0W5Pr5RMM3phIrw6uAGcIDQQSc4oG0fVcuCzo4obAd0rQgwC23rbAAkY6rZIoYxxKdpF5V/4UECZU3pS"
    "toG1Uy65zi6fvDqPkZm2w2Jb351neIdBKwiiKDMWlRDfUDYUfwBOEWKgJN2lqgpbaAWUjT43mqF/C1eXuSzrjQqfzJTaClKl"
    "LEnObnFbJ4HMdi/Q5VOH5Bmcu2ci2jT3+WE1nCsPm9K1vaHAB6Fw2Rl2jKWCVQOJ7RWxaVRJQELV3r0Sw1/fcRIkjSz1f7SS"
    "V8cKE66K5UJ+52wTfYwfMaWwc/yeZMStaGeXb/aRZfRnp/RUQb/6qb3vtctXXxhRRX3zji4xNAisI6BntGUh2vEJJj1uTKYF"
    "cElww8jPwQ4h9wboBzlVg33+XvI7soCpSmCZWcLrNdFbe+VSgCY3Q4S/cTk/SUgo3EW70Erahf7NKT0F58u+vPMCW5uLYmLT"
    "qD9qTbtBxv+SMWTZz0wFsEMhkVwQ7cywO0MWwj8PWkNbdXr5I2hTh70qt5WdFuGdypcpSR4Jx1VRsEnUoY3mDPNIkq121nln"
    "5T1kx0vecMcOFGKxqWOIlcw9euUpfDaP/G0PR+kiTk+EBVB5d6txRp0NlUoUVmRQp2QbncH0v/GYLPyWcvxIljXHSELehBUt"
    "b97He2iqMjs5bQIInMP4o1P7dAM7eKW5pCx6d4cW+GW80F24sm+UD2ZPIrvn51Ga8MD+VwSDM8EpDG6IpHedBK/acK4WNdBH"
    "CEIzbTX491j789pyRksVYpf4JORN6qRIXVCZST7c1meRMDI8ALNb2hgwIRYZk7U2KkJaqh2tOevOjTnkehyjIyBuLiYWwqt3"
    "OXNnNJXRVZCCXafiyrwarE7DqPg+bC63jrK2yYzGMKV8U7RpSUrROs7feYTioXOd0tNkd33t5F9fZZcvpIzZHNB0eJJcBN1B"
    "8Q+srm8YT4p6TnNGqA++VBpqF4EToMosXCmQ9K6TXgJViBKrLAonbjLXFysTpBjoKClRVoki6bNvueheSb23rUWiqMDMI7nd"
    "y98rs4mZVhSpQmVm94QWvpWkJ8g5WxLbeG2VlkDcA1UTGsEJtF1nqm0jshnJDKsivqYzfFTV9+p/um6wLBdZvlMtj8ksgMRn"
    "JNPMnziSVjQ2d2uDAuyBloliK2Tn923sM8aWtnL4FiJ/LXQfYx/Qpl3bfebrBkbgO0rXvf+AuIXWP5LPLv5u1Hx8RatGALTb"
    "TAybT6LEvggAi2Bnb1lXzsJzj4CpU7WIafIj22g4PI3RMvLnfPR2/dS+GzlzdmiSunUmjjl3JVty0NJI9gDeF2TsMuqr9roM"
    "Q4ySHKSlUF6enFsdNRsPurhvXd0vdABc+yU364bb7aYVV3C/xNsJWfklTaM96W25GBF/QfXnR3gYDylSvHW3qMeFxuoY44Go"
    "ERUtx9zuW5/rZzUcWooSvXfH5MhgMvwaBcqMhU0L/cukHJcanc36dkjSTkuJooXApVJE9Uam6UlrYCzfl9/pCcSDY5jZaoLG"
    "iuKvoWDtYrotNU3fzQO5HiuLt0Mi0J2c0GKrfAptB6aERo6poS1yBH6KLYXotStnzeWter5J2bQDlygCN8Obdx8zknBke1WG"
    "V+lDVayTzDwfWcknxyixrMkWpeFmETLsFihWQ0ZOHSQDqyU5DqTs+4Tc2R9+SW95mS2BQZ0Yh+K6qZf0siPPz86ayzjbqy8U"
    "uTBfBgamQLzQNgMxfIx8rYLilulW+dFbsdMrGi+39+nhW6byYCEPWshmpLEqZ+UnRNyl2b+QEiSmMin9EIZxZTkp217rTFOC"
    "18VdZXbujtqVt9SikGfqogWRKICKi/xOnLOtIcYGjD5b0YTEtcjTz7b7uaI+gCz4u4DdNwoEVcnUFO2baHlmkMNYn52MdleD"
    "bHRpQFV9FJLFyYoMWCFn9q7DZFc/FUeRAXWlvQpscytGrKSownZoPq9Png522KtK8dShB0Kznynsp8Xov8iw2j2jwW4XeIii"
    "AVVciImgir7i5RGztO8iWqx/45CjoAYLic+bGocmfhgjmb4+K5laumJ4e9HUvAMolNGwcWTLXgE7iCZe4e8YmtqemEmcpJ6a"
    "geP75TZkiU20u7zcEb0Qe49kHrmoS/m+gFV+5pC1ncgQb44EyPwgbBz6FSSC25eeA0pWIp8SQkaQPC8Sk2VJDoCER6HOd8ix"
    "W8UOw9bmQoB3zpRFjt/LU2Ivu9QgbdCFT5bEvlaVviVoX3K5vReb0o/XfgavjauBOJFyRdNQXdL7co/E33dKT87O+/Pm7lgI"
    "aZy2aJOPlc+Yt2OrCrjOKb3E+GO1k/sUQRqnLdrsq3hF5rNoUT/oiJiB5JLYgqNTel4KaZyWaDNFO3P+x1+Q22e+4wIMOnq4"
    "623ftD6TMPYbwTROC7TpgGLZZWf7AspH5JTtElc5hH8hiC0gSXtARQpQyp7cjEGzWLJRgDROGtp85qgv6TWaS1LcH5zGQhXy"
    "jLy5ux6GNE5ZtO1fLiLkztu5TEWsggRBs9s3uZk1syCNUxptrmgaKGhdBolBobVyArPxsaVx6uCEKFrWnO3bSWGmkZEfz+EV"
    "VRVKSe6cbZsgjVMeJ0TRNORUqws41z4qYa3PTqSQAtUpeXM/WWh1uiONUw8n3I1QXdr3Shfy6RzV641/CosejlGs9F0K8UzP"
    "mbXjn5DGaYOT5q86Wtqvq4fDr2i+cmt/TUegUi8z+bMzH/30+/QslkYaaSSE/wONGJcIYchYxgAAAABJRU5ErkJggg=="
)

# Prefer MicroStation's built-in PyQt5, falling back to the installer's bundled lib/ folder
_SCRIPT_DIR_BOOT = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() and __file__ else os.getcwd()
_BUNDLED_LIB_DIR = os.path.join(_SCRIPT_DIR_BOOT, "lib")
if os.path.isdir(_BUNDLED_LIB_DIR) and _BUNDLED_LIB_DIR not in sys.path:
    sys.path.append(_BUNDLED_LIB_DIR)

from PyQt5.QtCore import Qt, QTimer, QSize, QPointF, QRect, QRectF, QAbstractListModel, QModelIndex, pyqtSignal
from PyQt5.QtGui import (
    QFont, QFontDatabase, QFontMetrics, QFontMetricsF, QPixmap, QIcon, QColor, QPainter, QPen, QBrush,
    QPolygonF, QPainterPath
)
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QLabel, QLineEdit, QComboBox, QPushButton, QScrollArea, QFrame, QCheckBox,
    QDoubleSpinBox, QTabWidget, QTableWidget, QTableWidgetItem, QHeaderView,
    QFileDialog, QMessageBox, QDialog, QSplitter, QSizePolicy, QToolButton,
    QButtonGroup, QListView, QStyledItemDelegate, QStyle
)

def _resolve_script_dir() -> str:
    candidates = []
    if "__file__" in globals() and __file__:
        candidates.append(os.path.dirname(os.path.abspath(__file__)))
    if sys.argv and sys.argv[0]:
        p = os.path.abspath(sys.argv[0])
        candidates.append(p if os.path.isdir(p) else os.path.dirname(p))
    candidates.append(os.path.join(os.path.expanduser("~"), "Desktop", "SignLibrary"))
    candidates.append(os.getcwd())
    for c in candidates:
        if c and os.path.isdir(os.path.join(c, "assets")):
            return c
    for c in candidates:
        if c and os.path.isdir(c):
            return c
    return os.getcwd()


SCRIPT_DIR = _resolve_script_dir()


# ==============================================================================
# SECTION 1: SIGN CATALOG (MUTCD 11th Edition & VDOT VWAPM 2026)
# ==============================================================================

# Official MUTCD / VDOT RGB Color Constants
COL_WHITE = "#FFFFFF"
COL_BLACK = "#111111"
COL_RED = "#C8102E"
COL_YELLOW = "#FFCD00"
COL_ORANGE = "#FF6A13"       # Fluorescent Orange (TTC / VDOT Work Zones)
COL_FLUO_YG = "#C4D600"      # Fluorescent Yellow-Green (School / Ped / Bike)
COL_GREEN = "#006B54"        # Guide Signs
COL_BLUE = "#003DA5"         # Motorist Services / Evacuation
COL_BROWN = "#603913"        # Recreational & Cultural
COL_PINK = "#E066A6"         # Incident Management


# ==============================================================================
# MUTCD 11th EDITION FONT ENGINE (FHWA Standard Alphabets + Clearview IA-5)
# ==============================================================================
FHWA_SERIES_SPECS: Dict[str, Dict] = {
    "B": {
        "label": "FHWA Series B",
        "families": ["Highway B 2K", "Highway B Plus", "Roadgeek 2005 Series B", "Arial Narrow"],
        "width_ratio": 0.55,
        "loop_ratio": 0.75,
    },
    "C": {
        "label": "FHWA Series C",
        "families": ["Highway C 2K", "Highway C Plus", "Roadgeek 2005 Series C", "Arial Narrow"],
        "width_ratio": 0.66,
        "loop_ratio": 0.75,
    },
    "D": {
        "label": "FHWA Series D",
        "families": ["Highway D 2K", "Highway D Plus", "Roadgeek 2005 Series D", "Arial"],
        "width_ratio": 0.78,
        "loop_ratio": 0.75,
    },
    "E": {
        "label": "FHWA Series E",
        "families": ["Highway E 2K", "Highway E Plus", "Roadgeek 2005 Series E", "Arial"],
        "width_ratio": 0.88,
        "loop_ratio": 0.75,
    },
    "E(M)": {
        "label": "FHWA Series E(M)",
        "families": ["Highway E Mod 2K", "Highway E Mod Plus", "Roadgeek 2005 Series EM", "Arial"],
        "width_ratio": 0.92,
        "loop_ratio": 0.75,
    },
    "F": {
        "label": "FHWA Series F",
        "families": ["Highway F 2K", "Highway F Plus", "Roadgeek 2005 Series F", "Arial"],
        "width_ratio": 1.00,
        "loop_ratio": 0.75,
    },
    "Clearview 5-W": {
        "label": "ClearviewHwy 5-W (IA-5)",
        "families": ["ClearviewHwy 5-W", "ClearviewHwy 5-W-R", "ClearviewHwy-Five-W", "Highway E Mod 2K", "Arial"],
        "width_ratio": 0.84,
        "loop_ratio": 0.84,
    },
}

_LOADED_BENTLEY_FONTS: Set[str] = set()
_FONTS_INITIALIZED: bool = False
_UPPER_PRESERVE_TOKENS: Set[str] = {
    "EV", "US", "VA", "I", "N", "S", "E", "W", "NE", "NW", "SE", "SW",
    "MPH", "FT", "MI", "KM", "RXR", "RR", "DOT", "VDOT", "HOV", "HOT",
    "EZ", "E-ZPASS", "EZPASS", "ADA", "AM", "PM", "NO", "ST", "RD", "AVE", "BLVD", "PKWY",
}


def load_bentley_highway_fonts() -> Set[str]:
    """
    Discover and load Bentley-bundled FHWA Highway 2K / SignCAD / Clearview TrueType
    fonts into both Qt (QFontDatabase) and the Windows process (GDI FR_PRIVATE).
    """
    global _FONTS_INITIALIZED
    if _FONTS_INITIALIZED:
        return _LOADED_BENTLEY_FONTS
    _FONTS_INITIALIZED = True

    search_dirs: List[str] = []
    ms_fontpath = os.environ.get("MS_FONTPATH", "")
    for p in ms_fontpath.split(";"):
        p = p.strip()
        if p and os.path.isdir(p):
            search_dirs.append(p)

    # Search Bentley ProgramData installations (OpenRoads Designer, SignCAD, MicroStation, etc.)
    bentley_root = r"C:\ProgramData\Bentley"
    if os.path.isdir(bentley_root):
        for pat in (
            os.path.join(bentley_root, "*", "Configuration", "Organization-Civil", "*", "Fonts"),
            os.path.join(bentley_root, "*", "Configuration", "Organization", "Fonts"),
            os.path.join(bentley_root, "*", "Fonts"),
        ):
            for d in glob.glob(pat):
                if os.path.isdir(d) and d not in search_dirs:
                    search_dirs.append(d)

    local_fonts = os.path.join(SCRIPT_DIR, "fonts")
    if os.path.isdir(local_fonts):
        search_dirs.insert(0, local_fonts)

    patterns = ("Highway*2K.ttf", "Highway*Plus.ttf", "Clearview*.ttf", "Roadgeek*.ttf")
    gdi32 = None
    if os.name == "nt":
        try:
            import ctypes
            gdi32 = ctypes.windll.gdi32
        except Exception:
            gdi32 = None

    for fdir in search_dirs:
        for pat in patterns:
            for ttf in glob.glob(os.path.join(fdir, pat)):
                try:
                    fid = QFontDatabase.addApplicationFont(ttf)
                    if fid >= 0:
                        for fam in QFontDatabase.applicationFontFamilies(fid):
                            _LOADED_BENTLEY_FONTS.add(fam)
                except Exception:
                    pass
                if gdi32 is not None:
                    try:
                        gdi32.AddFontResourceExW(ttf, 0x10, 0)  # FR_PRIVATE
                    except Exception:
                        pass

    return _LOADED_BENTLEY_FONTS


def is_clearview_eligible(sign: "SignDefinition") -> bool:
    """
    MUTCD 11th Edition Interim Approval IA-5:
    Clearview is permitted ONLY on positive-contrast Guide signs (white legend on
    green, blue, or brown background) and is strictly prohibited on negative-contrast
    signs (Regulatory, Warning, School, Work Zone) and Route Shield numerals.
    """
    if sign.shape == "shield":
        return False
    if sign.bg_color not in (COL_GREEN, COL_BLUE, COL_BROWN):
        return False
    if sign.fg_color != COL_WHITE:
        return False
    return True


def get_sign_font_spec(sign: "SignDefinition", use_clearview: bool = False) -> Tuple[str, Dict, bool, str]:
    """
    Return (series_key, spec_dict, use_mixed_case, compliance_note) for a sign
    according to MUTCD 11th Edition / FHWA Standard Alphabets & IA-5 rules.
    """
    code = (sign.code or "").upper()
    legend = (sign.legend or "").strip()
    max_line_len = max((len(ln.strip()) for ln in legend.split("\n") if ln.strip()), default=0)

    # Positive-contrast Guide & Service signs (Green / Blue / Brown with White legend)
    if is_clearview_eligible(sign):
        is_street_or_bike = code.startswith("D3-") or code.startswith("D11-")
        if use_clearview:
            return ("Clearview 5-W", FHWA_SERIES_SPECS["Clearview 5-W"], True, "IA-5 positive-contrast, 84% loop")
        if is_street_or_bike:
            return ("C", FHWA_SERIES_SPECS["C"], True, "Mixed-case, 75% loop")
        return ("E(M)", FHWA_SERIES_SPECS["E(M)"], True, "Mixed-case, 75% loop")

    # Route Shields MUST ALWAYS use FHWA Series C or D (never Clearview)
    if sign.shape == "shield":
        series = "C" if max_line_len >= 3 else "D"
        note = "Route shields require FHWA (Clearview prohibited)" if use_clearview else "All caps / numerals"
        return (series, FHWA_SERIES_SPECS[series], False, note)

    # Series F: Extra-wide maximum-stroke Regulatory signs (STOP, YIELD)
    if code in ("R1-1", "R1-2"):
        note = "All caps (Clearview prohibited)" if use_clearview else "All caps, extra-wide stroke"
        return ("F", FHWA_SERIES_SPECS["F"], False, note)

    # Series E: Speed Limit & high-speed advisory speed numerals
    if code.startswith("R2-1") or code.startswith("R2-V1") or code.startswith("W13-"):
        note = "All caps (Clearview prohibited)" if use_clearview else "All caps, wide numerals"
        return ("E", FHWA_SERIES_SPECS["E"], False, note)

    # Series B: Parking signs (R7 / R8 including EV parking) & narrow long plaques
    if code.startswith("R7-") or code.startswith("R8-") or (code.endswith("P") and max_line_len >= 12):
        note = "All caps (Clearview prohibited)" if use_clearview else "All caps, narrow series"
        return ("B", FHWA_SERIES_SPECS["B"], False, note)

    # Series C: Long-legend Regulatory / Warning / Work Zone signs on compact panels
    if max_line_len >= 14 or (sign.shape == "diamond" and max_line_len >= 11):
        note = "All caps (Clearview prohibited)" if use_clearview else "All caps, narrow-medium"
        return ("C", FHWA_SERIES_SPECS["C"], False, note)

    # Series D: Standard general-purpose Regulatory, Warning, School, TTC
    note = "All caps (Clearview prohibited)" if use_clearview else "All caps, standard series"
    return ("D", FHWA_SERIES_SPECS["D"], False, note)


def format_sign_legend_case(text: str, use_mixed_case: bool) -> str:
    """Apply MUTCD case rule: ALL UPPERCASE for Reg/Warn/TTC, Mixed-Case for Guide/Street Name."""
    if not text:
        return text
    if not use_mixed_case:
        return text.upper()
    out_lines: List[str] = []
    for line in text.split("\n"):
        words = line.split(" ")
        fmt_words: List[str] = []
        for w in words:
            up = w.upper()
            if not w:
                fmt_words.append(w)
            elif up in _UPPER_PRESERVE_TOKENS or (up.startswith("I-") and len(up) > 2):
                fmt_words.append(up)
            elif any(ch.isdigit() for ch in w):
                fmt_words.append(up)
            else:
                fmt_words.append(w[0].upper() + w[1:].lower())
        out_lines.append(" ".join(fmt_words))
    return "\n".join(out_lines)


def resolve_qt_font_family(spec: Dict) -> str:
    """Pick the highest-priority installed Qt font family for an FHWA/Clearview series."""
    load_bentley_highway_fonts()
    available = set(QFontDatabase().families()) | _LOADED_BENTLEY_FONTS
    for fam in spec["families"]:
        if fam in available:
            return fam
    return "Arial Narrow" if spec["width_ratio"] <= 0.68 else "Arial"


@dataclass
class SignDefinition:
    code: str
    name: str
    standard: str
    category: str
    shape: str
    bg_color: str
    fg_color: str
    border_color: str
    legend: str
    width_in: float = 36.0
    height_in: float = 36.0
    symbol: str = ""
    freeway_size: str = ""
    min_size: str = ""
    section: str = ""
    keywords: str = ""
    accent_color: str = ""  # Optional secondary color (e.g., red header bar or red slash)
    edition: str = ""       # Optional edition tag (e.g., "11th Ed. New")
    size_class: str = "Conventional Road"

    @property
    def size_label(self) -> str:
        return f'{int(round(self.width_in))}" x {int(round(self.height_in))}"'

    def matches(self, query: str) -> bool:
        if not query:
            return True
        q = query.strip().lower()
        haystack = " ".join([
            self.code,
            self.name,
            self.standard,
            self.category,
            self.legend.replace("\n", " "),
            self.section,
            self.keywords,
            self.edition,
        ]).lower()
        return all(tok in haystack for tok in q.split())


# =============================================================================
# MUTCD 11th Edition Sign Size Reference (Conventional Road / Minimum / Oversized)
# References: MUTCD Tables 2B-1, 2C-1, 2D-1, 2I-1, 2M-1, 2N-1, 6G-1, 7B-1, 8B-1
# Format: code -> ((min_w, min_h), (oversized_w, oversized_h), mutcd_table_ref)
# =============================================================================
MUTCD_SIZE_CLASS_CONV = "Conventional Road"
MUTCD_SIZE_CLASS_MIN  = "Minimum"
MUTCD_SIZE_CLASS_OVER = "Oversized"

MUTCD_SIGN_SIZES: Dict[str, Tuple[Tuple[float, float], Tuple[float, float], str]] = {
    # --- Table 2B-1: Regulatory Signs and Plaques ---
    "R1-1":      ((30, 30), (48, 48), "Table 2B-1"),
    "R1-2":      ((30, 30), (60, 60), "Table 2B-1"),
    "R1-3P":     ((18, 6), (30, 12), "SHS Page 1-5"),
    "R1-7":      ((24, 30), (36, 48), "Table 6G-1"),
    "R1-8":      ((24, 30), (36, 48), "Table 6G-1"),
    "R2-1 (25)": ((18, 24), (48, 60), "Table 2B-1"),
    "R2-1 (35)": ((18, 24), (48, 60), "Table 2B-1"),
    "R2-1 (45)": ((24, 30), (48, 60), "Table 2B-1"),
    "R2-1 (55)": ((24, 30), (48, 60), "Table 2B-1"),
    "R2-1 (65)": ((36, 48), (48, 60), "Table 2B-1"),
    "R2-6P":     ((24, 18), (48, 36), "SHS 2012 Sup"),
    "R2-6aP":    ((24, 18), (48, 36), "SHS 2012 Sup"),
    "R2-10":     ((24, 30), (48, 60), "SHS 2012 Sup"),
    "R2-11":     ((24, 30), (48, 60), "SHS 2012 Sup"),
    "R2-12":     ((24, 36), (36, 54), "SHS 2012 Sup"),
    "R3-1":      ((24, 24), (48, 48), "Table 2B-1"),
    "R3-2":      ((24, 24), (48, 48), "Table 2B-1"),
    "R3-4":      ((24, 24), (48, 48), "Table 2B-1"),
    "R3-5L":     ((30, 36), (36, 48), "Table 2B-1"),
    "R3-5R":     ((30, 36), (36, 48), "Table 2B-1"),
    "R3-7L":     ((30, 30), (36, 36), "Table 2B-1"),
    "R3-7R":     ((30, 30), (36, 36), "Table 2B-1"),
    "R3-7bP":    ((18, 9),  (30, 15), "Table 2B-1"),
    "R3-8xa":    ((30, 24), (48, 36), "Table 2B-1"),
    "R3-33a":    ((36, 30), (60, 48), "Table 2B-1"),
    "R3-44b":    ((78, 48), (120, 72), "Table 2B-1"),
    "R3-51":     ((36, 48), (60, 72), "Table 2B-1"),
    "R3-51aP":   ((36, 12), (60, 18), "Table 2B-1"),
    "R3-51bP":   ((36, 18), (60, 24), "Table 2B-1"),
    "R3-51cP":   ((36, 18), (60, 24), "Table 2B-1"),
    "R3-51d":    ((36, 48), (60, 72), "Table 2B-1"),
    "R3-51e":    ((36, 48), (60, 72), "Table 2B-1"),
    "R3-52":     ((36, 36), (60, 60), "Table 2B-1"),
    "R3-52a":    ((48, 36), (72, 60), "Table 2B-1"),
    "R4-1":      ((24, 30), (48, 60), "Table 2B-1"),
    "R4-2":      ((24, 30), (48, 60), "Table 2B-1"),
    "R4-7":      ((24, 30), (48, 60), "Table 2B-1"),
    "R4-9":      ((24, 30), (48, 60), "Table 2B-1"),
    "R4-19":     ((24, 30), (36, 48), "Table 2B-1"),
    "R4-20":     ((18, 24), (36, 48), "Table 2B-1"),
    "R4-21":     ((18, 24), (36, 48), "Table 2B-1"),
    "R5-1":      ((30, 30), (48, 48), "Table 2B-1"),
    "R5-1a":     ((30, 18), (42, 30), "Table 2B-1"),
    "R5-2":      ((24, 24), (48, 48), "Table 2B-1"),
    "R5-2b":     ((24, 30), (36, 48), "Table 2B-1"),
    "R5-12":     ((24, 30), (36, 48), "Table 2B-1"),
    "R6-1L":     ((36, 12), (54, 18), "Table 2B-1"),
    "R6-1R":     ((36, 12), (54, 18), "Table 2B-1"),
    "R6-2":      ((24, 30), (48, 60), "Table 2B-1"),
    "R7-1":      ((12, 18), (18, 24), "Table 2B-1"),
    "R7-111":    ((12, 18), (18, 24), "Table 2B-1"),
    "R7-111a":   ((12, 18), (18, 24), "Table 2B-1"),
    "R7-111b":   ((12, 18), (18, 24), "Table 2B-1"),
    "R7-112P":   ((12, 9),  (18, 12), "Table 2B-1"),
    "R8-3":      ((18, 24), (48, 48), "Table 2B-1"),
    "R8-4":      ((30, 24), (48, 36), "Table 2B-1"),
    "R8-5":      ((18, 24), (48, 60), "Table 2B-1"),
    "R8-6":      ((18, 24), (48, 60), "Table 2B-1"),
    "R8-7":      ((30, 24), (48, 36), "Table 2B-1"),
    "R8-8":      ((24, 30), (48, 60), "Table 8B-1"),
    "R8-9":      ((18, 18), (48, 48), "Table 8B-1"),
    "R9-8":      ((36, 18), (36, 18), "Table 6G-1"),
    "R9-9":      ((24, 12), (30, 18), "Table 6G-1"),
    "R9-10":     ((24, 12), (48, 24), "Table 6G-1"),
    "R9-11":     ((24, 12), (48, 36), "Table 6G-1"),
    "R9-11a":    ((24, 12), (48, 24), "Table 6G-1"),
    "R9-12":     ((24, 12), (36, 18), "Table 6G-1"),
    "R9-20":     ((24, 24), (36, 36), "Table 9B-1"),
    "R9-21":     ((24, 30), (36, 48), "Table 9B-1"),
    "R10-6":     ((24, 30), (36, 48), "Table 2B-1"),
    "R10-7":     ((24, 30), (36, 48), "Table 2B-1"),
    "R10-10L":   ((24, 30), (36, 48), "Table 2B-1"),
    "R10-10R":   ((24, 30), (36, 48), "Table 2B-1"),
    "R10-11":    ((18, 24), (36, 48), "Table 2B-1"),
    "R10-11a":   ((24, 30), (36, 48), "Table 2B-1"),
    "R10-12":    ((24, 30), (36, 48), "Table 2B-1"),
    "R10-12b":   ((24, 30), (36, 48), "Table 2B-1"),
    "R10-13":    ((36, 24), (48, 36), "Table 2B-1"),
    "R10-14":    ((24, 36), (48, 60), "Table 2B-1"),
    "R10-14a":   ((24, 24), (48, 48), "Table 2B-1"),
    "R10-14b":   ((24, 36), (36, 48), "SHS 2012 Sup"),
    "R10-15L":   ((24, 30), (36, 42), "Table 2B-1"),
    "R10-15R":   ((24, 30), (36, 42), "Table 2B-1"),
    "R10-17a":   ((30, 36), (36, 48), "Table 2B-1"),
    "R10-18":    ((36, 24), (54, 36), "SHS 2012 Sup"),
    "R10-19P":   ((24, 12), (48, 24), "SHS 2012 Sup"),
    "R10-23a":   ((24, 30), (36, 48), "Table 2B-1"),
    "R11-2":     ((36, 24), (60, 36), "Table 2B-1"),
    "R11-3a":    ((48, 24), (72, 36), "Table 2B-1"),
    "R11-3b":    ((48, 24), (72, 36), "Table 2B-1"),
    "R11-4":     ((48, 24), (72, 36), "Table 2B-1"),
    "R12-1":     ((24, 30), (36, 48), "Table 2B-1"),
    "R12-2":     ((24, 30), (36, 48), "Table 2B-1"),
    "R12-3":     ((24, 36), (36, 48), "Table 2B-1"),
    "R12-4":     ((36, 24), (48, 36), "Table 2B-1"),
    "R12-5":     ((24, 36), (48, 60), "Table 2B-1"),
    "R13-1":     ((72, 54), (120, 90), "SHS 2012 Sup"),
    "R14-1":     ((24, 18), (36, 24), "Table 2B-1"),
    "R14-2":     ((24, 24), (42, 42), "Table 2B-1"),
    "R14-3":     ((24, 24), (42, 42), "Table 2B-1"),
    "R14-4":     ((24, 24), (42, 42), "Table 2B-1"),
    "R14-5":     ((24, 24), (42, 42), "Table 2B-1"),
    "R15-1":     ((48, 48), (48, 48), "Table 8B-1"),
    "R15-2":     ((27, 18), (27, 18), "Table 8B-1"),
    "R15-3P":    ((24, 12), (36, 18), "Table 8B-1"),
    "R15-4a":    ((24, 30), (36, 48), "Table 8B-1"),
    "R15-4b":    ((24, 30), (36, 48), "Table 8B-1"),
    "R15-4c":    ((24, 30), (36, 48), "Table 8B-1"),
    "R15-6a":    ((24, 30), (36, 48), "Table 8B-1"),
    "R15-8":     ((36, 18), (48, 24), "Table 8B-1"),
    "R16-4":     ((54, 24), (120, 54), "SHS 2012 Sup"),
    "R16-5":     ((24, 30), (36, 48), "Table 2B-1"),
    "R16-6":     ((24, 30), (36, 48), "Table 2B-1"),
    "R16-7":     ((60, 18), (132, 36), "SHS 2012 Sup"),
    "R16-8":     ((42, 18), (78, 36), "SHS 2012 Sup"),
    "R16-9":     ((42, 18), (78, 36), "SHS 2012 Sup"),
    "R16-10":    ((60, 18), (120, 36), "SHS 2012 Sup"),
    "R16-11":    ((60, 18), (120, 36), "SHS 2012 Sup"),
    "R16-15":    ((24, 30), (48, 60), "Table 2B-1"),
    "R16-15a":   ((24, 30), (48, 60), "Table 2B-1"),
    # --- Table 2C-1 / 6G-1 Rectangular Warning & TTC Signs / Plaques ---
    "W1-6":      ((36, 18), (60, 30), "Table 2C-1"),
    "W1-7":      ((36, 18), (60, 30), "Table 2C-1"),
    "W1-8":      ((12, 18), (36, 48), "Table 2C-1"),
    "W13-1P":    ((18, 18), (30, 30), "Table 2C-1"),
    "W13-20aP (MUTCD)": ((18, 18), (36, 36), "Table 2C-1"),
    "G20-1":     ((36, 18), (48, 24), "Table 6G-1"),
    "G20-4":     ((36, 18), (48, 24), "Table 6G-1"),
    "G20-5aP":   ((24, 18), (48, 36), "Table 6G-1"),
    "M4-8P":     ((24, 12), (30, 15), "Table 6G-1"),
    "M4-8a":     ((24, 18), (36, 24), "Table 6G-1"),
    "M4-9L":     ((30, 24), (48, 36), "Table 6G-1"),
    "M4-9R":     ((30, 24), (48, 36), "Table 6G-1"),
    "M4-10L":    ((36, 12), (60, 24), "Table 6G-1"),
    "M4-10R":    ((36, 12), (60, 24), "Table 6G-1"),
    # --- Table 7B-1: School Area Signs and Plaques ---
    "S1-1":      ((30, 30), (48, 48), "Table 7B-1"),
    "S3-1":      ((30, 30), (48, 48), "Table 7B-1"),
    "S4-3P":     ((24, 8),  (36, 12), "Table 7B-1"),
    "S4-5":      ((30, 30), (48, 48), "Table 7B-1"),
    "S5-1":      ((24, 48), (36, 72), "Table 7B-1"),
    "S5-2":      ((24, 30), (36, 48), "Table 7B-1"),
    "W16-7P":    ((24, 12), (36, 18), "Table 7B-1"),
    "W16-9P":    ((24, 12), (48, 36), "SHS 2012 Sup"),
    # --- Table 2D-1 / 2I-1: Guide & Motorist Services ---
    "D1-1":      ((48, 12), (96, 24), "Table 2D-1"),
    "D3-1":      ((24, 6),  (48, 12), "Table 2D-1"),
    "D4-1a":     ((24, 18), (36, 30), "Table 2D-1"),
    "D4-1b":     ((24, 18), (36, 30), "Table 2D-1"),
    "D5-1":      ((78, 36), (132, 60), "SHS 2012 Sup"),
    "D8-1":      ((60, 48), (96, 72), "Table 2D-1"),
    "D9-2":      ((24, 24), (30, 30), "Table 2I-1"),
    "D9-7":      ((24, 24), (30, 30), "Table 2I-1"),
    "D9-8":      ((24, 24), (30, 30), "Table 2I-1"),
    "D9-9":      ((24, 24), (30, 30), "Table 2I-1"),
    "D9-11b":    ((24, 24), (30, 30), "Table 2I-1"),
    "D9-11bP":   ((24, 18), (30, 24), "SHS 2012 Sup"),
    "D10-1":     ((10, 18), (12, 24), "Table 2H-1"),
    "D11-1c":    ((18, 12), (36, 24), "Table 9B-1"),
    "D11-1bP":   ((18, 6),  (36, 9),  "Table 9B-1"),
    "D11-10a":   ((24, 12), (48, 24), "Table 9B-1"),
    "D11-10b":   ((24, 18), (48, 30), "Table 9B-1"),
    "D11-10c":   ((24, 12), (48, 24), "Table 9B-1"),
    "D11-10d":   ((24, 18), (48, 30), "Table 9B-1"),
    "D11-10e":   ((24, 12), (48, 24), "Table 9B-1"),
    "D11-10f":   ((24, 18), (48, 30), "Table 9B-1"),
    "D11-20":    ((24, 18), (48, 30), "Table 9B-1"),
    "M1-1":      ((24, 24), (36, 36), "Table 2D-1"),
    "M1-4":      ((24, 24), (36, 36), "Table 2D-1"),
    "M1-5":      ((24, 24), (36, 36), "Table 2D-1"),
    "M2-1":      ((21, 15), (30, 21), "Table 2D-1"),
    "M3-1":      ((24, 12), (36, 18), "Table 2D-1"),
    "M3-2":      ((24, 12), (36, 18), "Table 2D-1"),
    "M3-3":      ((24, 12), (36, 18), "Table 2D-1"),
    "M3-4":      ((24, 12), (36, 18), "Table 2D-1"),
    "I-2":       ((24, 24), (30, 30), "Table 2I-1"),
    "I-5":       ((24, 24), (30, 30), "Table 2I-1"),
    "I-2 (Future)": ((36, 24), (72, 48), "Table 2D-1"),
    "I2-5":      ((48, 24), (96, 48), "Table 2H-1"),
    # --- Tables 2C-1 & 2N-1: Object Markers & Emergency Management ---
    "OM1-1":     ((18, 18), (24, 24), "Sec. 2C.63"),
    "OM1-2":     ((18, 18), (24, 24), "Sec. 2C.63"),
    "OM1-3":     ((18, 18), (24, 24), "Sec. 2C.63"),
    "OM2-1V":    ((6, 12),  (9, 18),  "Sec. 2C.63"),
    "OM2-2V":    ((6, 12),  (9, 18),  "Sec. 2C.63"),
    "OM3-L":     ((12, 36), (18, 48), "Sec. 2C.63"),
    "OM3-C":     ((12, 36), (18, 48), "Sec. 2C.63"),
    "OM3-R":     ((12, 36), (18, 48), "Sec. 2C.63"),
    "OM4-1":     ((18, 18), (24, 24), "Sec. 2C.66"),
    "OM4-2":     ((18, 18), (24, 24), "Sec. 2C.66"),
    "OM4-3":     ((18, 18), (24, 24), "Sec. 2C.66"),
    "EM-1":      ((18, 18), (36, 36), "Table 2N-1"),
    "EM-1a":     ((18, 18), (36, 36), "Table 2N-1"),
    "EM-2":      ((24, 18), (36, 30), "Table 2N-1"),
    "EM-3":      ((24, 18), (36, 30), "Table 2N-1"),
    "EM-4":      ((18, 24), (30, 36), "Table 2N-1"),
    "EM-5":      ((18, 24), (30, 36), "Table 2N-1"),
    "EM-6a":     ((24, 18), (36, 30), "Table 2N-1"),
    "EM-6b":     ((24, 18), (36, 30), "Table 2N-1"),
    "EM-6c":     ((24, 18), (36, 30), "Table 2N-1"),
    "EM-6d":     ((24, 18), (36, 30), "Table 2N-1"),
    "EM-7a":     ((24, 18), (36, 30), "Table 2N-1"),
    "EM-7b":     ((24, 18), (36, 30), "Table 2N-1"),
    "EM-7c":     ((24, 18), (36, 30), "Table 2N-1"),
    "EM-7d":     ((24, 18), (36, 30), "Table 2N-1"),
    "W8-4": ((24, 24), (48, 48), "SHS 2012 Sup"),
    "W8-12": ((30, 30), (48, 48), "SHS 2012 Sup"),
    "W8-15": ((24, 24), (48, 48), "SHS 2012 Sup"),
    "W8-17": ((24, 24), (48, 48), "SHS 2012 Sup"),
    "W8-24": ((30, 30), (48, 48), "SHS 2012 Sup"),
    "W20-2": ((30, 30), (48, 48), "SHS 2012 Sup"),
    "W20-3": ((30, 30), (48, 48), "SHS 2012 Sup"),
    "W20-4": ((30, 30), (48, 48), "SHS 2012 Sup"),
    "W20-5a": ((30, 30), (48, 48), "SHS 2012 Sup"),
    "W20-5L": ((30, 30), (48, 48), "SHS 2012 Sup"),
    "W20-5R": ((30, 30), (48, 48), "SHS 2012 Sup"),
    "W20-7": ((30, 30), (48, 48), "SHS 2012 Sup"),
    "W22-1": ((30, 30), (48, 48), "SHS 2012 Sup"),
    "W22-3": ((36, 30), (42, 36), "SHS 2012 Sup"),

}


def _parse_wh_str(txt: str) -> Optional[Tuple[float, float]]:
    if not txt:
        return None
    parts = [p.strip() for p in txt.lower().replace('"', '').replace("'", "").split("x")]
    if len(parts) == 2:
        try:
            return (float(parts[0]), float(parts[1]))
        except ValueError:
            return None
    return None


def get_mutcd_sign_sizes(sign: "SignDefinition") -> Dict[str, Tuple[float, float]]:
    """Return MUTCD 11th Ed. (width_in, height_in) for Conventional Road, Minimum, and Oversized."""
    cw, ch = float(sign.width_in), float(sign.height_in)
    conv = (cw, ch)

    if sign.code in MUTCD_SIGN_SIZES:
        mn, ov, _ = MUTCD_SIGN_SIZES[sign.code]
        return {
            MUTCD_SIZE_CLASS_CONV: conv,
            MUTCD_SIZE_CLASS_MIN: (float(mn[0]), float(mn[1])),
            MUTCD_SIZE_CLASS_OVER: (float(ov[0]), float(ov[1])),
        }

    # Recreational & Cultural Interest signs (MUTCD Table 2M-1)
    if sign.category == "Recreational":
        return {
            MUTCD_SIZE_CLASS_CONV: conv,
            MUTCD_SIZE_CLASS_MIN: (18.0, 18.0),
            MUTCD_SIZE_CLASS_OVER: (30.0, 30.0),
        }

    # Virginia Interstate & US Route shields (MUTCD Table 2D-1 / Sec. 2D.11)
    if sign.category in ("Virginia Interstate", "US Routes in Virginia"):
        if cw >= 30.0:
            return {
                MUTCD_SIZE_CLASS_CONV: conv,
                MUTCD_SIZE_CLASS_MIN: (30.0, 24.0),
                MUTCD_SIZE_CLASS_OVER: (45.0, 36.0),
            }
        return {
            MUTCD_SIZE_CLASS_CONV: conv,
            MUTCD_SIZE_CLASS_MIN: (24.0, 24.0),
            MUTCD_SIZE_CLASS_OVER: (36.0, 36.0),
        }

    # Pavement Markings (MUTCD Chapter 3B)
    if sign.category == "Pavement Markings":
        mn_w = max(12.0, round((cw * 0.75) / 2.0) * 2.0)
        mn_h = max(12.0, round((ch * 0.75) / 2.0) * 2.0)
        ov_w = round((cw * 1.25) / 2.0) * 2.0
        ov_h = round((ch * 1.25) / 2.0) * 2.0
        return {
            MUTCD_SIZE_CLASS_CONV: conv,
            MUTCD_SIZE_CLASS_MIN: (mn_w, mn_h),
            MUTCD_SIZE_CLASS_OVER: (ov_w, ov_h),
        }

    # Use explicit catalog min_size / freeway_size if valid (<= conv for min, >= conv for oversized)
    mn = _parse_wh_str(sign.min_size)
    if mn is None or mn[0] > cw or mn[1] > ch:
        mn_w = max(12.0, int((cw * 0.75) // 6) * 6)
        mn_h = max(12.0, int((ch * 0.75) // 6) * 6)
        mn = (float(min(cw, mn_w)), float(min(ch, mn_h)))

    ov = _parse_wh_str(sign.freeway_size)
    if ov is None or ov[0] < cw or ov[1] < ch:
        ov_w = int(((cw * 4.0) / 3.0 + 5.9) // 6) * 6
        ov_h = int(((ch * 4.0) / 3.0 + 5.9) // 6) * 6
        ov = (float(max(cw, ov_w)), float(max(ch, ov_h)))
    elif ov == conv and sign.category in ("Temporary Traffic Control", "VDOT Warning / TTC") and cw == 48.0 and ch == 48.0:
        # TTC 48x48 diamond oversized/expressway option is 48x48 standard or 60x60 oversized
        ov = (60.0, 60.0)

    return {
        MUTCD_SIZE_CLASS_CONV: conv,
        MUTCD_SIZE_CLASS_MIN: (float(mn[0]), float(mn[1])),
        MUTCD_SIZE_CLASS_OVER: (float(ov[0]), float(ov[1])),
    }


def get_mutcd_size_table_ref(sign: "SignDefinition") -> str:
    if sign.code in MUTCD_SIGN_SIZES:
        return MUTCD_SIGN_SIZES[sign.code][2]
    cat = sign.category
    if cat == "Regulatory":
        return "Table 2B-1"
    if cat == "Warning":
        return "Table 2C-1"
    if cat == "Temporary Traffic Control":
        return "Table 6G-1"
    if cat == "School Area":
        return "Table 7B-1"
    if cat in ("Guide & Services", "Virginia Interstate", "US Routes in Virginia"):
        return "Table 2D-1"
    if cat == "Recreational":
        return "Table 2M-1"
    if cat == "Markers & Emergency":
        return "Table 2N-1 / 2C"
    if cat == "Pavement Markings":
        return "Ch. 3B"
    return "VDOT VWAPM / MUTCD"


def sign_with_mutcd_size(sign: "SignDefinition", size_class: str) -> "SignDefinition":
    """Return a shallow copy of SignDefinition with MUTCD width_in/height_in for size_class."""
    sizes = get_mutcd_sign_sizes(sign)
    w, h = sizes.get(size_class, sizes[MUTCD_SIZE_CLASS_CONV])
    from dataclasses import replace
    return replace(sign, width_in=w, height_in=h, size_class=size_class)


# =============================================================================
# FHWA Standard Highway Signs (regulatory.pdf) Official Letter Heights & Series
# Maps base sign code -> (series_name, { (W, H): tuple_of_line_heights_in })
# When a single-value tuple (h,) is given, all lines use height h (in inches).
# When multiple values are given (e.g. R2-1: (4.0, 4.0, 10.0)), each line uses
# its corresponding height (last value repeats if extra lines exist).
# =============================================================================
REGULATORY_TEXT_SPECS: Dict[str, Tuple[str, Dict[Tuple[int, int], Tuple[float, ...]]]] = {
    "R1-1":    ("Series C", {(18, 18): (6.0,), (24, 24): (8.0,), (30, 30): (10.0,), (36, 36): (12.0,), (48, 48): (16.0,)}),
    "R1-2":    ("Series C", {(18, 18): (1.5,), (24, 24): (2.0,), (30, 30): (2.5,), (36, 36): (3.0,), (48, 48): (4.0,), (60, 60): (5.0,)}),
    "R1-3P":   ("Series C", {(18, 6): (3.0,), (24, 9): (5.0,), (30, 12): (6.0,), (36, 15): (7.0,), (48, 18): (9.0,)}),
    "R2-1":    ("Series E", {(18, 24): (3.0, 3.0, 8.0), (24, 30): (4.0, 4.0, 10.0), (36, 48): (6.0, 6.0, 14.0), (48, 60): (8.0, 8.0, 16.0)}),
    "R2-6P":   ("Series D", {(24, 18): (4.0,), (36, 24): (6.0,), (48, 36): (8.0,)}),
    "R3-5L":   ("Series D", {(30, 36): (6.0,), (36, 48): (8.0,)}),
    "R3-5R":   ("Series D", {(30, 36): (6.0,), (36, 48): (8.0,)}),
    "R3-7L":   ("Series C", {(30, 30): (4.0, 5.0, 4.0), (36, 36): (5.0, 6.0, 5.0)}),
    "R3-7R":   ("Series C", {(30, 30): (4.0, 5.0, 4.0), (36, 36): (5.0, 6.0, 5.0)}),
    "R4-1":    ("Series D", {(12, 18): (2.75,), (18, 24): (4.0,), (24, 30): (6.0,), (36, 48): (8.0,), (48, 60): (10.0,)}),
    "R4-2":    ("Series C", {(12, 18): (3.0,), (18, 24): (4.0,), (24, 30): (6.0,), (36, 48): (8.0,), (48, 60): (10.0,)}),
    "R4-9":    ("Series D", {(18, 24): (4.0,), (24, 30): (5.0,), (36, 48): (7.0,), (48, 60): (10.0,)}),
    "R5-1":    ("Series D", {(30, 30): (4.0,), (36, 36): (5.0,), (48, 48): (6.0,)}),
    "R5-1a":   ("Series D", {(30, 18): (5.0,), (36, 24): (6.0,), (42, 30): (8.0,)}),
    "R6-1L":   ("Series D", {(36, 12): (4.0,), (54, 18): (5.0,)}),
    "R6-1R":   ("Series D", {(36, 12): (4.0,), (54, 18): (5.0,)}),
    "R6-2":    ("Series D", {(12, 16): (3.0,), (18, 24): (5.0,), (24, 30): (6.0,), (36, 48): (10.0,), (48, 60): (12.0,)}),
    "R7-1":    ("Series C", {(12, 18): (3.0, 3.0, 2.0), (18, 24): (4.0, 4.0, 3.0)}),
    "R8-3":    ("Series D", {(18, 24): (4.0,), (24, 30): (6.0,), (36, 36): (8.0,), (48, 48): (10.0,)}),
    "R8-4":    ("Series D", {(30, 24): (4.0,), (48, 36): (6.0,)}),
    "R8-5":    ("Series D", {(18, 24): (3.0, 3.0, 2.0), (24, 30): (5.0, 5.0, 3.0), (36, 48): (7.0, 7.0, 4.0), (48, 60): (9.0, 9.0, 5.0)}),
    "R8-6":    ("Series D", {(18, 24): (3.0, 3.0, 2.0), (24, 30): (5.0, 5.0, 3.0), (36, 48): (7.0, 7.0, 4.0), (48, 60): (9.0, 9.0, 5.0)}),
    "R8-7":    ("Series D", {(30, 24): (4.0,), (48, 36): (6.0,)}),
    "R8-8":    ("Series D", {(24, 30): (4.0,), (36, 48): (6.0,), (48, 60): (8.0,)}),
    "R8-9":    ("Series C", {(18, 18): (3.0,), (24, 24): (4.0,), (36, 36): (6.0,), (48, 48): (8.0,)}),
    "R9-8":    ("Series D", {(36, 18): (4.0,)}),
    "R9-9":    ("Series D", {(24, 12): (3.0,), (30, 18): (4.0,)}),
    "R9-10":   ("Series C", {(24, 12): (2.0,), (48, 24): (4.0,)}),
    "R9-11":   ("Series C", {(24, 12): (1.5,), (48, 36): (4.0,)}),
    "R9-11a":  ("Series C", {(24, 12): (2.0,), (48, 24): (4.0,)}),
    "R10-6":   ("Series D", {(24, 36): (5.0, 3.0, 5.0), (24, 30): (4.0, 3.0, 4.0), (36, 48): (6.0, 4.0, 6.0)}),
    "R10-7":   ("Series C", {(24, 30): (6.0, 6.0, 4.0), (36, 48): (8.0, 8.0, 6.0)}),
    "R10-10L": ("Series C", {(24, 30): (5.0,), (36, 48): (7.0,)}),
    "R10-10R": ("Series C", {(24, 30): (5.0,), (36, 48): (7.0,)}),
    "R10-11":  ("Series E", {(18, 24): (4.0, 3.0), (24, 30): (5.0, 4.0), (36, 48): (8.0, 6.0)}),
    "R10-11a": ("Series E", {(24, 30): (5.0, 4.0), (36, 48): (8.0, 6.0)}),
    "R10-12":  ("Series C", {(24, 30): (3.0, 4.0, 3.0), (36, 48): (4.5, 6.0, 4.5)}),
    "R10-13":  ("Series C", {(36, 24): (4.75,), (48, 36): (6.5,)}),
    "R10-15L": ("Series D", {(24, 30): (2.5, 3.5), (30, 36): (3.0, 4.0), (36, 42): (3.5, 4.5)}),
    "R10-15R": ("Series D", {(24, 30): (2.5, 3.5), (30, 36): (3.0, 4.0), (36, 42): (3.5, 4.5)}),
    "R10-17a": ("Series D", {(30, 36): (4.0,), (36, 48): (5.0,)}),
    "R10-18":  ("Series C", {(24, 12): (2.0,), (36, 18): (3.0,), (48, 30): (4.0,), (72, 36): (6.0,)}),
    "R10-19P": ("Series D", {(24, 18): (3.0,), (36, 30): (4.0,), (48, 36): (6.0,)}),
    "R11-2":   ("Series D", {(36, 24): (6.0,), (48, 30): (8.0,), (60, 36): (10.0,)}),
    "R11-3a":  ("Series C", {(48, 24): (5.0, 4.0, 3.5), (60, 30): (6.0, 5.0, 4.0), (72, 36): (7.0, 6.0, 5.0)}),
    "R11-3b":  ("Series C", {(48, 24): (5.0, 4.0, 3.5), (60, 30): (6.0, 5.0, 4.0), (72, 36): (7.0, 6.0, 5.0)}),
    "R11-4":   ("Series C", {(48, 24): (5.0, 4.0, 5.0), (60, 30): (6.0, 5.0, 6.0), (72, 36): (7.0, 6.0, 7.0)}),
    "R12-1":   ("Series D", {(24, 30): (4.0, 4.0, 5.0), (36, 48): (6.0, 6.0, 8.0)}),
    "R12-2":   ("Series D", {(24, 30): (4.0, 4.0, 5.0), (36, 48): (6.0, 6.0, 8.0)}),
    "R12-3":   ("Series D", {(24, 36): (6.0, 5.0, 3.0), (36, 48): (8.0, 6.5, 4.0)}),
    "R12-4":   ("Series C", {(36, 24): (4.0,), (48, 36): (6.0,)}),
    "R12-5":   ("Series E", {(24, 36): (4.0,), (30, 42): (4.5,), (36, 48): (5.0,), (48, 60): (6.0,)}),
    "R13-1":   ("Series D", {(72, 54): (6.0,), (96, 72): (8.0,), (120, 90): (10.0,)}),
    "R14-1":   ("Series D", {(24, 18): (5.0,), (36, 24): (7.0,)}),
    "R14-2":   ("Series C", {(24, 24): (6.5,), (30, 30): (8.0,), (36, 36): (9.5,), (42, 42): (11.0,)}),
    "R14-3":   ("Series C", {(24, 24): (6.5,), (30, 30): (8.0,), (36, 36): (9.5,), (42, 42): (11.0,)}),
    "R15-1":   ("Series D", {(48, 48): (5.5,)}),
    "R15-2":   ("Series D", {(27, 18): (4.0,)}),
    "R15-3P":  ("Series D", {(24, 12): (4.0,), (36, 18): (6.0,)}),
    "R15-4a":  ("Series F", {(24, 30): (3.0,), (36, 48): (4.5,)}),
    "R15-4b":  ("Series F", {(24, 30): (3.0,), (36, 48): (4.5,)}),
    "R15-4c":  ("Series F", {(24, 30): (3.0,), (36, 48): (4.5,)}),
    "R15-6a":  ("Series C", {(24, 30): (4.0,), (36, 48): (6.0,)}),
    "R15-8":   ("Series F", {(36, 18): (4.0,), (48, 24): (5.0,)}),
    # --- 2012 Supplement (shs_2004_2012_sup.pdf) additions across all series ---
    "R2-6aP":  ("Series D", {(24, 18): (4.0,), (36, 24): (6.0,), (48, 36): (8.0,)}),
    "R2-10":   ("Series D", {(24, 30): (4.0,), (36, 48): (6.0,), (48, 60): (8.0,)}),
    "R2-11":   ("Series D", {(24, 30): (4.0,), (36, 48): (6.0,), (48, 60): (8.0,)}),
    "R2-12":   ("Series D", {(24, 36): (4.0,), (36, 54): (6.0,)}),
    "R10-14b": ("Series D", {(24, 36): (5.0, 3.0, 3.0, 4.0), (36, 48): (7.0, 4.0, 4.0, 6.0)}),
    "R16-4":   ("Series D", {(54, 24): (4.0,), (84, 42): (6.0,), (120, 54): (8.0,)}),
    "R16-5":   ("Series C", {(24, 30): (4.0,), (36, 48): (6.0,), (48, 60): (8.0,)}),
    "R16-6":   ("Series C", {(24, 30): (4.0,), (36, 48): (6.0,), (48, 60): (8.0,)}),
    "R16-7":   ("Series D", {(60, 18): (4.0,), (96, 30): (6.0,), (132, 36): (8.0,)}),
    "R16-8":   ("Series D", {(42, 18): (4.0,), (60, 30): (6.0,), (78, 36): (8.0,)}),
    "R16-9":   ("Series D", {(42, 18): (4.0,), (60, 30): (6.0,), (78, 36): (8.0,)}),
    "R16-10":  ("Series D", {(60, 18): (4.0,), (96, 30): (6.0,), (120, 36): (8.0,)}),
    "R16-11":  ("Series D", {(60, 18): (4.0,), (96, 30): (6.0,), (120, 36): (8.0,)}),
    "D1-1":    ("Series D", {(72, 18): (6.0,), (96, 24): (8.0,)}),
    "D3-1":    ("Series C", {(36, 9): (4.0,), (48, 15): (4.0,), (60, 24): (6.0,), (72, 33): (8.0,)}),
    "D5-1":    ("Series E", {(78, 36): (8.0,), (114, 48): (10.0, 8.0), (132, 60): (12.0, 10.0)}),
    "D9-11b":  ("Series E", {(24, 24): (4.0,), (30, 30): (5.0,)}),
    "D9-11bP": ("Series C", {(24, 18): (3.0,), (30, 24): (4.0,)}),
    "G20-5aP": ("Series D", {(24, 18): (4.0,), (36, 24): (6.0,), (48, 36): (8.0,)}),
    "M3-1":    ("Series C", {(24, 12): (6.0,), (36, 18): (8.0,)}),
    "M3-2":    ("Series C", {(24, 12): (6.0,), (36, 18): (8.0,)}),
    "M3-3":    ("Series C", {(24, 12): (6.0,), (36, 18): (8.0,)}),
    "M3-4":    ("Series C", {(24, 12): (6.0,), (36, 18): (8.0,)}),
    "W5-2":    ("Series D", {(18, 18): (3.0,), (30, 30): (5.0,), (36, 36): (6.0,), (48, 48): (8.0,)}),
    "W8-3":    ("Series C", {(18, 18): (3.0,), (30, 30): (5.0,), (36, 36): (6.0,), (48, 48): (8.0,)}),
    "W8-4":    ("Series C", {(18, 18): (3.0,), (24, 24): (4.0,), (30, 30): (5.0,), (36, 36): (6.0,), (48, 48): (8.0,)}),
    "W8-12":   ("Series D", {(30, 30): (5.0,), (36, 36): (6.0,), (48, 48): (8.0,)}),
    "W8-15":   ("Series C", {(24, 24): (4.0,), (30, 30): (5.0,), (36, 36): (6.0,), (48, 48): (8.0,)}),
    "W8-24":   ("Series D", {(30, 30): (4.0,), (36, 36): (5.0,), (48, 48): (7.0,)}),
    "W14-1":   ("Series D", {(24, 24): (5.0,), (30, 30): (6.0,), (36, 36): (7.0,), (48, 48): (10.0,)}),
    "W14-2":   ("Series D", {(24, 24): (5.0,), (30, 30): (6.0,), (36, 36): (7.0,), (48, 48): (10.0,)}),
    "W16-9P":  ("Series C", {(24, 12): (5.0,), (30, 18): (7.0,), (36, 24): (8.0,), (48, 36): (10.0,)}),
    "W20-2":   ("Series D", {(30, 30): (5.0,), (36, 36): (6.0,), (48, 48): (8.0,)}),
    "W20-3":   ("Series D", {(30, 30): (4.0,), (36, 36): (5.0,), (48, 48): (7.0,)}),
    "W20-4":   ("Series C", {(30, 30): (4.0,), (36, 36): (5.0,), (48, 48): (7.0,)}),
    "W20-5L":  ("Series C", {(30, 30): (4.0,), (36, 36): (5.0,), (48, 48): (6.0,)}),
    "W20-5R":  ("Series C", {(30, 30): (4.0,), (36, 36): (5.0,), (48, 48): (6.0,)}),
    "W20-5a":  ("Series C", {(30, 30): (5.0, 3.75, 3.75), (36, 36): (6.0, 4.5, 4.5), (48, 48): (8.0, 6.0, 6.0)}),
    "W22-1":   ("Series C", {(30, 30): (4.0,), (36, 36): (5.0,), (48, 48): (7.0,)}),
    "W22-3":   ("Series C", {(36, 30): (6.0,), (42, 36): (7.0,)}),
}


def get_shs_outline_spec(sign: "SignDefinition") -> Tuple[float, float, float]:
    """Return official FHWA Standard Highway Signs (margin_in, border_in, corner_radius_in)
    in inches for `sign` at its current (width_in, height_in)."""
    w = float(sign.width_in or 24.0)
    h = float(sign.height_in or 24.0)
    ref = min(w, h)
    # White-border guide/info/recreation/stop signs use flush or light-inset border per SHS
    is_white_border = (sign.border_color or "").upper() in ("#FFFFFF", "#FFF")
    if sign.shape == "octagon":
        # R1-1 STOP: white border 0.625"/0.75"/0.875"/1.25"
        if ref <= 24.0:
            return 0.375, 0.625, 0.0
        elif ref <= 30.0:
            return 0.500, 0.750, 0.0
        elif ref <= 36.0:
            return 0.625, 0.875, 0.0
        return 0.750, 1.250, 0.0
    if is_white_border and sign.shape == "rect":
        # SHS white-on-green / white-on-blue / white-on-brown guide signs
        if h <= 18.0:
            return 0.0, 0.625, min(1.5, ref * 0.20)
        elif h <= 24.0:
            return 0.0, 0.750, 1.5
        elif h <= 36.0:
            return 0.0, 1.000, 2.25
        elif h <= 48.0:
            return 0.0, 1.500, 2.5
        return 0.0, 2.000, 3.0
    # Standard FHWA SHS table (regulatory.pdf & shs_2004_2012_sup.pdf)
    if ref <= 24.0:
        margin, border, radius = 0.375, 0.625, 1.5
    elif ref <= 30.0:
        margin, border, radius = 0.500, 0.750, 1.875
    elif ref <= 36.0:
        margin, border, radius = 0.625, 0.875, 2.25
    else:
        margin, border, radius = 0.750, 1.250, 3.0
    radius = min(radius, ref * 0.22)
    return margin, border, radius


def get_regulatory_text_spec(sign: "SignDefinition", line_count: int) -> Optional[Tuple[List[float], str]]:
    """Return (per_line_heights_in, series_name) from FHWA regulatory.pdf for `sign` at its
    current (width_in, height_in), scaling proportionally if a non-listed size is used."""
    base_code = sign.code.split("(")[0].strip()
    entry = REGULATORY_TEXT_SPECS.get(base_code)
    if entry is None:
        return None
    series_name, size_map = entry
    key = (int(round(sign.width_in)), int(round(sign.height_in)))
    if key in size_map:
        raw_heights = size_map[key]
    else:
        ref_k = min(size_map.keys(), key=lambda k: abs(k[0] - sign.width_in) + abs(k[1] - sign.height_in))
        ratio = sign.height_in / max(1.0, float(ref_k[1]))
        raw_heights = tuple(round(h * ratio * 4.0) / 4.0 for h in size_map[ref_k])
    n = max(1, int(line_count))
    if len(raw_heights) == 1:
        heights = [float(raw_heights[0])] * n
    else:
        heights = [float(raw_heights[min(i, len(raw_heights) - 1)]) for i in range(n)]
    series_key = series_name.replace("FHWA Series ", "").replace("Series ", "").strip()
    return heights, series_key


def _reg(code, name, legend, w=36, h=48, shape="rect", bg=COL_WHITE, fg=COL_BLACK,
         border=COL_BLACK, symbol="", std="MUTCD", sec="", fw="", mn="", kw="", accent="", ed=""):
    return SignDefinition(
        code=code, name=name, standard=std, category="Regulatory",
        shape=shape, bg_color=bg, fg_color=fg, border_color=border,
        legend=legend, width_in=w, height_in=h, symbol=symbol,
        freeway_size=fw, min_size=mn, section=sec, keywords=kw, accent_color=accent, edition=ed
    )


def _warn(code, name, legend, w=36, h=36, shape="diamond", bg=COL_YELLOW, fg=COL_BLACK,
          border=COL_BLACK, symbol="", std="MUTCD", sec="", fw="48 x 48", mn="30 x 30", kw="", accent="", ed=""):
    return SignDefinition(
        code=code, name=name, standard=std, category="Warning",
        shape=shape, bg_color=bg, fg_color=fg, border_color=border,
        legend=legend, width_in=w, height_in=h, symbol=symbol,
        freeway_size=fw, min_size=mn, section=sec, keywords=kw, accent_color=accent, edition=ed
    )


def _ttc(code, name, legend, w=48, h=48, shape="diamond", bg=COL_ORANGE, fg=COL_BLACK,
         border=COL_BLACK, symbol="", std="MUTCD", sec="", fw="48 x 48", mn="36 x 36", kw="", accent=""):
    return SignDefinition(
        code=code, name=name, standard=std, category="Temporary Traffic Control",
        shape=shape, bg_color=bg, fg_color=fg, border_color=border,
        legend=legend, width_in=w, height_in=h, symbol=symbol,
        freeway_size=fw, min_size=mn, section=sec, keywords=kw, accent_color=accent
    )


def _school(code, name, legend, w=36, h=36, shape="pentagon", bg=COL_FLUO_YG, fg=COL_BLACK,
            border=COL_BLACK, symbol="", std="MUTCD", sec="", fw="", mn="30 x 30", kw=""):
    return SignDefinition(
        code=code, name=name, standard=std, category="School Area",
        shape=shape, bg_color=bg, fg_color=fg, border_color=border,
        legend=legend, width_in=w, height_in=h, symbol=symbol,
        freeway_size=fw, min_size=mn, section=sec, keywords=kw
    )


def _guide(code, name, legend, w=48, h=24, shape="rect", bg=COL_GREEN, fg=COL_WHITE,
           border=COL_WHITE, symbol="", std="MUTCD", sec="", fw="", mn="", kw="", accent="", ed=""):
    return SignDefinition(
        code=code, name=name, standard=std, category="Guide & Services",
        shape=shape, bg_color=bg, fg_color=fg, border_color=border,
        legend=legend, width_in=w, height_in=h, symbol=symbol,
        freeway_size=fw, min_size=mn, section=sec, keywords=kw, accent_color=accent, edition=ed
    )


def _rec(code, name, legend, w=24, h=24, shape="rect", bg=COL_BROWN, fg=COL_WHITE,
         border=COL_WHITE, symbol="", std="MUTCD", sec="", kw=""):
    return SignDefinition(
        code=code, name=name, standard=std, category="Recreational",
        shape=shape, bg_color=bg, fg_color=fg, border_color=border,
        legend=legend, width_in=w, height_in=h, symbol=symbol,
        section=sec, keywords=kw
    )


def _marker(code, name, legend, w=18, h=18, shape="diamond", bg=COL_YELLOW, fg=COL_BLACK,
            border=COL_BLACK, symbol="", std="MUTCD", sec="", kw="", accent=""):
    return SignDefinition(
        code=code, name=name, standard=std, category="Markers & Emergency",
        shape=shape, bg_color=bg, fg_color=fg, border_color=border,
        legend=legend, width_in=w, height_in=h, symbol=symbol,
        section=sec, keywords=kw, accent_color=accent
    )


def _pm(code, name, legend="", w=48, h=96, shape="rect", bg="#2B303A", fg=COL_WHITE,
        border="#4B5563", symbol="", std="MUTCD", sec="3B.20", kw="", accent=""):
    return SignDefinition(
        code=code, name=name, standard=std, category="Pavement Markings",
        shape=shape, bg_color=bg, fg_color=fg, border_color=border,
        legend=legend, width_in=w, height_in=h, symbol=symbol,
        section=sec, keywords="pavement marking stencil road " + kw, accent_color=accent
    )


def _vdot(code, name, legend, category, w=48, h=48, shape="diamond", bg=COL_ORANGE, fg=COL_BLACK,
          border=COL_BLACK, symbol="", sec="", fw="48 x 48", mn="36 x 36", kw="", accent=""):
    return SignDefinition(
        code=code, name=name, standard="VDOT VWAPM", category=category,
        shape=shape, bg_color=bg, fg_color=fg, border_color=border,
        legend=legend, width_in=w, height_in=h, symbol=symbol,
        freeway_size=fw, min_size=mn, section=sec, keywords="virginia vdot vwapm " + kw,
        accent_color=accent
    )


def build_sign_catalog() -> List[SignDefinition]:
    """Return the full list of MUTCD 11th Edition + VDOT VWAPM (2026) signs."""
    signs: List[SignDefinition] = [
        # =====================================================================
        # MUTCD REGULATORY SIGNS (Chart Left)
        # =====================================================================
        _reg("R1-1", "Stop", "STOP", 36, 36, shape="octagon", bg=COL_RED, fg=COL_WHITE, border=COL_WHITE,
             sec="2B.05 / 6G.02", fw="48 x 48", mn="30 x 30", kw="intersection halt"),
        _reg("R1-2", "Yield", "YIELD", 36, 36, shape="yield", bg=COL_WHITE, fg=COL_RED, border=COL_RED,
             sec="2B.08 / 6G.02", fw="48 x 48", mn="30 x 30", kw="triangle give way"),
        _reg("R1-3P", "All Way (Plaque)", "ALL WAY", 18, 6, bg=COL_RED, fg=COL_WHITE, border=COL_WHITE,
             sec="2B.05", kw="4-way stop plaque"),
        _reg("R1-7", "Wait on Stop", "WAIT\nON\nSTOP", 24, 30, sec="6L.03", fw="24 x 30", kw="afad flagger"),
        _reg("R1-8", "Go on Slow", "GO\nON\nSLOW", 24, 30, sec="6L.03", fw="24 x 30", kw="afad flagger"),
        _reg("R2-1 (25)", "Speed Limit 25", "SPEED\nLIMIT\n25", 24, 30, sec="2B.13 / 6G.08", fw="48 x 60", kw="mph"),
        _reg("R2-1 (35)", "Speed Limit 35", "SPEED\nLIMIT\n35", 24, 30, sec="2B.13 / 6G.08", fw="48 x 60", kw="mph"),
        _reg("R2-1 (45)", "Speed Limit 45", "SPEED\nLIMIT\n45", 36, 48, sec="2B.13 / 6G.08", fw="48 x 60", kw="mph"),
        _reg("R2-1 (55)", "Speed Limit 55", "SPEED\nLIMIT\n55", 36, 48, sec="2B.13 / 6G.08", fw="48 x 60", kw="mph"),
        _reg("R2-1 (65)", "Speed Limit 65", "SPEED\nLIMIT\n65", 48, 60, sec="2B.13 / 6G.08", fw="48 x 60", kw="mph"),
        _reg("R2-6P", "Fines Higher (Plaque)", "FINES\nHIGHER", 36, 24, sec="6G.08", fw="48 x 36", mn="36 x 24"),
        _reg("R2-6aP", "Fines Double (Plaque)", "FINES\nDOUBLE", 36, 24, sec="6G.08", fw="48 x 36", mn="36 x 24"),
        _reg("R2-10", "Begin Higher Fines Zone", "BEGIN\nHIGHER\nFINES\nZONE", 36, 48, sec="6G.08", fw="48 x 64", mn="24 x 30"),
        _reg("R2-11", "End Higher Fines Zone", "END\nHIGHER\nFINES\nZONE", 36, 48, sec="6G.08", fw="48 x 64", mn="24 x 30"),
        _reg("R2-12", "End Work Zone Speed Limit", "END\nWORK ZONE\nSPEED LIMIT", 36, 54, sec="6G.08", fw="48 x 60", mn="24 x 30"),
        _reg("R3-1", "No Right Turn", "", 36, 36, symbol="no_right", accent=COL_RED, sec="2B.18", fw="48 x 48", kw="prohibition"),
        _reg("R3-2", "No Left Turn", "", 36, 36, symbol="no_left", accent=COL_RED, sec="2B.18", fw="48 x 48", kw="prohibition"),
        _reg("R3-4", "No U-Turn", "", 36, 36, symbol="no_u", accent=COL_RED, sec="2B.18", fw="48 x 48", kw="prohibition"),
        _reg("R3-5L", "Left Turn Only", "ONLY", 30, 36, symbol="arrow_left", sec="2B.19", kw="mandatory lane"),
        _reg("R3-5R", "Right Turn Only", "ONLY", 30, 36, symbol="arrow_right", sec="2B.19", kw="mandatory lane"),
        _reg("R3-7L", "Left Lane Must Turn Left", "LEFT LANE\nMUST\nTURN LEFT", 30, 30, sec="2B.20"),
        _reg("R3-7R", "Right Lane Must Turn Right", "RIGHT LANE\nMUST\nTURN RIGHT", 30, 30, sec="2B.20"),
        _reg("R4-1", "Do Not Pass", "DO NOT\nPASS", 36, 48, sec="2B.28 / 6G.07", fw="48 x 60"),
        _reg("R4-2", "Pass With Care", "PASS\nWITH\nCARE", 36, 48, sec="2B.29 / 6G.02", fw="48 x 60"),
        _reg("R4-7", "Keep Right (Symbol)", "KEEP\nRIGHT", 36, 48, symbol="keep_right", sec="2B.32", fw="48 x 60"),
        _reg("R4-9", "Stay In Lane", "STAY IN\nLANE", 36, 48, sec="6G.07", fw="48 x 60"),
        _reg("R5-1", "Do Not Enter", "DO NOT\nENTER", 36, 36, border=COL_WHITE, symbol="do_not_enter", accent=COL_RED, sec="2B.37", fw="48 x 48", mn="30 x 30"),
        _reg("R5-1a", "Wrong Way", "WRONG\nWAY", 36, 24, bg=COL_RED, fg=COL_WHITE, border=COL_WHITE, sec="2B.38", fw="42 x 30"),
        _reg("R5-2", "No Trucks", "", 24, 24, symbol="no_trucks", accent=COL_RED, sec="2B.39", kw="commercial vehicle"),
        _reg("R6-1L", "One Way (Left)", "ONE WAY", 36, 12, bg=COL_BLACK, fg=COL_WHITE, border=COL_WHITE, symbol="one_way_left", sec="2B.40", fw="54 x 18"),
        _reg("R6-1R", "One Way (Right)", "ONE WAY", 36, 12, bg=COL_BLACK, fg=COL_WHITE, border=COL_WHITE, symbol="one_way_right", sec="2B.40", fw="54 x 18"),
        _reg("R6-2", "One Way (Vertical)", "ONE\nWAY", 36, 48, symbol="arrow_up", sec="2B.40", fw="48 x 60", mn="24 x 30"),
        _reg("R7-1", "No Parking Any Time", "NO\nPARKING\nANY TIME", 12, 18, fg=COL_RED, border=COL_RED, sec="2B.46"),
        _reg("R8-3", "No Parking (Symbol)", "P", 36, 36, symbol="no_parking", accent=COL_RED, sec="2B.46 / 6G.02", fw="48 x 48", mn="24 x 24"),
        _reg("R8-8", "Do Not Stop on Tracks", "DO NOT\nSTOP\nON TRACKS", 36, 48, sec="8B.09 / TTC-56", fw="48 x 60", kw="railroad"),
        _reg("R9-8", "Pedestrian Crosswalk", "PEDESTRIAN\nCROSSWALK", 36, 18, sec="6G.09", kw="ped"),
        _reg("R9-9", "Sidewalk Closed", "SIDEWALK\nCLOSED", 24, 12, sec="6G.10", kw="pedestrian"),
        _reg("R9-10", "Sidewalk Closed Use Other Side", "SIDEWALK CLOSED\nUSE OTHER SIDE", 24, 12, sec="6G.10", kw="pedestrian"),
        _reg("R9-11", "Sidewalk Closed Ahead Cross Here", "SIDEWALK CLOSED\nAHEAD\nCROSS HERE", 24, 12, sec="6G.10", kw="pedestrian"),
        _reg("R9-11a", "Sidewalk Closed Cross Here", "SIDEWALK CLOSED\nCROSS HERE", 24, 12, sec="6G.10", kw="pedestrian"),
        _reg("R9-12", "Bike Lane Closed", "BIKE LANE\nCLOSED", 24, 12, sec="6P.01", kw="bicycle"),
        _reg("R8-4", "Emergency Parking Only", "EMERGENCY\nPARKING\nONLY", 30, 24, sec="2B.46"),
        _reg("R8-5", "No Stopping on Pavement", "NO\nSTOPPING\nON\nPAVEMENT", 24, 30, fg=COL_RED, border=COL_RED, sec="2B.46"),
        _reg("R8-6", "No Stopping Except on Shoulder", "NO\nSTOPPING\nEXCEPT ON\nSHOULDER", 24, 30, fg=COL_RED, border=COL_RED, sec="2B.46"),
        _reg("R8-7", "Emergency Stopping Only", "EMERGENCY\nSTOPPING\nONLY", 30, 24, sec="2B.46"),
        _reg("R8-9", "Tracks Out of Service", "TRACKS\nOUT OF\nSERVICE", 24, 24, sec="8B.10", kw="railroad"),
        _reg("R10-6", "Stop Here on Red", "STOP\nHERE\nON RED", 24, 36, sec="6L.04", kw="signal"),
        _reg("R10-7", "Do Not Block Intersection", "DO NOT\nBLOCK\nINTERSECTION", 24, 30, sec="2B.53"),
        _reg("R10-10L", "Left Turn Signal", "LEFT\nTURN\nSIGNAL", 24, 30, sec="2B.53", kw="signal"),
        _reg("R10-10R", "Right Turn Signal", "RIGHT\nTURN\nSIGNAL", 24, 30, sec="2B.53", kw="signal"),
        _reg("R10-11", "No Turn on Red (Ball)", "NO\nTURN\nON RED", 24, 30, sec="2B.54", kw="signal"),
        _reg("R10-11a", "No Turn on Red", "NO\nTURN\nON RED", 24, 30, sec="2B.54", kw="signal"),
        _reg("R10-12", "Left Turn Yield on Green", "LEFT TURN\nYIELD\nON GREEN", 24, 30, sec="2B.53", kw="signal"),
        _reg("R10-13", "Emergency Signal", "EMERGENCY\nSIGNAL", 36, 24, sec="2B.53"),
        _reg("R10-15L", "Turning Vehicles Yield to Pedestrians (L)", "TURNING\nVEHICLES\nYIELD TO PEDS", 30, 36, sec="2B.53", kw="pedestrian"),
        _reg("R10-15R", "Turning Vehicles Yield to Pedestrians (R)", "TURNING\nVEHICLES\nYIELD TO PEDS", 30, 36, sec="2B.53", kw="pedestrian"),
        _reg("R10-17a", "Right on Red Arrow After Stop", "RIGHT\nON RED\nARROW\nAFTER\nSTOP", 30, 36, sec="2B.54"),
        _reg("R10-18", "Traffic Laws Photo Enforced", "TRAFFIC LAWS\nPHOTO ENFORCED", 36, 24, sec="2B.55"),
        _reg("R10-19P", "Photo Enforced (Plaque)", "PHOTO\nENFORCED", 24, 12, sec="2B.55"),
        _reg("R11-2", "Road Closed", "ROAD\nCLOSED", 48, 30, sec="2B.58 / 6G.04"),
        _reg("R11-3a", "Road Closed Local Traffic Only", "ROAD CLOSED\nXX MILES AHEAD\nLOCAL TRAFFIC ONLY", 60, 30, sec="6G.05"),
        _reg("R11-3b", "Bridge Out Local Traffic Only", "BRIDGE OUT\nXX MILES AHEAD\nLOCAL TRAFFIC ONLY", 60, 30, sec="2B.58"),
        _reg("R11-4", "Road Closed to Thru Traffic", "ROAD CLOSED\nTO\nTHRU TRAFFIC", 60, 30, sec="2B.58"),
        _reg("R12-1", "Weight Limit", "WEIGHT\nLIMIT\n10 TONS", 24, 30, sec="2B.59 / 6G.06", fw="36 x 48"),
        _reg("R12-2", "Axle Weight Limit", "AXLE\nWEIGHT\nLIMIT\n5 TONS", 24, 30, sec="2B.59"),
        _reg("R12-3", "No Trucks Over Weight", "NO\nTRUCKS\nOVER 7000 LBS\nEMPTY WT", 24, 36, sec="2B.59"),
        _reg("R12-4", "Weight Limit Per Axle / Gross", "WEIGHT LIMIT\n2 TONS PER AXLE\n10 TONS GROSS", 36, 24, sec="2B.59"),
        _reg("R12-5", "Weight Limit (Truck Silhouettes)", "WEIGHT\nLIMIT\n8T / 12T / 16T", 24, 36, sec="2B.59", kw="trucks"),
        _reg("R13-1", "Weigh Station", "TRUCKS\nOVER 10 TONS\nMUST ENTER\nWEIGH STATION\nNEXT RIGHT", 72, 54, sec="2B.60"),
        _reg("R14-1", "Truck Route", "TRUCK\nROUTE", 24, 18, sec="2B.61"),
        _reg("R14-2", "Hazardous Material Route", "HM", 24, 24, symbol="hm_green", sec="2B.62", kw="hazmat"),
        _reg("R14-3", "Hazardous Material Prohibited", "HM", 24, 24, symbol="hm_no", accent=COL_RED, sec="2B.62", kw="hazmat"),
        _reg("R14-4", "National Network Route", "", 24, 24, symbol="truck_green", sec="2B.63", kw="truck"),
        _reg("R14-5", "National Network Prohibited", "", 24, 24, symbol="no_trucks", accent=COL_RED, sec="2B.63", kw="truck"),
        _reg("R15-1", "Railroad Crossing (Crossbuck)", "RAILROAD\nCROSSING", 48, 48, shape="crossbuck", sec="8B.03", kw="grade crossing"),
        _reg("R15-2", "Number of Tracks (Plaque)", "2\nTRACKS", 27, 18, sec="8B.03", kw="railroad crossbuck"),
        _reg("R15-3P", "Exempt (Railroad Plaque)", "EXEMPT", 24, 12, sec="8B.07", kw="railroad"),
        _reg("R15-4a", "Right Lane Only (Light Rail)", "RIGHT\nLANE\nONLY", 24, 30, sec="8B.11", kw="railroad"),
        _reg("R15-4b", "Left Lane Only (Light Rail)", "LEFT\nLANE\nONLY", 24, 30, sec="8B.11", kw="railroad"),
        _reg("R15-4c", "Center Lane Only (Light Rail)", "CENTER\nLANE\nONLY", 24, 30, sec="8B.11", kw="railroad"),
        _reg("R15-6a", "Do Not Pass Stopped Train", "DO NOT\nPASS\nSTOPPED\nTRAIN", 24, 30, sec="8B.12", kw="railroad"),
        _reg("R15-8", "Look (Railroad)", "LOOK", 36, 18, symbol="double_arrow_horiz", sec="8B.16", kw="railroad"),
        _reg("R16-4", "Fender Bender Move Vehicles", "FENDER BENDER\nMOVE VEHICLES\nFROM TRAVEL LANES", 54, 24, sec="2B.65", kw="crash"),
        _reg("R16-5", "Lights On When Using Wipers", "LIGHTS\nON WHEN\nUSING\nWIPERS", 24, 30, sec="2B.64", kw="headlights"),
        _reg("R16-6", "Lights On When Raining", "LIGHTS\nON\nWHEN\nRAINING", 24, 30, sec="2B.64", kw="headlights"),
        _reg("R16-7", "Turn On Headlights Next 15 Miles", "TURN ON HEADLIGHTS\nNEXT 15 MILES", 60, 18, sec="2B.64"),
        _reg("R16-8", "Turn On Headlights", "TURN ON\nHEADLIGHTS", 42, 18, sec="2B.64"),
        _reg("R16-9", "Check Headlights", "CHECK\nHEADLIGHTS", 42, 18, sec="2B.64"),
        _reg("R16-10", "Begin Daytime Headlight Section", "BEGIN DAYTIME\nHEADLIGHT SECTION", 60, 18, sec="2B.64"),
        _reg("R16-11", "End Daytime Headlight Section", "END DAYTIME\nHEADLIGHT SECTION", 60, 18, sec="2B.64"),

        # =====================================================================
        # MUTCD 11TH EDITION (REV. 1 / 2024 SHS) — NEW REGULATORY SIGNS
        # =====================================================================
        # Bicycle & Pedestrian / Hybrid Beacon Regulatory
        _reg("R3-7bP", "Except Bicycles (Plaque)", "EXCEPT\nBICYCLES", 24, 12,
             sec="9B.05", kw="11th edition bicycle bike turn lane plaque", ed="11th Ed. New"),
        _reg("R3-8xa", "Advance Intersection Lane Control w/ Bike Lane", "BIKE\nLANE", 36, 30,
             symbol="bike_lane_control", sec="9B.05", kw="11th edition bicycle lane control", ed="11th Ed. New"),
        _reg("R4-19", "Bicycle Passing Clearance (3 FT)", "PASS\n3 FT MIN", 30, 36,
             symbol="bike_passing", sec="9B.15", kw="11th edition bicycle passing clearance", ed="11th Ed. New"),
        _reg("R9-20", "Bicycles Allowed Use of Full Lane", "MAY USE\nFULL LANE", 30, 30,
             symbol="bike", sec="9B.14", kw="11th edition r4-11 redesignated bicycle full lane", ed="11th Ed. New"),
        _reg("R9-21", "Bicycle Use Shoulder Only", "BICYCLES\nUSE\nSHOULDER\nONLY", 30, 36,
             sec="9B.16", kw="11th edition bicycle shoulder", ed="11th Ed. New"),
        _reg("R10-12b", "Left Turn Yield to Bicycles", "LEFT TURN\nYIELD TO\nBICYCLES", 30, 36,
             symbol="bike", sec="9B.22", kw="11th edition bicycle signal yield", ed="11th Ed. New"),
        _reg("R10-14", "Emergency Vehicle Hybrid Beacon (Stop Here on Flashing Red)",
             "EMERGENCY\nSIGNAL\nSTOP HERE ON\nFLASHING RED", 36, 48,
             sec="4N.02", kw="11th edition hybrid beacon emergency", ed="11th Ed. New"),
        _reg("R10-14a", "Emergency Vehicle Hybrid Beacon (Stop on Flashing Red)",
             "EMERGENCY\nSIGNAL\nSTOP ON\nFLASHING RED", 36, 36,
             sec="4N.02", kw="11th edition hybrid beacon emergency", ed="11th Ed. New"),
        _reg("R10-14b", "Stop Here on Flashing Red (Emergency Beacon)",
             "STOP HERE\nON FLASHING\nRED", 30, 36,
             sec="4N.02", kw="11th edition hybrid beacon emergency", ed="11th Ed. New"),
        _reg("R10-23a", "Crosswalk Stop on Steady Red / Yield on Flashing Red",
             "CROSSWALK\nSTOP ON RED\nYIELD ON FLASHING\nRED AFTER STOP", 24, 36,
             sec="4J.02", kw="11th edition hawk pedestrian hybrid beacon", ed="11th Ed. New"),

        # Part-Time Shoulder Use & Priced Managed Lanes
        _reg("R3-33a", "Right (Left) Lane Must Exit", "RIGHT LANE\nMUST EXIT", 48, 36,
             sec="2B.31", fw="60 x 48", kw="11th edition lane drop exit", ed="11th Ed. New"),
        _reg("R3-44b", "Priced Managed Lane Operation (Overhead)",
             "EXPRESS LANE\nTOLL ONLY\nOR HOV 3+", 96, 60,
             sec="2G.17", fw="120 x 72", kw="11th edition priced managed lane toll hov", ed="11th Ed. New"),
        _reg("R3-51", "Part-Time Travel on Shoulder Operation",
             "PART-TIME\nTRAVEL ON\nSHOULDER\n6-9 AM", 48, 60,
             sec="2G.24", fw="60 x 72", kw="11th edition part-time shoulder use ptsu", ed="11th Ed. New"),
        _reg("R3-51aP", "No Trucks (Part-Time Shoulder Plaque)", "NO TRUCKS", 48, 18,
             sec="2G.24", fw="60 x 18", kw="11th edition part-time shoulder plaque", ed="11th Ed. New"),
        _reg("R3-51bP", "No Trucks or Buses (Part-Time Shoulder Plaque)", "NO TRUCKS\nOR BUSES", 48, 24,
             sec="2G.24", fw="60 x 24", kw="11th edition part-time shoulder plaque", ed="11th Ed. New"),
        _reg("R3-51cP", "Emergency Stopping Only Other Times (Plaque)",
             "EMERGENCY\nSTOPPING ONLY\nOTHER TIMES", 48, 24,
             sec="2G.24", fw="60 x 24", kw="11th edition part-time shoulder plaque", ed="11th Ed. New"),
        _reg("R3-51d", "Part-Time Travel on Shoulder Variable Operation",
             "PART-TIME\nTRAVEL ON\nSHOULDER\nWHEN FLASHING", 48, 60,
             sec="2G.24", fw="60 x 72", kw="11th edition part-time shoulder variable", ed="11th Ed. New"),
        _reg("R3-51e", "Part-Time Travel on Shoulder on Green Arrow",
             "PART-TIME\nTRAVEL ON\nSHOULDER\nON GREEN ARROW", 48, 60,
             sec="2G.24", fw="60 x 72", kw="11th edition part-time shoulder green arrow", ed="11th Ed. New"),
        _reg("R3-52", "Part-Time Travel on Shoulder Ends",
             "PART-TIME\nTRAVEL ON\nSHOULDER\nENDS", 48, 48,
             sec="2G.24", fw="60 x 60", kw="11th edition part-time shoulder ends", ed="11th Ed. New"),
        _reg("R3-52a", "Part-Time Travel on Shoulder Ends (Advance)",
             "PART-TIME\nTRAVEL ON\nSHOULDER ENDS\n1/2 MILE", 60, 48,
             sec="2G.24", fw="72 x 60", kw="11th edition part-time shoulder ends", ed="11th Ed. New"),

        # Movement, Exclusion, EV Parking & Distracted Driving
        _reg("R4-20", "All Traffic", "ALL\nTRAFFIC", 24, 30, symbol="arrow_right",
             sec="2B.40", kw="11th edition movement regulation", ed="11th Ed. New"),
        _reg("R4-21", "Right (Left) Turn Only", "RIGHT TURN\nONLY", 24, 30, symbol="arrow_right",
             sec="2B.40", kw="11th edition movement regulation", ed="11th Ed. New"),
        _reg("R5-2b", "No Thru Trucks", "NO THRU\nTRUCKS", 24, 30,
             sec="2B.47", fw="36 x 48", kw="11th edition exclusion commercial", ed="11th Ed. New"),
        _reg("R5-12", "No Thru Traffic", "NO THRU\nTRAFFIC", 24, 30,
             sec="2B.47", fw="36 x 48", kw="11th edition exclusion cut-through", ed="11th Ed. New"),
        _reg("R7-111", "Electric Vehicle Parking Only", "EV PARKING\nONLY", 12, 18,
             fg=COL_GREEN, border=COL_GREEN, symbol="ev_charging",
             sec="2B.54", kw="11th edition ev electric vehicle parking charging", ed="11th Ed. New"),
        _reg("R7-111a", "Electric Vehicle Charging Only", "EV CHARGING\nONLY", 12, 18,
             fg=COL_GREEN, border=COL_GREEN, symbol="ev_charging",
             sec="2B.54", kw="11th edition ev electric vehicle charging", ed="11th Ed. New"),
        _reg("R7-111b", "EV Parking While Charging Only (Time Limit)",
             "2 HR EV\nCHARGING\nONLY", 12, 18,
             fg=COL_GREEN, border=COL_GREEN, symbol="ev_charging",
             sec="2B.54", kw="11th edition ev electric vehicle time limit", ed="11th Ed. New"),
        _reg("R7-112P", "While Charging Only (EV Plaque)", "WHILE\nCHARGING\nONLY", 12, 9,
             fg=COL_GREEN, border=COL_GREEN,
             sec="2B.54", kw="11th edition ev electric vehicle plaque", ed="11th Ed. New"),
        _reg("R16-15", "No Hand-Held Phone Use By Driver", "NO HAND-HELD\nPHONE USE\nBY DRIVER", 30, 36,
             symbol="no_phone", accent=COL_RED,
             sec="2B.72", fw="48 x 60", kw="11th edition distracted driving cell phone hands-free", ed="11th Ed. New"),
        _reg("R16-15a", "No Hand-Held Phone Use (Symbol)", "HANDS-FREE\nLAW", 30, 36,
             symbol="no_phone", accent=COL_RED,
             sec="2B.72", fw="48 x 60", kw="11th edition distracted driving cell phone", ed="11th Ed. New"),

        # --- Additional FHWA Regulatory Signs (regulatory.pdf, non-metric) ---
        _reg("R1-2a", "To Oncoming Traffic (Plaque)", "TO\nONCOMING\nTRAFFIC", 24, 18, sec="2B.08", kw="yield plaque"),
        _reg("R1-3", "4-Way (Plaque)", "4-WAY", 18, 6, bg=COL_RED, fg=COL_WHITE, border=COL_WHITE, sec="2B.05", kw="stop plaque"),
        _reg("R1-5L", "Yield Here to Pedestrians (Left)", "YIELD\nHERE TO\nPEDESTRIANS", 18, 18, sec="2B.11", kw="crosswalk ped"),
        _reg("R1-5R", "Yield Here to Pedestrians (Right)", "YIELD\nHERE TO\nPEDESTRIANS", 18, 18, sec="2B.11", kw="crosswalk ped"),
        _reg("R1-5aL", "Yield Here to Pedestrians (Left, Vertical)", "YIELD\nHERE TO\nPEDESTRIANS", 18, 24, sec="2B.11", kw="crosswalk ped"),
        _reg("R1-5aR", "Yield Here to Pedestrians (Right, Vertical)", "YIELD\nHERE TO\nPEDESTRIANS", 18, 24, sec="2B.11", kw="crosswalk ped"),
        _reg("R1-6", "In-Street Pedestrian Crossing (Yield)", "STATE LAW\nYIELD TO\nPEDESTRIANS\nWITHIN\nCROSSWALK", 12, 36, sec="2B.12", kw="in-street ped crosswalk"),
        _reg("R1-6a", "In-Street Pedestrian Crossing (Stop)", "STATE LAW\nSTOP FOR\nPEDESTRIANS\nWITHIN\nCROSSWALK", 12, 36, sec="2B.12", kw="in-street ped crosswalk"),
        _reg("R2-2", "Truck Speed Limit", "TRUCKS\n40", 24, 24, sec="2B.14", kw="speed mph"),
        _reg("R2-3", "Night Speed Limit", "NIGHT\n45", 24, 24, bg=COL_BLACK, fg=COL_WHITE, border=COL_WHITE, sec="2B.15", kw="speed mph night"),
        _reg("R2-4", "Minimum Speed Limit", "MINIMUM\nSPEED\n40", 24, 30, sec="2B.16", kw="speed mph"),
        _reg("R2-4a", "Combined Speed Limit", "SPEED\nLIMIT\n55\nMINIMUM\n40", 24, 48, sec="2B.16", kw="speed mph minimum"),
        _reg("R3-1a", "No Right Turn Across Tracks (Blank-Out)", "NO RIGHT\nTURN\nACROSS\nTRACKS", 24, 30, sec="8B.08", kw="railroad light rail"),
        _reg("R3-2a", "No Left Turn Across Tracks (Blank-Out)", "NO LEFT\nTURN\nACROSS\nTRACKS", 24, 30, sec="8B.08", kw="railroad light rail"),
        _reg("R3-3", "No Turns", "NO\nTURNS", 24, 24, sec="2B.18", kw="prohibition"),
        _reg("R3-6L", "Optional Movement Lane (Left/Thru)", "LEFT\nOR THRU", 30, 36, symbol="arrow_left", sec="2B.21", kw="lane control"),
        _reg("R3-6R", "Optional Movement Lane (Right/Thru)", "RIGHT\nOR THRU", 30, 36, symbol="arrow_right", sec="2B.21", kw="lane control"),
        _reg("R3-5a", "Straight Through Only", "ONLY", 30, 36, symbol="arrow_up", sec="2B.19", kw="mandatory lane"),
        _reg("R3-5b", "Left Lane (Plaque)", "LEFT LANE", 30, 12, sec="2B.19", kw="lane plaque"),
        _reg("R3-5c", "HOV 2+ (Plaque)", "HOV 2+", 30, 12, sec="2B.19", kw="lane plaque"),
        _reg("R3-5d", "Taxi Lane (Plaque)", "TAXI LANE", 30, 12, sec="2B.19", kw="lane plaque"),
        _reg("R3-5e", "Center Lane (Plaque)", "CENTER LANE", 30, 12, sec="2B.19", kw="lane plaque"),
        _reg("R3-5f", "Right Lane (Plaque)", "RIGHT LANE", 30, 12, sec="2B.19", kw="lane plaque"),
        _reg("R3-5g", "Bus Lane (Plaque)", "BUS LANE", 30, 12, sec="2B.19", kw="lane plaque"),
        _reg("R3-8", "Advance Intersection Lane Control (2-Lane)", "LEFT ONLY\nTHRU", 30, 30, sec="2B.22", kw="lane control"),
        _reg("R3-8a", "Advance Intersection Lane Control (3-Lane)", "LEFT ONLY\nLEFT/THRU\nTHRU ONLY", 48, 30, sec="2B.22", kw="lane control"),
        _reg("R3-8b", "Advance Intersection Lane Control (3-Lane All Only)", "LEFT ONLY\nTHRU ONLY\nRIGHT ONLY", 48, 30, sec="2B.22", kw="lane control"),
        _reg("R3-9a", "Two-Way Left Turn Only (Overhead)", "ONLY", 30, 36, symbol="two_way_left_only", sec="2B.24", kw="center turn lane"),
        _reg("R3-9b", "Two-Way Left Turn Only (Post-Mounted)", "CENTER\nLANE\nONLY", 24, 36, symbol="two_way_left_center", sec="2B.24", kw="center turn lane"),
        _reg("R3-9d", "Reversible Lane Control (Time)", "CENTER LANE\n7-9 AM\n4-6 PM", 36, 48, sec="2B.26", kw="reversible lane"),
        _reg("R3-9f", "Do Not Use Center Lane", "DO NOT\nUSE\nCENTER\nLANE", 36, 48, sec="2B.26", kw="reversible lane"),
        _reg("R3-9g", "End Reverse Lane", "END\nREVERSE\nLANE\n400 FEET", 48, 36, sec="2B.26", kw="reversible lane"),
        _reg("R3-9h", "Begin Reverse Lane", "BEGIN\nREVERSE\nLANE\n400 FEET", 48, 36, sec="2B.26", kw="reversible lane"),
        _reg("R3-9i", "End Reverse Lane (Overhead)", "END\nREVERSE\nLANE\nONLY", 36, 48, sec="2B.26", kw="reversible lane"),
        _reg("R3-10", "Preferential Lane Ahead (HOV 2+)", "HOV 2+\nONLY\nAHEAD", 30, 42, sec="2G.03", kw="hov preferential"),
        _reg("R3-10a", "Preferential Lane Ahead (Bus)", "BUS\nLANE\nAHEAD", 30, 42, sec="2G.03", kw="bus preferential"),
        _reg("R3-10b", "Preferential Lane Ahead (HOV 2+ Time)", "HOV 2+\nONLY\n6AM-9AM\nMON-FRI", 30, 42, sec="2G.03", kw="hov preferential"),
        _reg("R3-11", "Preferential Lane (HOV 2+ Only)", "HOV 2+\nONLY\n24 HOURS", 30, 42, sec="2G.03", kw="hov preferential"),
        _reg("R3-11a", "Preferential Lane (Bus Only)", "BUSES\nONLY", 30, 42, sec="2G.03", kw="bus preferential"),
        _reg("R3-11b", "Preferential Lane (HOV 2+ Left Lane)", "LEFT LANE\nHOV 2+\nONLY", 30, 42, sec="2G.03", kw="hov preferential"),
        _reg("R3-11c", "Preferential Lane (HOV 2+ Right Lane)", "RIGHT LANE\nHOV 2+\nONLY", 30, 42, sec="2G.03", kw="hov preferential"),
        _reg("R3-12", "Preferential Lane Ends (HOV 2+)", "HOV 2+\nLANE\nENDS", 30, 42, sec="2G.07", kw="hov ends"),
        _reg("R3-12a", "Preferential Lane Ends (HOV 1/2 Mile)", "HOV\nLANE\nENDS\n1/2 MILE", 30, 42, sec="2G.07", kw="hov ends"),
        _reg("R3-12b", "Preferential Lane Ends (HOV)", "HOV\nLANE\nENDS", 30, 42, sec="2G.07", kw="hov ends"),
        _reg("R3-13", "Preferential Lane Ahead (Overhead HOV 2+)", "HOV 2+\nONLY\nAHEAD", 66, 36, sec="2G.04", kw="hov overhead"),
        _reg("R3-13a", "Preferential Lane Ahead (Overhead HOV 2+ Time)", "HOV 2+\nONLY\n6AM-9AM MON-FRI", 66, 36, sec="2G.04", kw="hov overhead"),
        _reg("R3-14", "Preferential Lane Operation (Overhead HOV 2+)", "HOV 2+\nONLY\n6AM-9AM\nMON-FRI", 72, 60, sec="2G.05", kw="hov overhead"),
        _reg("R3-14a", "Preferential Lane Operation (Overhead Buses)", "BUSES AND\nHOV 2+\nONLY", 72, 60, sec="2G.05", kw="hov overhead"),
        _reg("R3-14b", "Preferential Lane Operation (Overhead Schedule)", "HOV 2+\n6AM-9AM\nMON-FRI", 72, 60, sec="2G.05", kw="hov overhead"),
        _reg("R3-15", "Preferential Lane Ends (Overhead HOV)", "HOV\nLANE\nENDS", 66, 36, sec="2G.07", kw="hov overhead"),
        _reg("R3-15a", "Preferential Lane Ends (Overhead HOV 1/2 Mile)", "HOV\nLANE\nENDS 1/2 MILE", 66, 36, sec="2G.07", kw="hov overhead"),
        _reg("R3-17", "Bike Lane", "BIKE LANE", 30, 24, symbol="bike", sec="9B.04", kw="bicycle lane"),
        _reg("R3-17a", "Bike Lane Ahead (Plaque)", "AHEAD", 30, 12, sec="9B.04", kw="bicycle plaque"),
        _reg("R3-17b", "Bike Lane Ends (Plaque)", "ENDS", 30, 12, sec="9B.04", kw="bicycle plaque"),
        _reg("R3-18", "No U-Turn or Left Turn", "", 24, 24, symbol="no_u_left", accent=COL_RED, sec="2B.18", kw="prohibition"),
        _reg("R4-3", "Slower Traffic Keep Right", "SLOWER\nTRAFFIC\nKEEP\nRIGHT", 24, 30, sec="2B.30", kw="passing lane"),
        _reg("R4-4", "Begin Right Turn Lane Yield to Bikes", "BEGIN\nRIGHT TURN LANE\nYIELD TO BIKES", 36, 30, sec="9B.05", kw="bicycle turn lane"),
        _reg("R4-5", "Trucks Use Right Lane", "TRUCKS\nUSE\nRIGHT\nLANE", 24, 30, sec="2B.31", kw="truck lane"),
        _reg("R4-6", "Truck Lane (Distance)", "TRUCK\nLANE\n500 FEET", 24, 30, sec="2B.31", kw="truck lane"),
        _reg("R4-7a", "Keep Right (Horizontal Arrow)", "KEEP\nRIGHT", 18, 24, symbol="arrow_right", sec="2B.32", kw="median"),
        _reg("R4-7b", "Keep Right (30-Deg Arrow)", "KEEP\nRIGHT", 18, 24, symbol="arrow_right", sec="2B.32", kw="median"),
        _reg("R4-8", "Keep Left (Symbol)", "KEEP\nLEFT", 24, 30, symbol="keep_left", sec="2B.32", kw="median"),
        _reg("R4-10", "Runaway Vehicles Only", "RUNAWAY\nVEHICLES\nONLY", 48, 48, sec="2B.34", kw="truck escape ramp"),
        _reg("R5-1b", "Bicycle Wrong Way", "WRONG\nWAY", 12, 18, bg=COL_RED, fg=COL_WHITE, border=COL_WHITE, sec="9B.07", kw="bicycle wrong way"),
        _reg("R5-2a", "No Trucks (Word)", "NO\nTRUCKS", 24, 24, sec="2B.39", kw="commercial vehicle"),
        _reg("R5-3", "No Motor Vehicles", "NO MOTOR\nVEHICLES", 24, 24, sec="2B.39", kw="exclusion"),
        _reg("R5-4", "Commercial Vehicles Excluded", "COMMERCIAL\nVEHICLES\nEXCLUDED", 24, 30, sec="2B.39", kw="truck exclusion"),
        _reg("R5-5", "Vehicles With Lugs Prohibited", "VEHICLES\nWITH LUGS\nPROHIBITED", 24, 30, sec="2B.39", kw="exclusion"),
        _reg("R5-6", "No Bicycles", "", 24, 24, symbol="no_bike", accent=COL_RED, sec="9B.08", kw="bicycle prohibited"),
        _reg("R5-7", "Non-Motorized Traffic Prohibited", "NON-MOTORIZED\nTRAFFIC\nPROHIBITED", 30, 24, sec="2B.39", kw="freeway exclusion"),
        _reg("R5-8", "Motor-Driven Cycles Prohibited", "MOTOR-DRIVEN\nCYCLES\nPROHIBITED", 30, 24, sec="2B.39", kw="freeway exclusion"),
        _reg("R5-10a", "Pedestrians Bicycles Motor-Driven Cycles Prohibited", "PEDESTRIANS\nBICYCLES\nMOTOR-DRIVEN\nCYCLES\nPROHIBITED", 30, 36, sec="2B.39", kw="freeway exclusion"),
        _reg("R5-10c", "Pedestrians Prohibited", "PEDESTRIANS\nPROHIBITED", 24, 12, sec="2B.39", kw="freeway exclusion"),
        _reg("R6-3", "Divided Highway Crossing (4-Leg)", "DIVIDED\nHIGHWAY", 24, 18, sec="2B.42", kw="median crossing"),
        _reg("R6-3a", "Divided Highway Crossing (T-Intersection)", "DIVIDED\nHIGHWAY", 24, 18, sec="2B.42", kw="median crossing"),
        _reg("R7-2", "No Parking (Time)", "NO\nPARKING\n8:30 AM\nTO 5:30 PM", 12, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking"),
        _reg("R7-2a", "No Parking (Time, Symbol)", "NO\nPARKING\n8:30 AM\nTO 5:30 PM", 12, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking"),
        _reg("R7-3", "No Parking Except Sundays & Holidays", "NO\nPARKING\nEXCEPT\nSUNDAYS AND\nHOLIDAYS", 12, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking"),
        _reg("R7-4", "No Standing Any Time", "NO\nSTANDING\nANY TIME", 12, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking standing"),
        _reg("R7-5", "One Hour Parking", "ONE HOUR\nPARKING\n9 AM - 7 PM", 12, 18, fg=COL_GREEN, border=COL_GREEN, sec="2B.46", kw="parking time limit"),
        _reg("R7-6", "No Parking Loading Zone", "NO\nPARKING\nLOADING\nZONE", 12, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking loading"),
        _reg("R7-7", "No Parking Bus Stop", "NO\nPARKING\nBUS STOP", 12, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking bus"),
        _reg("R7-8", "Reserved Parking (Accessible)", "RESERVED\nPARKING", 12, 18, fg=COL_GREEN, border=COL_GREEN, symbol="wheelchair", sec="2B.46", kw="handicap ada accessible"),
        _reg("R7-8a", "Van Accessible (Plaque)", "VAN\nACCESSIBLE", 12, 6, fg=COL_GREEN, border=COL_GREEN, sec="2B.46", kw="handicap ada plaque"),
        _reg("R7-8b", "Van Accessible (Arrow Plaque)", "VAN ACCESSIBLE", 12, 6, fg=COL_GREEN, border=COL_GREEN, symbol="arrow_right", sec="2B.46", kw="handicap ada plaque"),
        _reg("R7-9", "No Parking Bike Lane", "NO\nPARKING\nBIKE LANE", 12, 18, fg=COL_RED, border=COL_RED, sec="9B.10", kw="bicycle parking"),
        _reg("R7-9a", "No Parking Bike Lane (Symbol)", "BIKE\nLANE", 12, 18, symbol="no_parking_top", accent=COL_RED, sec="9B.10", kw="bicycle parking"),
        _reg("R7-107", "No Parking Bus Stop (Logo)", "NO\nPARKING\nBUS STOP", 12, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking transit"),
        _reg("R7-107a", "No Parking Bus Stop (Symbol)", "BUS STOP", 12, 30, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking transit"),
        _reg("R7-108", "2 Hour Parking (Time)", "2 HR\nPARKING\n8:30 AM\nTO 5:30 PM", 12, 18, fg=COL_GREEN, border=COL_GREEN, sec="2B.46", kw="parking time limit"),
        _reg("R7-200", "No Parking / Time Limit Combination", "NO PARKING\nANY TIME /\n1 HR PARKING", 24, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking combo"),
        _reg("R7-201", "Tow-Away Zone (Plaque)", "TOW-AWAY\nZONE", 12, 6, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking tow plaque"),
        _reg("R7-201a", "Tow-Away Zone (Symbol Plaque)", "TOW-AWAY\nZONE", 12, 6, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking tow plaque"),
        _reg("R7-202", "This Side of Sign (Plaque)", "THIS SIDE\nOF SIGN", 12, 6, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking plaque"),
        _reg("R7-203", "Emergency Snow Route", "EMERGENCY\nSNOW ROUTE\nNO PARKING\nIF OVER 2 IN.", 18, 24, fg=COL_RED, border=COL_RED, sec="2B.46", kw="snow parking"),
        _reg("R8-1", "No Parking on Pavement", "NO\nPARKING\nON\nPAVEMENT", 24, 30, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking rural"),
        _reg("R8-2", "No Parking Except on Shoulder", "NO\nPARKING\nEXCEPT ON\nSHOULDER", 24, 30, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking rural"),
        _reg("R8-3a", "No Parking (Word)", "NO\nPARKING", 24, 30, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking"),
        _reg("R8-3b", "No Parking Time/Day Plaque", "EXCEPT\nSUNDAYS &\nHOLIDAYS", 24, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking plaque"),
        _reg("R8-3c", "On Pavement (Plaque)", "ON\nPAVEMENT", 24, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking plaque"),
        _reg("R8-3d", "On Bridge (Plaque)", "ON\nBRIDGE", 24, 18, fg=COL_RED, border=COL_RED, sec="2B.46", kw="parking plaque"),
        _reg("R8-10", "Stop Here When Flashing", "STOP\nHERE\nWHEN\nFLASHING", 24, 36, sec="8B.11", kw="railroad signal"),
        _reg("R9-1", "Walk on Left Facing Traffic", "WALK\nON LEFT\nFACING\nTRAFFIC", 18, 24, sec="2B.51", kw="pedestrian"),
        _reg("R9-2", "Cross Only at Crosswalks", "CROSS\nONLY AT\nCROSS\nWALKS", 12, 18, sec="2B.51", kw="pedestrian"),
        _reg("R9-3", "No Pedestrian Crossing (Word)", "NO\nPEDESTRIAN\nCROSSING", 18, 18, sec="2B.51", kw="pedestrian"),
        _reg("R9-3a", "No Pedestrian Crossing (Symbol)", "", 18, 18, symbol="no_ped", accent=COL_RED, sec="2B.51", kw="pedestrian prohibited"),
        _reg("R9-3b", "Use Crosswalk (Plaque)", "USE\nCROSSWALK", 18, 12, sec="2B.51", kw="pedestrian plaque"),
        _reg("R9-3c", "Ride With Traffic", "RIDE WITH\nTRAFFIC", 12, 18, symbol="bike", sec="9B.06", kw="bicycle"),
        _reg("R9-4", "No Hitchhiking (Word)", "NO\nHITCH\nHIKING", 18, 24, sec="2B.51", kw="pedestrian"),
        _reg("R9-4a", "No Hitchhiking (Symbol)", "NO HITCH\nHIKING", 18, 18, accent=COL_RED, sec="2B.51", kw="pedestrian"),
        _reg("R9-5", "Use Ped Signal (Bicycle)", "USE PED\nSIGNAL", 12, 18, symbol="bike", sec="9B.11", kw="bicycle signal"),
        _reg("R9-6", "Bicyclists Yield to Pedestrians", "YIELD\nTO PEDS", 12, 18, symbol="bike", sec="9B.12", kw="bicycle ped"),
        _reg("R9-7", "Shared-Use Path Restriction (Keep Left/Right)", "KEEP\nLEFT / RIGHT", 12, 18, sec="9B.12", kw="bicycle ped path"),
        _reg("R10-1", "Cross on Green Light Only", "CROSS\nON GREEN\nLIGHT\nONLY", 12, 18, sec="2B.52", kw="pedestrian signal"),
        _reg("R10-2a", "Cross Only on Walk Signal", "CROSS\nONLY ON\nWALK\nSIGNAL", 9, 12, sec="2B.52", kw="pedestrian signal"),
        _reg("R10-3", "Push Button for Green Light", "PUSH\nBUTTON\nFOR\nGREEN\nLIGHT", 9, 12, sec="2B.52", kw="pedestrian signal"),
        _reg("R10-3a", "Push Button for Walk Signal", "PUSH\nBUTTON\nFOR\nWALK\nSIGNAL", 9, 12, sec="2B.52", kw="pedestrian signal"),
        _reg("R10-4", "Push Button for Green Light (Wait)", "TO CROSS\nSTREET\nPUSH BUTTON\nWAIT FOR\nGREEN LIGHT", 9, 12, sec="2B.52", kw="pedestrian signal"),
        _reg("R10-4a", "Push Button for Walk Signal (Wait)", "TO CROSS\nSTREET\nPUSH BUTTON\nWAIT FOR\nWALK SIGNAL", 9, 12, sec="2B.52", kw="pedestrian signal"),
        _reg("R10-3b", "Push Button to Cross (Symbol)", "PUSH BUTTON\nTO CROSS", 9, 12, symbol="ped_push_cross", sec="2B.52", kw="pedestrian signal"),
        _reg("R10-3c", "Push Button to Cross (Word/Symbol)", "PUSH BUTTON\nFOR WALK\nSTART / STOP", 9, 15, symbol="ped_push_cross", sec="2B.52", kw="pedestrian signal"),
        _reg("R10-3d", "Push Button to Cross (Flashing/Steady)", "PUSH BUTTON\nFLASH: FINISH\nSTEADY: STOP", 9, 15, symbol="ped_push_cross", sec="2B.52", kw="pedestrian signal"),
        _reg("R10-3e", "Push Button to Cross (Countdown)", "PUSH BUTTON\nCOUNTDOWN\nTO FINISH", 9, 15, symbol="ped_push_cross", sec="2B.52", kw="pedestrian signal"),
        _reg("R10-4b", "Push Button for Walk (Symbol)", "PUSH BUTTON\nFOR", 9, 12, symbol="ped_push_walk", sec="2B.52", kw="pedestrian signal"),
        _reg("R10-5", "Left on Green Arrow Only", "LEFT ON\nGREEN\nARROW\nONLY", 24, 30, sec="2B.53", kw="signal left turn"),
        _reg("R10-6a", "Stop Here on Red (Diagonal Arrow)", "STOP\nHERE ON\nRED", 24, 30, sec="2B.53", kw="signal"),
        _reg("R10-8", "Use Lane With Green Arrow", "USE LANE\nWITH GREEN\nARROW", 36, 42, sec="2B.53", kw="signal lane"),
        _reg("R10-11b", "No Turn on Red (Square)", "NO TURN\nON RED", 36, 36, sec="2B.54", kw="signal"),
        _reg("R10-16", "U-Turn Yield to Right Turn", "U-TURN\nYIELD TO\nRIGHT\nTURN", 30, 36, sec="2B.53", kw="signal u-turn"),
        _reg("R10-20a", "No Turn on Red Time (3-Line Plaque)", "MON - FRI\n7-9 AM\n4-7 PM", 24, 24, sec="2B.54", kw="signal time plaque"),
        _reg("R10-20a (2-Line)", "No Turn on Red Time (2-Line Plaque)", "SUNDAY\n7-11 AM", 24, 18, sec="2B.54", kw="signal time plaque"),
        _reg("R10-21", "Left Turn Yield on Green (Protected)", "LEFT TURN\nYIELD\nON GREEN", 24, 30, sec="2B.53", kw="signal"),
        _reg("R10-22", "Bicycle Signal Actuation", "WAIT ON\nGREEN\nTO REQUEST\nSIGNAL", 12, 18, symbol="bike", sec="9B.13", kw="bicycle signal"),
        _reg("R11-1", "Keep Off Median", "KEEP OFF\nMEDIAN", 24, 30, sec="2B.57", kw="median"),
        _reg("R15-5", "Light Rail Do Not Pass", "DO NOT\nPASS\nTRAIN", 24, 30, sec="8B.24", kw="light rail transit"),
        _reg("R15-5a", "Do Not Pass Stopped Train", "DO NOT\nPASS\nSTOPPED\nTRAIN", 24, 30, sec="8B.24", kw="light rail transit"),
        _reg("R15-6", "Do Not Drive on Tracks (Symbol)", "DO NOT\nDRIVE ON\nTRACKS", 24, 24, accent=COL_RED, sec="8B.25", kw="light rail transit"),
        _reg("R15-7", "Light Rail Divided Highway Crossing (T)", "DIVIDED\nHIGHWAY\nLRT", 24, 24, sec="8B.26", kw="light rail crossing"),
        _reg("R15-7a", "Light Rail Divided Highway Crossing (T-Right)", "DIVIDED\nHIGHWAY\nLRT", 24, 24, sec="8B.26", kw="light rail crossing"),
        _reg("R16-1", "Buckle Up Seat Belt", "BUCKLE UP\nSTATE LAW", 18, 24, sec="2B.66", kw="seatbelt"),

        # =====================================================================
        # MUTCD WARNING SIGNS (Chart Right - Yellow)
        # =====================================================================
        _warn("W1-1L", "Left Turn", "", 36, 36, symbol="turn_left", sec="2C.07", kw="horizontal alignment"),
        _warn("W1-1R", "Right Turn", "", 36, 36, symbol="turn_right", sec="2C.07", kw="horizontal alignment"),
        _warn("W1-2L", "Left Curve", "", 36, 36, symbol="curve_left", sec="2C.07", kw="horizontal alignment"),
        _warn("W1-2R", "Right Curve", "", 36, 36, symbol="curve_right", sec="2C.07", kw="horizontal alignment"),
        _warn("W1-4L", "Reverse Curve (Left)", "", 36, 36, symbol="reverse_curve_left", sec="2C.07"),
        _warn("W1-4R", "Reverse Curve (Right)", "", 36, 36, symbol="reverse_curve_right", sec="2C.07"),
        _warn("W1-6", "One-Direction Large Arrow", "", 48, 24, shape="rect", symbol="arrow_right", sec="2C.12", fw="60 x 30"),
        _warn("W1-7", "Two-Direction Large Arrow", "", 48, 24, shape="rect", symbol="double_arrow_horiz", sec="2C.12"),
        _warn("W1-8", "Chevron Alignment", "", 18, 24, shape="rect", symbol="chevron", sec="2C.09", fw="36 x 48"),
        _warn("W2-1", "Cross Road", "", 36, 36, symbol="cross_road", sec="2C.46", kw="intersection"),
        _warn("W2-2", "Side Road", "", 36, 36, symbol="side_road", sec="2C.46", kw="intersection"),
        _warn("W2-4", "T-Intersection", "", 36, 36, symbol="t_intersection", sec="2C.46"),
        _warn("W2-5", "Y-Intersection", "", 36, 36, symbol="y_intersection", sec="2C.46"),
        _warn("W2-6", "Circular Intersection", "", 36, 36, symbol="roundabout", sec="2C.46", kw="roundabout"),
        _warn("W3-1", "Stop Ahead", "", 36, 36, symbol="stop_ahead", accent=COL_RED, sec="2C.36"),
        _warn("W3-2", "Yield Ahead", "", 36, 36, symbol="yield_ahead", accent=COL_RED, sec="2C.36"),
        _warn("W3-3", "Signal Ahead", "", 36, 36, symbol="signal", sec="2C.36", kw="traffic light"),
        _warn("W3-4", "Be Prepared to Stop", "BE\nPREPARED\nTO STOP", 36, 36, sec="2C.36"),
        _warn("W3-5", "Reduced Speed Limit Ahead", "REDUCED\nSPEED\nAHEAD", 36, 36, sec="2C.38"),
        _warn("W4-1", "Merging Traffic", "", 36, 36, symbol="merge_right", sec="2C.40"),
        _warn("W4-2", "Lane Ends", "", 36, 36, symbol="lane_ends", sec="2C.42"),
        _warn("W4-3", "Added Lane", "", 36, 36, symbol="added_lane", sec="2C.41"),
        _warn("W5-1", "Road Narrows", "ROAD\nNARROWS", 36, 36, sec="2C.19"),
        _warn("W5-2", "Narrow Bridge", "NARROW\nBRIDGE", 36, 36, sec="2C.20"),
        _warn("W5-3", "One Lane Bridge", "ONE LANE\nBRIDGE", 36, 36, sec="2C.21"),
        _warn("W6-1", "Divided Highway", "", 36, 36, symbol="divided_hwy", sec="2C.23"),
        _warn("W6-2", "Divided Highway Ends", "", 36, 36, symbol="divided_hwy_ends", sec="2C.24"),
        _warn("W6-3", "Two-Way Traffic", "", 36, 36, symbol="two_way", sec="2C.44"),
        _warn("W7-1", "Hill (Grade)", "", 36, 36, symbol="truck", sec="2C.16"),
        _warn("W8-1", "Bump", "BUMP", 36, 36, sec="2C.28"),
        _warn("W8-2", "Dip", "DIP", 36, 36, sec="2C.29"),
        _warn("W8-3", "Pavement Ends", "PAVEMENT\nENDS", 36, 36, sec="2C.30"),
        _warn("W8-5", "Slippery When Wet", "SLIPPERY\nWHEN WET", 36, 36, sec="2C.32"),
        _warn("W8-8", "Rough Road", "ROUGH\nROAD", 36, 36, sec="2C.32"),
        _warn("W10-1", "Grade Crossing Advance", "R R", 36, 36, shape="circle", symbol="rr", sec="8B.06", fw="48 dia."),
        _warn("W11-1", "Bicycle Warning", "", 36, 36, symbol="bike", sec="2C.49"),
        _warn("W11-2", "Pedestrian Crossing", "", 36, 36, symbol="ped", sec="2C.50"),
        _warn("W11-3", "Deer Crossing", "", 36, 36, symbol="deer", sec="2C.50"),
        _warn("W11-10", "Truck Crossing", "", 36, 36, symbol="truck", sec="2C.49", kw="trucks heavy vehicles"),
        _warn("W12-1", "Double Arrow", "", 36, 36, symbol="double_arrow", sec="2C.25"),
        _warn("W12-2", "Low Clearance", "13'-6\"", 36, 36, symbol="low_clearance", sec="2C.27"),
        _warn("W13-1P", "Advisory Speed (Plaque)", "35\nMPH", 24, 24, shape="rect", sec="2C.08", fw="30 x 30"),
        _warn("W14-1", "Dead End", "DEAD\nEND", 30, 30, sec="2C.26"),
        _warn("W14-2", "No Outlet", "NO\nOUTLET", 30, 30, sec="2C.26"),
        _warn("W14-3", "No Passing Zone (Pennant)", "NO PASSING\nZONE", 48, 36, shape="pennant", sec="2C.45", fw="64 x 48"),

        # =====================================================================
        # MUTCD 11TH EDITION (REV. 1 / 2024 SHS) — NEW WARNING SIGNS & PLAQUES
        # =====================================================================
        _warn("W2-3a", "Oblique Side Road (Acute)", "", 36, 36,
              symbol="side_road_acute", sec="2C.46", kw="11th edition intersection acute oblique", ed="11th Ed. New"),
        _warn("W2-10", "Traffic Entering When Flashing", "TRAFFIC\nENTERING\nWHEN FLASHING", 36, 36,
              sec="2C.47", kw="11th edition active intersection warning flashing", ed="11th Ed. New"),
        _warn("W2-11", "Traffic Approaching When Flashing", "TRAFFIC\nAPPROACHING\nWHEN FLASHING", 36, 36,
              sec="2C.47", kw="11th edition active intersection warning flashing", ed="11th Ed. New"),
        _warn("W4-8", "Dual Lanes Merge to Center (Symbol)", "", 36, 36,
              symbol="dual_merge_center", sec="2C.45", kw="11th edition dual lanes merge center", ed="11th Ed. New"),
        _warn("W9-4", "Dual Lanes Merge to Center (Advance)", "LANES\nMERGE TO\nCENTER", 36, 36,
              sec="2C.45", kw="11th edition dual lanes merge center advance", ed="11th Ed. New"),
        _warn("W5-2a", "Narrow Underpass", "NARROW\nUNDERPASS", 36, 36,
              sec="2C.24", kw="11th edition underpass clearance narrow", ed="11th Ed. New"),
        _warn("W5-3a", "One Lane Underpass", "ONE LANE\nUNDERPASS", 36, 36,
              sec="2C.25", kw="11th edition underpass single lane", ed="11th Ed. New"),
        _warn("W6-5", "Two-Way Traffic on Three-Lane Roadway (2L/1R)", "", 36, 36,
              symbol="two_way_3lane", sec="2C.51", kw="11th edition three lane two-way", ed="11th Ed. New"),
        _warn("W6-5a", "Two-Way Traffic on Three-Lane Roadway (1L/2R)", "", 36, 36,
              symbol="two_way_3lane_r", sec="2C.51", kw="11th edition three lane two-way", ed="11th Ed. New"),
        _warn("W9-5", "Bicycle Lane Merge / Transition", "BIKE LANE\nMERGE", 36, 36,
              symbol="bike", sec="9C.07", kw="11th edition bicycle bike lane merge transition", ed="11th Ed. New"),
        _warn("W9-5a", "Bicycle Lane Ends / Transition", "BIKE LANE\nENDS", 36, 36,
              symbol="bike", sec="9C.07", kw="11th edition bicycle bike lane ends transition", ed="11th Ed. New"),
        _warn("W13-20", "Vehicle Speed Feedback Sign", "YOUR SPEED\n35", 30, 36,
              shape="rect", symbol="speed_feedback", sec="2C.13", fw="48 x 60",
              kw="11th edition radar speed feedback electronic", ed="11th Ed. New"),
        _warn("W13-20aP (MUTCD)", "Vehicle Speed Feedback (Plaque)", "YOUR SPEED\n35 MPH", 24, 24,
              shape="rect", bg=COL_WHITE, symbol="speed_feedback", sec="2B.21", fw="36 x 36",
              kw="11th edition radar speed feedback plaque", ed="11th Ed. New"),
        _warn("W18-1", "No Traffic Signs", "NO\nTRAFFIC\nSIGNS", 30, 30,
              sec="2C.66", fw="36 x 36", kw="11th edition low volume rural road", ed="11th Ed. New"),

        # =====================================================================
        # MUTCD TEMPORARY TRAFFIC CONTROL (Chart Right - Orange)
        # =====================================================================
        _ttc("W20-1", "Road Work Ahead", "ROAD\nWORK\nAHEAD", 48, 48, sec="6H.03", kw="construction advance"),
        _ttc("W20-2", "Detour Ahead", "DETOUR\nAHEAD", 36, 36, sec="6H.04", kw="detour advance"),
        _ttc("W20-3", "Road Closed Ahead", "ROAD\nCLOSED\nAHEAD", 36, 36, sec="6H.05", kw="closure advance"),
        _ttc("W20-4", "One Lane Road Ahead", "ONE LANE\nROAD\nAHEAD", 36, 36, sec="6H.06", kw="closure advance"),
        _ttc("W20-5L", "Left Lane Closed Ahead", "LEFT LANE\nCLOSED\nAHEAD", 36, 36, sec="6H.07", kw="closure"),
        _ttc("W20-5R", "Right Lane Closed Ahead", "RIGHT LANE\nCLOSED\nAHEAD", 36, 36, sec="6H.07", kw="closure"),
        _ttc("W20-5a", "Right Two Lanes Closed", "RIGHT TWO\nLANES\nCLOSED", 36, 36, sec="6H.07", kw="closure"),
        _ttc("W20-7", "Flagger (Symbol)", "", 36, 36, symbol="flagger", sec="6H.15", kw="flagman advance"),
        _ttc("W21-1", "Workers (Symbol)", "", 48, 48, symbol="workers", sec="6H.18", kw="men working"),
        _ttc("W21-2", "Fresh Oil / Tar", "FRESH\nTAR", 48, 48, sec="6H.19"),
        _ttc("W21-3", "Road Machinery Ahead", "ROAD\nMACHINERY\nAHEAD", 48, 48, sec="6H.20"),
        _ttc("W21-5", "Shoulder Work", "SHOULDER\nWORK", 48, 48, sec="6H.22"),
        _ttc("W21-5a", "Right Shoulder Closed", "RIGHT\nSHOULDER\nCLOSED", 48, 48, sec="6H.22"),
        _ttc("W21-5b", "Right Shoulder Closed Ahead", "RIGHT\nSHOULDER\nCLOSED AHEAD", 48, 48, sec="6H.22"),
        _ttc("W21-7", "Utility Work Ahead", "UTILITY\nWORK\nAHEAD", 48, 48, sec="6H.24"),
        _ttc("W22-1", "Blasting Zone Ahead", "BLASTING\nZONE\nAHEAD", 36, 36, sec="6H.25"),
        _ttc("W22-3", "End Blasting Zone", "END\nBLASTING\nZONE", 36, 30, shape="rect", sec="6H.25", fw="42 x 36"),
        _ttc("W23-2", "New Traffic Pattern Ahead", "NEW\nTRAFFIC\nPATTERN\nAHEAD", 48, 48, sec="6H.14"),
        _ttc("W24-1", "Double Reverse Curve", "", 48, 48, symbol="reverse_curve_right", sec="6H.31", mn="30 x 30"),
        _ttc("W11-10 (TTC)", "Trucks (Work Zone)", "", 48, 48, symbol="truck", sec="6H.21", kw="trucks orange"),
        _ttc("W8-4 (TTC)", "Soft Shoulder", "SOFT\nSHOULDER", 48, 48, sec="6H.26"),
        _ttc("W8-9 (TTC)", "Low Shoulder", "LOW\nSHOULDER", 48, 48, sec="6H.26"),
        _ttc("W8-11 (TTC)", "Uneven Lanes", "UNEVEN\nLANES", 48, 48, sec="6H.27"),
        _ttc("W8-12 (TTC)", "No Center Line", "NO\nCENTER\nLINE", 48, 48, sec="6H.29"),
        _ttc("W8-15 (TTC)", "Grooved Pavement", "GROOVED\nPAVEMENT", 48, 48, sec="6H.01"),
        _ttc("W8-17 (TTC)", "Shoulder Drop-Off", "SHOULDER\nDROP-OFF", 48, 48, sec="6H.26"),
        _ttc("W8-24 (TTC)", "Steel Plate Ahead", "STEEL\nPLATE\nAHEAD", 48, 48, sec="6H.28"),
        _ttc("G20-1", "Road Work Next XX Miles", "ROAD WORK\nNEXT 5 MILES", 36, 18, shape="rect", sec="6H.35", fw="48 x 24"),
        _ttc("G20-2", "End Road Work", "END\nROAD WORK", 48, 24, shape="rect", sec="6H.36", fw="48 x 24", mn="36 x 18"),
        _ttc("G20-4", "Pilot Car Follow Me", "PILOT CAR\nFOLLOW ME", 36, 18, shape="rect", sec="6H.37"),
        _ttc("G20-5aP", "Work Zone (Plaque)", "WORK\nZONE", 36, 24, shape="rect", sec="6G.08", fw="48 x 36"),
        _ttc("E5-2", "Exit Open", "EXIT\nOPEN", 48, 36, shape="rect", sec="6H.12", fw="48 x 36"),
        _ttc("E5-2a", "Exit Closed", "EXIT\nCLOSED", 48, 36, shape="rect", sec="6H.12", fw="48 x 36"),
        _ttc("E5-3", "Exit Only", "EXIT\nONLY", 48, 36, shape="rect", sec="6H.13", fw="48 x 36"),
        _ttc("M4-8P", "Detour (Plaque)", "DETOUR", 24, 12, shape="rect", sec="6I.02", fw="30 x 15"),
        _ttc("M4-8a", "End Detour", "END\nDETOUR", 24, 18, shape="rect", sec="6I.02", fw="24 x 18"),
        _ttc("M4-9L", "Detour (Left Arrow)", "DETOUR", 36, 30, shape="rect", symbol="arrow_left", sec="6I.02", fw="48 x 36"),
        _ttc("M4-9R", "Detour (Right Arrow)", "DETOUR", 36, 30, shape="rect", symbol="arrow_right", sec="6I.02", fw="48 x 36"),
        _ttc("M4-10L", "Detour Arrow (Left)", "DETOUR", 48, 18, shape="rect", symbol="arrow_left", sec="6I.02"),
        _ttc("M4-10R", "Detour Arrow (Right)", "DETOUR", 48, 18, shape="rect", symbol="arrow_right", sec="6I.02"),

        # =====================================================================
        # MUTCD SCHOOL AREA SIGNS (Chart Right - Fluorescent Yellow-Green)
        # =====================================================================
        _school("S1-1", "School Crossing", "", 36, 36, shape="pentagon", symbol="school_ped", sec="7B.08", kw="children"),
        _school("S3-1", "School Bus Stop Ahead", "SCHOOL BUS\nSTOP AHEAD", 36, 36, shape="diamond", sec="7B.13"),
        _school("S4-3P", "School (Plaque)", "SCHOOL", 24, 8, shape="rect", sec="7B.09"),
        _school("S4-5", "Reduced School Speed Ahead", "SCHOOL\nSPEED LIMIT\nAHEAD", 36, 36, shape="diamond", sec="7B.16"),
        _school("S5-1", "School Speed Limit 25", "SCHOOL\nSPEED\nLIMIT 25", 24, 48, shape="rect", sec="7B.15"),
        _school("S5-2", "End School Zone", "END\nSCHOOL\nZONE", 24, 30, shape="rect", bg=COL_WHITE, sec="7B.15"),
        _school("W16-7P", "Diagonal Down Arrow (Plaque)", "", 24, 12, shape="rect", symbol="arrow_diag_down", sec="7B.12"),
        _school("W16-9P", "Ahead (Plaque)", "AHEAD", 24, 12, shape="rect", sec="7B.11"),

        # =====================================================================
        # MUTCD GUIDE & MOTORIST SERVICES SIGNS (Chart Right - Green & Blue)
        # =====================================================================
        _guide("D1-1", "Destination Sign", "RICHMOND  12", 72, 18, symbol="arrow_right", sec="2D.37"),
        _guide("D3-1", "Street Name", "MAIN ST", 36, 9, sec="2D.43"),
        _guide("D5-1", "Rest Area 1 Mile", "REST AREA\n1 MILE", 78, 36, bg=COL_BLUE, sec="2I.05"),
        _guide("D8-1", "Weigh Station 1 Mile", "WEIGH\nSTATION\n1 MILE", 78, 60, sec="2D.49"),
        _guide("D10-1", "Milepost (Reference Location)", "MILE\n42", 10, 18, sec="2H.05"),
        _guide("M1-1", "Interstate Route Shield", "95", 24, 24, shape="shield", bg=COL_BLUE, accent=COL_RED, symbol="interstate", sec="2D.11"),
        _guide("M1-4", "U.S. Route Shield", "1", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, symbol="us_route", sec="2D.11"),
        _guide("M1-5", "State Route Shield", "VA 28", 24, 24, bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, sec="2D.11"),
        _guide("M2-1", "Junction (Plaque)", "JCT", 21, 15, bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, sec="2D.13"),
        _guide("M3-1", "North (Cardinal)", "NORTH", 24, 12, bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, sec="2D.15"),
        _guide("M3-2", "East (Cardinal)", "EAST", 24, 12, bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, sec="2D.15"),
        _guide("M3-3", "South (Cardinal)", "SOUTH", 24, 12, bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, sec="2D.15"),
        _guide("M3-4", "West (Cardinal)", "WEST", 24, 12, bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, sec="2D.15"),
        _guide("I-2", "Hospital", "H", 24, 24, bg=COL_BLUE, sec="2I.02", kw="medical emergency"),
        _guide("I-5", "Airport", "AIRPORT", 24, 24, bg=COL_BLUE, sec="2I.02"),
        _guide("D9-2", "Hospital Service", "H", 24, 24, bg=COL_BLUE, sec="2I.02"),
        _guide("D9-7", "Gas Service", "GAS", 24, 24, bg=COL_BLUE, sec="2I.02"),
        _guide("D9-8", "Food Service", "FOOD", 24, 24, bg=COL_BLUE, sec="2I.02"),
        _guide("D9-9", "Lodging Service", "LODGING", 24, 24, bg=COL_BLUE, sec="2I.02"),

        # =====================================================================
        # MUTCD 11TH EDITION (REV. 1 / 2024 SHS) — NEW GUIDE, SERVICE & BIKE
        # =====================================================================
        _guide("D11-1c", "Alternative Bike Route Guide", "BIKE\nROUTE", 24, 18,
               symbol="bike", sec="9D.02", kw="11th edition bicycle wayfinding", ed="11th Ed. New"),
        _guide("D11-1bP", "BIKE ROUTE (Plaque)", "BIKE ROUTE", 24, 6,
               sec="9D.02", kw="11th edition bicycle wayfinding plaque", ed="11th Ed. New"),
        _guide("D11-10a", "Shared-Use Path Destination (1 Dest.)", "DOWNTOWN  2", 36, 18,
               symbol="bike", sec="9D.11", kw="11th edition shared-use path bicycle trail", ed="11th Ed. New"),
        _guide("D11-10b", "Shared-Use Path Destination (2 Dest.)", "PARK  1\nTRAILHEAD  3", 36, 24,
               symbol="bike", sec="9D.11", kw="11th edition shared-use path bicycle trail", ed="11th Ed. New"),
        _guide("D11-10c", "Shared-Use Path Destination (Ped & Bike)", "RIVERWALK  1/2", 36, 18,
               symbol="bike", sec="9D.11", kw="11th edition shared-use path ped bike", ed="11th Ed. New"),
        _guide("D11-10d", "Shared-Use Path Destination (Multi-Mode)", "GREENWAY  4", 36, 24,
               symbol="bike", sec="9D.11", kw="11th edition shared-use path mode symbols", ed="11th Ed. New"),
        _guide("D11-10e", "Shared-Use Path Destination (Directional)", "CITY CENTER  2", 36, 18,
               symbol="arrow_right", sec="9D.11", kw="11th edition shared-use path directional", ed="11th Ed. New"),
        _guide("D11-10f", "Shared-Use Path Destination (Multi-Line)", "NORTH TRAIL  3\nWEST PARK  1", 36, 24,
               symbol="arrow_left", sec="9D.11", kw="11th edition shared-use path directional", ed="11th Ed. New"),
        _guide("D11-20", "Shared-Use Path Mode & Destination Guide", "SHARED-USE\nPATH  2 MI", 36, 24,
               symbol="bike", sec="9D.11", kw="11th edition shared-use path mode guide", ed="11th Ed. New"),
        _guide("D9-11b", "Electric Vehicle Charging (General Service)", "EV", 24, 24,
               bg=COL_BLUE, symbol="ev_charging", sec="2I.02",
               kw="11th edition ev electric vehicle charging service", ed="11th Ed. New"),
        _guide("D9-11bP", "EV Charging Directional (Plaque)", "EV CHARGING", 24, 18,
               bg=COL_BLUE, symbol="arrow_right", sec="2I.02",
               kw="11th edition ev electric vehicle charging plaque", ed="11th Ed. New"),
        _guide("I-2 (Future)", "Future Interstate Corridor", "FUTURE\nI-XX\nCORRIDOR", 48, 36,
               sec="2H.07", fw="72 x 48", kw="11th edition future interstate corridor", ed="11th Ed. New"),
        _guide("I2-5", "Highway Construction Project Information", "HIGHWAY\nPROJECT\nINFO", 60, 36,
               sec="2H.08", fw="96 x 48", kw="11th edition project information construction", ed="11th Ed. New"),
        _guide("D4-1a", "Parking Area Advance", "PARKING\nAHEAD", 30, 24,
               sec="2D.47", kw="11th edition public parking area advance", ed="11th Ed. New"),
        _guide("D4-1b", "Parking Area Entrance Direction", "PARKING", 30, 24,
               symbol="arrow_right", sec="2D.47", kw="11th edition public parking entrance", ed="11th Ed. New"),

        # =====================================================================
        # MUTCD RECREATIONAL & CULTURAL INTEREST AREA SIGNS (RS-Series - Brown)
        # =====================================================================
        _rec("RS-002", "Airport (Recreational)", "", 24, 24, symbol="airplane", sec="2M.04", kw="flight aviation"),
        _rec("RS-005", "Bus Stop", "BUS", 24, 24, sec="2M.04", kw="transit"),
        _rec("RS-006", "Gas Station", "GAS", 24, 24, sec="2M.04", kw="fuel"),
        _rec("RS-007", "Lodging", "LODGING", 24, 24, sec="2M.04", kw="hotel motel"),
        _rec("RS-008", "Telephone", "PHONE", 24, 24, sec="2M.04"),
        _rec("RS-009", "Food / Restaurant", "FOOD", 24, 24, sec="2M.04", kw="dining"),
        _rec("RS-010", "Camping (General)", "", 24, 24, symbol="tent", sec="2M.04", kw="tent camp"),
        _rec("RS-011", "Deer Viewing Area", "", 24, 24, symbol="deer", sec="2M.04", kw="wildlife"),
        _rec("RS-012", "Bear Viewing Area", "BEAR\nVIEWING", 24, 24, sec="2M.04", kw="wildlife"),
        _rec("RS-013", "Amphitheater", "AMPHI-\nTHEATER", 24, 24, sec="2M.04"),
        _rec("RS-015", "Ranger Station", "RANGER\nSTATION", 24, 24, sec="2M.04"),
        _rec("RS-017", "Pets / Dog Area", "PETS", 24, 24, sec="2M.04", kw="dog"),
        _rec("RS-020", "First Aid", "", 24, 24, symbol="first_aid", sec="2M.04", kw="medical cross"),
        _rec("RS-021", "Restrooms", "", 24, 24, symbol="restroom", sec="2M.04", kw="toilet bathroom"),
        _rec("RS-022", "Men's Restroom", "MEN", 24, 24, sec="2M.04", kw="restroom"),
        _rec("RS-023", "Women's Restroom", "WOMEN", 24, 24, sec="2M.04", kw="restroom"),
        _rec("RS-024", "Hospital / Medical", "", 24, 24, symbol="first_aid", sec="2M.04", kw="medical"),
        _rec("RS-026", "Drinking Water", "WATER", 24, 24, sec="2M.04"),
        _rec("RS-027", "Lighthouse", "LIGHT-\nHOUSE", 24, 24, sec="2M.04"),
        _rec("RS-031", "Trash / Litter Container", "TRASH", 24, 24, sec="2M.04", kw="litter"),
        _rec("RS-034", "Parking Area", "P", 24, 24, sec="2M.04", kw="parking"),
        _rec("RS-035", "Picnic Shelter", "", 24, 24, symbol="picnic", sec="2M.04"),
        _rec("RS-036", "Accessible Restrooms", "", 24, 24, symbol="wheelchair", sec="2M.04", kw="ada handicapped"),
        _rec("RS-037", "Sanitary Station (RV Dump)", "RV\nDUMP", 24, 24, sec="2M.04"),
        _rec("RS-039", "Campfire", "CAMP-\nFIRE", 24, 24, sec="2M.04"),
        _rec("RS-040", "Trailer Camping", "TRAILER\nCAMPING", 24, 24, sec="2M.04", kw="rv"),
        _rec("RS-041", "Tent Camping", "", 24, 24, symbol="tent", sec="2M.04", kw="camping"),
        _rec("RS-042", "Camping Area", "", 24, 24, symbol="tent", sec="2M.04"),
        _rec("RS-044", "Picnic Area", "", 24, 24, symbol="picnic", sec="2M.04", kw="table"),
        _rec("RS-045", "Trail / Hiking", "TRAIL", 24, 24, sec="2M.04", kw="hiking"),
        _rec("RS-046", "Downhill Skiing", "SKIING", 24, 24, sec="2M.04", kw="winter"),
        _rec("RS-047", "Cross-Country Skiing", "XC\nSKIING", 24, 24, sec="2M.04", kw="winter"),
        _rec("RS-055", "Boat Launch / Ramp", "", 24, 24, symbol="anchor", sec="2M.04", kw="marina boating"),
        _rec("RS-056", "Sailboating", "SAILING", 24, 24, sec="2M.04", kw="boat"),
        _rec("RS-058", "Swimming", "SWIM", 24, 24, sec="2M.04", kw="beach"),
        _rec("RS-060", "Marina", "", 24, 24, symbol="anchor", sec="2M.04", kw="boat"),
        _rec("RS-062", "Fishing", "", 24, 24, symbol="fish", sec="2M.04"),
        _rec("RS-064", "Horseback Riding", "HORSE\nTRAIL", 24, 24, sec="2M.04", kw="equestrian"),
        _rec("RS-068", "Hiking Trail", "HIKING\nTRAIL", 24, 24, sec="2M.04"),
        _rec("RS-076", "Scenic Overlook", "OVERLOOK", 24, 24, sec="2M.04", kw="view"),
        _rec("RS-080", "Winter Recreation", "WINTER\nREC", 24, 24, sec="2M.04", kw="snow"),
        _rec("RS-081", "Snowmobiling", "SNOW-\nMOBILE", 24, 24, sec="2M.04"),
        _rec("RS-095", "Bicycle Trail", "", 24, 24, symbol="bike", sec="2M.04", kw="bike cycling"),
        _rec("RS-101", "Winding Trail / Scenic Route", "SCENIC\nROUTE", 24, 24, sec="2M.04"),
        _rec("RS-114", "Restrooms (Text)", "RESTROOMS", 24, 24, sec="2M.04"),
        _rec("RS-115", "Playground", "PLAY-\nGROUND", 24, 24, sec="2M.04"),
        _rec("RS-123", "Accessible / Handicapped", "", 24, 24, symbol="wheelchair", sec="2M.04", kw="ada"),
        _rec("RS-141", "Wildlife Viewing", "WILDLIFE\nVIEWING", 24, 24, sec="2M.04"),
        _rec("RS-200", "Recycling", "RECYCLE", 24, 24, sec="2M.04"),

        # =====================================================================
        # MUTCD OBJECT MARKERS (OM1-OM4) & EMERGENCY MANAGEMENT (EM-1..EM-7d)
        # =====================================================================
        _marker("OM1-1", "Object Marker Type 1 (Yellow Reflectors)", "", 18, 18, shape="diamond", bg=COL_YELLOW, symbol="om_dots_yellow", sec="2C.63"),
        _marker("OM1-2", "Object Marker Type 1 (Black w/ Yellow Reflectors)", "", 18, 18, shape="diamond", bg=COL_BLACK, fg=COL_YELLOW, border=COL_YELLOW, symbol="om_dots_yellow", sec="2C.63"),
        _marker("OM1-3", "Object Marker Type 1 (All Yellow)", "", 18, 18, shape="diamond", bg=COL_YELLOW, sec="2C.63"),
        _marker("OM2-1V", "Object Marker Type 2 (3 Yellow Reflectors Vertical)", "", 6, 12, shape="rect", bg=COL_WHITE, fg=COL_YELLOW, border=COL_BLACK, symbol="om_dots_v", sec="2C.63"),
        _marker("OM2-2V", "Object Marker Type 2 (All Yellow Vertical)", "", 6, 12, shape="rect", bg=COL_YELLOW, sec="2C.63"),
        _marker("OM3-L", "Object Marker Type 3 (Striped Left)", "", 12, 36, shape="marker_striped", bg=COL_YELLOW, sec="2C.63"),
        _marker("OM3-C", "Object Marker Type 3 (Striped Center)", "", 12, 36, shape="marker_striped", bg=COL_YELLOW, sec="2C.63"),
        _marker("OM3-R", "Object Marker Type 3 (Striped Right)", "", 12, 36, shape="marker_striped", bg=COL_YELLOW, sec="2C.63"),
        _marker("OM4-1", "End-of-Roadway Marker (Red w/ Red Reflectors)", "", 18, 18, shape="diamond", bg=COL_RED, fg=COL_WHITE, border=COL_WHITE, symbol="om_dots_red", sec="2C.63"),
        _marker("OM4-2", "End-of-Roadway Marker (Black w/ Red Reflectors)", "", 18, 18, shape="diamond", bg=COL_BLACK, fg=COL_RED, border=COL_RED, symbol="om_dots_red", sec="2C.63"),
        _marker("OM4-3", "End-of-Roadway Marker (All Red)", "", 18, 18, shape="diamond", bg=COL_RED, fg=COL_WHITE, border=COL_WHITE, sec="2C.63"),
        _marker("EM-1", "Hurricane Evacuation Route", "EVACUATION\nROUTE", 24, 24, shape="circle", bg=COL_BLUE, fg=COL_WHITE, border=COL_WHITE, sec="2N.03", kw="hurricane"),
        _marker("EM-1a", "Tsunami Evacuation Route", "TSUNAMI\nEVACUATION\nROUTE", 24, 24, shape="circle", bg=COL_BLUE, fg=COL_WHITE, border=COL_WHITE, sec="2N.03"),
        _marker("EM-2", "Area Closed", "AREA\nCLOSED", 30, 24, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, sec="2N.04"),
        _marker("EM-3", "Traffic Control Point", "TRAFFIC\nCONTROL\nPOINT", 30, 24, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, sec="2N.05"),
        _marker("EM-4", "Maintain Top Safe Speed", "MAINTAIN\nTOP\nSAFE\nSPEED", 24, 30, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, sec="2N.06"),
        _marker("EM-5", "Road Use Permit Required", "ROAD USE\nPERMIT\nREQUIRED\nFOR THRU\nTRAFFIC", 24, 30, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, sec="2N.07"),
        _marker("EM-6a", "Medical Center (Emergency)", "MEDICAL\nCENTER", 30, 24, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, symbol="arrow_right", sec="2N.08"),
        _marker("EM-6b", "Welfare Center (Emergency)", "WELFARE\nCENTER", 30, 24, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, symbol="arrow_right", sec="2N.08"),
        _marker("EM-6c", "Registration Center (Emergency)", "REGISTRATION\nCENTER", 30, 24, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, symbol="arrow_right", sec="2N.08"),
        _marker("EM-6d", "Decontamination Center", "DECONTAMINATION\nCENTER", 30, 24, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, symbol="arrow_right", sec="2N.08"),
        _marker("EM-7a", "Emergency Shelter", "EMERGENCY\nSHELTER", 30, 24, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, symbol="arrow_left", sec="2N.09"),
        _marker("EM-7b", "Hurricane Shelter", "HURRICANE\nSHELTER", 30, 24, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, symbol="arrow_left", sec="2N.09"),
        _marker("EM-7c", "Fallout Shelter", "FALLOUT\nSHELTER", 30, 24, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, symbol="arrow_left", sec="2N.09"),
        _marker("EM-7d", "Chemical Shelter", "CHEMICAL\nSHELTER", 30, 24, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK, symbol="arrow_left", sec="2N.09"),

        # =====================================================================
        # MUTCD PAVEMENT MARKINGS (Part 3 — Arrows, Symbols & Word Markings)
        # =====================================================================
        _pm("PM-THRU", "Pavement Thru Arrow", "", 40, 114, symbol="arrow_up", kw="straight lane arrow"),
        _pm("PM-LEFT", "Pavement Left-Turn Arrow", "", 76, 96, symbol="turn_left", kw="turn lane arrow"),
        _pm("PM-RIGHT", "Pavement Right-Turn Arrow", "", 76, 96, symbol="turn_right", kw="turn lane arrow"),
        _pm("PM-THRU-L", "Pavement Thru / Left Arrow", "", 92, 152, symbol="lane_left", kw="combo arrow"),
        _pm("PM-THRU-R", "Pavement Thru / Right Arrow", "", 92, 152, symbol="lane_right", kw="combo arrow"),
        _pm("PM-LR", "Pavement Left / Right Arrow", "", 112, 96, symbol="double_arrow_horiz", kw="combo arrow"),
        _pm("PM-WRONG", "Pavement Wrong-Way Arrow", "", 60, 282, symbol="arrow_down", kw="wrong way"),
        _pm("PM-DROP-L", "Pavement Lane-Drop Left Arrow", "", 76, 120, symbol="curve_left", kw="lane drop"),
        _pm("PM-DROP-R", "Pavement Lane-Drop Right Arrow", "", 76, 120, symbol="curve_right", kw="lane drop"),
        _pm("PM-BIKE-SYM", "Pavement Bike Lane Symbol", "", 48, 72, symbol="bike", sec="9C.04", kw="bicycle"),
        _pm("PM-BIKE", "Pavement Word: BIKE", "BIKE", 48, 72, sec="9C.04", kw="bicycle"),
        _pm("PM-LANE", "Pavement Word: LANE", "LANE", 48, 72, sec="3B.20"),
        _pm("PM-ONLY", "Pavement Word: ONLY", "ONLY", 48, 96, sec="3B.20"),
        _pm("PM-SCHOOL", "Pavement Word: SCHOOL", "SCHOOL", 72, 96, sec="7C.03"),
        _pm("PM-STOP", "Pavement Word: STOP", "STOP", 60, 96, sec="3B.20"),
        _pm("PM-RXR", "Pavement Railroad Crossing (R X R)", "R R", 72, 144, symbol="rr", sec="8B.27", kw="railroad"),
        _pm("PM-ADA", "Pavement Accessibility Parking", "", 48, 48, bg=COL_BLUE, fg=COL_WHITE, border=COL_WHITE, symbol="wheelchair", sec="3B.20", kw="handicapped"),
        _pm("PM-YIELD", "Pavement Yield Line Triangles", "", 72, 36, symbol="pm_yield", sec="3B.16", kw="shark teeth"),
        _pm("PM-HUMP", "Pavement Speed Hump Marking", "", 72, 72, symbol="pm_hump", sec="3B.25", kw="chevron"),

        # =====================================================================
        # VDOT VWAPM (Version 11.0, January 2026) — REGULATORY SIGNS (Table 6G-1)
        # =====================================================================
        _vdot("R1-V1", "Proceed When Way Is Clear", "PROCEED WHEN\nWAY IS CLEAR",
              "VDOT Regulatory", 48, 18, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              sec="VWAPM 6G.11aV", fw="—", mn="36 x 12", kw="one lane two way"),
        _vdot("R2-V1", "Work Zone $500 Max Fine For Speeding", "WORK ZONE\n$500 MAX FINE\nFOR SPEEDING",
              "VDOT Regulatory", 48, 30, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              accent=COL_ORANGE, sec="VWAPM 6G.07a", fw="72 x 42", mn="—", kw="speeding fine"),
        _vdot("R3-20L", "Begin Left Turn Lane w/ Arrow", "BEGIN\nLEFT TURN\nLANE",
              "VDOT Regulatory", 24, 36, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              symbol="arrow_left", sec="VWAPM 6G.10aV", fw="24 x 36", mn="—"),
        _vdot("R3-20R", "Begin Right Turn Lane w/ Arrow", "BEGIN\nRIGHT TURN\nLANE",
              "VDOT Regulatory", 24, 36, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              symbol="arrow_right", sec="VWAPM 6G.10aV", fw="24 x 36", mn="—"),
        _vdot("R4-9a", "Stay In Lane To Merge Point", "STAY IN LANE\nTO MERGE\nPOINT",
              "VDOT Regulatory", 36, 48, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              sec="VWAPM 6G.07", fw="48 x 60", mn="—", kw="late merge zipper"),
        _vdot("R4-V6", "Lane Closed Do Not Pass (Vehicle-Mounted)", "LANE CLOSED\nDO NOT PASS",
              "VDOT Regulatory", 84, 36, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              sec="VWAPM 6H.10", fw="84 x 36", mn="—", kw="shadow vehicle truck mounted"),
        _vdot("R5-V1", "Restricted Width Route", "RESTRICTED\nWIDTH ROUTE\nXX FT - XX IN",
              "VDOT Regulatory", 66, 36, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              sec="VWAPM 6G.06aV", fw="108 x 60", mn="42 x 30"),
        _vdot("R11-V1", "Ramp Closed", "RAMP\nCLOSED",
              "VDOT Regulatory", 48, 30, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              sec="VWAPM 6G.05", fw="48 x 30", mn="—"),
        _vdot("R11-V2", "Closed - Local Traffic Only", "CLOSED\nLOCAL TRAFFIC\nONLY",
              "VDOT Regulatory", 60, 30, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              sec="VWAPM 6G.05", fw="60 x 30", mn="48 x 24"),
        _vdot("R12-V1", "Weight Limit (Symbol)", "WEIGHT\nLIMIT",
              "VDOT Regulatory", 36, 42, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              symbol="truck", sec="VWAPM 6G.06", fw="48 x 54", mn="—"),
        _vdot("R22-2", "Turn Off 2-Way Radio & Cell Phone", "TURN OFF\n2-WAY RADIO\nAND CELL PHONE",
              "VDOT Regulatory", 42, 36, shape="rect", bg=COL_WHITE, fg=COL_BLACK, border=COL_BLACK,
              sec="VWAPM 6G.11", fw="42 x 36", mn="—", kw="blasting"),

        # =====================================================================
        # VDOT VWAPM (Version 11.0, January 2026) — WARNING / TTC SIGNS (Table 6H-1)
        # =====================================================================
        _vdot("W1-V1L", "One-Direction Large Arrow (Left)", "",
              "VDOT Warning / TTC", 96, 48, shape="rect", symbol="arrow_left",
              sec="VWAPM 6H.08aV", fw="96 x 48", mn="—"),
        _vdot("W1-V1R", "One-Direction Large Arrow (Right)", "",
              "VDOT Warning / TTC", 96, 48, shape="rect", symbol="arrow_right",
              sec="VWAPM 6H.08aV", fw="96 x 48", mn="—"),
        _vdot("W5-VP1", "Lane Width (Plaque)", "XX FT\nLANE WIDTH",
              "VDOT Warning / TTC", 48, 18, shape="rect",
              sec="VWAPM 6H.10", fw="60 x 18", mn="—"),
        _vdot("W8-V4", "Unmarked Pavement Ahead", "UNMARKED\nPAVEMENT\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.29"),
        _vdot("W8-V5", "Shoulder Drop Off", "SHOULDER\nDROP OFF",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.26"),
        _vdot("W9-2a", "Merge Here Take Turns", "MERGE HERE\nTAKE TURNS",
              "VDOT Warning / TTC", 36, 48, shape="rect", sec="VWAPM 6N.19", fw="36 x 48", mn="—", kw="zipper"),
        _vdot("W9-3", "Interior Lane Shift Ahead", "INTERIOR\nLANE SHIFT\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.07"),
        _vdot("W9-3c", "Center Lane Closed Ahead", "CENTER LANE\nCLOSED\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.07"),
        _vdot("W11-V2", "Construction Entrance", "CONSTRUCTION\nENTRANCE",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.21"),
        _vdot("W11-V3", "Watch for Turning Vehicles", "WATCH FOR\nTURNING\nVEHICLES",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.21"),
        _vdot("W11-V4", "Trucks Entering Highway", "TRUCKS\nENTERING\nHIGHWAY",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.21"),
        _vdot("W13-20aP", "Vehicle Speed Feedback (Plaque)", "YOUR SPEED\nXX MPH",
              "VDOT Warning / TTC", 30, 24, shape="rect", sec="VWAPM 6H.02bV", fw="48 x 36", mn="—"),
        _vdot("W16-VP2", "Every 1/2 Mile (Plaque)", "EVERY 1/2 MILE",
              "VDOT Warning / TTC", 60, 18, shape="rect", sec="VWAPM 6H.22aV", fw="60 x 18", mn="48 x 12"),
        _vdot("W16-VP3", "XX FEET (Plaque)", "500 FEET",
              "VDOT Warning / TTC", 60, 18, shape="rect", sec="VWAPM 6H.15", fw="60 x 18", mn="48 x 12"),
        _vdot("W16-VP4L", "Next Exit Left (Plaque)", "NEXT EXIT LEFT",
              "VDOT Warning / TTC", 60, 18, shape="rect", sec="VWAPM 6H.22aV", fw="60 x 18", mn="48 x 12"),
        _vdot("W16-VP4R", "Next Exit Right (Plaque)", "NEXT EXIT RIGHT",
              "VDOT Warning / TTC", 60, 18, shape="rect", sec="VWAPM 6H.22aV", fw="60 x 18", mn="48 x 12"),
        _vdot("W16-VP5", "Exit Number (Plaque)", "EXIT XX",
              "VDOT Warning / TTC", 60, 18, shape="rect", sec="VWAPM 6H.22aV", fw="60 x 18", mn="48 x 12"),
        _vdot("W20-8(V)", "Slow (Stop/Slow Paddle)", "SLOW",
              "VDOT Warning / TTC", 24, 24, shape="octagon", sec="VWAPM 6D.02", fw="36 x 36", mn="24 x 24", kw="flagger afad"),
        _vdot("W20-V1", "Road Work Ahead - Shoulder Closed", "ROAD WORK AHEAD\nSHOULDER CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—", kw="vehicle mounted shadow"),
        _vdot("W20-V2C", "Road Work Ahead - Center Lane Closed", "ROAD WORK AHEAD\nCENTER LANE CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—", kw="vehicle mounted"),
        _vdot("W20-V2aL", "Road Work Ahead - Left Lane Closed", "ROAD WORK AHEAD\nLEFT LANE CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—", kw="vehicle mounted"),
        _vdot("W20-V2aR", "Road Work Ahead - Right Lane Closed", "ROAD WORK AHEAD\nRIGHT LANE CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—", kw="vehicle mounted"),
        _vdot("W20-V3L", "Mowing Ahead - Left Shoulder Closed", "MOWING AHEAD\nLEFT SHOULDER CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—"),
        _vdot("W20-V3R", "Mowing Ahead - Right Shoulder Closed", "MOWING AHEAD\nRIGHT SHOULDER CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—"),
        _vdot("W20-V4L", "Mowing Ahead - Left Lane Closed", "MOWING AHEAD\nLEFT LANE CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—"),
        _vdot("W20-V4R", "Mowing Ahead - Right Lane Closed", "MOWING AHEAD\nRIGHT LANE CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—"),
        _vdot("W20-V5L", "Line Painting Ahead - Left Lane Closed", "LINE PAINTING AHEAD\nLEFT LANE CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—"),
        _vdot("W20-V5R", "Line Painting Ahead - Right Lane Closed", "LINE PAINTING AHEAD\nRIGHT LANE CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—"),
        _vdot("W20-V6R", "Spraying Ahead - Right Shoulder Closed", "SPRAYING AHEAD\nRIGHT SHOULDER CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—"),
        _vdot("W20-V7R", "Spraying Ahead - Right Lane Closed", "SPRAYING AHEAD\nRIGHT LANE CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—"),
        _vdot("W20-V8R", "Pre-Storm Treatment - Right Lane Closed", "PRE-STORM TREATMENT\nRIGHT LANE CLOSED",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM 6H.11", fw="84 x 36", mn="—"),
        _vdot("W20-V9", "Pre-Storm Treatment", "PRE-STORM\nTREATMENT",
              "VDOT Warning / TTC", 48, 18, shape="rect", sec="VWAPM 6H.11", fw="48 x 18", mn="—"),
        _vdot("W20-V10", "Keep Back 100 FT", "KEEP BACK\n100 FT",
              "VDOT Warning / TTC", 18, 18, shape="rect", sec="VWAPM 6H.11", fw="18 x 18", mn="—"),
        _vdot("W20-V11", "Road Closed High Water", "ROAD CLOSED\nHIGH WATER",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.05"),
        _vdot("W20-V12", "Ramp Closed Ahead", "RAMP\nCLOSED\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.05"),
        _vdot("W20-V13L", "Left Turn Lane Closed Ahead", "LEFT TURN\nLANE CLOSED\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.07"),
        _vdot("W20-V13R", "Right Turn Lane Closed Ahead", "RIGHT TURN\nLANE CLOSED\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.07"),
        _vdot("W20-V15", "Median Crossover Closed Ahead", "MEDIAN\nCROSSOVER\nCLOSED AHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.07"),
        _vdot("W20-V16", "Median Crossover Closed", "MEDIAN\nCROSSOVER\nCLOSED",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.07"),
        _vdot("W20-V25", "Emergency Scene Ahead", "EMERGENCY\nSCENE\nAHEAD",
              "VDOT Warning / TTC", 48, 48, bg=COL_PINK, sec="VWAPM 6O.01", kw="incident management pink"),
        _vdot("W20-V26", "Rumble Strips Ahead", "RUMBLE\nSTRIPS\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM TTC-23A"),
        _vdot("W20-V27", "Emergency Work Ahead", "EMERGENCY\nWORK\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.03"),
        _vdot("W20-V28", "Rumble Strips with Arrow", "RUMBLE\nSTRIPS",
              "VDOT Warning / TTC", 48, 48, symbol="arrow_right", sec="VWAPM TTC-16"),
        _vdot("W20-V29", "Wet Paint Ahead - Stay Off Lines", "WET PAINT AHEAD\nSTAY OFF LINES",
              "VDOT Warning / TTC", 84, 36, shape="rect", sec="VWAPM TTC-11", fw="84 x 36", mn="—"),
        _vdot("W21-V1", "Watch for Slow Moving Vehicles", "WATCH FOR\nSLOW MOVING\nVEHICLES",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.22"),
        _vdot("W21-V2", "Road Work Next 2 Miles", "ROAD WORK\nNEXT\n2 MILES",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.03"),
        _vdot("W21-V3", "Mowing Next 2 Miles", "MOWING\nNEXT\n2 MILES",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.03aV"),
        _vdot("W21-V4", "Line Painting Next 5 Miles", "LINE PAINTING\nNEXT\n5 MILES",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.03aV"),
        _vdot("W21-V5", "Spraying Next 5 Miles", "SPRAYING\nNEXT\n5 MILES",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.03aV"),
        _vdot("W21-V6", "Cleanup Crew Working", "CLEANUP\nCREW\nWORKING",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM Table 6H-1"),
        _vdot("W21-V7", "Litter Pick Up", "LITTER\nPICK UP",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.01"),
        _vdot("W21-V8", "Survey Crew Ahead", "SURVEY\nCREW\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.23"),
        _vdot("W21-V9L", "All Traffic Merge Left", "ALL TRAFFIC\nMERGE\nLEFT",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM TTC-45"),
        _vdot("W21-V9R", "All Traffic Merge Right", "ALL TRAFFIC\nMERGE\nRIGHT",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM TTC-45"),
        _vdot("W21-V10", "Slow", "SLOW",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.15"),
        _vdot("W21-V11", "Both Shoulders Closed", "BOTH\nSHOULDERS\nCLOSED",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.22"),
        _vdot("W21-V12", "Both Shoulders Closed Ahead", "BOTH\nSHOULDERS\nCLOSED AHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.22"),
        _vdot("W21-V13", "Pull-Off Area", "PULL-OFF\nAREA",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.22aV"),
        _vdot("W21-V14L", "Left Pull-Off Area", "LEFT\nPULL-OFF\nAREA",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.22aV"),
        _vdot("W21-V14R", "Right Pull-Off Area", "RIGHT\nPULL-OFF\nAREA",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.22aV"),
        _vdot("W21-V15", "No Pull-Off Area", "NO\nPULL-OFF\nAREA",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.22aV"),
        _vdot("W21-V16", "Ramp Work Ahead", "RAMP\nWORK\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.09"),
        _vdot("W21-V17", "Signal Work Ahead", "SIGNAL\nWORK\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.09aV"),
        _vdot("W21-V18", "Line Painting Ahead", "LINE\nPAINTING\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM Table 6H-1"),
        _vdot("W21-V19", "Road Patching Ahead", "ROAD\nPATCHING\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM TTC-65"),
        _vdot("W21-V20", "Road Patching Next X Miles", "ROAD PATCHING\nNEXT X MILES",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM TTC-65"),
        _vdot("W21-V25", "Bridge Inspection Ahead", "BRIDGE\nINSPECTION\nAHEAD",
              "VDOT Warning / TTC", 48, 48, sec="VWAPM 6H.23"),
        _vdot("G20-V1a", "Work Vehicle Frequent Turns", "WORK VEHICLE\nFREQUENT TURNS",
              "VDOT Warning / TTC", 48, 18, shape="rect", sec="VWAPM 6H.37aV", fw="48 x 18", mn="—"),
        _vdot("G20-V2", "End Mowing", "END\nMOWING",
              "VDOT Warning / TTC", 48, 24, shape="rect", sec="VWAPM 6H.36", fw="48 x 24", mn="36 x 18"),
        _vdot("G20-V3", "End Survey", "END\nSURVEY",
              "VDOT Warning / TTC", 48, 24, shape="rect", sec="VWAPM 6H.36", fw="48 x 24", mn="36 x 18"),
        _vdot("G20-V4", "Caution Frequent Stops", "CAUTION\nFREQUENT STOPS",
              "VDOT Warning / TTC", 48, 24, shape="rect", sec="VWAPM 6H.37bV", fw="Var.", mn="Var."),
        _vdot("G20-VP1", "XX Miles Ahead (Plaque)", "XX MILES AHEAD",
              "VDOT Warning / TTC", 66, 18, shape="rect", sec="VWAPM 6G.06", fw="108 x 18", mn="42 x 12"),

        # =====================================================================
        # VDOT VWAPM (Version 11.0, January 2026) — GUIDE & DETOUR SIGNS (Table 6I-1)
        # =====================================================================
        _vdot("E5-V1", "Exit (TTC)", "EXIT",
              "VDOT Guide & Detour", 48, 48, shape="rect", symbol="arrow_diag_up",
              sec="VWAPM 6H.12", fw="48 x 48", mn="—"),
        _vdot("E5-V2", "Pull-Off Area Entrance", "PULL-OFF\nAREA",
              "VDOT Guide & Detour", 48, 48, shape="rect", symbol="arrow_right",
              sec="VWAPM 6H.22aV", fw="48 x 48", mn="—"),
        _vdot("E5-V3", "Turn Lane Open", "TURN LANE\nOPEN",
              "VDOT Guide & Detour", 48, 36, shape="rect", sec="VWAPM 6H.12", fw="48 x 36", mn="—"),
        _vdot("E5-V4", "Turn Lane Closed", "TURN LANE\nCLOSED",
              "VDOT Guide & Detour", 48, 36, shape="rect", sec="VWAPM 6H.12", fw="48 x 36", mn="—"),
        _vdot("E5-V5", "Turn Lane with Arrow", "TURN\nLANE",
              "VDOT Guide & Detour", 48, 48, shape="rect", symbol="arrow_right",
              sec="VWAPM 6H.13", fw="48 x 48", mn="36 x 36"),
        _vdot("M4-V1", "Detour - Up Arrow", "DETOUR",
              "VDOT Guide & Detour", 30, 24, shape="rect", symbol="arrow_up",
              sec="VWAPM 6I.02", fw="48 x 36", mn="—"),
        _vdot("M4-V2", "Detour - 45° Arrow", "DETOUR",
              "VDOT Guide & Detour", 30, 24, shape="rect", symbol="arrow_diag_up",
              sec="VWAPM 6I.02", fw="48 x 36", mn="—"),
        _vdot("M4-V3", "Detour - Advance Turn 90°", "DETOUR",
              "VDOT Guide & Detour", 30, 24, shape="rect", symbol="turn_right",
              sec="VWAPM 6I.02", fw="48 x 36", mn="—"),
        _vdot("M4-V4", "Detour - Advance Turn Diagonal", "DETOUR",
              "VDOT Guide & Detour", 30, 24, shape="rect", symbol="arrow_adv_diag",
              sec="VWAPM 6I.02", fw="48 x 36", mn="—"),
        _vdot("M4-V6a", "TTC Business Entrance (1 Line)", "BUSINESS ENTRANCE",
              "VDOT Guide & Detour", 48, 24, shape="rect", bg=COL_BLUE, fg=COL_WHITE, border=COL_WHITE,
              symbol="arrow_right", sec="VWAPM 6I.02aV", fw="Var. x 24", mn="Var. x 24"),
        _vdot("M4-V6b", "TTC Business Entrance (2 Lines)", "BUSINESS\nENTRANCE",
              "VDOT Guide & Detour", 48, 30, shape="rect", bg=COL_BLUE, fg=COL_WHITE, border=COL_WHITE,
              symbol="arrow_right", sec="VWAPM 6I.02aV", fw="Var. x 30", mn="Var. x 30"),
        _vdot("M4-V7b", "Bike Detour", "BIKE\nDETOUR",
              "VDOT Guide & Detour", 48, 36, shape="rect", sec="VWAPM 6I.02", fw="60 x 48", mn="36 x 30"),
        _vdot("M4-V9c", "Bike Diversion w/ Arrow", "BIKE",
              "VDOT Guide & Detour", 48, 36, shape="rect", symbol="arrow_right",
              sec="VWAPM 6I.02", fw="60 x 48", mn="36 x 24"),
        _vdot("M4-VP1a", "Street Name Plaque (1 Line)", "MAIN ST",
              "VDOT Guide & Detour", 36, 15, shape="rect", sec="VWAPM 6I.02", fw="Var. x 18", mn="Var. x 12"),
        _vdot("M4-VP1b", "Street Name Plaque (2 Lines)", "BROAD\nSTREET",
              "VDOT Guide & Detour", 36, 24, shape="rect", sec="VWAPM 6I.02", fw="Var. x 30", mn="Var. x 18"),
        _vdot("M5-1(V)", "Advance Turn Arrow (Plaque)", "",
              "VDOT Guide & Detour", 21, 15, shape="rect", symbol="turn_right",
              sec="VWAPM 6I.02", fw="30 x 21", mn="—"),
        _vdot("M6-1(V)", "Direction Arrow (Plaque)", "",
              "VDOT Guide & Detour", 21, 15, shape="rect", symbol="arrow_right",
              sec="VWAPM 6I.02", fw="30 x 21", mn="—"),

        # --- Virginia Highways: Primary (Mainline) Interstates (6) ---
        _vdot("I-64", "Interstate 64 (WV Line to Bowers Hill / Chesapeake)", "64",
              "Virginia Interstate", 24, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="virginia highway interstate mainline east west covington charlottesville richmond hampton roads chesapeake m1-1"),
        _vdot("I-66", "Interstate 66 (I-81 Middletown to Washington D.C.)", "66",
              "Virginia Interstate", 24, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="virginia highway interstate mainline east west northern virginia arlington strasburg middletown m1-1"),
        _vdot("I-77", "Interstate 77 (NC Line to WV Line / Bland County)", "77",
              "Virginia Interstate", 24, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="virginia highway interstate mainline north south southwest carroll bland wytheville big walker tunnel m1-1"),
        _vdot("I-81", "Interstate 81 (Bristol TN Line to Frederick WV Line)", "81",
              "Virginia Interstate", 24, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="virginia highway interstate mainline north south shenandoah valley bristol roanoke staunton harrisonburg winchester m1-1"),
        _vdot("I-85", "Interstate 85 (NC Line near Bracey to Petersburg)", "85",
              "Virginia Interstate", 24, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="virginia highway interstate mainline north south southside bracey petersburg richmond m1-1"),
        _vdot("I-95", "Interstate 95 (NC Line Emporia to Woodrow Wilson Bridge)", "95",
              "Virginia Interstate", 24, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="virginia highway interstate mainline north south emporia petersburg richmond fredericksburg alexandria northern virginia m1-1"),

        # --- Virginia Highways: Auxiliary (3-Digit Loop & Spur) Interstates (10) ---
        _vdot("I-195", "Interstate 195 (Downtown Expressway to Bryan Park, Richmond)", "195",
              "Virginia Interstate", 30, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="virginia highway interstate auxiliary spur richmond downtown expressway bryan park m1-1"),
        _vdot("I-264", "Interstate 264 (Bowers Hill to Virginia Beach Oceanfront)", "264",
              "Virginia Interstate", 30, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="virginia highway interstate auxiliary hampton roads chesapeake portsmouth norfolk virginia beach m1-1"),
        _vdot("I-295", "Interstate 295 (Richmond-Petersburg Eastern Bypass)", "295",
              "Virginia Interstate", 30, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="virginia highway interstate auxiliary bypass loop richmond petersburg short pump m1-1"),
        _vdot("I-381", "Interstate 381 (Commonwealth Ave Spur, Bristol)", "381",
              "Virginia Interstate", 30, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="virginia highway interstate auxiliary spur bristol commonwealth ave m1-1"),
        _vdot("I-395", "Interstate 395 (Shirley Highway, Springfield to D.C.)", "395",
              "Virginia Interstate", 30, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="virginia highway interstate auxiliary spur shirley highway northern virginia springfield alexandria arlington m1-1"),
        _vdot("I-464", "Interstate 464 (Chesapeake to Downtown Norfolk Connector)", "464",
              "Virginia Interstate", 30, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="virginia highway interstate auxiliary connector hampton roads chesapeake norfolk portsmouth m1-1"),
        _vdot("I-495", "Interstate 495 (Capital Beltway, Northern Virginia)", "495",
              "Virginia Interstate", 30, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="virginia highway interstate auxiliary loop capital beltway northern virginia mclean alexandria springfield m1-1"),
        _vdot("I-564", "Interstate 564 (Naval Station Norfolk Spur)", "564",
              "Virginia Interstate", 30, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="virginia highway interstate auxiliary spur hampton roads naval station norfolk m1-1"),
        _vdot("I-581", "Interstate 581 (Downtown Roanoke Spur)", "581",
              "Virginia Interstate", 30, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="virginia highway interstate auxiliary spur roanoke us 220 elm ave m1-1"),
        _vdot("I-664", "Interstate 664 (Hampton Roads Beltway / Monitor-Merrimac)", "664",
              "Virginia Interstate", 30, 24, shape="shield", bg=COL_BLUE, fg=COL_WHITE,
              border=COL_WHITE, accent=COL_RED, symbol="interstate",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="virginia highway interstate auxiliary loop hampton roads beltway chesapeake hampton monitor merrimac m1-1"),

        # =====================================================================
        # US ROUTES IN VIRGINIA — Primary (1- & 2-Digit) U.S. Routes (17)
        # =====================================================================
        _vdot("US 1", "U.S. Route 1 (NC Line Palmer Springs to D.C. 14th St Bridge)", "1",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary north south south hill petersburg richmond fredericksburg alexandria arlington m1-4"),
        _vdot("US 11", "U.S. Route 11 (Bristol to WV Line / Shenandoah Valley)", "11",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary north south bristol roanoke lexington staunton winchester shenandoah valley m1-4"),
        _vdot("US 11E", "U.S. Route 11E (Bristol TN Line / Commonwealth Ave)", "11E",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia primary east split bristol commonwealth ave m1-4"),
        _vdot("US 11W", "U.S. Route 11W (Bristol TN Line / Euclid Ave)", "11W",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia primary west split bristol euclid ave m1-4"),
        _vdot("US 13", "U.S. Route 13 (NC Line Suffolk to MD Line Eastern Shore)", "13",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary north south suffolk hampton roads chesapeake bay bridge tunnel eastern shore m1-4"),
        _vdot("US 15", "U.S. Route 15 (NC Line Clarksville to MD Point of Rocks)", "15",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary north south piedmont clarksville farmville culpeper warrenton leesburg m1-4"),
        _vdot("US 17", "U.S. Route 17 (NC Line Chesapeake to Winchester)", "17",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary north south chesapeake hampton roads gloucester tappahannock fredericksburg warrenton winchester m1-4"),
        _vdot("US 19", "U.S. Route 19 (Bristol TN Line to Bluefield WV Line)", "19",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary north south southwest bristol abingdon lebanon tazewell bluefield m1-4"),
        _vdot("US 21", "U.S. Route 21 (NC Line Grayson County to Wytheville)", "21",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary north south blue ridge grayson independence speedwell wytheville m1-4"),
        _vdot("US 23", "U.S. Route 23 (Weber City TN Line to Pound Gap KY Line)", "23",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary north south southwest weber city gate city duffield norton wise pound m1-4"),
        _vdot("US 29", "U.S. Route 29 (NC Line Danville to D.C. Key Bridge)", "29",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary north south piedmont danville lynchburg charlottesville culpeper warrenton northern virginia rosslyn m1-4"),
        _vdot("US 33", "U.S. Route 33 (WV Line Shenandoah Mtn to Richmond)", "33",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary east west harrisonburg swift run gap skyline drive stanardsville louisa richmond m1-4"),
        _vdot("US 48", "U.S. Route 48 (Corridor H: WV Line to I-81 Strasburg)", "48",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary east west corridor h strasburg shenandoah valley m1-4"),
        _vdot("US 50", "U.S. Route 50 (WV Line Gore to D.C. Roosevelt Bridge)", "50",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary east west gore winchester middleburg fairfax falls church arlington m1-4"),
        _vdot("US 52", "U.S. Route 52 (NC Line Cana to WV East River Mtn)", "52",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary north south cana hillsville wytheville bland bluefield m1-4"),
        _vdot("US 58", "U.S. Route 58 (Cumberland Gap to Virginia Beach)", "58",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary east west longest highway cumberland gap bristol galax martinsville danville south hill emporia suffolk norfolk virginia beach m1-4"),
        _vdot("US 60", "U.S. Route 60 (WV Line Callaghan to Virginia Beach)", "60",
              "US Routes in Virginia", 24, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="36 x 36", mn="24 x 24",
              kw="us route virginia primary east west covington lexington amherst richmond williamsburg newport news norfolk rudee inlet m1-4"),

        # =====================================================================
        # US ROUTES IN VIRGINIA — Auxiliary (3-Digit) U.S. Routes (13)
        # =====================================================================
        _vdot("US 211", "U.S. Route 211 (New Market to Warrenton / Luray)", "211",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary new market massanutten thornton gap shenandoah luray sperryville warrenton m1-4"),
        _vdot("US 219", "U.S. Route 219 (Rich Creek to WV Line / Giles County)", "219",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary rich creek giles county new river peterstown m1-4"),
        _vdot("US 220", "U.S. Route 220 (NC Line Ridgeway to WV Line Monterey)", "220",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary ridgeway martinsville roanoke clifton forge warm springs monterey highland m1-4"),
        _vdot("US 221", "U.S. Route 221 (NC Line Independence to Lynchburg)", "221",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary independence hillsville floyd roanoke bedford lynchburg m1-4"),
        _vdot("US 250", "U.S. Route 250 (WV Line Monterey Mtn to Richmond)", "250",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary monterey staunton waynesboro rockfish gap charlottesville richmond m1-4"),
        _vdot("US 258", "U.S. Route 258 (NC Line Franklin to Fort Monroe Hampton)", "258",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary franklin smithfield james river bridge newport news hampton fort monroe m1-4"),
        _vdot("US 301", "U.S. Route 301 (NC Line Emporia to MD Nice Bridge)", "301",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary emporia petersburg richmond bowling green dahlgren m1-4"),
        _vdot("US 340", "U.S. Route 340 (Greenville to WV Line / Page Valley)", "340",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary greenville waynesboro luray front royal berryville page valley harpers ferry m1-4"),
        _vdot("US 360", "U.S. Route 360 (Danville to Reedville / Northern Neck)", "360",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary danville south boston burkeville richmond mechanicsville tappahannock reedville northern neck m1-4"),
        _vdot("US 421", "U.S. Route 421 (Bristol TN Line to Pennington Gap KY)", "421",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary southwest bristol gate city weber city duffield pennington gap st charles m1-4"),
        _vdot("US 460", "U.S. Route 460 (KY/WV Line to Norfolk)", "460",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary breaks park bluefield glen lyn blacksburg roanoke lynchburg farmville petersburg suffolk norfolk m1-4"),
        _vdot("US 501", "U.S. Route 501 (NC Line South Boston to Buena Vista)", "501",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary south boston brookneal lynchburg glasgow james river buena vista m1-4"),
        _vdot("US 522", "U.S. Route 522 (Powhatan to WV Line Cross Junction)", "522",
              "US Routes in Virginia", 30, 24, shape="shield", bg=COL_WHITE, fg=COL_BLACK,
              border=COL_BLACK, symbol="us_route",
              sec="MUTCD 2D.11 / VDOT", fw="45 x 36", mn="30 x 24",
              kw="us route virginia auxiliary powhatan goochland culpeper front royal winchester cross junction m1-4"),
    ]
    return signs


CATEGORIES_ORDER = [
    "All",
    "Regulatory",
    "Warning",
    "Temporary Traffic Control",
    "School Area",
    "Guide & Services",
    "Recreational",
    "Markers & Emergency",
    "Pavement Markings",
    "VDOT Regulatory",
    "VDOT Warning / TTC",
    "VDOT Guide & Detour",
    "Virginia Interstate",
    "US Routes in Virginia",
]

STANDARDS_ORDER = [
    "All Standards",
    "MUTCD",
    "MUTCD 11th Ed. (New)",
    "VDOT VWAPM",
]

# ==============================================================================
# SECTION 2: HIGH-DPI VECTOR SIGN RENDERER (PyQt5 QPainter)
# ==============================================================================

_PIXMAP_CACHE: Dict[Tuple[str, int, int, str], QPixmap] = {}


def clear_renderer_cache():
    _PIXMAP_CACHE.clear()


def _make_octagon(rect: QRectF) -> QPolygonF:
    cx, cy = rect.center().x(), rect.center().y()
    r = min(rect.width(), rect.height()) / 2.0
    c = r * math.tan(math.pi / 8.0)
    pts = [
        QPointF(cx - c, cy - r), QPointF(cx + c, cy - r),
        QPointF(cx + r, cy - c), QPointF(cx + r, cy + c),
        QPointF(cx + c, cy + r), QPointF(cx - c, cy + r),
        QPointF(cx - r, cy + c), QPointF(cx - r, cy - c),
    ]
    return QPolygonF(pts)


def _make_diamond(rect: QRectF) -> QPolygonF:
    cx, cy = rect.center().x(), rect.center().y()
    rx, ry = rect.width() / 2.0, rect.height() / 2.0
    return QPolygonF([
        QPointF(cx, cy - ry),
        QPointF(cx + rx, cy),
        QPointF(cx, cy + ry),
        QPointF(cx - rx, cy),
    ])


def _make_yield(rect: QRectF) -> QPolygonF:
    return QPolygonF([
        QPointF(rect.left(), rect.top() + rect.height() * 0.06),
        QPointF(rect.right(), rect.top() + rect.height() * 0.06),
        QPointF(rect.center().x(), rect.bottom() - rect.height() * 0.04),
    ])


def _make_pentagon(rect: QRectF) -> QPolygonF:
    cx = rect.center().x()
    return QPolygonF([
        QPointF(cx, rect.top()),
        QPointF(rect.right(), rect.top() + rect.height() * 0.36),
        QPointF(rect.right() - rect.width() * 0.14, rect.bottom()),
        QPointF(rect.left() + rect.width() * 0.14, rect.bottom()),
        QPointF(rect.left(), rect.top() + rect.height() * 0.36),
    ])


def _make_pennant(rect: QRectF) -> QPolygonF:
    return QPolygonF([
        QPointF(rect.left(), rect.top() + rect.height() * 0.12),
        QPointF(rect.right(), rect.center().y()),
        QPointF(rect.left(), rect.bottom() - rect.height() * 0.12),
    ])


def _make_us_shield(rect: QRectF, inset_scale: float = 1.0) -> QPainterPath:
    """Cutout U.S. Route shield matching reference: twin top scallops, 45° upper bevels, concave waist, broad belly, ogee point."""
    path = QPainterPath()
    x, y, w, h = rect.x(), rect.y(), rect.width(), rect.height()
    cx, cy = x + w * 0.5, y + h * 0.5
    hw, hh = w * 0.5 * inset_scale, h * 0.5 * inset_scale
    pts = _us_shield_vertices_local(hw, hh)
    path.moveTo(cx + pts[0][0], cy - pts[0][1])
    for px, py in pts[1:]:
        path.lineTo(cx + px, cy - py)
    path.closeSubpath()
    return path


def _make_shield(rect: QRectF) -> QPainterPath:
    """Official MUTCD M1-1 Interstate shield silhouette with top twin scallops and smooth curved sides."""
    path = QPainterPath()
    x, y, w, h = rect.x(), rect.y(), rect.width(), rect.height()
    path.moveTo(x + w * 0.10, y + h * 0.02)
    path.quadTo(x + w * 0.30, y + h * 0.10, x + w * 0.50, y + h * 0.00)
    path.quadTo(x + w * 0.70, y + h * 0.10, x + w * 0.90, y + h * 0.02)
    path.cubicTo(x + w * 1.03, y + h * 0.34, x + w * 0.95, y + h * 0.78, x + w * 0.50, y + h * 0.99)
    path.cubicTo(x + w * 0.05, y + h * 0.78, x - w * 0.03, y + h * 0.34, x + w * 0.10, y + h * 0.02)
    path.closeSubpath()
    return path


def _draw_arrow(p: QPainter, rect: QRectF, direction: str, color: QColor):
    p.save()
    p.setPen(Qt.NoPen)
    p.setBrush(QBrush(color))
    cx, cy = rect.center().x(), rect.center().y()
    w, h = rect.width(), rect.height()
    s = min(w, h)
    p.translate(cx, cy)
    angle_map = {
        "arrow_right": 0,
        "arrow_left": 180,
        "arrow_up": -90,
        "arrow_down": 90,
        "arrow_diag_up": -45,
        "arrow_diag_down": 45,
    }
    p.rotate(angle_map.get(direction, 0))
    shaft_h = s * 0.20
    head_w = s * 0.36
    head_h = s * 0.44
    half_len = s * 0.42
    poly = QPolygonF([
        QPointF(-half_len, -shaft_h / 2),
        QPointF(half_len - head_w, -shaft_h / 2),
        QPointF(half_len - head_w, -head_h / 2),
        QPointF(half_len, 0),
        QPointF(half_len - head_w, head_h / 2),
        QPointF(half_len - head_w, shaft_h / 2),
        QPointF(-half_len, shaft_h / 2),
    ])
    p.drawPolygon(poly)
    p.restore()


def _draw_symbol(p: QPainter, sign: SignDefinition, inner: QRectF):
    sym = sign.symbol
    if not sym:
        return
    fg = QColor(sign.fg_color)
    cx, cy = inner.center().x(), inner.center().y()
    w, h = inner.width(), inner.height()
    s = min(w, h)

    if sym in ("arrow_right", "arrow_left", "arrow_up", "arrow_down", "arrow_diag_up", "arrow_diag_down"):
        if not sign.legend:
            target = inner
        elif sign.shape == "diamond":
            target = QRectF(cx - inner.width() * 0.34, cy - inner.height() * 0.02,
                            inner.width() * 0.68, inner.height() * 0.34)
        else:
            target = QRectF(inner.left(), inner.center().y() + inner.height() * 0.02,
                            inner.width(), inner.height() * 0.42)
        _draw_arrow(p, target, sym, fg)
        return

    if sym == "arrow_adv_diag":
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        ad_x0 = cx - s * 0.10
        ad_y0 = cy + h * 0.36 if sign.legend else cy + s * 0.28
        ad_yb = cy + h * 0.19 if sign.legend else cy + s * 0.06
        ad_w = s * 0.095
        pen = QPen(fg, max(2.0, ad_w), Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin)
        p.setPen(pen)
        p.drawLine(QPointF(ad_x0, ad_y0), QPointF(ad_x0, ad_yb))
        p.drawLine(QPointF(ad_x0, ad_yb), QPointF(ad_x0 + s * 0.14, ad_yb - s * 0.14))
        p.setPen(Qt.NoPen)
        p.drawEllipse(QPointF(ad_x0, ad_yb), ad_w * 0.5, ad_w * 0.5)
        hw = s * 0.115 * 0.70710678
        bx, by = ad_x0 + s * 0.11, ad_yb - s * 0.11
        p.drawPolygon(QPolygonF([
            QPointF(ad_x0 + s * 0.22, ad_yb - s * 0.22),
            QPointF(bx - hw, by - hw),
            QPointF(bx + hw, by + hw),
        ]))
        p.restore()
        return

    if sym == "double_arrow_horiz":
        if sign.legend:
            ay = inner.center().y() + inner.height() * 0.04
            ah = inner.height() * 0.38
        else:
            ay = inner.top()
            ah = inner.height()
        _draw_arrow(p, QRectF(inner.left(), ay, inner.width() * 0.52, ah), "arrow_left", fg)
        _draw_arrow(p, QRectF(inner.center().x() - inner.width() * 0.02, ay, inner.width() * 0.52, ah), "arrow_right", fg)
        return

    if sym == "double_arrow":
        _draw_arrow(p, QRectF(inner.left(), inner.center().y() - s * 0.15, inner.width() * 0.55, s * 0.45), "arrow_diag_down", fg)
        p.save()
        p.translate(cx, cy)
        p.scale(-1, 1)
        p.translate(-cx, -cy)
        _draw_arrow(p, QRectF(inner.left(), inner.center().y() - s * 0.15, inner.width() * 0.55, s * 0.45), "arrow_diag_down", fg)
        p.restore()
        return

    if sym == "chevron":
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        poly = QPolygonF([
            QPointF(cx - w * 0.25, inner.top() + h * 0.08),
            QPointF(cx + w * 0.05, inner.top() + h * 0.08),
            QPointF(cx + w * 0.35, cy),
            QPointF(cx + w * 0.05, inner.bottom() - h * 0.08),
            QPointF(cx - w * 0.25, inner.bottom() - h * 0.08),
            QPointF(cx + w * 0.05, cy),
        ])
        p.drawPolygon(poly)
        p.restore()
        return

    if sym in ("turn_right", "turn_left", "curve_right", "curve_left"):
        p.save()
        if sign.legend:
            # Place bent/curved arrow cleanly in lower half below legend (e.g. M4-V3 DETOUR)
            p.translate(cx, cy + h * 0.22)
            sc = s * 0.56
        else:
            p.translate(cx, cy)
            sc = s
        if "left" in sym:
            p.scale(-1, 1)
        pen = QPen(fg, max(2.0, sc * 0.12), Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        path = QPainterPath()
        if "turn" in sym:
            path.moveTo(-sc * 0.12, sc * 0.32)
            path.lineTo(-sc * 0.12, -sc * 0.08)
            path.lineTo(sc * 0.18, -sc * 0.08)
        else:
            path.moveTo(-sc * 0.14, sc * 0.32)
            path.cubicTo(-sc * 0.14, 0, -sc * 0.04, -sc * 0.12, sc * 0.18, -sc * 0.12)
        p.drawPath(path)
        # Arrowhead
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        ay = -sc * 0.08 if "turn" in sym else -sc * 0.12
        head = QPolygonF([
            QPointF(sc * 0.34, ay),
            QPointF(sc * 0.12, ay - sc * 0.14),
            QPointF(sc * 0.12, ay + sc * 0.14),
        ])
        p.drawPolygon(head)
        p.restore()
        return

    if sym in ("reverse_curve_right", "reverse_curve_left"):
        p.save()
        p.translate(cx, cy)
        if "left" in sym:
            p.scale(-1, 1)
        pen = QPen(fg, max(2.0, s * 0.10), Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin)
        p.setPen(pen)
        path = QPainterPath()
        path.moveTo(-s * 0.16, s * 0.32)
        path.cubicTo(-s * 0.16, s * 0.05, s * 0.14, s * 0.05, s * 0.14, -s * 0.20)
        p.drawPath(path)
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        p.drawPolygon(QPolygonF([
            QPointF(s * 0.14, -s * 0.35),
            QPointF(s * 0.02, -s * 0.15),
            QPointF(s * 0.26, -s * 0.15),
        ]))
        p.restore()
        return

    if sym in ("cross_road", "side_road", "t_intersection", "y_intersection"):
        p.save()
        pen = QPen(fg, max(2.0, s * 0.105), Qt.SolidLine, Qt.FlatCap)
        p.setPen(pen)
        if sym == "cross_road":
            p.drawLine(QPointF(cx, cy - s * 0.32), QPointF(cx, cy + s * 0.32))
            p.drawLine(QPointF(cx - s * 0.32, cy), QPointF(cx + s * 0.32, cy))
        elif sym == "side_road":
            p.drawLine(QPointF(cx - s * 0.06, cy - s * 0.24), QPointF(cx - s * 0.06, cy + s * 0.24))
            p.drawLine(QPointF(cx - s * 0.06, cy), QPointF(cx + s * 0.23, cy))
        elif sym == "t_intersection":
            p.drawLine(QPointF(cx, cy - s * 0.10), QPointF(cx, cy + s * 0.25))
            p.drawLine(QPointF(cx - s * 0.21, cy - s * 0.10), QPointF(cx + s * 0.21, cy - s * 0.10))
        elif sym == "y_intersection":
            p.drawLine(QPointF(cx, cy + s * 0.01), QPointF(cx, cy + s * 0.26))
            p.drawLine(QPointF(cx, cy + s * 0.01), QPointF(cx - s * 0.165, cy - s * 0.165))
            p.drawLine(QPointF(cx, cy + s * 0.01), QPointF(cx + s * 0.165, cy - s * 0.165))
            p.setPen(Qt.NoPen)
            p.setBrush(fg)
            p.drawEllipse(QPointF(cx, cy + s * 0.01), s * 0.052, s * 0.052)
        p.restore()
        return

    if sym == "roundabout":
        # Official MUTCD W2-6: 3 counter-clockwise curved arrows forming a circle
        p.save()
        r = s * 0.25
        pen = QPen(fg, max(2.0, s * 0.085), Qt.SolidLine, Qt.FlatCap)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        arc_rect = QRectF(cx - r, cy - r, r * 2, r * 2)
        for base_deg in (15, 135, 255):
            p.drawArc(arc_rect, base_deg * 16, 72 * 16)
            # Arrowhead at counter-clockwise leading tip (base_deg + 72)
            tip_rad = math.radians(base_deg + 72)
            tx = cx + r * math.cos(tip_rad)
            ty = cy - r * math.sin(tip_rad)
            # Counter-clockwise tangent vector: (-sin, -cos) in Qt Y-down
            ux, uy = -math.sin(tip_rad), -math.cos(tip_rad)
            nx, ny = -uy, ux
            ah = s * 0.13
            aw = s * 0.095
            p.save()
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(fg))
            p.drawPolygon(QPolygonF([
                QPointF(tx + ux * ah * 0.55, ty + uy * ah * 0.55),
                QPointF(tx - ux * ah * 0.55 + nx * aw, ty - uy * ah * 0.55 + ny * aw),
                QPointF(tx - ux * ah * 0.55 - nx * aw, ty - uy * ah * 0.55 - ny * aw),
            ]))
            p.restore()
        p.restore()
        return

    if sym in ("merge_right", "lane_ends", "added_lane"):
        p.save()
        if sym == "merge_right":
            pen = QPen(fg, max(2.0, s * 0.075), Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin)
            p.setPen(pen)
            p.drawLine(QPointF(cx - s * 0.055, cy + s * 0.26), QPointF(cx - s * 0.055, cy - s * 0.14))
            path = QPainterPath(QPointF(cx + s * 0.175, cy + s * 0.21))
            path.quadTo(QPointF(cx + s * 0.02, cy + s * 0.05), QPointF(cx - s * 0.055, cy - s * 0.06))
            p.drawPath(path)
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(fg))
            p.drawPolygon(QPolygonF([
                QPointF(cx - s * 0.055, cy - s * 0.29),
                QPointF(cx - s * 0.165, cy - s * 0.11),
                QPointF(cx + s * 0.055, cy - s * 0.11),
            ]))
        elif sym == "lane_ends":
            pen = QPen(fg, max(2.0, s * 0.075), Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin)
            p.setPen(pen)
            p.drawLine(QPointF(cx - s * 0.16, cy + s * 0.26), QPointF(cx - s * 0.16, cy - s * 0.26))
            path = QPainterPath(QPointF(cx + s * 0.16, cy + s * 0.26))
            path.lineTo(QPointF(cx + s * 0.16, cy + s * 0.02))
            path.lineTo(QPointF(cx + s * 0.04, cy - s * 0.11))
            path.lineTo(QPointF(cx + s * 0.04, cy - s * 0.26))
            p.drawPath(path)
        else:
            pen = QPen(fg, max(2.0, s * 0.065), Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin)
            p.setPen(pen)
            p.drawLine(QPointF(cx - s * 0.125, cy + s * 0.24), QPointF(cx - s * 0.125, cy - s * 0.13))
            path = QPainterPath(QPointF(cx + s * 0.195, cy + s * 0.22))
            path.quadTo(QPointF(cx + s * 0.125, cy + s * 0.08), QPointF(cx + s * 0.125, cy - s * 0.05))
            path.lineTo(QPointF(cx + s * 0.125, cy - s * 0.13))
            p.drawPath(path)
            p.setPen(QPen(fg, max(1.5, s * 0.028), Qt.SolidLine, Qt.FlatCap))
            p.drawLine(QPointF(cx, cy + s * 0.23), QPointF(cx, cy + s * 0.04))
            p.drawLine(QPointF(cx, cy - s * 0.01), QPointF(cx, cy - s * 0.07))
            p.drawLine(QPointF(cx, cy - s * 0.11), QPointF(cx, cy - s * 0.17))
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(fg))
            for ax in (-s * 0.125, s * 0.125):
                p.drawPolygon(QPolygonF([
                    QPointF(cx + ax, cy - s * 0.26),
                    QPointF(cx + ax - s * 0.085, cy - s * 0.11),
                    QPointF(cx + ax + s * 0.085, cy - s * 0.11),
                ]))
        p.restore()
        return

    if sym == "two_way":
        _draw_arrow(p, QRectF(cx - s * 0.32, cy - s * 0.32, s * 0.32, s * 0.64), "arrow_down", fg)
        _draw_arrow(p, QRectF(cx, cy - s * 0.32, s * 0.32, s * 0.64), "arrow_up", fg)
        return

    if sym in ("two_way_left_only", "two_way_left_center"):
        # Official MUTCD R3-9a / R3-9b: two interlocking opposing 90-deg curved left-turn arrows
        p.save()
        if sym == "two_way_left_only":
            y_mid = cy - h * 0.14
            bh = h * 0.44
        else:
            y_mid = cy + h * 0.015
            bh = h * 0.32
        bw = w * 0.72
        sw_t = max(2.2, min(bw * 0.11, bh * 0.19))
        r_arc = min(bw * 0.18, bh * 0.28)
        # Upper arrow: starts top-left going down, curves right to right-pointing arrowhead
        ux0 = cx - bw * 0.14
        uy0 = y_mid - bh * 0.46
        uy_h = y_mid - bh * 0.14
        ux_tip = cx + bw * 0.46
        ux_base = ux_tip - bw * 0.18
        p1 = QPainterPath(QPointF(ux0, uy0))
        p1.lineTo(ux0, uy_h - r_arc)
        p1.quadTo(QPointF(ux0, uy_h), QPointF(ux0 + r_arc, uy_h))
        p1.lineTo(ux_base, uy_h)
        # Lower arrow: starts bottom-right going up, curves left to left-pointing arrowhead
        lx0 = cx + bw * 0.14
        ly0 = y_mid + bh * 0.46
        ly_h = y_mid + bh * 0.14
        lx_tip = cx - bw * 0.46
        lx_base = lx_tip + bw * 0.18
        p2 = QPainterPath(QPointF(lx0, ly0))
        p2.lineTo(lx0, ly_h + r_arc)
        p2.quadTo(QPointF(lx0, ly_h), QPointF(lx0 - r_arc, ly_h))
        p2.lineTo(lx_base, ly_h)
        p.setPen(QPen(fg, sw_t, Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin))
        p.setBrush(Qt.NoBrush)
        p.drawPath(p1)
        p.drawPath(p2)
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        hh = sw_t * 1.35
        p.drawPolygon(QPolygonF([QPointF(ux_tip, uy_h), QPointF(ux_base - sw_t * 0.2, uy_h - hh), QPointF(ux_base - sw_t * 0.2, uy_h + hh)]))
        p.drawPolygon(QPolygonF([QPointF(lx_tip, ly_h), QPointF(lx_base + sw_t * 0.2, ly_h - hh), QPointF(lx_base + sw_t * 0.2, ly_h + hh)]))
        p.restore()
        return

    if sym in ("divided_hwy", "divided_hwy_ends"):
        # Official MUTCD W6-1 (Divided Highway) / W6-2 (Divided Highway Ends):
        # rounded-nose median island + two opposing S-curved directional arrows
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        is_start = (sym == "divided_hwy")
        rw = s * 0.060
        # Median island (top for W6-1 with bottom semicircular nose; bottom for W6-2 with top nose)
        if is_start:
            y_flat = cy - s * 0.30
            y_nc = cy - s * 0.13
            mp = QPainterPath()
            mp.moveTo(cx - rw, y_flat)
            mp.lineTo(cx + rw, y_flat)
            mp.lineTo(cx + rw, y_nc)
            for k in range(1, 13):
                ang = math.pi * (k / 12.0)  # 0 -> pi (downward semicircle in Qt +Y down)
                mp.lineTo(cx + rw * math.cos(ang), y_nc + rw * math.sin(ang))
            mp.closeSubpath()
        else:
            y_flat = cy + s * 0.30
            y_nc = cy + s * 0.13
            mp = QPainterPath()
            mp.moveTo(cx + rw, y_flat)
            mp.lineTo(cx - rw, y_flat)
            mp.lineTo(cx - rw, y_nc)
            for k in range(1, 13):
                ang = math.pi + math.pi * (k / 12.0)  # pi -> 2pi (upward semicircle in Qt +Y down)
                mp.lineTo(cx + rw * math.cos(ang), y_nc + rw * math.sin(ang))
            mp.closeSubpath()
        p.drawPath(mp)

        # Opposing S-curved arrows (left points DOWN, right points UP)
        x_wide = s * 0.175
        x_narrow = s * 0.095
        sw_a = max(1.8, s * 0.062)
        hw = s * 0.082
        hl = s * 0.135
        pen = QPen(fg, sw_a, Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)

        def _x_at_dgn_y(dy):
            # dy in DGN +Y-up coordinates
            y_c = dy if is_start else -dy
            if y_c <= -s * 0.08:
                return x_narrow
            if y_c >= s * 0.11:
                return x_wide
            t = (y_c - (-s * 0.08)) / (s * 0.19)
            return x_narrow + (x_wide - x_narrow) * 0.5 * (1.0 - math.cos(math.pi * t))

        # Left arrow (points DOWN in DGN, i.e. +Y in Qt)
        l_top_dy = s * 0.25 if is_start else s * 0.27
        l_base_dy = -s * 0.17 if is_start else -s * 0.165
        l_tip_dy = l_base_dy - hl
        lp = QPainterPath()
        for k in range(17):
            dy = l_top_dy + (l_base_dy - l_top_dy) * (k / 16.0)
            px, py = cx - _x_at_dgn_y(dy), cy - dy
            if k == 0:
                lp.moveTo(px, py)
            else:
                lp.lineTo(px, py)
        p.drawPath(lp)

        # Right arrow (points UP in DGN, i.e. -Y in Qt)
        r_bot_dy = -s * 0.27 if is_start else -s * 0.25
        r_base_dy = s * 0.165 if is_start else s * 0.17
        r_tip_dy = r_base_dy + hl
        rp = QPainterPath()
        for k in range(17):
            dy = r_bot_dy + (r_base_dy - r_bot_dy) * (k / 16.0)
            px, py = cx + _x_at_dgn_y(dy), cy - dy
            if k == 0:
                rp.moveTo(px, py)
            else:
                rp.lineTo(px, py)
        p.drawPath(rp)

        # Arrowheads
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        lx_tip = cx - _x_at_dgn_y(l_base_dy)
        p.drawPolygon(QPolygonF([
            QPointF(lx_tip, cy - l_tip_dy),
            QPointF(lx_tip - hw, cy - (l_base_dy + s * 0.01)),
            QPointF(lx_tip + hw, cy - (l_base_dy + s * 0.01)),
        ]))
        rx_tip = cx + _x_at_dgn_y(r_base_dy)
        p.drawPolygon(QPolygonF([
            QPointF(rx_tip, cy - r_tip_dy),
            QPointF(rx_tip - hw, cy - (r_base_dy - s * 0.01)),
            QPointF(rx_tip + hw, cy - (r_base_dy - s * 0.01)),
        ]))
        p.restore()
        return

    if sym == "signal":
        p.save()
        bw, bh = s * 0.26, s * 0.56
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(QColor(COL_BLACK)))
        p.drawRoundedRect(QRectF(cx - bw / 2, cy - bh / 2, bw, bh), 4, 4)
        r = bw * 0.28
        for idx, col in enumerate([COL_RED, COL_YELLOW, COL_GREEN]):
            p.setBrush(QBrush(QColor(col)))
            p.drawEllipse(QPointF(cx, cy - bh * 0.30 + idx * bh * 0.30), r, r)
        p.restore()
        return

    if sym == "stop_ahead":
        p.save()
        oct_r = QRectF(cx - s * 0.20, cy - s * 0.06, s * 0.40, s * 0.40)
        p.setPen(QPen(QColor(COL_WHITE), 1.5))
        p.setBrush(QBrush(QColor(COL_RED)))
        p.drawPolygon(_make_octagon(oct_r))
        _draw_arrow(p, QRectF(cx - s * 0.16, cy - s * 0.36, s * 0.32, s * 0.28), "arrow_up", fg)
        p.restore()
        return

    if sym == "yield_ahead":
        p.save()
        tri_r = QRectF(cx - s * 0.20, cy - s * 0.04, s * 0.40, s * 0.38)
        p.setPen(QPen(QColor(COL_RED), max(2.0, s * 0.07)))
        p.setBrush(QBrush(QColor(COL_WHITE)))
        p.drawPolygon(_make_yield(tri_r))
        _draw_arrow(p, QRectF(cx - s * 0.16, cy - s * 0.36, s * 0.32, s * 0.28), "arrow_up", fg)
        p.restore()
        return

    if sym == "do_not_enter":
        p.save()
        # Official MUTCD R5-1: 35" dia red circle on 36"x36" white plate + white bar
        r = min(w, h) * 0.465
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(QColor(COL_RED)))
        p.drawEllipse(QPointF(cx, cy), r, r)
        p.setBrush(QBrush(QColor(COL_WHITE)))
        p.drawRect(QRectF(cx - r * 0.76, cy - r * 0.155, r * 1.52, r * 0.31))
        p.restore()
        return

    if sym in ("no_left", "no_right", "no_u", "no_u_left", "no_parking", "no_parking_top", "no_trucks", "no_bike", "no_ped"):
        p.save()
        if sym == "no_parking_top":
            cy_p = inner.top() + inner.height() * 0.34
            r_p = s * 0.30
            p.setPen(QPen(fg))
            f_p = QFont("Arial", max(8, int(r_p * 1.15)), QFont.Bold)
            p.setFont(f_p)
            p.drawText(QRectF(cx - r_p, cy_p - r_p, r_p * 2.0, r_p * 2.0), Qt.AlignCenter, "P")
            pen_r = QPen(QColor(COL_RED), max(2.0, r_p * 0.24))
            p.setPen(pen_r)
            p.setBrush(Qt.NoBrush)
            p.drawEllipse(QPointF(cx, cy_p), r_p, r_p)
            d_p = r_p * 0.70
            p.drawLine(QPointF(cx - d_p, cy_p - d_p), QPointF(cx + d_p, cy_p + d_p))
            p.restore()
            return
        if sym == "no_right":
            _draw_symbol_inner_turn(p, cx, cy, s * 0.75, fg, flip=False)
        elif sym == "no_left":
            _draw_symbol_inner_turn(p, cx, cy, s * 0.75, fg, flip=True)
        elif sym == "no_u":
            pen = QPen(fg, max(2.0, s * 0.085), Qt.SolidLine, Qt.FlatCap)
            p.setPen(pen)
            p.setBrush(Qt.NoBrush)
            r_u = s * 0.11
            path = QPainterPath()
            path.moveTo(cx + r_u, cy + s * 0.20)
            path.lineTo(cx + r_u, cy - s * 0.05)
            path.arcTo(QRectF(cx - r_u, cy - s * 0.05 - r_u, r_u * 2.0, r_u * 2.0), 0, 180)
            path.lineTo(cx - r_u, cy + s * 0.09)
            p.drawPath(path)
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(fg))
            p.drawPolygon(QPolygonF([
                QPointF(cx - r_u, cy + s * 0.22),
                QPointF(cx - r_u - s * 0.10, cy + s * 0.07),
                QPointF(cx - r_u + s * 0.10, cy + s * 0.07),
            ]))
        elif sym == "no_u_left":
            # MUTCD R3-18: combined U-turn arch + left-turn horizontal branch inside red circle
            pen = QPen(fg, max(2.0, s * 0.072), Qt.SolidLine, Qt.FlatCap)
            p.setPen(pen)
            p.setBrush(Qt.NoBrush)
            r_u = s * 0.095
            cx_u = cx + s * 0.045
            cy_u = cy - s * 0.055
            path = QPainterPath()
            path.moveTo(cx_u + r_u, cy + s * 0.20)
            path.lineTo(cx_u + r_u, cy_u)
            path.arcTo(QRectF(cx_u - r_u, cy_u - r_u, r_u * 2.0, r_u * 2.0), 0, 180)
            path.lineTo(cx_u - r_u, cy + s * 0.09)
            p.drawPath(path)
            p.drawLine(QPointF(cx_u - r_u, cy_u - s * 0.01), QPointF(cx - s * 0.17, cy_u - s * 0.01))
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(fg))
            p.drawPolygon(QPolygonF([
                QPointF(cx_u - r_u, cy + s * 0.21),
                QPointF(cx_u - r_u - s * 0.08, cy + s * 0.075),
                QPointF(cx_u - r_u + s * 0.08, cy + s * 0.075),
            ]))
            p.drawPolygon(QPolygonF([
                QPointF(cx - s * 0.27, cy_u - s * 0.01),
                QPointF(cx - s * 0.145, cy_u - s * 0.09),
                QPointF(cx - s * 0.145, cy_u + s * 0.07),
            ]))
        elif sym == "no_trucks":
            _draw_truck(p, QRectF(cx - s * 0.28, cy - s * 0.20, s * 0.56, s * 0.40), fg)
        elif sym == "no_bike":
            _draw_bike(p, QRectF(cx - s * 0.28, cy - s * 0.20, s * 0.56, s * 0.40), fg)
        elif sym == "no_ped":
            p.setPen(Qt.NoPen)
            sc = s * 0.85
            bg_q = QColor(sign.bg_color)
            for is_hole, poly_pts in _FHWA_PERSON_SILHOUETTES["ped"]:
                p.setBrush(QBrush(bg_q if is_hole else fg))
                p.drawPolygon(QPolygonF([QPointF(cx + x * sc, cy - y * sc) for x, y in poly_pts]))
        # Red prohibition ring + slash
        r = s * 0.37
        pen = QPen(QColor(COL_RED), max(2.2, s * 0.09))
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        p.drawEllipse(QPointF(cx, cy), r, r)
        d = r * 0.70
        p.drawLine(QPointF(cx - d, cy - d), QPointF(cx + d, cy + d))
        p.restore()
        return

    if sym == "rr":
        p.save()
        pen = QPen(fg, max(2.0, s * 0.09))
        p.setPen(pen)
        d = s * 0.32
        p.drawLine(QPointF(cx - d, cy - d), QPointF(cx + d, cy + d))
        p.drawLine(QPointF(cx - d, cy + d), QPointF(cx + d, cy - d))
        p.restore()
        return

    if sym == "truck":
        if sign.code == "W7-1":
            # Official MUTCD W7-1 Hill: black wedge slope + truck angled downhill
            p.save()
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(fg))
            p.drawPolygon(QPolygonF([
                QPointF(cx - s * 0.36, cy + s * 0.24),
                QPointF(cx + s * 0.36, cy + s * 0.24),
                QPointF(cx - s * 0.36, cy - s * 0.06),
            ]))
            p.translate(cx + s * 0.02, cy - s * 0.06)
            p.rotate(22.0)
            p.scale(-1, 1)  # cab facing downhill right
            _draw_truck(p, QRectF(-s * 0.24, -s * 0.16, s * 0.48, s * 0.28), fg)
            p.restore()
            return
        target = QRectF(cx - s * 0.32, cy - s * 0.18, s * 0.64, s * 0.38)
        if sign.legend:
            target = QRectF(cx - s * 0.26, cy + s * 0.04, s * 0.52, s * 0.30)
        _draw_truck(p, target, fg)
        return

    if sym in _FHWA_PERSON_SILHOUETTES:
        p.save()
        p.setPen(Qt.NoPen)
        sc = s * (1.08 if sign.shape == "pentagon" else 1.56)
        yo = h * (0.04 if sign.shape == "pentagon" else 0.0)
        bg_q = QColor(sign.bg_color)
        for is_hole, poly_pts in _FHWA_PERSON_SILHOUETTES[sym]:
            p.setBrush(QBrush(bg_q if is_hole else fg))
            p.drawPolygon(QPolygonF([QPointF(cx + x * sc, cy + yo - y * sc) for x, y in poly_pts]))
        p.restore()
        return

    if sym == "bike":
        target = QRectF(cx - s * 0.30, cy - s * 0.20, s * 0.60, s * 0.40)
        if sign.legend:
            target = QRectF(cx - s * 0.24, inner.bottom() - h * 0.36, s * 0.48, h * 0.30)
        _draw_bike(p, target, fg)
        return

    if sym == "bike_lane_control":
        p.save()
        # Left black bike-lane panel with white bike + white "BIKE / LANE", right white lane with up arrow
        left_box = QRectF(inner.left() + w * 0.04, inner.top() + h * 0.06, w * 0.44, h * 0.88)
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(QColor(COL_BLACK)))
        p.drawRoundedRect(left_box, 2, 2)
        _draw_bike(p, QRectF(left_box.left() + 3, left_box.top() + left_box.height() * 0.10,
                             left_box.width() - 6, left_box.height() * 0.36), QColor(COL_WHITE))
        p.setPen(QPen(QColor(COL_WHITE)))
        bf = QFont("Arial Narrow")
        bf.setBold(True)
        bf.setPixelSize(max(6, int(left_box.height() * 0.165)))
        p.setFont(bf)
        p.drawText(QRectF(left_box.left(), left_box.center().y() - left_box.height() * 0.02,
                          left_box.width(), left_box.height() * 0.46),
                   Qt.AlignCenter, "BIKE\nLANE")
        _draw_arrow(p, QRectF(inner.center().x() + w * 0.04, inner.top() + h * 0.14,
                              w * 0.40, h * 0.72), "arrow_up", fg)
        p.restore()
        return

    if sym == "bike_passing":
        # Official MUTCD R4-19: rear-view car (left) + double-headed arrow (center) + bicycle (right)
        p.save()
        bg_c = QColor(sign.bg_color)
        cw = w * 0.28
        ch = h * 0.21
        car_cx = inner.left() + w * 0.22
        car_bot = inner.bottom() - h * 0.11
        car_top = car_bot - ch
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        # Tires
        tw_c, th_c = cw * 0.18, ch * 0.24
        p.drawRoundedRect(QRectF(car_cx - cw * 0.44, car_bot - th_c, tw_c, th_c), 1.5, 1.5)
        p.drawRoundedRect(QRectF(car_cx + cw * 0.26, car_bot - th_c, tw_c, th_c), 1.5, 1.5)
        # Lower car body
        p.drawRoundedRect(QRectF(car_cx - cw * 0.50, car_bot - ch * 0.58, cw, ch * 0.42), 2, 2)
        # Side mirrors
        p.drawRoundedRect(QRectF(car_cx - cw * 0.57, car_bot - ch * 0.62, cw * 0.11, ch * 0.09), 1, 1)
        p.drawRoundedRect(QRectF(car_cx + cw * 0.46, car_bot - ch * 0.62, cw * 0.11, ch * 0.09), 1, 1)
        # Upper cabin trapezoid
        p.drawPolygon(QPolygonF([
            QPointF(car_cx - cw * 0.42, car_bot - ch * 0.54),
            QPointF(car_cx + cw * 0.42, car_bot - ch * 0.54),
            QPointF(car_cx + cw * 0.30, car_top),
            QPointF(car_cx - cw * 0.30, car_top),
        ]))
        # Rear windshield + taillights + license plate cutouts
        p.setBrush(QBrush(bg_c))
        p.drawPolygon(QPolygonF([
            QPointF(car_cx - cw * 0.33, car_bot - ch * 0.59),
            QPointF(car_cx + cw * 0.33, car_bot - ch * 0.59),
            QPointF(car_cx + cw * 0.23, car_top + ch * 0.09),
            QPointF(car_cx - cw * 0.23, car_top + ch * 0.09),
        ]))
        p.drawRect(QRectF(car_cx - cw * 0.42, car_bot - ch * 0.44, cw * 0.18, ch * 0.11))
        p.drawRect(QRectF(car_cx + cw * 0.24, car_bot - ch * 0.44, cw * 0.18, ch * 0.11))
        p.drawRect(QRectF(car_cx - cw * 0.10, car_bot - ch * 0.41, cw * 0.20, ch * 0.10))

        # Double-headed horizontal clearance arrow in center
        mid_y = car_bot - ch * 0.46
        ax_l = inner.left() + w * 0.41
        ax_r = inner.left() + w * 0.59
        ah_w = w * 0.055
        ah_h = s * 0.055
        p.setPen(QPen(fg, max(1.5, s * 0.032), Qt.SolidLine, Qt.FlatCap))
        p.drawLine(QPointF(ax_l + ah_w * 0.75, mid_y), QPointF(ax_r - ah_w * 0.75, mid_y))
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        p.drawPolygon(QPolygonF([
            QPointF(ax_l, mid_y),
            QPointF(ax_l + ah_w, mid_y - ah_h),
            QPointF(ax_l + ah_w, mid_y + ah_h),
        ]))
        p.drawPolygon(QPolygonF([
            QPointF(ax_r, mid_y),
            QPointF(ax_r - ah_w, mid_y - ah_h),
            QPointF(ax_r - ah_w, mid_y + ah_h),
        ]))

        # Bicycle on right
        _draw_bike(p, QRectF(inner.right() - w * 0.36, car_bot - ch * 0.96,
                             w * 0.29, ch * 0.96), fg)
        p.restore()
        return

    if sym in ("ped_push_walk", "ped_push_cross"):
        # Official MUTCD R10-3b/c/d/e & R10-4b pedestrian push-button symbols:
        # Walking person (+ upraised hand for R10-3b/c/d/e) in middle, right arrow at bottom
        p.save()
        def _draw_walker_qt(wcx, wcy, wh):
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(fg))
            hr = wh * 0.12
            p.drawEllipse(QPointF(wcx + wh * 0.02, wcy - wh * 0.36), hr, hr)
            pen_w = QPen(fg, max(1.6, wh * 0.11), Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
            p.setPen(pen_w)
            p.drawLine(QPointF(wcx, wcy - wh * 0.22), QPointF(wcx - wh * 0.03, wcy + wh * 0.06))
            p.drawLine(QPointF(wcx - wh * 0.01, wcy - wh * 0.14), QPointF(wcx + wh * 0.16, wcy - wh * 0.02))
            p.drawLine(QPointF(wcx - wh * 0.01, wcy - wh * 0.14), QPointF(wcx - wh * 0.17, wcy - wh * 0.01))
            p.drawLine(QPointF(wcx - wh * 0.03, wcy + wh * 0.06), QPointF(wcx + wh * 0.15, wcy + wh * 0.42))
            p.drawLine(QPointF(wcx - wh * 0.03, wcy + wh * 0.06), QPointF(wcx - wh * 0.17, wcy + wh * 0.42))

        def _draw_hand_qt(hcx, hcy, hh):
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(fg))
            # Palm
            p.drawRoundedRect(QRectF(hcx - hh * 0.22, hcy - hh * 0.02, hh * 0.44, hh * 0.42), 2, 2)
            # 4 upright fingers + thumb
            fw_h = hh * 0.085
            for idx_f, (fx, fh_f) in enumerate([(-0.17, 0.34), (-0.06, 0.40), (0.05, 0.39), (0.16, 0.31)]):
                p.drawRoundedRect(QRectF(hcx + hh * fx - fw_h * 0.5, hcy - hh * fh_f, fw_h, hh * (fh_f + 0.04)), 1.2, 1.2)
            p.drawRoundedRect(QRectF(hcx - hh * 0.33, hcy + hh * 0.02, hh * 0.14, hh * 0.22), 1.2, 1.2)

        sym_y = inner.top() + h * 0.58
        if sym == "ped_push_walk":
            _draw_walker_qt(cx, sym_y, h * 0.26)
        else:
            _draw_walker_qt(cx - w * 0.20, sym_y, h * 0.22)
            _draw_hand_qt(cx + w * 0.20, sym_y, h * 0.21)

        # Bottom horizontal right-pointing arrow
        ay = inner.bottom() - h * 0.14
        ax_l, ax_r = cx - w * 0.26, cx + w * 0.26
        ah_w, ah_h = w * 0.16, h * 0.065
        p.setPen(QPen(fg, max(1.8, h * 0.035), Qt.SolidLine, Qt.FlatCap))
        p.drawLine(QPointF(ax_l, ay), QPointF(ax_r - ah_w * 0.75, ay))
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        p.drawPolygon(QPolygonF([
            QPointF(ax_r, ay),
            QPointF(ax_r - ah_w, ay - ah_h),
            QPointF(ax_r - ah_w, ay + ah_h),
        ]))
        p.restore()
        return

    if sym == "ev_charging":
        p.save()
        # Lightning bolt + plug silhouette in lower half (or center if short legend)
        cy_ev = inner.bottom() - h * 0.22 if len(sign.legend) > 3 else cy + h * 0.12
        bh = min(w, h) * 0.34
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        bolt = QPolygonF([
            QPointF(cx + bh * 0.08, cy_ev - bh * 0.55),
            QPointF(cx - bh * 0.32, cy_ev + bh * 0.05),
            QPointF(cx - bh * 0.02, cy_ev + bh * 0.05),
            QPointF(cx - bh * 0.14, cy_ev + bh * 0.55),
            QPointF(cx + bh * 0.32, cy_ev - bh * 0.08),
            QPointF(cx + bh * 0.02, cy_ev - bh * 0.08),
        ])
        p.drawPolygon(bolt)
        p.restore()
        return

    if sym == "no_phone":
        p.save()
        cy_p = inner.bottom() - h * 0.26
        r = min(w, h) * 0.22
        # Phone rectangle
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        p.drawRoundedRect(QRectF(cx - r * 0.38, cy_p - r * 0.62, r * 0.76, r * 1.24), 2, 2)
        p.setBrush(QBrush(QColor(COL_WHITE)))
        p.drawRect(QRectF(cx - r * 0.24, cy_p - r * 0.42, r * 0.48, r * 0.72))
        # Red prohibition ring + slash
        pen = QPen(QColor(COL_RED), max(2.0, r * 0.24))
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        p.drawEllipse(QPointF(cx, cy_p), r, r)
        d = r * 0.70
        p.drawLine(QPointF(cx - d, cy_p - d), QPointF(cx + d, cy_p + d))
        p.restore()
        return

    if sym == "side_road_acute":
        p.save()
        pen = QPen(fg, max(2.0, s * 0.12), Qt.SolidLine, Qt.FlatCap)
        p.setPen(pen)
        p.drawLine(QPointF(cx - s * 0.08, cy - s * 0.30), QPointF(cx - s * 0.08, cy + s * 0.30))
        p.drawLine(QPointF(cx - s * 0.08, cy + s * 0.04), QPointF(cx + s * 0.24, cy - s * 0.24))
        p.restore()
        return

    if sym == "dual_merge_center":
        p.save()
        # Official MUTCD 11th Ed. W4-8: symmetric left & right lane edges tapering smoothly to center
        # + dashed center lane divider in the lower two-lane section
        pen = QPen(fg, max(2.0, s * 0.085), Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        left_path = QPainterPath()
        left_path.moveTo(cx - s * 0.24, cy + s * 0.30)
        left_path.lineTo(cx - s * 0.24, cy + s * 0.10)
        left_path.lineTo(cx - s * 0.12, cy - s * 0.08)
        left_path.lineTo(cx - s * 0.12, cy - s * 0.30)
        p.drawPath(left_path)

        right_path = QPainterPath()
        right_path.moveTo(cx + s * 0.24, cy + s * 0.30)
        right_path.lineTo(cx + s * 0.24, cy + s * 0.10)
        right_path.lineTo(cx + s * 0.12, cy - s * 0.08)
        right_path.lineTo(cx + s * 0.12, cy - s * 0.30)
        p.drawPath(right_path)

        # Dashed center lane divider between the two merging lanes
        dash_pen = QPen(fg, max(1.6, s * 0.05), Qt.SolidLine, Qt.FlatCap)
        p.setPen(dash_pen)
        p.drawLine(QPointF(cx, cy + s * 0.30), QPointF(cx, cy + s * 0.16))
        p.drawLine(QPointF(cx, cy + s * 0.08), QPointF(cx, cy - s * 0.04))
        p.restore()
        return

    if sym in ("two_way_3lane", "two_way_3lane_r"):
        if sym == "two_way_3lane":
            _draw_arrow(p, QRectF(cx - s * 0.36, cy - s * 0.30, s * 0.24, s * 0.60), "arrow_down", fg)
            _draw_arrow(p, QRectF(cx - s * 0.12, cy - s * 0.30, s * 0.24, s * 0.60), "arrow_down", fg)
            _draw_arrow(p, QRectF(cx + s * 0.12, cy - s * 0.30, s * 0.24, s * 0.60), "arrow_up", fg)
        else:
            _draw_arrow(p, QRectF(cx - s * 0.36, cy - s * 0.30, s * 0.24, s * 0.60), "arrow_down", fg)
            _draw_arrow(p, QRectF(cx - s * 0.12, cy - s * 0.30, s * 0.24, s * 0.60), "arrow_up", fg)
            _draw_arrow(p, QRectF(cx + s * 0.12, cy - s * 0.30, s * 0.24, s * 0.60), "arrow_up", fg)
        return

    if sym == "speed_feedback":
        p.save()
        # Dark LED readout panel in bottom half with amber digits
        led_rect = QRectF(inner.left() + w * 0.10, inner.center().y() + h * 0.04, w * 0.80, h * 0.40)
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(QColor(COL_BLACK)))
        p.drawRoundedRect(led_rect, 2, 2)
        p.setPen(QPen(QColor("#FFB000")))
        f = QFont("Arial Narrow", max(6, int(led_rect.height() * 0.58)), QFont.Bold)
        p.setFont(f)
        p.drawText(led_rect, Qt.AlignCenter, "35")
        p.restore()
        return

    if sym == "deer":
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        sc = s * (0.95 if sign.legend else 1.65)
        yo = h * (0.16 if sign.legend else 0.0)
        poly = QPolygonF([QPointF(cx + x * sc, cy + yo - y * sc) for x, y in _DEER_SILHOUETTE_PTS])
        p.drawPolygon(poly)
        p.restore()
        return

    if sym in ("keep_right", "keep_left"):
        p.save()
        sgn = 1.0 if sym == "keep_right" else -1.0
        # Official MUTCD R4-7 / R4-8: rounded-nose median island + smooth S-curved pass-around arrow
        y_top = cy - h * 0.37
        y_nc = cy - h * 0.16
        mx = cx - sgn * w * 0.14
        rw = w * 0.075
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        # Top median flange + vertical pier with semicircular bottom nose
        p.drawRect(QRectF(mx - w * 0.13, y_top, w * 0.26, h * 0.042))
        pier = QPainterPath()
        pier.moveTo(mx - rw, y_top)
        pier.lineTo(mx + rw, y_top)
        pier.lineTo(mx + rw, y_nc)
        pier.arcTo(QRectF(mx - rw, y_nc - rw, rw * 2.0, rw * 2.0), 0, -180)
        pier.closeSubpath()
        p.drawPath(pier)
        # Smooth S-curved arrow shaft sweeping around median nose
        x0 = cx - sgn * w * 0.01
        x1 = cx + sgn * w * 0.21
        y0 = cy - h * 0.025
        y1 = cy - h * 0.24
        shaft = QPainterPath(QPointF(x0, y0))
        for k in range(1, 17):
            t = k / 16.0
            px = x0 + (x1 - x0) * 0.5 * (1.0 - math.cos(math.pi * t))
            py = y0 + (y1 - y0) * t
            shaft.lineTo(px, py)
        shaft.lineTo(x1, cy - h * 0.27)
        p.setPen(QPen(fg, max(2.5, w * 0.095), Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin))
        p.setBrush(Qt.NoBrush)
        p.drawPath(shaft)
        # Bold MUTCD upward arrowhead
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        p.drawPolygon(QPolygonF([
            QPointF(x1, cy - h * 0.385),
            QPointF(x1 + w * 0.12, cy - h * 0.235),
            QPointF(x1 + w * 0.047, cy - h * 0.258),
            QPointF(x1 - w * 0.047, cy - h * 0.258),
            QPointF(x1 - w * 0.12, cy - h * 0.235),
        ]))
        p.restore()
        return

    if sym == "low_clearance":
        _draw_arrow(p, QRectF(cx - s * 0.14, inner.top() - s * 0.08, s * 0.28, s * 0.26), "arrow_down", fg)
        _draw_arrow(p, QRectF(cx - s * 0.14, inner.bottom() - s * 0.18, s * 0.28, s * 0.26), "arrow_up", fg)
        return

    if sym in ("one_way_left", "one_way_right"):
        # Full-plate wide white arrow so "ONE WAY" text sits cleanly inside the arrow shaft
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(QColor(COL_WHITE)))
        ax0, ax1 = inner.left() - w * 0.04, inner.right() + w * 0.04
        aw = ax1 - ax0
        ah = h * 0.96
        sh_h = ah * 0.52
        hw = aw * 0.24
        if sym == "one_way_right":
            poly = QPolygonF([
                QPointF(ax0, cy - sh_h / 2), QPointF(ax1 - hw, cy - sh_h / 2),
                QPointF(ax1 - hw, cy - ah / 2), QPointF(ax1, cy),
                QPointF(ax1 - hw, cy + ah / 2), QPointF(ax1 - hw, cy + sh_h / 2),
                QPointF(ax0, cy + sh_h / 2),
            ])
        else:
            poly = QPolygonF([
                QPointF(ax1, cy - sh_h / 2), QPointF(ax0 + hw, cy - sh_h / 2),
                QPointF(ax0 + hw, cy - ah / 2), QPointF(ax0, cy),
                QPointF(ax0 + hw, cy + ah / 2), QPointF(ax0 + hw, cy + sh_h / 2),
                QPointF(ax1, cy + sh_h / 2),
            ])
        p.drawPolygon(poly)
        p.restore()
        return

    if sym in ("hm_green", "hm_no", "truck_green"):
        p.save()
        ring_col = QColor(COL_RED) if sym == "hm_no" else QColor(COL_GREEN)
        r = s * 0.42
        p.setPen(QPen(ring_col, max(2.2, s * 0.10)))
        p.setBrush(Qt.NoBrush)
        p.drawEllipse(QPointF(cx, cy), r, r)
        if sym == "truck_green":
            _draw_truck(p, QRectF(cx - s * 0.30, cy - s * 0.18, s * 0.60, s * 0.36), fg)
        if sym == "hm_no":
            d = r * 0.70
            p.drawLine(QPointF(cx - d, cy - d), QPointF(cx + d, cy + d))
        p.restore()
        return

    if sym == "airplane":
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        poly = QPolygonF([
            QPointF(cx, cy - s * 0.44),
            QPointF(cx + s * 0.07, cy - s * 0.30),
            QPointF(cx + s * 0.07, cy - s * 0.10),
            QPointF(cx + s * 0.44, cy + s * 0.08),
            QPointF(cx + s * 0.44, cy + s * 0.17),
            QPointF(cx + s * 0.07, cy + s * 0.08),
            QPointF(cx + s * 0.06, cy + s * 0.30),
            QPointF(cx + s * 0.20, cy + s * 0.40),
            QPointF(cx + s * 0.20, cy + s * 0.45),
            QPointF(cx, cy + s * 0.40),
            QPointF(cx - s * 0.20, cy + s * 0.45),
            QPointF(cx - s * 0.20, cy + s * 0.40),
            QPointF(cx - s * 0.06, cy + s * 0.30),
            QPointF(cx - s * 0.07, cy + s * 0.08),
            QPointF(cx - s * 0.44, cy + s * 0.17),
            QPointF(cx - s * 0.44, cy + s * 0.08),
            QPointF(cx - s * 0.07, cy - s * 0.10),
            QPointF(cx - s * 0.07, cy - s * 0.30),
        ])
        p.drawPolygon(poly)
        p.restore()
        return

    if sym == "tent":
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        p.drawPolygon(QPolygonF([QPointF(cx, cy - s * 0.36), QPointF(cx + s * 0.44, cy + s * 0.34), QPointF(cx - s * 0.44, cy + s * 0.34)]))
        p.setBrush(QBrush(QColor(sign.bg_color)))
        p.drawPolygon(QPolygonF([QPointF(cx, cy + s * 0.02), QPointF(cx + s * 0.14, cy + s * 0.34), QPointF(cx - s * 0.14, cy + s * 0.34)]))
        p.restore()
        return

    if sym == "first_aid":
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        arm, thick = s * 0.38, s * 0.24
        p.drawRect(QRectF(cx - thick / 2, cy - arm, thick, arm * 2))
        p.drawRect(QRectF(cx - arm, cy - thick / 2, arm * 2, thick))
        p.restore()
        return

    if sym == "picnic":
        p.save()
        p.setPen(QPen(fg, max(2.0, s * 0.09), Qt.SolidLine, Qt.FlatCap))
        p.drawLine(QPointF(cx - s * 0.34, cy - s * 0.14), QPointF(cx + s * 0.34, cy - s * 0.14))
        p.drawLine(QPointF(cx - s * 0.42, cy + s * 0.08), QPointF(cx + s * 0.42, cy + s * 0.08))
        p.drawLine(QPointF(cx - s * 0.20, cy - s * 0.14), QPointF(cx - s * 0.34, cy + s * 0.32))
        p.drawLine(QPointF(cx + s * 0.20, cy - s * 0.14), QPointF(cx + s * 0.34, cy + s * 0.32))
        p.restore()
        return

    if sym == "restroom":
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        p.drawRect(QRectF(cx - s * 0.03, cy - s * 0.36, s * 0.06, s * 0.72))
        for ox, is_w in ((-s * 0.24, False), (s * 0.24, True)):
            p.drawEllipse(QPointF(cx + ox, cy - s * 0.26), s * 0.08, s * 0.08)
            if is_w:
                p.drawPolygon(QPolygonF([
                    QPointF(cx + ox, cy - s * 0.14), QPointF(cx + ox + s * 0.14, cy + s * 0.16),
                    QPointF(cx + ox - s * 0.14, cy + s * 0.16),
                ]))
            else:
                p.drawRect(QRectF(cx + ox - s * 0.09, cy - s * 0.14, s * 0.18, s * 0.28))
            p.drawRect(QRectF(cx + ox - s * 0.07, cy + s * 0.14, s * 0.05, s * 0.22))
            p.drawRect(QRectF(cx + ox + s * 0.02, cy + s * 0.14, s * 0.05, s * 0.22))
        p.restore()
        return

    if sym == "wheelchair":
        # Official MUTCD International Symbol of Accessibility (ISA):
        # Solid head, torso + forward arm, seat + angled lower leg + foot, open C-arc wheel
        p.save()
        has_leg = bool((sign.legend or "").strip())
        cy_w = inner.top() + inner.height() * 0.69 if has_leg else cy
        sw = s * 0.62 if has_leg else s
        w_fg = fg
        if has_leg:
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(QColor(COL_BLUE)))
            p.drawRoundedRect(QRectF(cx - sw * 0.46, cy_w - sw * 0.46, sw * 0.92, sw * 0.92), sw * 0.08, sw * 0.08)
            w_fg = QColor(COL_WHITE)
        # Open C-arc wheel (122 deg CCW to 338 deg so it does not cut through torso/seat)
        wcx, wcy = cx - sw * 0.065, cy_w + sw * 0.140
        wr = sw * 0.185
        p.setPen(QPen(w_fg, max(2.0, sw * 0.060), Qt.SolidLine, Qt.FlatCap))
        p.setBrush(Qt.NoBrush)
        p.drawArc(QRectF(wcx - wr, wcy - wr, wr * 2.0, wr * 2.0), int(122 * 16), int(216 * 16))
        # Continuous body: torso -> seat -> lower leg -> foot
        p.setPen(QPen(w_fg, max(2.0, sw * 0.068), Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        body_path = QPainterPath()
        body_path.moveTo(cx - sw * 0.075, cy_w - sw * 0.195)
        body_path.lineTo(cx - sw * 0.075, cy_w + sw * 0.055)
        body_path.lineTo(cx + sw * 0.165, cy_w + sw * 0.055)
        body_path.lineTo(cx + sw * 0.250, cy_w + sw * 0.295)
        body_path.lineTo(cx + sw * 0.315, cy_w + sw * 0.270)
        p.drawPath(body_path)
        # Forward arm at chest height
        p.setPen(QPen(w_fg, max(1.8, sw * 0.058), Qt.SolidLine, Qt.RoundCap))
        p.drawLine(QPointF(cx - sw * 0.075, cy_w - sw * 0.075), QPointF(cx + sw * 0.115, cy_w - sw * 0.075))
        # Solid head
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(w_fg))
        p.drawEllipse(QPointF(cx - sw * 0.075, cy_w - sw * 0.295), sw * 0.072, sw * 0.072)
        p.restore()
        return

    if sym == "anchor":
        p.save()
        p.setPen(QPen(fg, max(2.0, s * 0.08), Qt.SolidLine, Qt.RoundCap))
        p.setBrush(Qt.NoBrush)
        p.drawEllipse(QPointF(cx, cy - s * 0.32), s * 0.08, s * 0.08)
        p.drawLine(QPointF(cx, cy - s * 0.24), QPointF(cx, cy + s * 0.32))
        p.drawLine(QPointF(cx - s * 0.20, cy - s * 0.10), QPointF(cx + s * 0.20, cy - s * 0.10))
        p.drawArc(QRectF(cx - s * 0.32, cy - s * 0.06, s * 0.64, s * 0.42), 200 * 16, 140 * 16)
        p.restore()
        return

    if sym == "fish":
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        p.drawEllipse(QPointF(cx - s * 0.06, cy), s * 0.30, s * 0.16)
        p.drawPolygon(QPolygonF([
            QPointF(cx + s * 0.18, cy), QPointF(cx + s * 0.40, cy - s * 0.18),
            QPointF(cx + s * 0.40, cy + s * 0.18),
        ]))
        p.restore()
        return

    if sym in ("om_dots_yellow", "om_dots_red", "om_dots_v"):
        p.save()
        dot_col = QColor(COL_YELLOW) if sym != "om_dots_red" else QColor(COL_RED)
        ring_pen = QPen(QColor(COL_BLACK) if sign.bg_color in (COL_YELLOW, COL_WHITE) else QColor(COL_WHITE), 1.0)
        p.setPen(ring_pen)
        p.setBrush(QBrush(dot_col))
        if sym == "om_dots_v":
            r = min(w, h) * 0.24
            for oy in (-h * 0.30, 0.0, h * 0.30):
                p.drawEllipse(QPointF(cx, cy + oy), r, r)
        else:
            r = s * 0.095
            step = s * 0.26
            for dx in (-step, 0.0, step):
                for dy in (-step, 0.0, step):
                    if abs(dx) + abs(dy) <= step * 1.5:
                        p.drawEllipse(QPointF(cx + dx, cy + dy), r, r)
        p.restore()
        return

    if sym == "pm_yield":
        p.save()
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        for ox in (-w * 0.30, 0.0, w * 0.30):
            p.drawPolygon(QPolygonF([
                QPointF(cx + ox - w * 0.11, cy - h * 0.26),
                QPointF(cx + ox + w * 0.11, cy - h * 0.26),
                QPointF(cx + ox, cy + h * 0.28),
            ]))
        p.restore()
        return

    if sym == "pm_hump":
        p.save()
        p.setPen(QPen(fg, max(2.2, s * 0.08), Qt.SolidLine, Qt.FlatCap, Qt.MiterJoin))
        p.setBrush(Qt.NoBrush)
        for oy in (-h * 0.16, h * 0.16):
            p.drawPolyline(QPolygonF([
                QPointF(cx - w * 0.28, cy + oy + h * 0.14),
                QPointF(cx, cy + oy - h * 0.14),
                QPointF(cx + w * 0.28, cy + oy + h * 0.14),
            ]))
        p.restore()
        return


def _draw_symbol_inner_turn(p: QPainter, cx: float, cy: float, s: float, fg: QColor, flip: bool):
    p.save()
    p.translate(cx, cy)
    if flip:
        p.scale(-1, 1)
    pen = QPen(fg, max(2.0, s * 0.105), Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin)
    p.setPen(pen)
    p.setBrush(Qt.NoBrush)
    r_arc = s * 0.11
    path = QPainterPath()
    path.moveTo(-s * 0.10, s * 0.27)
    path.lineTo(-s * 0.10, -s * 0.08 + r_arc)
    path.arcTo(QRectF(-s * 0.10, -s * 0.08, r_arc * 2.0, r_arc * 2.0), 180, -90)
    path.lineTo(s * 0.15, -s * 0.08)
    p.drawPath(path)
    p.setPen(Qt.NoPen)
    p.setBrush(QBrush(fg))
    p.drawPolygon(QPolygonF([
        QPointF(s * 0.31, -s * 0.08),
        QPointF(s * 0.10, -s * 0.21),
        QPointF(s * 0.10, s * 0.05),
    ]))
    p.restore()


# Official public-domain FHWA MUTCD W11-3 leaping deer silhouette in normalized [-0.5, +0.5] diamond coords (+Y up)
_DEER_SILHOUETTE_PTS = [
    (-0.1591, -0.0535), (-0.1672, -0.0443), (-0.1742, -0.0355), (-0.1825, -0.0272), (-0.1867, -0.0221), (-0.1872, -0.0136),
    (-0.1871, -0.0012), (-0.1873, 0.0073), (-0.1897, 0.0162), (-0.1964, 0.0295), (-0.1996, 0.0358), (-0.1999, 0.044),
    (-0.1965, 0.0492), (-0.1918, 0.0545), (-0.1828, 0.054), (-0.1772, 0.0523), (-0.167, 0.0497), (-0.1558, 0.0465),
    (-0.1449, 0.043), (-0.1351, 0.0397), (-0.1325, 0.0517), (-0.1295, 0.0629), (-0.1256, 0.0734), (-0.1204, 0.0831),
    (-0.1128, 0.0951), (-0.1099, 0.1023), (-0.1099, 0.1105), (-0.111, 0.1251), (-0.1112, 0.1331), (-0.111, 0.141),
    (-0.1104, 0.149), (-0.1093, 0.157), (-0.1125, 0.1613), (-0.1172, 0.1641), (-0.1226, 0.1657), (-0.128, 0.1662),
    (-0.133, 0.1685), (-0.1377, 0.1721), (-0.1425, 0.1737), (-0.1469, 0.1762), (-0.1482, 0.1819), (-0.1454, 0.1872),
    (-0.1401, 0.1907), (-0.135, 0.1929), (-0.1288, 0.195), (-0.1225, 0.1967), (-0.1167, 0.1983), (-0.1024, 0.202),
    (-0.095, 0.2032), (-0.0873, 0.2039), (-0.0772, 0.2047), (-0.072, 0.2054), (-0.0654, 0.2084), (-0.0602, 0.2126),
    (-0.0569, 0.218), (-0.0583, 0.224), (-0.0654, 0.2265), (-0.0705, 0.2263), (-0.0798, 0.2251), (-0.0894, 0.2249),
    (-0.0984, 0.2271), (-0.1061, 0.2329), (-0.1091, 0.2374), (-0.1117, 0.2451), (-0.1075, 0.2411), (-0.1034, 0.237),
    (-0.0988, 0.2335), (-0.0903, 0.2303), (-0.0827, 0.2316), (-0.0832, 0.2399), (-0.0849, 0.2468), (-0.0829, 0.2555),
    (-0.0811, 0.2444), (-0.0746, 0.2375), (-0.0663, 0.2346), (-0.0591, 0.2354), (-0.0545, 0.2433), (-0.0551, 0.2566),
    (-0.0603, 0.2703), (-0.0693, 0.2795), (-0.0599, 0.2766), (-0.0543, 0.2695), (-0.0509, 0.2603), (-0.048, 0.2511),
    (-0.0425, 0.2471), (-0.0362, 0.2512), (-0.0316, 0.2595), (-0.0294, 0.2706), (-0.0321, 0.2828), (-0.0424, 0.2947),
    (-0.0323, 0.2891), (-0.0258, 0.2814), (-0.0232, 0.2717), (-0.0246, 0.2598), (-0.0315, 0.2467), (-0.0399, 0.2337),
    (-0.0473, 0.2204), (-0.0515, 0.206), (-0.0468, 0.2087), (-0.042, 0.2102), (-0.0368, 0.2104), (-0.0312, 0.2092),
    (-0.0354, 0.202), (-0.0389, 0.1964), (-0.0434, 0.1921), (-0.0507, 0.1889), (-0.0499, 0.1799), (-0.0493, 0.1708),
    (-0.0494, 0.1618), (-0.0506, 0.1529), (-0.0522, 0.1444), (-0.0521, 0.1365), (-0.05, 0.1156), (-0.0472, 0.0996),
    (-0.0393, 0.0831), (-0.0216, 0.0602), (-0.0107, 0.0505), (0.0019, 0.0427), (0.0152, 0.0356), (0.0281, 0.0278),
    (0.0354, 0.0231), (0.0411, 0.0202), (0.0473, 0.0184), (0.0559, 0.0169), (0.0711, 0.0144), (0.0836, 0.0109),
    (0.0954, 0.0043), (0.1086, -0.0072), (0.1176, -0.0054), (0.1237, -0.0024), (0.1278, 0.001), (0.1351, 0.0105),
    (0.1378, 0.0173), (0.1395, 0.0254), (0.1401, 0.0352), (0.1449, 0.0296), (0.1488, 0.0235), (0.1516, 0.0172),
    (0.1532, 0.0109), (0.1529, 0.0054), (0.1508, 0.0007), (0.147, -0.0037), (0.142, -0.008), (0.136, -0.0119),
    (0.1301, -0.0154), (0.1235, -0.0178), (0.1159, -0.0189), (0.1182, -0.0269), (0.1195, -0.0347), (0.1197, -0.0425),
    (0.1185, -0.0504), (0.1157, -0.0681), (0.1124, -0.0848), (0.1133, -0.101), (0.1228, -0.1175), (0.1302, -0.126),
    (0.1382, -0.1348), (0.1449, -0.1431), (0.1486, -0.1503), (0.1491, -0.1574), (0.1483, -0.1672), (0.1478, -0.1816),
    (0.1489, -0.2028), (0.1507, -0.2081), (0.1561, -0.2172), (0.1646, -0.223), (0.1649, -0.2287), (0.1652, -0.2345),
    (0.1654, -0.2402), (0.1657, -0.2459), (0.1575, -0.2417), (0.152, -0.2372), (0.1479, -0.2329), (0.1438, -0.2291),
    (0.1353, -0.2199), (0.1308, -0.2078), (0.1287, -0.1915), (0.1277, -0.17), (0.1164, -0.1496), (0.0917, -0.1282),
    (0.0654, -0.1093), (0.0492, -0.0967), (0.0425, -0.0871), (0.0373, -0.0774), (0.0323, -0.0686), (0.026, -0.0616),
    (-0.0043, -0.0467), (-0.0398, -0.0388), (-0.0774, -0.0303), (-0.1141, -0.0139), (-0.1236, -0.0108), (-0.133, -0.0077),
    (-0.1428, -0.0002), (-0.152, 0.0079), (-0.1619, 0.0153), (-0.1735, 0.0211), (-0.1716, 0.0108), (-0.1707, 0.0011),
    (-0.1702, -0.0085), (-0.1695, -0.0181), (-0.1671, -0.0233), (-0.1631, -0.027), (-0.1591, -0.0302), (-0.1569, -0.0368),
    (-0.1581, -0.044), (-0.1578, -0.0497),
]


# Official public-domain FHWA MUTCD human-figure silhouettes in normalized [-0.5, +0.5] sign coords (+Y up)
# Each entry is a list of (is_hole, [(x, y), ...]) polygons.
_FHWA_PERSON_SILHOUETTES = {
    "flagger": [
        (False, [(-0.1491, 0.1342), (0.1326, 0.1342), (0.237, 0.1133), (0.2539, 0.1624), (0.2817, 0.1568), (0.2595, 0.0665), (0.1333, 0.0758), (0.1573, -0.2973), (0.1299, -0.297), (0.0774, -0.0826), (0.0419, -0.2969), (0.0157, -0.2969), (0.0129, 0.075), (-0.1491, 0.1064), (-0.1491, 0.1342)]),
        (False, [(-0.2817, 0.1342), (-0.16, 0.1342), (-0.16, -0.0173), (-0.2817, -0.0173), (-0.2817, 0.1342)]),
        (False, [(0.0655, 0.2692), (0.0886, 0.2645), (0.1075, 0.2518), (0.1203, 0.2329), (0.1249, 0.2098), (0.1203, 0.1867), (0.1075, 0.1678), (0.0886, 0.155), (0.0655, 0.1504), (0.0424, 0.155), (0.0235, 0.1678), (0.0107, 0.1867), (0.006, 0.2098), (0.0107, 0.2329), (0.0235, 0.2518), (0.0424, 0.2645), (0.0655, 0.2692)]),
    ],
    "workers": [
        (False, [(-0.1842, -0.2468), (-0.2255, -0.2468), (-0.2168, 0.0313), (-0.2072, 0.0551), (-0.2566, 0.1033), (-0.226, 0.1341), (-0.1955, 0.1649), (-0.165, 0.1957), (-0.1345, 0.2266), (-0.1188, 0.2154), (-0.1026, 0.209), (-0.0861, 0.2068), (-0.0692, 0.2082), (-0.0398, -0.0634), (-0.0087, -0.0897), (0.0224, -0.1159), (0.0536, -0.1422), (0.0847, -0.1684), (0.0702, -0.1272), (0.0717, -0.0917), (0.0887, -0.0697), (0.1209, -0.0686), (0.2565, -0.1095), (0.1185, -0.2472), (-0.0275, -0.2472), (0.0266, -0.1418), (-0.111, -0.0264), (-0.0867, -0.0956), (-0.0911, -0.2468), (-0.1241, -0.2468), (-0.1297, -0.1191), (-0.1643, -0.0566), (-0.1842, -0.2468)]),
        (False, [(-0.0853, 0.3363), (-0.063, 0.3318), (-0.0448, 0.3195), (-0.0324, 0.3012), (-0.0279, 0.2789), (-0.0324, 0.2565), (-0.0448, 0.2382), (-0.063, 0.2259), (-0.0853, 0.2214), (-0.1077, 0.2259), (-0.126, 0.2382), (-0.1383, 0.2565), (-0.1428, 0.2789), (-0.1383, 0.3012), (-0.126, 0.3195), (-0.1077, 0.3318), (-0.0853, 0.3363)]),
        (True, [(-0.0955, 0.0702), (-0.0768, -0.0328), (-0.1138, 0.001), (-0.0955, 0.0702)]),
        (True, [(-0.2061, 0.1068), (-0.1735, 0.1379), (-0.1909, 0.0945), (-0.2061, 0.1068)]),
    ],
    "ped": [
        (False, [(-0.1889, 0.0357), (-0.0909, 0.101), (-0.0848, 0.1257), (-0.0729, 0.1627), (-0.0548, 0.1998), (-0.03, 0.2248), (0.0131, 0.2232), (0.0716, 0.1956), (0.1232, 0.1632), (0.1457, 0.1473), (0.1457, -0.0006), (0.1159, 0.0046), (0.1042, 0.1226), (0.0958, 0.1243), (0.0873, 0.126), (0.0789, 0.1277), (0.0705, 0.1294), (0.0859, 0.0825), (0.0947, 0.0382), (0.0963, -0.0017), (0.0899, -0.0356), (0.1496, -0.2794), (0.1094, -0.3079), (0.0225, -0.0823), (-0.0177, -0.1251), (-0.0735, -0.295), (-0.1266, -0.2755), (-0.0786, -0.0965), (-0.0229, 0.0033), (-0.0443, 0.077), (-0.067, 0.0474), (-0.1733, 0.0124), (-0.1889, 0.0357)]),
        (False, [(-0.0475, 0.3302), (-0.0294, 0.3265), (-0.0145, 0.3165), (-0.0045, 0.3017), (-0.0008, 0.2835), (-0.0045, 0.2654), (-0.0145, 0.2505), (-0.0294, 0.2405), (-0.0475, 0.2368), (-0.0657, 0.2405), (-0.0805, 0.2505), (-0.0905, 0.2654), (-0.0942, 0.2835), (-0.0905, 0.3017), (-0.0805, 0.3165), (-0.0657, 0.3265), (-0.0475, 0.3302)]),
    ],
    "school_ped": [
        (False, [(0.1069, 0.2), (0.1005, 0.1953), (0.0934, 0.1917), (0.0857, 0.1893), (0.0778, 0.1882), (0.0692, 0.1884), (0.0646, 0.1778), (0.0385, 0.1538), (0.0063, 0.0448), (-0.041, 0.0253), (-0.0677, 0.0844), (-0.1087, 0.1076), (-0.1161, 0.1037), (-0.1239, 0.1015), (-0.133, 0.1011), (-0.1407, 0.1019), (-0.1743, 0.0722), (-0.2028, -0.0191), (-0.2573, -0.0708), (-0.2417, -0.0858), (-0.1771, -0.0431), (-0.1687, -0.009), (-0.1583, -0.0406), (-0.2, -0.1691), (-0.1854, -0.1736), (-0.2288, -0.3375), (-0.2056, -0.3458), (-0.1437, -0.182), (-0.1187, -0.1837), (-0.0503, -0.3427), (-0.026, -0.3354), (-0.0753, -0.1809), (-0.0679, -0.1792), (-0.0604, -0.1774), (-0.054, -0.1757), (-0.0476, -0.1736), (-0.0726, -0.0969), (-0.0104, -0.082), (-0.0233, -0.0191), (-0.0382, -0.0191), (-0.0281, -0.0035), (0.0236, 0.0149), (0.0375, 0.0392), (0.058, -0.0462), (0.0181, -0.1719), (0.0069, -0.3632), (0.0507, -0.367), (0.0663, -0.208), (0.0931, -0.1486), (0.1135, -0.2302), (0.1892, -0.3715), (0.2292, -0.3521), (0.158, -0.2052), (0.1653, -0.0785), (0.241, -0.0563), (0.2208, 0.0177), (0.2014, 0.0149), (0.2076, 0.0549), (0.1458, 0.1722), (0.1125, 0.1871), (0.1069, 0.2)]),
        (False, [(0.1162, 0.2444), (0.1147, 0.2321), (0.1105, 0.221), (0.1038, 0.2112), (0.0944, 0.203), (0.0811, 0.1966), (0.0668, 0.1946), (0.0524, 0.1968), (0.0391, 0.2032), (0.03, 0.2113), (0.0231, 0.2211), (0.0188, 0.2323), (0.0173, 0.2444), (0.0195, 0.2589), (0.0257, 0.2719), (0.0353, 0.2826), (0.0477, 0.2903), (0.0596, 0.2937), (0.0717, 0.294), (0.0835, 0.2914), (0.0945, 0.2858), (0.1037, 0.2777), (0.1106, 0.2678), (0.1149, 0.2565), (0.1163, 0.2444)]),
        (False, [(-0.0863, 0.1547), (-0.0887, 0.1408), (-0.0946, 0.1286), (-0.1038, 0.1185), (-0.1158, 0.1112), (-0.1318, 0.1076), (-0.1476, 0.1098), (-0.1618, 0.1171), (-0.1731, 0.1291), (-0.1794, 0.1439), (-0.1803, 0.1597), (-0.1761, 0.175), (-0.1669, 0.1882), (-0.1538, 0.1974), (-0.1385, 0.2015), (-0.1226, 0.2006), (-0.1078, 0.1943), (-0.099, 0.1868), (-0.0921, 0.1772), (-0.0877, 0.1663), (-0.0863, 0.1547)]),
        (True, [(0.1413, 0.0882), (0.1747, 0.0371), (0.1663, 0.0059), (0.1552, 0.0031), (0.1413, 0.0882)]),
        (True, [(-0.076, 0.0142), (-0.0677, -0.0035), (-0.0753, -0.0257), (-0.0854, -0.0274), (-0.076, 0.0142)]),
    ],
}


def _draw_truck(p: QPainter, r: QRectF, fg: QColor):
    p.save()
    p.setPen(Qt.NoPen)
    p.setBrush(QBrush(fg))
    # Cargo box
    p.drawRoundedRect(QRectF(r.left() + r.width() * 0.26, r.top() + r.height() * 0.10,
                             r.width() * 0.68, r.height() * 0.56), 2, 2)
    # Cab
    p.drawRoundedRect(QRectF(r.left() + r.width() * 0.05, r.top() + r.height() * 0.30,
                             r.width() * 0.24, r.height() * 0.36), 2, 2)
    # Wheels
    wr = r.height() * 0.16
    p.drawEllipse(QPointF(r.left() + r.width() * 0.18, r.bottom() - wr * 1.1), wr, wr)
    p.drawEllipse(QPointF(r.left() + r.width() * 0.76, r.bottom() - wr * 1.1), wr, wr)
    p.restore()


def _draw_bike(p: QPainter, r: QRectF, fg: QColor):
    p.save()
    pen = QPen(fg, max(1.8, r.height() * 0.09))
    p.setPen(pen)
    p.setBrush(Qt.NoBrush)
    wr = r.height() * 0.32
    y_w = r.bottom() - wr - 1
    p.drawEllipse(QPointF(r.left() + wr + 2, y_w), wr, wr)
    p.drawEllipse(QPointF(r.right() - wr - 2, y_w), wr, wr)
    p.drawLine(QPointF(r.left() + wr + 2, y_w), QPointF(r.center().x(), r.top() + r.height() * 0.25))
    p.drawLine(QPointF(r.center().x(), r.top() + r.height() * 0.25), QPointF(r.right() - wr - 2, y_w))
    p.drawLine(QPointF(r.left() + wr + 2, y_w), QPointF(r.center().x(), y_w))
    p.restore()


def _draw_person_symbol(p: QPainter, r: QRectF, fg: QColor, kind: str):
    p.save()
    cx, cy = r.center().x(), r.center().y()
    h = r.height()
    p.setPen(Qt.NoPen)
    p.setBrush(QBrush(fg))
    # Head
    hr = h * 0.11
    p.drawEllipse(QPointF(cx, r.top() + hr * 1.4), hr, hr)
    # Torso & limbs
    pen = QPen(fg, max(2.2, h * 0.10), Qt.SolidLine, Qt.RoundCap)
    p.setPen(pen)
    neck_y = r.top() + hr * 2.8
    hip_y = cy + h * 0.12
    p.drawLine(QPointF(cx, neck_y), QPointF(cx, hip_y))
    p.drawLine(QPointF(cx, hip_y), QPointF(cx - h * 0.14, r.bottom() - h * 0.06))
    p.drawLine(QPointF(cx, hip_y), QPointF(cx + h * 0.14, r.bottom() - h * 0.06))
    if kind == "flagger":
        p.drawLine(QPointF(cx, neck_y + h * 0.06), QPointF(cx - h * 0.22, neck_y + h * 0.14))
        p.drawLine(QPointF(cx, neck_y + h * 0.06), QPointF(cx + h * 0.22, neck_y - h * 0.06))
        # Flag
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(fg))
        p.drawRect(QRectF(cx - h * 0.34, neck_y + h * 0.06, h * 0.16, h * 0.16))
    elif kind == "workers":
        p.drawLine(QPointF(cx, neck_y + h * 0.06), QPointF(cx + h * 0.20, hip_y + h * 0.10))
        p.drawLine(QPointF(cx + h * 0.12, hip_y + h * 0.18), QPointF(cx + h * 0.30, r.bottom() - h * 0.06))
    else:
        p.drawLine(QPointF(cx, neck_y + h * 0.06), QPointF(cx - h * 0.18, hip_y - h * 0.02))
        p.drawLine(QPointF(cx, neck_y + h * 0.06), QPointF(cx + h * 0.18, hip_y - h * 0.02))
    p.restore()


def render_sign_pixmap(
    sign: SignDefinition,
    width: int = 88,
    height: int = 88,
    custom_legend: str = "",
    use_clearview: bool = False,
) -> QPixmap:
    """Render a crisp, aspect-accurate QPixmap for any SignDefinition using MUTCD FHWA/Clearview fonts."""
    series_key, font_spec, use_mixed_case, _ = get_sign_font_spec(sign, use_clearview=use_clearview)
    raw_legend = custom_legend if custom_legend else sign.legend
    legend_text = format_sign_legend_case(raw_legend, use_mixed_case) if raw_legend else ""
    cache_key = (sign.code, width, height, legend_text, series_key)
    if cache_key in _PIXMAP_CACHE:
        return _PIXMAP_CACHE[cache_key]

    pm = QPixmap(width, height)
    pm.fill(Qt.transparent)

    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing, True)
    p.setRenderHint(QPainter.TextAntialiasing, True)

    pad = max(3.0, min(width, height) * 0.06)
    avail_w = width - 2 * pad
    avail_h = height - 2 * pad

    # Aspect ratio from real sign dimensions
    aspect = max(0.35, min(3.0, float(sign.width_in) / max(1.0, float(sign.height_in))))
    if sign.shape in ("octagon", "diamond", "circle", "yield", "pentagon", "crossbuck", "shield"):
        side = min(avail_w, avail_h)
        sw, sh = side, side
    else:
        if avail_w / max(1.0, avail_h) > aspect:
            sh = avail_h
            sw = sh * aspect
        else:
            sw = avail_w
            sh = sw / aspect

    rect = QRectF((width - sw) / 2.0, (height - sh) / 2.0, sw, sh)
    bg = QColor(sign.bg_color)
    fg = QColor(sign.fg_color)
    border = QColor(sign.border_color)
    stroke_w = max(1.5, min(sw, sh) * 0.045)

    # --- Draw Sign Plate & Inner Border ---
    if sign.shape == "octagon":
        poly = _make_octagon(rect)
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(bg))
        p.drawPolygon(poly)
        p.setPen(QPen(border, stroke_w))
        p.setBrush(Qt.NoBrush)
        p.drawPolygon(_make_octagon(rect.adjusted(stroke_w * 1.1, stroke_w * 1.1, -stroke_w * 1.1, -stroke_w * 1.1)))
        inner = rect.adjusted(sw * 0.14, sh * 0.16, -sw * 0.14, -sh * 0.16)

    elif sign.shape == "yield":
        poly = _make_yield(rect)
        p.setPen(QPen(border, max(3.0, min(sw, sh) * 0.12), Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        p.setBrush(QBrush(bg))
        p.drawPolygon(poly)
        inner = QRectF(rect.left() + sw * 0.18, rect.top() + sh * 0.16, sw * 0.64, sh * 0.34)

    elif sign.shape == "diamond":
        poly = _make_diamond(rect)
        p.setPen(QPen(QColor("#222222"), 1.0))
        p.setBrush(QBrush(bg))
        p.drawPolygon(poly)
        inset = max(2.5, min(sw, sh) * 0.065)
        p.setPen(QPen(border, max(1.5, min(sw, sh) * 0.032)))
        p.setBrush(Qt.NoBrush)
        p.drawPolygon(_make_diamond(rect.adjusted(inset, inset, -inset, -inset)))
        inner = rect.adjusted(sw * 0.22, sh * 0.22, -sw * 0.22, -sh * 0.22)

    elif sign.shape == "pentagon":
        poly = _make_pentagon(rect)
        p.setPen(QPen(QColor("#222222"), 1.0))
        p.setBrush(QBrush(bg))
        p.drawPolygon(poly)
        inset = max(2.5, min(sw, sh) * 0.055)
        p.setPen(QPen(border, max(1.5, min(sw, sh) * 0.032)))
        p.setBrush(Qt.NoBrush)
        p.drawPolygon(_make_pentagon(rect.adjusted(inset, inset, -inset, -inset)))
        inner = rect.adjusted(sw * 0.18, sh * 0.22, -sw * 0.18, -sh * 0.14)

    elif sign.shape == "circle":
        p.setPen(QPen(QColor("#222222"), 1.0))
        p.setBrush(QBrush(bg))
        p.drawEllipse(rect)
        p.setPen(QPen(border, stroke_w))
        p.setBrush(Qt.NoBrush)
        p.drawEllipse(rect.adjusted(stroke_w * 1.1, stroke_w * 1.1, -stroke_w * 1.1, -stroke_w * 1.1))
        inner = rect.adjusted(sw * 0.15, sh * 0.15, -sw * 0.15, -sh * 0.15)

    elif sign.shape == "pennant":
        poly = _make_pennant(rect)
        p.setPen(QPen(border, stroke_w))
        p.setBrush(QBrush(bg))
        p.drawPolygon(poly)
        inner = QRectF(rect.left() + sw * 0.06, rect.top() + sh * 0.28, sw * 0.62, sh * 0.44)

    elif sign.shape == "shield":
        if sign.symbol == "us_route":
            # Cutout U.S. Route shield: white outer margin + thick black inner border band + "US" header + numeral
            outer_path = _make_us_shield(rect, 1.0)
            p.setPen(QPen(QColor("#222222"), 1.0))
            p.setBrush(QBrush(QColor(COL_WHITE)))
            p.drawPath(outer_path)
            blk_path = _make_us_shield(rect, 0.935)
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(QColor("#111111")))
            p.drawPath(blk_path)
            in_path = _make_us_shield(rect, 0.855)
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(QColor(COL_WHITE)))
            p.drawPath(in_path)
            # Bold black "US" header in upper shield zone
            p.setPen(QPen(QColor("#111111")))
            f_us = QFont("Arial", 10, QFont.Bold)
            f_us.setPixelSize(max(7, int(sh * 0.19)))
            p.setFont(f_us)
            p.drawText(QRectF(rect.left() + sw * 0.22, rect.top() + sh * 0.14, sw * 0.56, sh * 0.24), Qt.AlignCenter, "US")
            inner = QRectF(rect.left() + sw * 0.16, rect.top() + sh * 0.36, sw * 0.68, sh * 0.44)
        else:
            path = _make_shield(rect)
            p.setPen(QPen(border, stroke_w))
            p.setBrush(QBrush(bg))
            p.drawPath(path)
            if sign.accent_color:
                p.save()
                p.setClipPath(path)
                p.setPen(Qt.NoPen)
                p.setBrush(QBrush(QColor(sign.accent_color)))
                p.drawRect(QRectF(rect.left(), rect.top(), sw, sh * 0.28))
                if sign.symbol == "interstate":
                    p.setPen(QPen(QColor(COL_WHITE), max(1.0, stroke_w * 0.85)))
                    p.drawLine(QPointF(rect.left(), rect.top() + sh * 0.28), QPointF(rect.right(), rect.top() + sh * 0.28))
                    p.setPen(QPen(QColor(COL_WHITE)))
                    f_hdr = QFont("Arial Narrow", 8, QFont.Bold)
                    f_hdr.setPixelSize(max(6, int(sh * 0.105)))
                    f_hdr.setStretch(82)
                    p.setFont(f_hdr)
                    p.drawText(QRectF(rect.left() + sw * 0.12, rect.top() + sh * 0.08, sw * 0.76, sh * 0.18), Qt.AlignCenter, "INTERSTATE")
                p.restore()
                p.setPen(QPen(border, stroke_w))
                p.setBrush(Qt.NoBrush)
                p.drawPath(path)
            inner = QRectF(rect.left() + sw * 0.17, rect.top() + sh * 0.31, sw * 0.66, sh * 0.48)

    elif sign.shape == "crossbuck":
        # Official MUTCD R15-1: 12-vertex 90° X-shaped Crossbuck (48"x9" blades at ±45°)
        p.save()
        p.translate(rect.center())
        c45 = math.sqrt(0.5)
        def _cb_poly(L, t):
            n = t * math.sqrt(2.0)
            pts = [
                (L * c45 - t * c45, -L * c45 - t * c45),
                (L * c45 + t * c45, -L * c45 + t * c45),
                (n, 0.0),
                (L * c45 + t * c45, L * c45 - t * c45),
                (L * c45 - t * c45, L * c45 + t * c45),
                (0.0, n),
                (-L * c45 + t * c45, L * c45 + t * c45),
                (-L * c45 - t * c45, L * c45 - t * c45),
                (-n, 0.0),
                (-L * c45 - t * c45, -L * c45 + t * c45),
                (-L * c45 + t * c45, -L * c45 - t * c45),
                (0.0, -n),
            ]
            return QPolygonF([QPointF(x, y) for x, y in pts])
        L_out, t_out = sw * 0.56, sw * 0.105
        p.setPen(QPen(border, 1.5))
        p.setBrush(QBrush(bg))
        p.drawPolygon(_cb_poly(L_out, t_out))
        p.setPen(QPen(border, 1.0))
        p.setBrush(Qt.NoBrush)
        p.drawPolygon(_cb_poly(L_out * 0.94, t_out * 0.78))
        # Rotated blade legends: "RAIL" / "ROAD" on \ blade (+45°), "CROSSING" on / blade (-45°)
        cf = QFont("Arial Narrow")
        cf.setBold(True)
        cf.setPixelSize(max(6, int(sw * 0.115)))
        p.setFont(cf)
        p.setPen(QPen(fg))
        p.save()
        p.rotate(45.0)
        p.drawText(QRectF(-L_out * 0.92, -t_out, L_out * 0.72, t_out * 2.0), Qt.AlignCenter, "RAIL")
        p.drawText(QRectF(L_out * 0.20, -t_out, L_out * 0.72, t_out * 2.0), Qt.AlignCenter, "ROAD")
        p.restore()
        p.save()
        p.rotate(-45.0)
        p.drawText(QRectF(-L_out * 0.92, -t_out, L_out * 1.84, t_out * 2.0), Qt.AlignCenter, "CROSSING")
        p.restore()
        p.restore()
        inner = rect

    elif sign.shape == "marker_striped":
        # MUTCD 2C.70 Type 3 Object Markers (12x36): alternating 3" 45-deg black/yellow stripes
        # OM3-L: \ (downward to right), OM3-R: / (downward to left), OM3-C: ^ (chevron downward to both sides)
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(bg))
        p.drawRect(rect)
        p.save()
        p.setClipRect(rect)
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(QColor(COL_BLACK)))
        code_u = sign.code.upper()
        band_y = sw * 0.35355339  # 3" * sqrt(2) for 12"-wide marker
        period_y = 2.0 * band_y
        k_max = int((sh + sw) / period_y) + 2
        if "OM3-C" in code_u:
            cx_m = rect.center().x()
            hw_m = sw * 0.5
            for k in range(-k_max, k_max + 1):
                y0 = rect.center().y() + k * period_y
                y1 = y0 + band_y
                # Chevron ^ (in Qt +Y down: apex at center is higher = smaller Y, outer edges lower = larger Y)
                poly = QPolygonF([
                    QPointF(rect.left(), y0 + hw_m),
                    QPointF(cx_m, y0),
                    QPointF(rect.right(), y0 + hw_m),
                    QPointF(rect.right(), y1 + hw_m),
                    QPointF(cx_m, y1),
                    QPointF(rect.left(), y1 + hw_m),
                ])
                p.drawPolygon(poly)
        elif "OM3-R" in code_u:
            # / downward to the left (in Qt +Y down: left edge is larger Y, right edge is smaller Y)
            for k in range(-k_max, k_max + 1):
                y0 = rect.center().y() + k * period_y
                y1 = y0 + band_y
                poly = QPolygonF([
                    QPointF(rect.left(), y0 + sw * 0.5),
                    QPointF(rect.right(), y0 - sw * 0.5),
                    QPointF(rect.right(), y1 - sw * 0.5),
                    QPointF(rect.left(), y1 + sw * 0.5),
                ])
                p.drawPolygon(poly)
        else:
            # OM3-L: \ downward to the right (in Qt +Y down: left edge is smaller Y, right edge is larger Y)
            for k in range(-k_max, k_max + 1):
                y0 = rect.center().y() + k * period_y
                y1 = y0 + band_y
                poly = QPolygonF([
                    QPointF(rect.left(), y0 - sw * 0.5),
                    QPointF(rect.right(), y0 + sw * 0.5),
                    QPointF(rect.right(), y1 + sw * 0.5),
                    QPointF(rect.left(), y1 - sw * 0.5),
                ])
                p.drawPolygon(poly)
        p.restore()
        p.setPen(QPen(QColor(COL_BLACK), 1.5))
        p.setBrush(Qt.NoBrush)
        p.drawRect(rect)
        inner = rect

    else:  # "rect"
        shs_m, shs_b, shs_r = get_shs_outline_spec(sign)
        px_per_in_out = sh / max(1.0, float(sign.height_in))
        rad = max(2.0, shs_r * px_per_in_out)
        p.setPen(QPen(QColor("#333333"), 1.0))
        p.setBrush(QBrush(bg))
        p.drawRoundedRect(rect, rad, rad)
        # Optional top orange accent band (e.g., VDOT R2-V1 Work Zone $500 Max Fine)
        if sign.accent_color and sign.code == "R2-V1":
            p.save()
            clip = QPainterPath()
            clip.addRoundedRect(rect, rad, rad)
            p.setClipPath(clip)
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(QColor(sign.accent_color)))
            p.drawRect(QRectF(rect.left(), rect.top(), sw, sh * 0.30))
            p.restore()
        brd_px = max(1.3, shs_b * px_per_in_out)
        inset = max(1.0, (shs_m + shs_b * 0.5) * px_per_in_out)
        p.setPen(QPen(border, brd_px))
        p.setBrush(Qt.NoBrush)
        p.drawRoundedRect(rect.adjusted(inset, inset, -inset, -inset), max(1.0, rad - inset), max(1.0, rad - inset))
        inner_pad = (shs_m + shs_b) * px_per_in_out + 1.5
        inner = rect.adjusted(inner_pad, inner_pad, -inner_pad, -inner_pad)

    # --- Draw Vector Symbol (if any) ---
    if sign.symbol:
        _draw_symbol(p, sign, inner)

    # --- Draw Legend Text ---
    if legend_text and sign.symbol == "do_not_enter":
        # White "DO NOT" above the horizontal bar and "ENTER" below it inside the red circle
        p.save()
        p.setPen(QPen(QColor(COL_WHITE)))
        f_dne = QFont("Arial Narrow")
        f_dne.setBold(True)
        f_dne.setPixelSize(max(6, int(min(inner.width(), inner.height()) * 0.14)))
        p.setFont(f_dne)
        p.drawText(QRectF(inner.left(), inner.top() + inner.height() * 0.15, inner.width(), inner.height() * 0.24),
                   Qt.AlignCenter, "DO NOT")
        p.drawText(QRectF(inner.left(), inner.center().y() + inner.height() * 0.12, inner.width(), inner.height() * 0.24),
                   Qt.AlignCenter, "ENTER")
        p.restore()
    elif legend_text and sign.symbol == "rr":
        # Official MUTCD W10-1: "R" cleanly in left and right quadrants of the X
        p.save()
        p.setPen(QPen(fg))
        f_rr = QFont("Arial Narrow", max(6, int(min(inner.width(), inner.height()) * 0.28)), QFont.Bold)
        p.setFont(f_rr)
        p.drawText(QRectF(inner.left(), inner.top(), inner.width() * 0.42, inner.height()), Qt.AlignCenter, "R")
        p.drawText(QRectF(inner.right() - inner.width() * 0.42, inner.top(), inner.width() * 0.42, inner.height()), Qt.AlignCenter, "R")
        p.restore()
    elif legend_text and sign.shape != "crossbuck" and sign.symbol not in ("do_not_enter", "bike_lane_control"):
        text_rect = inner
        if sign.symbol == "speed_feedback":
            legend_text = legend_text.split("\n")[0]
            text_rect = QRectF(inner.left(), inner.top(), inner.width(), inner.height() * 0.50)
        elif sign.symbol in ("keep_right", "keep_left", "no_parking_top", "two_way_left_only"):
            text_rect = QRectF(inner.left(), inner.center().y() + inner.height() * 0.04, inner.width(), inner.height() * 0.44)
        elif sign.symbol == "two_way_left_center":
            # Split CENTER / LANE at top and ONLY at bottom around middle curved arrows
            p.save()
            p.setPen(QPen(fg))
            fam_tw = resolve_qt_font_family(font_spec)
            f_top = QFont(fam_tw, max(6, int(inner.height() * 0.105)), QFont.Bold)
            p.setFont(f_top)
            p.drawText(QRectF(inner.left(), inner.top() + inner.height() * 0.02, inner.width(), inner.height() * 0.30),
                       Qt.AlignCenter, "CENTER\nLANE")
            p.drawText(QRectF(inner.left(), inner.bottom() - inner.height() * 0.26, inner.width(), inner.height() * 0.24),
                       Qt.AlignCenter, "ONLY")
            p.restore()
            legend_text = ""
        elif sign.symbol == "low_clearance":
            text_rect = QRectF(inner.left(), inner.center().y() - inner.height() * 0.22, inner.width(), inner.height() * 0.44)
        elif sign.symbol == "one_way_left":
            text_rect = QRectF(inner.left() + inner.width() * 0.20, inner.top() + inner.height() * 0.24,
                               inner.width() * 0.74, inner.height() * 0.52)
        elif sign.symbol == "one_way_right":
            text_rect = QRectF(inner.left() + inner.width() * 0.06, inner.top() + inner.height() * 0.24,
                               inner.width() * 0.74, inner.height() * 0.52)
        elif sign.symbol in ("hm_green", "hm_no"):
            text_rect = inner.adjusted(inner.width() * 0.22, inner.height() * 0.22,
                                       -inner.width() * 0.22, -inner.height() * 0.22)
        elif sign.symbol in ("ped_push_walk", "ped_push_cross"):
            text_rect = QRectF(inner.left() + inner.width() * 0.06, inner.top() + inner.height() * 0.03,
                               inner.width() * 0.88, inner.height() * 0.39)
        elif sign.symbol and sign.symbol not in ("rr", "interstate", "us_route", "no_parking"):
            text_rect = QRectF(inner.left(), inner.top(), inner.width(), inner.height() * 0.56)

        lines = [ln for ln in legend_text.split("\n") if ln.strip()]
        if lines:
            text_color = QColor(COL_BLACK) if sign.symbol in ("one_way_left", "one_way_right") else fg
            p.setPen(QPen(text_color))
            shs_spec = get_regulatory_text_spec(sign, len(lines))
            if shs_spec is not None and sign.height_in > 0:
                shs_heights_in, shs_series = shs_spec
                eff_font_spec = FHWA_SERIES_SPECS.get(shs_series, font_spec)
                fam = resolve_qt_font_family(eff_font_spec)
                is_highway_ttf = fam.startswith("Highway ") or fam.startswith("Clearview") or fam.startswith("Roadgeek")
                px_per_in = sh / float(sign.height_in)
                # Compute per-line pixel heights from exact SHS inches, clamped to fit inside text_rect
                line_px = [max(4.5, h_in * px_per_in * 1.18) for h_in in shs_heights_in]
                gap_px = max(1.0, min(line_px) * 0.28)
                total_h = sum(line_px) + gap_px * max(0, len(lines) - 1)
                if total_h > text_rect.height() * 0.96 and total_h > 0:
                    k_v = (text_rect.height() * 0.96) / total_h
                    line_px = [max(4.5, h * k_v) for h in line_px]
                    gap_px *= k_v
                    total_h = sum(line_px) + gap_px * max(0, len(lines) - 1)
                # Horizontal fit check per line
                for idx_l, ln in enumerate(lines):
                    f_try = QFont(fam, 10, QFont.Normal if is_highway_ttf else QFont.Bold)
                    f_try.setStyleStrategy(QFont.PreferAntialias)
                    f_try.setPixelSize(max(5, int(round(line_px[idx_l]))))
                    mw = QFontMetricsF(f_try).horizontalAdvance(ln)
                    if mw > text_rect.width() * 0.96 and mw > 0:
                        line_px[idx_l] = max(4.5, line_px[idx_l] * (text_rect.width() * 0.96 / mw))
                total_h = sum(line_px) + gap_px * max(0, len(lines) - 1)
                y_cur = text_rect.center().y() - total_h / 2.0
                for idx_l, ln in enumerate(lines):
                    f_ln = QFont(fam, 10, QFont.Normal if is_highway_ttf else QFont.Bold)
                    f_ln.setStyleStrategy(QFont.PreferAntialias)
                    f_ln.setPixelSize(max(5, int(round(line_px[idx_l]))))
                    p.setFont(f_ln)
                    p.drawText(QRectF(text_rect.left(), y_cur, text_rect.width(), line_px[idx_l] * 1.08),
                               Qt.AlignCenter, ln)
                    y_cur += line_px[idx_l] + gap_px
            else:
                max_font = max(5.5, min(text_rect.height() / max(1, len(lines)) * 0.85, text_rect.width() * 0.42))
                fam = resolve_qt_font_family(font_spec)
                is_highway_ttf = fam.startswith("Highway ") or fam.startswith("Clearview") or fam.startswith("Roadgeek")
                font = QFont(fam, 10, QFont.Normal if is_highway_ttf else QFont.Bold)
                font.setStyleStrategy(QFont.PreferAntialias)
                # Fit font size cleanly inside text_rect
                pt = max_font
                while pt > 4.5:
                    font.setPointSizeF(pt)
                    fm = QFontMetricsF(font)
                    total_h = fm.height() * len(lines) * 0.92
                    max_w = max(fm.horizontalAdvance(ln) for ln in lines)
                    if total_h <= text_rect.height() * 1.02 and max_w <= text_rect.width() * 0.98:
                        break
                    pt -= 0.5
                p.setFont(font)
                p.drawText(text_rect, Qt.AlignCenter, "\n".join(lines))

    p.end()
    _PIXMAP_CACHE[cache_key] = pm
    return pm

# ==============================================================================
# SECTION 3: MICROSTATION 2026 DGN PLACEMENT & MANIFEST ENGINE
# ==============================================================================

HAS_MICROSTATION = False
try:
    from MSPyBentley import *
    from MSPyBentleyGeom import *
    from MSPyECObjects import *
    from MSPyDgnPlatform import *
    from MSPyDgnView import *
    from MSPyMstnPlatform import *
    HAS_MICROSTATION = True
except Exception:
    HAS_MICROSTATION = False


ITEM_LIB_NAME = "SignLibrary"
ITEM_TYPE_NAME = "TrafficSign"


def _hex_to_rgb(hex_str: str) -> Tuple[int, int, int]:
    h = (hex_str or "#FFFFFF").lstrip("#")
    if len(h) != 6:
        return (255, 255, 255)
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _get_dgn_color(hex_str: str, dgn_file) -> int:
    r, g, b = _hex_to_rgb(hex_str)
    color_def = IntColorDef(r, g, b)
    return DgnColorMap.CreateElementColor(color_def, None, None, dgn_file)


def _rotate_pt(x: float, y: float, angle_rad: float, cx: float, cy: float, cz: float) -> "DPoint3d":
    ca = math.cos(angle_rad)
    sa = math.sin(angle_rad)
    rx = x * ca - y * sa
    ry = x * sa + y * ca
    return DPoint3d(cx + rx, cy + ry, cz)


def _quad_pt(p0, p1, p2, t: float) -> Tuple[float, float]:
    u = 1.0 - t
    return (
        u * u * p0[0] + 2.0 * u * t * p1[0] + t * t * p2[0],
        u * u * p0[1] + 2.0 * u * t * p1[1] + t * t * p2[1],
    )


def _cubic_pt(p0, p1, p2, p3, t: float) -> Tuple[float, float]:
    u = 1.0 - t
    return (
        u**3 * p0[0] + 3.0 * u**2 * t * p1[0] + 3.0 * u * t**2 * p2[0] + t**3 * p3[0],
        u**3 * p0[1] + 3.0 * u**2 * t * p1[1] + 3.0 * u * t**2 * p2[1] + t**3 * p3[1],
    )


def _rounded_rect_vertices_local(w: float, h: float, radius: float, segs_per_corner: int = 5) -> List[Tuple[float, float]]:
    """Rounded-corner rectangle polygon (Y-up DGN)."""
    hw, hh = w * 0.5, h * 0.5
    r = max(0.0, min(radius, hw * 0.45, hh * 0.45))
    corners = [
        (hw - r, hh - r, 0.0, math.pi * 0.5),
        (-hw + r, hh - r, math.pi * 0.5, math.pi),
        (-hw + r, -hh + r, math.pi, math.pi * 1.5),
        (hw - r, -hh + r, math.pi * 1.5, math.pi * 2.0),
    ]
    pts: List[Tuple[float, float]] = []
    for cx_c, cy_c, a0, a1 in corners:
        for i in range(segs_per_corner + 1):
            a = a0 + (a1 - a0) * (i / float(segs_per_corner))
            pts.append((cx_c + r * math.cos(a), cy_c + r * math.sin(a)))
    return pts


def _us_shield_vertices_local(hw: float, hh: float) -> List[Tuple[float, float]]:
    """Cutout U.S. Route shield polygon (56 smooth vertices, Y-up DGN) matching reference image."""
    # Right half from top center crest down to bottom ogee point
    tc = (0.0, 1.00 * hh)
    tr_c = (0.30 * hw, 0.78 * hh)
    tr_s = (0.59 * hw, 1.00 * hh)
    # Diagonal upper-right bevel from top-right peak to side point
    rn_c = (0.795 * hw, 0.79 * hh)
    rn_e = (1.00 * hw, 0.58 * hh)
    # Deep concave upper-side notch curving inward to narrow waist then out to belly
    rw_c = (0.72 * hw, 0.30 * hh)
    rw_b = (0.93 * hw, -0.02 * hh)
    # Broad, full rounded lower belly
    rb_1 = (1.03 * hw, -0.30 * hh)
    rb_2 = (0.90 * hw, -0.78 * hh)
    rb_e = (0.44 * hw, -0.84 * hh)
    # Bottom concave ogee point
    bo_c = (0.16 * hw, -0.86 * hh)
    bot = (0.0, -1.00 * hh)

    right_pts: List[Tuple[float, float]] = [tc]
    for i in range(1, 7):
        right_pts.append(_quad_pt(tc, tr_c, tr_s, i / 6.0))
    for i in range(1, 4):
        right_pts.append(_quad_pt(tr_s, rn_c, rn_e, i / 3.0))
    for i in range(1, 8):
        right_pts.append(_quad_pt(rn_e, rw_c, rw_b, i / 7.0))
    for i in range(1, 9):
        right_pts.append(_cubic_pt(rw_b, rb_1, rb_2, rb_e, i / 8.0))
    for i in range(1, 5):
        right_pts.append(_quad_pt(rb_e, bo_c, bot, i / 4.0))

    pts = list(right_pts)
    for px, py in reversed(right_pts[1:-1]):
        pts.append((-px, py))
    return pts


def _shield_vertices_local(hw: float, hh: float) -> List[Tuple[float, float]]:
    """Official MUTCD M1-1 Interstate shield polygon (40 smooth vertices, Y-up DGN)."""
    tl = (-0.80 * hw, 0.96 * hh)
    tc = (0.0, 1.00 * hh)
    tr = (0.80 * hw, 0.96 * hh)
    lc = (-0.40 * hw, 0.80 * hh)
    rc = (0.40 * hw, 0.80 * hh)
    r1 = (1.06 * hw, 0.32 * hh)
    r2 = (0.90 * hw, -0.56 * hh)
    bot = (0.0, -0.98 * hh)
    l2 = (-0.90 * hw, -0.56 * hh)
    l1 = (-1.06 * hw, 0.32 * hh)

    pts: List[Tuple[float, float]] = []
    for i in range(0, 7):
        pts.append(_quad_pt(tl, lc, tc, i / 6.0))
    for i in range(1, 7):
        pts.append(_quad_pt(tc, rc, tr, i / 6.0))
    for i in range(1, 15):
        pts.append(_cubic_pt(tr, r1, r2, bot, i / 14.0))
    for i in range(1, 14):
        pts.append(_cubic_pt(bot, l2, l1, tl, i / 14.0))
    return pts


def _interstate_crown_local(hw: float, hh: float) -> Tuple[List[Tuple[float, float]], float, float]:
    """Return (crown_polygon_pts, div_y, div_x) clipped exactly to the inner shield curve."""
    tl = (-0.80 * hw, 0.96 * hh)
    tc = (0.0, 1.00 * hh)
    tr = (0.80 * hw, 0.96 * hh)
    lc = (-0.40 * hw, 0.80 * hh)
    rc = (0.40 * hw, 0.80 * hh)
    r1 = (1.06 * hw, 0.32 * hh)
    r2 = (0.90 * hw, -0.56 * hh)
    bot = (0.0, -0.98 * hh)

    div_y = 0.44 * hh
    # Binary search t on right cubic where y == div_y
    lo, hi = 0.0, 0.55
    for _ in range(24):
        mid = 0.5 * (lo + hi)
        if _cubic_pt(tr, r1, r2, bot, mid)[1] > div_y:
            lo = mid
        else:
            hi = mid
    t_div = 0.5 * (lo + hi)
    div_x = _cubic_pt(tr, r1, r2, bot, t_div)[0]

    pts: List[Tuple[float, float]] = []
    for i in range(0, 7):
        pts.append(_quad_pt(tl, lc, tc, i / 6.0))
    for i in range(1, 7):
        pts.append(_quad_pt(tc, rc, tr, i / 6.0))
    for i in range(1, 6):
        pts.append(_cubic_pt(tr, r1, r2, bot, t_div * (i / 5.0)))
    for i in range(5, 0, -1):
        px, py = _cubic_pt(tr, r1, r2, bot, t_div * (i / 5.0))
        pts.append((-px, py))
    return pts, div_y, div_x


def _rounded_rect_pts(hw: float, hh: float, r: float, segs: int = 4) -> List[Tuple[float, float]]:
    r = max(0.0, min(r, hw * 0.45, hh * 0.45))
    if r <= 1e-6:
        return [(-hw, -hh), (hw, -hh), (hw, hh), (-hw, hh)]
    pts: List[Tuple[float, float]] = []
    corners = [
        (hw - r, -hh + r, -math.pi / 2.0, 0.0),
        (hw - r,  hh - r,  0.0,           math.pi / 2.0),
        (-hw + r, hh - r,  math.pi / 2.0, math.pi),
        (-hw + r, -hh + r, math.pi,       1.5 * math.pi),
    ]
    for cx, cy, a0, a1 in corners:
        for i in range(segs + 1):
            a = a0 + (a1 - a0) * (i / float(segs))
            pts.append((cx + r * math.cos(a), cy + r * math.sin(a)))
    return pts


def _shape_vertices_local(shape: str, w: float, h: float, scale_inset: float = 1.0,
                          inset_uor: Optional[float] = None, corner_r_uor: float = 0.0) -> List[Tuple[float, float]]:
    if inset_uor is not None:
        hw = max(1e-3, (w / 2.0) - inset_uor)
        hh = max(1e-3, (h / 2.0) - inset_uor)
    else:
        hw = (w * scale_inset) / 2.0
        hh = (h * scale_inset) / 2.0

    if shape == "octagon":
        r = min(hw, hh)
        c = r * math.tan(math.pi / 8.0)
        return [
            (-c, hh), (c, hh), (r, c), (r, -c),
            (c, -hh), (-c, -hh), (-r, -c), (-r, c),
        ]
    elif shape == "diamond":
        if corner_r_uor > 1e-6:
            # Square rotated 45 deg with exact SHS corner radius
            side = min(hw, hh) * math.sqrt(2.0)
            hs = side / 2.0
            r_eff = max(0.0, corner_r_uor - (inset_uor or 0.0))
            raw = _rounded_rect_pts(hs, hs, r_eff, segs=4)
            c45 = math.sqrt(0.5)
            return [(x * c45 - y * c45, x * c45 + y * c45) for x, y in raw]
        return [(0.0, hh), (hw, 0.0), (0.0, -hh), (-hw, 0.0)]
    elif shape == "yield":
        return [(-hw, hh * 0.90), (hw, hh * 0.90), (0.0, -hh * 0.92)]
    elif shape == "pentagon":
        return [
            (0.0, hh), (hw, hh * 0.28), (hw * 0.72, -hh),
            (-hw * 0.72, -hh), (-hw, hh * 0.28),
        ]
    elif shape == "pennant":
        return [(-hw, hh * 0.76), (hw, 0.0), (-hw, -hh * 0.76)]
    elif shape == "circle":
        r = min(hw, hh)
        return [
            (r * math.cos(2.0 * math.pi * i / 32.0), r * math.sin(2.0 * math.pi * i / 32.0))
            for i in range(32)
        ]
    elif shape == "shield":
        return _shield_vertices_local(hw, hh)
    elif shape == "crossbuck":
        # Official MUTCD R15-1: 12-vertex 90° X-shaped Crossbuck (48"x9" blades at ±45°)
        s = min(w, h)
        # scale_inset == 1.0 is outer plate; scale_inset < 1.0 is evenly inset inner border
        L = s * (0.50 if scale_inset >= 0.99 else 0.482)
        t = s * (0.094 if scale_inset >= 0.99 else 0.078)
        c45 = math.sqrt(0.5)
        n = t * math.sqrt(2.0)
        return [
            (L * c45 - t * c45, L * c45 + t * c45),
            (L * c45 + t * c45, L * c45 - t * c45),
            (n, 0.0),
            (L * c45 + t * c45, -L * c45 + t * c45),
            (L * c45 - t * c45, -L * c45 - t * c45),
            (0.0, -n),
            (-L * c45 + t * c45, -L * c45 - t * c45),
            (-L * c45 - t * c45, -L * c45 + t * c45),
            (-n, 0.0),
            (-L * c45 - t * c45, L * c45 - t * c45),
            (-L * c45 + t * c45, L * c45 + t * c45),
            (0.0, n),
        ]
    else:  # rect / marker_striped
        r_eff = max(0.0, corner_r_uor - (inset_uor or 0.0)) if corner_r_uor > 1e-6 else 0.0
        return _rounded_rect_pts(hw, hh, r_eff, segs=4)


def _apply_shape_style(eeh, stroke_color: int, fill_color: Optional[int], weight: int = 2):
    props = ElementPropertiesSetter()
    props.SetColor(stroke_color)
    props.SetWeight(weight)
    props.Apply(eeh)
    if fill_color is not None:
        handler = eeh.GetHandler()
        if handler is not None and hasattr(handler, "AddSolidFill"):
            try:
                handler.AddSolidFill(eeh, fill_color, True)
            except Exception:
                pass


def _create_poly_shape(pts_local: List[Tuple[float, float]], origin, angle_rad: float,
                       is3d: bool, dgn_model, stroke_color: int, fill_color: Optional[int], weight: int = 2):
    # Enforce CCW (+Z normal) winding so mirrored/flipped shapes are never backface-culled in 3D views
    if len(pts_local) >= 3:
        area2 = 0.0
        n_p = len(pts_local)
        for i in range(n_p):
            x1, y1 = pts_local[i]
            x2, y2 = pts_local[(i + 1) % n_p]
            area2 += (x1 * y2 - x2 * y1)
        if area2 < 0.0:
            pts_local = list(reversed(pts_local))
    arr = DPoint3dArray()
    for lx, ly in pts_local:
        arr.append(_rotate_pt(lx, ly, angle_rad, origin.x, origin.y, origin.z))
    eeh = EditElementHandle()
    if ShapeHandler.CreateShapeElement(eeh, None, arr, is3d, dgn_model) != BentleyStatus.eSUCCESS:
        return None
    _apply_shape_style(eeh, stroke_color, fill_color, weight=weight)
    return eeh


def _resolve_dgn_font(font_spec: Dict):
    """Resolve the best available MicroStation TrueType DgnFont for an FHWA/Clearview series."""
    load_bentley_highway_fonts()
    for fam in font_spec["families"]:
        try:
            f = DgnFontManager.FindSystemFont(fam, DgnFontFilter.eTrueType)
            if f is not None:
                is_native_hwy = (
                    fam.startswith("Highway ")
                    or fam.startswith("Clearview")
                    or fam.startswith("Roadgeek")
                    or fam.startswith("FHWA ")
                )
                # Native Highway/FHWA/Clearview fonts already encode their series aspect ratio (1:1).
                # Arial Narrow is already ~0.82x condensed, so compensate to avoid double-condensing.
                if is_native_hwy:
                    w_scale = 1.0
                elif fam.lower() == "arial narrow":
                    w_scale = min(1.0, float(font_spec.get("width_ratio", 0.78)) / 0.82)
                else:
                    w_scale = float(font_spec.get("width_ratio", 0.78))
                return f, w_scale
        except Exception:
            pass
    return DgnFontManager.GetDefaultTrueTypeFont(), float(font_spec.get("width_ratio", 0.78))


def _create_text_child(text_str: str, lx: float, ly: float, origin, angle_rad: float,
                       text_h: float, color_idx: int, dgn_model, font_spec: Optional[Dict] = None,
                       extra_rot_rad: float = 0.0, max_width_uor: float = 0.0):
    model = dgn_model.GetDgnModel()
    tb_props = TextBlockProperties.Create(model)
    para_props = ParagraphProperties.Create(model)
    try:
        para_props.SetJustification(TextElementJustification.eCenterMiddle)
    except Exception:
        pass
    spec = font_spec or FHWA_SERIES_SPECS["D"]
    font, w_scale = _resolve_dgn_font(spec)
    text_w = text_h * w_scale

    def _make_eeh(tw: float, th: float, ux: float, uy: float, uz: float, rot: float):
        rp = RunProperties.Create(font, DPoint2d(tw, th), model)
        try:
            rp.SetColor(color_idx)
        except Exception:
            pass
        tb_loc = TextBlock(tb_props, para_props, rp, model)
        tb_loc.AppendText(text_str)
        tb_loc.SetUserOrigin(DPoint3d(ux, uy, uz))
        if abs(rot) > 1e-6:
            try:
                tb_loc.SetOrientation(RotMatrix.FromAxisAndRotationAngle(2, rot))
            except Exception:
                pass
        eh_loc = EditElementHandle()
        if TextElemHandler.CreateElement(eh_loc, None, tb_loc) != TextBlockToElementResult.eTEXTBLOCK_TO_ELEMENT_RESULT_Success:
            return None
        return eh_loc

    def _calc_range(eh_loc):
        try:
            rng = DRange3d()
            dh = eh_loc.GetDisplayHandler()
            if dh is not None and dh.CalcElementRange(eh_loc, rng, None) == BentleyStatus.eSUCCESS:
                return rng
        except Exception:
            pass
        return None

    # Probe unrotated at (0,0,0) to measure real rendered TrueType width and center offset
    # (MicroStation TextBlock can render wider & right-shifted when text_w < text_h).
    dx_fix, dy_fix = 0.0, 0.0
    probe = _make_eeh(text_w, text_h, 0.0, 0.0, 0.0, 0.0)
    if probe is not None:
        rng = _calc_range(probe)
        if rng is not None:
            actual_w = float(rng.high.x - rng.low.x)
            if max_width_uor > 0.0 and actual_w > max_width_uor and actual_w > 1e-6:
                ratio = max_width_uor / actual_w
                text_w = text_w * ratio
                if text_h > 1e-6 and (text_w / text_h) < 0.52:
                    text_h = text_w / 0.52
                probe2 = _make_eeh(text_w, text_h, 0.0, 0.0, 0.0, 0.0)
                if probe2 is not None:
                    rng2 = _calc_range(probe2)
                    if rng2 is not None:
                        rng = rng2
                        actual_w2 = float(rng.high.x - rng.low.x)
                        if actual_w2 > max_width_uor and actual_w2 > 1e-6:
                            r2 = (max_width_uor / actual_w2) * 0.98
                            text_w *= r2
                            text_h *= r2
                            probe3 = _make_eeh(text_w, text_h, 0.0, 0.0, 0.0, 0.0)
                            if probe3 is not None:
                                rng3 = _calc_range(probe3)
                                if rng3 is not None:
                                    rng = rng3
            dx_fix = -0.5 * float(rng.low.x + rng.high.x)
            dy_fix = -0.5 * float(rng.low.y + rng.high.y)

    # Rotate local center compensation by extra_rot_rad, then place at rotated (lx, ly)
    if abs(extra_rot_rad) > 1e-6:
        ce_r, se_r = math.cos(extra_rot_rad), math.sin(extra_rot_rad)
        fx = dx_fix * ce_r - dy_fix * se_r
        fy = dx_fix * se_r + dy_fix * ce_r
    else:
        fx, fy = dx_fix, dy_fix
    pt = _rotate_pt(lx + fx, ly + fy, angle_rad, origin.x, origin.y, origin.z)
    eeh = _make_eeh(text_w, text_h, pt.x, pt.y, pt.z, angle_rad + extra_rot_rad)
    if eeh is None:
        return None
    props = ElementPropertiesSetter()
    props.SetColor(color_idx)
    props.Apply(eeh)
    return eeh


def _polygon_x_span_at_y(poly: List[Tuple[float, float]], y: float) -> Optional[Tuple[float, float]]:
    """Return the exact (x_min, x_max) horizontal span of a closed polygon at height y."""
    xs: List[float] = []
    n = len(poly)
    for i in range(n):
        x1, y1 = poly[i]
        x2, y2 = poly[(i + 1) % n]
        if abs(y2 - y1) < 1e-9:
            if abs(y - y1) < 1e-9:
                xs.append(x1)
                xs.append(x2)
        elif (y1 <= y <= y2) or (y2 <= y <= y1):
            t = (y - y1) / (y2 - y1)
            xs.append(x1 + t * (x2 - x1))
    if len(xs) < 2:
        return None
    x_lo, x_hi = min(xs), max(xs)
    if x_hi - x_lo <= 1e-9:
        return None
    return (x_lo, x_hi)


def _measure_line_unit_width(text_str: str, dgn_model, font_spec: Optional[Dict] = None) -> float:
    """Measure the exact MicroStation TrueType width-to-height ratio for a text line."""
    spec = font_spec or FHWA_SERIES_SPECS["D"]
    try:
        model = dgn_model.GetDgnModel()
        tb_props = TextBlockProperties.Create(model)
        para_props = ParagraphProperties.Create(model)
        font, w_scale = _resolve_dgn_font(spec)
        ref_h = 100.0
        run_props = RunProperties.Create(font, DPoint2d(ref_h * w_scale, ref_h), model)
        tb = TextBlock(tb_props, para_props, run_props, model)
        tb.AppendText(text_str)
        rng = tb.GetNominalRange()
        w = float(rng.high.x - rng.low.x)
        if w > 1e-6:
            return w / ref_h
    except Exception:
        pass
    return max(0.5, len(text_str) * float(spec.get("width_ratio", 0.78)) * 0.88)


def _fit_lines_in_shape(
    shape: str,
    w_uor: float,
    h_uor: float,
    lines: List[str],
    dgn_model,
    font_spec: Optional[Dict] = None,
    y_center_override: Optional[float] = None,
    y_min_limit: Optional[float] = None,
) -> Tuple[float, List[Tuple[float, float]]]:
    """
    Compute the largest text height and exact (cx, cy) per line such that every
    measured TrueType line fits strictly inside the sign's inner border polygon
    (and above `y_min_limit` when sharing the sign with a lower vector symbol).
    """
    safe_pts = _shape_vertices_local(shape, w_uor, h_uor, 0.78)
    unit_widths = [_measure_line_unit_width(ln, dgn_model, font_spec=font_spec) for ln in lines]

    if y_center_override is not None:
        y_center = y_center_override
    elif shape == "yield":
        y_center = h_uor * 0.16
    elif shape == "pentagon":
        y_center = -h_uor * 0.06
    elif shape == "shield":
        y_center = -h_uor * 0.04
    else:
        y_center = 0.0

    def _layout_for(th: float) -> Optional[List[Tuple[float, float]]]:
        line_step = th * 1.28
        start_y = y_center + ((len(lines) - 1) / 2.0) * line_step
        positions: List[Tuple[float, float]] = []
        for idx, uw in enumerate(unit_widths):
            ly = start_y - idx * line_step
            if y_min_limit is not None and (ly - th * 0.52) < y_min_limit:
                return None
            span_top = _polygon_x_span_at_y(safe_pts, ly + th * 0.52)
            span_bot = _polygon_x_span_at_y(safe_pts, ly - th * 0.52)
            if span_top is None or span_bot is None:
                return None
            x_left = max(span_top[0], span_bot[0])
            x_right = min(span_top[1], span_bot[1])
            avail_w = x_right - x_left
            if uw * th > avail_w:
                return None
            positions.append((0.5 * (x_left + x_right), ly))
        return positions

    lo = min(w_uor, h_uor) * 0.02
    hi = h_uor * 0.58
    best_h = lo
    best_pos = _layout_for(lo) or [(0.0, y_center) for _ in lines]

    for _ in range(18):
        mid = 0.5 * (lo + hi)
        pos = _layout_for(mid)
        if pos is not None:
            best_h = mid
            best_pos = pos
            lo = mid
        else:
            hi = mid

    return best_h, best_pos


def _dgn_bar_pts(x1: float, y1: float, x2: float, y2: float, thickness: float) -> List[Tuple[float, float]]:
    """Return 4 vertices of a filled rectangle bar from (x1, y1) to (x2, y2) with width `thickness`."""
    dx, dy = x2 - x1, y2 - y1
    length = math.hypot(dx, dy)
    if length < 1e-9:
        return []
    nx, ny = -dy / length * (thickness * 0.5), dx / length * (thickness * 0.5)
    return [(x1 + nx, y1 + ny), (x2 + nx, y2 + ny), (x2 - nx, y2 - ny), (x1 - nx, y1 - ny)]


def _dgn_circle_pts(cx: float, cy: float, r: float, n: int = 24) -> List[Tuple[float, float]]:
    return [(cx + r * math.cos(2.0 * math.pi * i / n), cy + r * math.sin(2.0 * math.pi * i / n)) for i in range(n)]


def _dgn_rect_pts(cx: float, cy: float, rw: float, rh: float) -> List[Tuple[float, float]]:
    hx, hy = rw * 0.5, rh * 0.5
    return [(cx - hx, cy - hy), (cx + hx, cy - hy), (cx + hx, cy + hy), (cx - hx, cy + hy)]


def _dgn_arrow_pts(cx: float, cy: float, bw: float, bh: float, direction: str) -> List[Tuple[float, float]]:
    """Filled MUTCD-style arrow polygon centered at (cx, cy) inside (bw, bh), DGN +Y up."""
    if direction in ("arrow_right", "arrow_left"):
        s = 1.0 if direction == "arrow_right" else -1.0
        hw, hh = bw * 0.44, bh * 0.34
        sh = hh * 0.40
        hx = hw * 0.15
        return [
            (cx - s * hw, cy - sh), (cx + s * hx, cy - sh), (cx + s * hx, cy - hh),
            (cx + s * hw, cy),
            (cx + s * hx, cy + hh), (cx + s * hx, cy + sh), (cx - s * hw, cy + sh),
        ]
    if direction in ("arrow_up", "arrow_down"):
        s = 1.0 if direction == "arrow_up" else -1.0
        hw, hh = bw * 0.34, bh * 0.44
        sw = hw * 0.40
        hy = hh * 0.15
        return [
            (cx - sw, cy - s * hh), (cx + sw, cy - s * hh), (cx + sw, cy + s * hy),
            (cx + hw, cy + s * hy), (cx, cy + s * hh), (cx - hw, cy + s * hy), (cx - sw, cy + s * hy),
        ]
    # Diagonal up-right or down-left
    ang = math.radians(45.0 if direction == "arrow_diag_up" else -135.0)
    ca, sa = math.cos(ang), math.sin(ang)
    base = _dgn_arrow_pts(0.0, 0.0, min(bw, bh) * 0.92, min(bw, bh) * 0.72, "arrow_right")
    return [(cx + x * ca - y * sa, cy + x * sa + y * ca) for x, y in base]


def _add_dgn_symbol(
    cell_eeh,
    sign: SignDefinition,
    origin,
    angle_rad: float,
    w_uor: float,
    h_uor: float,
    is3d: bool,
    dgn_model,
    dgn_file,
    fg_col: int,
    bg_col: int,
) -> bool:
    """Add true vector MUTCD/VDOT symbol geometry to a MicroStation sign cell. Returns True if drawn."""
    sym = (sign.symbol or "").strip()
    if not sym:
        return False

    has_legend = bool((sign.legend or "").strip())
    s = min(w_uor, h_uor) * 0.80  # usable symbol span inside inner border
    col_red = _get_dgn_color(COL_RED, dgn_file)
    col_white = _get_dgn_color(COL_WHITE, dgn_file)
    col_black = _get_dgn_color(COL_BLACK, dgn_file)
    col_yellow = _get_dgn_color(COL_YELLOW, dgn_file)
    col_green = _get_dgn_color(COL_GREEN, dgn_file)
    col_amber = _get_dgn_color("#FFB000", dgn_file)

    def _add_poly(pts, fill_c=fg_col, stroke_c=None, weight=1):
        if not pts or len(pts) < 3:
            return
        sc = fill_c if stroke_c is None else stroke_c
        sh = _create_poly_shape(pts, origin, angle_rad, is3d, dgn_model, sc, fill_c, weight=weight)
        if sh is not None:
            NormalCellHeaderHandler.AddChildElement(cell_eeh, sh)

    def _add_bar(x1, y1, x2, y2, thick, col=fg_col):
        _add_poly(_dgn_bar_pts(x1, y1, x2, y2, thick), fill_c=col)

    def _add_path(pts, thick, col=fg_col):
        """Draw a single continuous mitered closed polygon ribbon of constant width (zero gaps/notches)."""
        n_p = len(pts)
        if n_p < 2:
            return
        hw = thick * 0.5
        left_pts = []
        right_pts = []
        for i, (px, py) in enumerate(pts):
            if i == 0:
                dx, dy = pts[1][0] - px, pts[1][1] - py
                ln = math.hypot(dx, dy) or 1.0
                nx, ny = -dy / ln, dx / ln
                left_pts.append((px + nx * hw, py + ny * hw))
                right_pts.append((px - nx * hw, py - ny * hw))
            elif i == n_p - 1:
                dx, dy = px - pts[i - 1][0], py - pts[i - 1][1]
                ln = math.hypot(dx, dy) or 1.0
                nx, ny = -dy / ln, dx / ln
                left_pts.append((px + nx * hw, py + ny * hw))
                right_pts.append((px - nx * hw, py - ny * hw))
            else:
                dx1, dy1 = px - pts[i - 1][0], py - pts[i - 1][1]
                l1 = math.hypot(dx1, dy1) or 1.0
                nx1, ny1 = -dy1 / l1, dx1 / l1
                dx2, dy2 = pts[i + 1][0] - px, pts[i + 1][1] - py
                l2 = math.hypot(dx2, dy2) or 1.0
                nx2, ny2 = -dy2 / l2, dx2 / l2
                bx, by = nx1 + nx2, ny1 + ny2
                bl = math.hypot(bx, by)
                if bl < 1e-6:
                    bx, by, ml = nx1, ny1, hw
                else:
                    bx, by = bx / bl, by / bl
                    dot_n = max(0.55, bx * nx1 + by * ny1)
                    ml = min(hw * 1.45, hw / dot_n)
                left_pts.append((px + bx * ml, py + by * ml))
                right_pts.append((px - bx * ml, py - by * ml))
        _add_poly(left_pts + list(reversed(right_pts)), fill_c=col, weight=0)

    def _add_ring(cx, cy, r_out, r_in, col=col_red, segs=24):
        for i in range(segs):
            a0 = 2.0 * math.pi * i / segs
            a1 = 2.0 * math.pi * (i + 1) / segs
            pts = [
                (cx + r_out * math.cos(a0), cy + r_out * math.sin(a0)),
                (cx + r_out * math.cos(a1), cy + r_out * math.sin(a1)),
                (cx + r_in * math.cos(a1), cy + r_in * math.sin(a1)),
                (cx + r_in * math.cos(a0), cy + r_in * math.sin(a0)),
            ]
            _add_poly(pts, fill_c=col, weight=0)

    def _add_bike(cx, cy, bw, bh, col=fg_col):
        r_w = min(bw * 0.19, bh * 0.34)
        lx, rx = cx - bw * 0.28, cx + bw * 0.28
        wy = cy - bh * 0.14
        t = max(r_w * 0.22, s * 0.018)
        _add_ring(lx, wy, r_w, max(r_w * 0.65, r_w - t), col=col, segs=16)
        _add_ring(rx, wy, r_w, max(r_w * 0.65, r_w - t), col=col, segs=16)
        # Frame
        crank_x, crank_y = cx - bw * 0.04, wy
        seat_x, seat_y = cx - bw * 0.10, wy + bh * 0.42
        stem_x, stem_y = cx + bw * 0.18, wy + bh * 0.42
        _add_bar(lx, wy, crank_x, crank_y, t, col)
        _add_bar(lx, wy, seat_x, seat_y, t, col)
        _add_bar(crank_x, crank_y, seat_x, seat_y, t, col)
        _add_bar(seat_x, seat_y, stem_x, stem_y, t, col)
        _add_bar(crank_x, crank_y, stem_x, stem_y, t, col)
        _add_bar(rx, wy, stem_x, stem_y, t, col)
        # Seat & handlebars
        _add_bar(seat_x - bw * 0.07, seat_y + t * 0.7, seat_x + bw * 0.07, seat_y + t * 0.7, t * 1.1, col)
        _add_bar(stem_x - bw * 0.04, stem_y + t * 0.7, stem_x + bw * 0.08, stem_y + t * 0.7, t * 1.1, col)

    def _add_truck(cx, cy, bw, bh, col=fg_col):
        _add_poly(_dgn_rect_pts(cx - bw * 0.14, cy + bh * 0.10, bw * 0.58, bh * 0.56), fill_c=col)
        _add_poly(_dgn_rect_pts(cx + bw * 0.28, cy + bh * 0.02, bw * 0.24, bh * 0.40), fill_c=col)
        wr = min(bw, bh) * 0.16
        _add_poly(_dgn_circle_pts(cx - bw * 0.24, cy - bh * 0.24, wr, 16), fill_c=col)
        _add_poly(_dgn_circle_pts(cx + bw * 0.24, cy - bh * 0.24, wr, 16), fill_c=col)

    def _add_person(cx, cy, bw, bh, kind, col=fg_col):
        t = bw * 0.14
        _add_poly(_dgn_circle_pts(cx, cy + bh * 0.34, bw * 0.13, 16), fill_c=col)
        _add_bar(cx, cy + bh * 0.22, cx, cy - bh * 0.06, t * 1.2, col)
        _add_bar(cx, cy - bh * 0.06, cx - bw * 0.18, cy - bh * 0.38, t, col)
        _add_bar(cx, cy - bh * 0.06, cx + bw * 0.18, cy - bh * 0.38, t, col)
        _add_bar(cx - bw * 0.24, cy + bh * 0.10, cx + bw * 0.24, cy + bh * 0.10, t * 0.85, col)
        if kind == "flagger":
            _add_poly(_dgn_rect_pts(cx + bw * 0.30, cy + bh * 0.20, bw * 0.18, bh * 0.16), fill_c=col_red)
        elif kind == "school_ped":
            # Second smaller student beside
            ox = cx + bw * 0.28
            _add_poly(_dgn_circle_pts(ox, cy + bh * 0.20, bw * 0.10, 14), fill_c=col)
            _add_bar(ox, cy + bh * 0.10, ox, cy - bh * 0.14, t * 0.95, col)
            _add_bar(ox, cy - bh * 0.14, ox - bw * 0.12, cy - bh * 0.38, t * 0.8, col)
            _add_bar(ox, cy - bh * 0.14, ox + bw * 0.12, cy - bh * 0.38, t * 0.8, col)

    # --- Arrows ---
    if sym in ("arrow_right", "arrow_left", "arrow_up", "arrow_down", "arrow_diag_up", "arrow_diag_down"):
        if has_legend:
            if sign.shape == "diamond":
                _add_poly(_dgn_arrow_pts(0.0, -h_uor * 0.09, w_uor * 0.44, h_uor * 0.22, sym))
            else:
                _add_poly(_dgn_arrow_pts(0.0, -h_uor * 0.19, w_uor * 0.62, h_uor * 0.34, sym))
        else:
            _add_poly(_dgn_arrow_pts(0.0, 0.0, w_uor * 0.72, h_uor * 0.64, sym))
        return True

    if sym == "arrow_adv_diag":
        ad_y0 = -h_uor * 0.36 if has_legend else -s * 0.28
        ad_yb = -h_uor * 0.19 if has_legend else -s * 0.06
        ad_x0 = -s * 0.10
        ad_w = s * 0.095
        _add_bar(ad_x0, ad_y0, ad_x0, ad_yb, ad_w)
        _add_poly(_dgn_circle_pts(ad_x0, ad_yb, ad_w * 0.5, 14))
        _add_bar(ad_x0, ad_yb, ad_x0 + s * 0.14, ad_yb + s * 0.14, ad_w)
        hw = s * 0.115 * 0.70710678
        bx, by = ad_x0 + s * 0.11, ad_yb + s * 0.11
        _add_poly([
            (ad_x0 + s * 0.22, ad_yb + s * 0.22),
            (bx - hw, by + hw),
            (bx + hw, by - hw),
        ])
        return True

    if sym in ("one_way_right", "one_way_left"):
        # Official MUTCD R6-1L / R6-1R: full-plate wide white arrow so "ONE WAY" fits cleanly inside the shaft
        ax0, ax1 = -w_uor * 0.44, w_uor * 0.44
        sh = h_uor * 0.25
        hh = h_uor * 0.39
        if sym == "one_way_right":
            hx = w_uor * 0.18
            pts = [
                (ax0, -sh), (hx, -sh), (hx, -hh),
                (ax1, 0.0),
                (hx, hh), (hx, sh), (ax0, sh),
            ]
        else:
            hx = -w_uor * 0.18
            pts = [
                (ax1, -sh), (hx, -sh), (hx, -hh),
                (ax0, 0.0),
                (hx, hh), (hx, sh), (ax1, sh),
            ]
        _add_poly(pts, fill_c=col_white)
        return True

    if sym == "double_arrow_horiz":
        dy2 = -h_uor * 0.20 if has_legend else 0.0
        ah2 = h_uor * 0.32 if has_legend else h_uor * 0.56
        _add_poly(_dgn_arrow_pts(-w_uor * 0.19, dy2, w_uor * 0.42, ah2, "arrow_left"))
        _add_poly(_dgn_arrow_pts(w_uor * 0.19, dy2, w_uor * 0.42, ah2, "arrow_right"))
        return True

    if sym == "double_arrow":
        for da_sgn in (-1.0, 1.0):
            _add_bar(da_sgn * s * 0.03, s * 0.13, da_sgn * s * 0.145, -s * 0.07, s * 0.072)
            _add_poly([
                (da_sgn * s * 0.205, -s * 0.165),
                (da_sgn * s * 0.065, -s * 0.135),
                (da_sgn * s * 0.215, -s * 0.025),
            ])
        return True

    if sym == "chevron":
        _add_poly([
            (-w_uor * 0.22, h_uor * 0.36), (w_uor * 0.04, h_uor * 0.36),
            (w_uor * 0.30, 0.0), (w_uor * 0.04, -h_uor * 0.36),
            (-w_uor * 0.22, -h_uor * 0.36), (w_uor * 0.04, 0.0),
        ])
        return True

    # --- Turns & Curves ---
    if sym in ("turn_right", "turn_left", "curve_right", "curve_left"):
        flip = -1.0 if "left" in sym else 1.0
        # When combined with legend text (e.g. M4-V3 DETOUR), place arrow cleanly in lower half
        sc = s * 0.58 if has_legend else s
        yo = -h_uor * 0.16 if has_legend else 0.0
        t = sc * 0.105
        if "turn" in sym:
            tr_r = sc * 0.085
            tr_cx = flip * (-sc * 0.13 + tr_r)
            tr_cy = yo + sc * 0.09 - tr_r
            pts_t = [(flip * (-sc * 0.13), yo - sc * 0.27)]
            for k in range(6):
                a = math.pi - (k / 5.0) * (math.pi * 0.5)
                pts_t.append((tr_cx + flip * tr_r * math.cos(a), tr_cy + tr_r * math.sin(a)))
            pts_t.append((flip * sc * 0.14, yo + sc * 0.09))
            _add_path(pts_t, t)
            ay = yo + sc * 0.09
            _add_poly([
                (flip * sc * 0.30, ay),
                (flip * sc * 0.11, ay + sc * 0.135),
                (flip * sc * 0.11, ay - sc * 0.135),
            ])
        else:
            cv_r = sc * 0.24
            cv_cx = flip * (-sc * 0.11 + cv_r)
            cv_cy = yo - sc * 0.07
            pts_c = [(flip * (-sc * 0.11), yo - sc * 0.28)]
            for k in range(9):
                a = math.pi - (k / 8.0) * (math.pi * 0.25)
                pts_c.append((cv_cx + flip * cv_r * math.cos(a), cv_cy + cv_r * math.sin(a)))
            c45 = 0.70710678
            ex, ey = pts_c[-1]
            bx, by = ex + flip * sc * 0.06 * c45, ey + sc * 0.06 * c45
            pts_c.append((bx, by))
            pts_c.append((ex + flip * sc * 0.10 * c45, ey + sc * 0.10 * c45))
            _add_path(pts_c, t)
            _add_poly([
                (bx + flip * sc * 0.19 * c45, by + sc * 0.19 * c45),
                (bx - flip * sc * 0.135 * c45, by + sc * 0.135 * c45),
                (bx + flip * sc * 0.135 * c45, by - sc * 0.135 * c45),
            ])
        return True

    if sym in ("reverse_curve_right", "reverse_curve_left"):
        flip = -1.0 if "left" in sym else 1.0
        t = s * 0.085
        p0 = (-flip * s * 0.105, -s * 0.15)
        p1 = (-flip * s * 0.105, s * 0.01)
        p2 = (flip * s * 0.105, -s * 0.01)
        p3 = (flip * s * 0.105, s * 0.13)
        pts_c = [(-flip * s * 0.105, -s * 0.25)]
        for k in range(15):
            tt = k / 14.0
            uu = 1.0 - tt
            px = uu**3 * p0[0] + 3 * uu**2 * tt * p1[0] + 3 * uu * tt**2 * p2[0] + tt**3 * p3[0]
            py = uu**3 * p0[1] + 3 * uu**2 * tt * p1[1] + 3 * uu * tt**2 * p2[1] + tt**3 * p3[1]
            pts_c.append((px, py))
        pts_c.append((flip * s * 0.105, s * 0.16))
        _add_path(pts_c, t)
        _add_poly([
            (flip * s * 0.105, s * 0.29),
            (flip * s * 0.105 - s * 0.105, s * 0.13),
            (flip * s * 0.105 + s * 0.105, s * 0.13),
        ])
        return True

    # --- Intersections (including MUTCD 11th Ed. W2-3a Oblique Side Road Acute!) ---
    if sym == "side_road_acute":
        t = s * 0.12
        _add_bar(-s * 0.08, -s * 0.28, -s * 0.08, s * 0.28, t)
        _add_bar(-s * 0.08, -s * 0.04, s * 0.22, s * 0.22, t)
        return True

    if sym in ("cross_road", "side_road", "t_intersection", "y_intersection"):
        t = s * 0.13
        if sym == "cross_road":
            _add_bar(0.0, -s * 0.28, 0.0, s * 0.28, t)
            _add_bar(-s * 0.28, 0.0, s * 0.28, 0.0, t)
        elif sym == "side_road":
            _add_bar(-s * 0.06, -s * 0.28, -s * 0.06, s * 0.28, t)
            _add_bar(-s * 0.06, 0.0, s * 0.26, 0.0, t)
        elif sym == "t_intersection":
            _add_bar(0.0, -s * 0.25, 0.0, s * 0.10, s * 0.10)
            _add_bar(-s * 0.21, s * 0.10, s * 0.21, s * 0.10, s * 0.10)
        elif sym == "y_intersection":
            _add_bar(0.0, -s * 0.26, 0.0, -s * 0.01, s * 0.10)
            _add_bar(0.0, -s * 0.01, -s * 0.165, s * 0.165, s * 0.095)
            _add_bar(0.0, -s * 0.01, s * 0.165, s * 0.165, s * 0.095)
            _add_poly(_dgn_circle_pts(0.0, -s * 0.01, s * 0.052, 14), fill_c=fg_col)
        return True

    if sym == "roundabout":
        # Official MUTCD W2-6: 3 counter-clockwise curved arrows forming a circle
        r = s * 0.23
        t = s * 0.07
        for base_deg in (15, 135, 255):
            arc_pts = []
            for k in range(8):
                ang = math.radians(base_deg + k * 72.0 / 7.0)
                arc_pts.append((r * math.cos(ang), r * math.sin(ang)))
            _add_path(arc_pts, t)
            tip_rad = math.radians(base_deg + 72.0)
            tx, ty = r * math.cos(tip_rad), r * math.sin(tip_rad)
            ux, uy = -math.sin(tip_rad), math.cos(tip_rad)
            nx, ny = -uy, ux
            ah, aw = s * 0.11, s * 0.08
            _add_poly([
                (tx + ux * ah * 0.55, ty + uy * ah * 0.55),
                (tx - ux * ah * 0.55 + nx * aw, ty - uy * ah * 0.55 + ny * aw),
                (tx - ux * ah * 0.55 - nx * aw, ty - uy * ah * 0.55 - ny * aw),
            ])
        return True

    # --- Merges & Lane Transitions (including MUTCD 11th Ed. W4-8 Dual Lanes Merge to Center!) ---
    if sym == "dual_merge_center":
        # Official MUTCD 11th Ed. W4-8: symmetric left & right solid lane edges tapering smoothly
        # into a single center lane + dashed center lane divider in the lower two-lane section
        t = s * 0.085
        _add_path([
            (-s * 0.23, -s * 0.28),
            (-s * 0.23, -s * 0.09),
            (-s * 0.11, s * 0.08),
            (-s * 0.11, s * 0.28),
        ], t)
        _add_path([
            (s * 0.23, -s * 0.28),
            (s * 0.23, -s * 0.09),
            (s * 0.11, s * 0.08),
            (s * 0.11, s * 0.28),
        ], t)
        # Dashed center lane divider
        td = s * 0.048
        _add_bar(0.0, -s * 0.28, 0.0, -s * 0.15, td)
        _add_bar(0.0, -s * 0.07, 0.0, s * 0.05, td)
        return True

    if sym in ("merge_right", "lane_ends", "added_lane"):
        if sym == "merge_right":
            _add_bar(-s * 0.055, -s * 0.26, -s * 0.055, s * 0.14, s * 0.075)
            _add_poly([(-s * 0.055, s * 0.29), (-s * 0.165, s * 0.11), (s * 0.055, s * 0.11)])
            mr_pts = []
            for k in range(10):
                tk = k / 9.0
                uk = 1.0 - tk
                mr_pts.append((
                    uk * uk * (s * 0.175) + 2.0 * uk * tk * (s * 0.02) + tk * tk * (-s * 0.055),
                    uk * uk * (-s * 0.21) + 2.0 * uk * tk * (-s * 0.05) + tk * tk * (s * 0.06),
                ))
            _add_path(mr_pts, s * 0.070)
        elif sym == "lane_ends":
            _add_bar(-s * 0.13, -s * 0.21, -s * 0.13, s * 0.21, s * 0.062)
            _add_path([
                (s * 0.14, -s * 0.21),
                (s * 0.14, -s * 0.03),
                (s * 0.05, s * 0.08),
                (s * 0.05, s * 0.21),
            ], s * 0.062)
            _add_poly(_dgn_rect_pts(s * 0.005, -s * 0.17, s * 0.032, s * 0.052), fill_c=fg_col)
            _add_poly(_dgn_rect_pts(s * 0.005, -s * 0.05, s * 0.032, s * 0.052), fill_c=fg_col)
            _add_poly(_dgn_rect_pts(s * 0.005, s * 0.07, s * 0.032, s * 0.052), fill_c=fg_col)
        else:
            _add_bar(-s * 0.125, -s * 0.24, -s * 0.125, s * 0.13, s * 0.065)
            _add_poly([(-s * 0.125, s * 0.26), (-s * 0.210, s * 0.11), (-s * 0.040, s * 0.11)])
            _add_bar(0.0, -s * 0.23, 0.0, -s * 0.04, s * 0.028)
            _add_poly(_dgn_rect_pts(0.0, s * 0.04, s * 0.028, s * 0.06), fill_c=fg_col)
            _add_poly(_dgn_rect_pts(0.0, s * 0.14, s * 0.028, s * 0.06), fill_c=fg_col)
            al_pts = []
            for k in range(9):
                tk = k / 8.0
                uk = 1.0 - tk
                al_pts.append((
                    uk * uk * (s * 0.195) + 2.0 * uk * tk * (s * 0.125) + tk * tk * (s * 0.125),
                    uk * uk * (-s * 0.22) + 2.0 * uk * tk * (-s * 0.08) + tk * tk * (s * 0.05),
                ))
            al_pts.extend([(s * 0.125, s * 0.09), (s * 0.125, s * 0.13)])
            _add_path(al_pts, s * 0.065)
            _add_poly([(s * 0.125, s * 0.26), (s * 0.040, s * 0.11), (s * 0.210, s * 0.11)])
        return True

    # --- Two-Way Traffic (including MUTCD 11th Ed. W6-5 & W6-5a 3-lane!) ---
    if sym == "two_way":
        _add_poly(_dgn_arrow_pts(-s * 0.16, 0.0, s * 0.30, s * 0.60, "arrow_down"))
        _add_poly(_dgn_arrow_pts(s * 0.16, 0.0, s * 0.30, s * 0.60, "arrow_up"))
        return True

    if sym in ("two_way_left_only", "two_way_left_center"):
        # Official MUTCD R3-9a / R3-9b: two interlocking opposing 90-deg curved left-turn arrows
        if sym == "two_way_left_only":
            y_mid = h_uor * 0.15
            bh = h_uor * 0.44
        else:
            y_mid = -h_uor * 0.015
            bh = h_uor * 0.32
        bw = w_uor * 0.72
        sw_t = min(bw * 0.11, bh * 0.19)
        r_arc = min(bw * 0.18, bh * 0.28)
        # Upper arrow: starts top-left going down, curves smoothly right to right-pointing arrowhead
        ux0 = -bw * 0.14
        uy0 = y_mid + bh * 0.46
        uy_h = y_mid + bh * 0.14
        ux_tip = bw * 0.46
        ux_base = ux_tip - bw * 0.18
        u_pts = [(ux0, uy0), (ux0, uy_h + r_arc)]
        for k in range(1, 10):
            ang = math.radians(180.0 + 90.0 * (k / 9.0))  # 180 -> 270 deg around (ux0 + r_arc, uy_h + r_arc)
            u_pts.append((ux0 + r_arc + r_arc * math.cos(ang), uy_h + r_arc + r_arc * math.sin(ang)))
        u_pts.append((ux_base, uy_h))
        _add_path(u_pts, sw_t)
        hh = sw_t * 1.35
        _add_poly([(ux_tip, uy_h), (ux_base - sw_t * 0.2, uy_h + hh), (ux_base - sw_t * 0.2, uy_h - hh)])
        # Lower arrow: starts bottom-right going up, curves smoothly left to left-pointing arrowhead
        lx0 = bw * 0.14
        ly0 = y_mid - bh * 0.46
        ly_h = y_mid - bh * 0.14
        lx_tip = -bw * 0.46
        lx_base = lx_tip + bw * 0.18
        l_pts = [(lx0, ly0), (lx0, ly_h - r_arc)]
        for k in range(1, 10):
            ang = math.radians(0.0 + 90.0 * (k / 9.0))  # 0 -> 90 deg around (lx0 - r_arc, ly_h - r_arc)
            l_pts.append((lx0 - r_arc + r_arc * math.cos(ang), ly_h - r_arc + r_arc * math.sin(ang)))
        l_pts.append((lx_base, ly_h))
        _add_path(l_pts, sw_t)
        _add_poly([(lx_tip, ly_h), (lx_base + sw_t * 0.2, ly_h - hh), (lx_base + sw_t * 0.2, ly_h + hh)])
        return True

    if sym == "two_way_3lane":
        _add_poly(_dgn_arrow_pts(-s * 0.24, 0.0, s * 0.22, s * 0.56, "arrow_down"))
        _add_poly(_dgn_arrow_pts(0.0, 0.0, s * 0.22, s * 0.56, "arrow_down"))
        _add_poly(_dgn_arrow_pts(s * 0.24, 0.0, s * 0.22, s * 0.56, "arrow_up"))
        return True

    if sym == "two_way_3lane_r":
        _add_poly(_dgn_arrow_pts(-s * 0.24, 0.0, s * 0.22, s * 0.56, "arrow_down"))
        _add_poly(_dgn_arrow_pts(0.0, 0.0, s * 0.22, s * 0.56, "arrow_up"))
        _add_poly(_dgn_arrow_pts(s * 0.24, 0.0, s * 0.22, s * 0.56, "arrow_up"))
        return True

    if sym in ("divided_hwy", "divided_hwy_ends"):
        # Official MUTCD W6-1 (Divided Highway) / W6-2 (Divided Highway Ends):
        # rounded-nose median island + two opposing S-curved directional arrows
        is_start = (sym == "divided_hwy")
        rw = s * 0.060
        if is_start:
            y_flat = s * 0.30
            y_nc = s * 0.13
            pier_pts = [(rw, y_flat), (-rw, y_flat), (-rw, y_nc)]
            for k in range(1, 13):
                ang = math.pi + math.pi * (k / 12.0)  # bottom semicircle
                pier_pts.append((rw * math.cos(ang), y_nc + rw * math.sin(ang)))
        else:
            y_flat = -s * 0.30
            y_nc = -s * 0.13
            pier_pts = [(-rw, y_flat), (rw, y_flat), (rw, y_nc)]
            for k in range(1, 13):
                ang = math.pi * (k / 12.0)  # top semicircle
                pier_pts.append((rw * math.cos(ang), y_nc + rw * math.sin(ang)))
        _add_poly(pier_pts)

        x_wide = s * 0.175
        x_narrow = s * 0.095
        ht = s * 0.031
        hw = s * 0.082
        hl = s * 0.135

        def _x_at_y(dy):
            y_c = dy if is_start else -dy
            if y_c <= -s * 0.08:
                return x_narrow
            if y_c >= s * 0.11:
                return x_wide
            t = (y_c - (-s * 0.08)) / (s * 0.19)
            return x_narrow + (x_wide - x_narrow) * 0.5 * (1.0 - math.cos(math.pi * t))

        def _ribbon_poly(pts_xy, half_w):
            left_s, right_s = [], []
            n = len(pts_xy)
            for k in range(n):
                if k == 0:
                    dx = pts_xy[1][0] - pts_xy[0][0]
                    dy = pts_xy[1][1] - pts_xy[0][1]
                elif k == n - 1:
                    dx = pts_xy[k][0] - pts_xy[k - 1][0]
                    dy = pts_xy[k][1] - pts_xy[k - 1][1]
                else:
                    dx = pts_xy[k + 1][0] - pts_xy[k - 1][0]
                    dy = pts_xy[k + 1][1] - pts_xy[k - 1][1]
                L = math.hypot(dx, dy) or 1.0
                nx, ny = -dy / L * half_w, dx / L * half_w
                left_s.append((pts_xy[k][0] + nx, pts_xy[k][1] + ny))
                right_s.append((pts_xy[k][0] - nx, pts_xy[k][1] - ny))
            return left_s + list(reversed(right_s))

        # Left arrow (points DOWN)
        l_top_y = s * 0.25 if is_start else s * 0.27
        l_base_y = -s * 0.17 if is_start else -s * 0.165
        l_pts = [(-_x_at_y(l_top_y + (l_base_y - l_top_y) * (k / 16.0)),
                  l_top_y + (l_base_y - l_top_y) * (k / 16.0)) for k in range(17)]
        _add_poly(_ribbon_poly(l_pts, ht))
        lx_tip = -_x_at_y(l_base_y)
        _add_poly([(lx_tip, l_base_y - hl), (lx_tip - hw, l_base_y + s * 0.01), (lx_tip + hw, l_base_y + s * 0.01)])

        # Right arrow (points UP)
        r_bot_y = -s * 0.27 if is_start else -s * 0.25
        r_base_y = s * 0.165 if is_start else s * 0.17
        r_pts = [(_x_at_y(r_bot_y + (r_base_y - r_bot_y) * (k / 16.0)),
                  r_bot_y + (r_base_y - r_bot_y) * (k / 16.0)) for k in range(17)]
        _add_poly(_ribbon_poly(r_pts, ht))
        rx_tip = _x_at_y(r_base_y)
        _add_poly([(rx_tip, r_base_y + hl), (rx_tip - hw, r_base_y - s * 0.01), (rx_tip + hw, r_base_y - s * 0.01)])
        return True

    if sym in ("keep_right", "keep_left"):
        # Official MUTCD R4-7 / R4-8: rounded-nose median island + smooth S-curved pass-around arrow
        sgn = 1.0 if sym == "keep_right" else -1.0
        y_top = h_uor * 0.37
        y_nc = h_uor * 0.16
        mx = -sgn * w_uor * 0.14
        rw = w_uor * 0.075
        # Top median flange
        _add_poly(_dgn_rect_pts(mx, y_top - h_uor * 0.021, w_uor * 0.26, h_uor * 0.042))
        # Vertical median pier with smooth semicircular bottom nose
        pier_pts = [(mx + rw, y_top), (mx - rw, y_top), (mx - rw, y_nc)]
        for k in range(1, 13):
            ang = math.pi + math.pi * (k / 12.0)  # 180 deg -> 360 deg (bottom semicircle)
            pier_pts.append((mx + rw * math.cos(ang), y_nc + rw * math.sin(ang)))
        pier_pts.append((mx + rw, y_nc))
        _add_poly(pier_pts)
        # Smooth S-curved pass-around arrow sweeping around the median nose
        x0 = -sgn * w_uor * 0.01
        x1 = sgn * w_uor * 0.21
        y0 = h_uor * 0.025
        y1 = h_uor * 0.24
        shaft_pts = []
        for k in range(0, 17):
            t = k / 16.0
            px = x0 + (x1 - x0) * 0.5 * (1.0 - math.cos(math.pi * t))
            py = y0 + (y1 - y0) * t
            shaft_pts.append((px, py))
        shaft_pts.append((x1, h_uor * 0.27))
        _add_path(shaft_pts, w_uor * 0.095)
        # Bold MUTCD upward arrowhead
        _add_poly([
            (x1, h_uor * 0.385),
            (x1 - w_uor * 0.12, h_uor * 0.235),
            (x1 - w_uor * 0.047, h_uor * 0.258),
            (x1 + w_uor * 0.047, h_uor * 0.258),
            (x1 + w_uor * 0.12, h_uor * 0.235),
        ])
        return True

    # --- Advance Traffic Control ---
    if sym == "signal":
        bw, bh = s * 0.26, s * 0.56
        _add_poly(_dgn_rect_pts(0.0, 0.0, bw, bh), fill_c=col_black)
        r = bw * 0.27
        for idx, col in enumerate([col_red, col_yellow, col_green]):
            _add_poly(_dgn_circle_pts(0.0, bh * 0.30 - idx * bh * 0.30, r, 16), fill_c=col)
        return True

    if sym == "stop_ahead":
        oct_pts = [(x, y - s * 0.10) for x, y in _shape_vertices_local("octagon", s * 0.38, s * 0.38, 1.0)]
        _add_poly(oct_pts, fill_c=col_red, stroke_c=col_white, weight=1)
        _add_poly(_dgn_arrow_pts(0.0, s * 0.22, s * 0.30, s * 0.28, "arrow_up"))
        return True

    if sym == "yield_ahead":
        tri_pts = [(x, y - s * 0.10) for x, y in _shape_vertices_local("yield", s * 0.38, s * 0.36, 1.0)]
        _add_poly(tri_pts, fill_c=col_red)
        inner_tri = [(x, y - s * 0.10) for x, y in _shape_vertices_local("yield", s * 0.24, s * 0.22, 1.0)]
        _add_poly(inner_tri, fill_c=col_white)
        _add_poly(_dgn_arrow_pts(0.0, s * 0.22, s * 0.30, s * 0.28, "arrow_up"))
        return True

    # --- Prohibitions & Regulatory Symbols ---
    if sym == "do_not_enter":
        # Official MUTCD R5-1: 35" dia red circle on 36"x36" white plate + white bar
        r = min(w_uor, h_uor) * 0.465
        _add_poly(_dgn_circle_pts(0.0, 0.0, r, 36), fill_c=col_red)
        _add_poly(_dgn_rect_pts(0.0, 0.0, r * 1.52, r * 0.31), fill_c=col_white)
        return True

    if sym in ("no_left", "no_right", "no_u", "no_u_left", "no_parking", "no_parking_top", "no_trucks", "no_bike", "no_ped"):
        if sym == "no_parking_top":
            cy_p = h_uor * 0.17
            r_out = min(w_uor, h_uor) * 0.34
            r_in = r_out * 0.78
            t_p = _create_text_child("P", 0.0, cy_p, origin, angle_rad, r_out * 1.05, fg_col, dgn_model)
            if t_p is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, t_p)
            _add_ring(0.0, cy_p, r_out, r_in, col=col_red, segs=24)
            d = r_out * 0.68
            _add_bar(-d, cy_p + d, d, cy_p - d, r_out - r_in, col=col_red)
            return True
        if sym in ("no_right", "no_left"):
            flip = -1.0 if sym == "no_left" else 1.0
            t = s * 0.075
            r_arc = s * 0.075
            cx_a = flip * (-s * 0.07 + r_arc)
            cy_a = s * 0.06 - r_arc
            pts_turn = [(flip * (-s * 0.07), -s * 0.21)]
            for k in range(7):
                ang = math.pi - (k / 6.0) * (math.pi * 0.5)
                pts_turn.append((cx_a + flip * r_arc * math.cos(ang), cy_a + r_arc * math.sin(ang)))
            pts_turn.append((flip * s * 0.11, s * 0.06))
            _add_path(pts_turn, t)
            _add_poly([(flip * s * 0.24, s * 0.06), (flip * s * 0.08, s * 0.16), (flip * s * 0.08, -s * 0.04)])
        elif sym == "no_u":
            t = s * 0.075
            r_u = s * 0.105
            cy_u = s * 0.055
            pts_u = [(r_u, -s * 0.20)]
            for k in range(13):
                ang = (k / 12.0) * math.pi
                pts_u.append((r_u * math.cos(ang), cy_u + r_u * math.sin(ang)))
            pts_u.append((-r_u, -s * 0.09))
            _add_path(pts_u, t)
            _add_poly([(-r_u, -s * 0.22), (-r_u - s * 0.095, -s * 0.07), (-r_u + s * 0.095, -s * 0.07)])
        elif sym == "no_u_left":
            # MUTCD R3-18: combined U-turn arch + left-turn horizontal branch
            t = s * 0.068
            r_u = s * 0.095
            cx_u = s * 0.045
            cy_u = s * 0.055
            pts_u = [(cx_u + r_u, -s * 0.20)]
            for k in range(13):
                ang = (k / 12.0) * math.pi
                pts_u.append((cx_u + r_u * math.cos(ang), cy_u + r_u * math.sin(ang)))
            pts_u.append((cx_u - r_u, -s * 0.09))
            _add_path(pts_u, t)
            _add_poly([(cx_u - r_u, -s * 0.21), (cx_u - r_u - s * 0.08, -s * 0.075), (cx_u - r_u + s * 0.08, -s * 0.075)])
            _add_bar(cx_u - r_u + t * 0.2, cy_u + s * 0.01, -s * 0.17, cy_u + s * 0.01, t)
            _add_poly([(-s * 0.27, cy_u + s * 0.01), (-s * 0.145, cy_u + s * 0.09), (-s * 0.145, cy_u - s * 0.07)])
        elif sym == "no_trucks":
            _add_truck(0.0, 0.0, s * 0.48, s * 0.34, col=fg_col)
        elif sym == "no_bike":
            _add_bike(0.0, 0.0, s * 0.48, s * 0.34, col=fg_col)
        elif sym == "no_ped":
            sc_p = s * 0.68
            for is_hole, poly_pts in _FHWA_PERSON_SILHOUETTES["ped"]:
                col_p = bg_col if is_hole else fg_col
                _add_poly([(x * sc_p, y * sc_p) for x, y in poly_pts], fill_c=col_p, stroke_c=col_p, weight=0)
        r_out = s * 0.38
        r_in = r_out * 0.78
        _add_ring(0.0, 0.0, r_out, r_in, col=col_red, segs=24)
        d = r_out * 0.68
        _add_bar(-d, d, d, -d, r_out - r_in, col=col_red)
        return True

    if sym == "rr":
        d = s * 0.30
        _add_bar(-d, -d, d, d, s * 0.09)
        _add_bar(-d, d, d, -d, s * 0.09)
        return True

    # --- MUTCD 11th Edition Special Symbols ---
    if sym == "bike_lane_control":
        _add_poly(_dgn_rect_pts(-w_uor * 0.21, 0.0, w_uor * 0.38, h_uor * 0.74), fill_c=col_black)
        _add_bike(-w_uor * 0.21, h_uor * 0.12, w_uor * 0.30, h_uor * 0.24, col=col_white)
        _add_poly(_dgn_arrow_pts(w_uor * 0.21, 0.0, w_uor * 0.32, h_uor * 0.58, "arrow_up"), fill_c=fg_col)
        return True

    if sym == "bike_passing":
        # Official MUTCD R4-19: rear-view car (left) + double-headed arrow (center) + bicycle (right)
        car_cx = -w_uor * 0.255
        cw = w_uor * 0.28
        ch = h_uor * 0.21
        car_bot = -h_uor * 0.325
        # Tires
        _add_poly(_dgn_rect_pts(car_cx - cw * 0.35, car_bot + ch * 0.12, cw * 0.18, ch * 0.24), fill_c=fg_col)
        _add_poly(_dgn_rect_pts(car_cx + cw * 0.35, car_bot + ch * 0.12, cw * 0.18, ch * 0.24), fill_c=fg_col)
        # Lower car body
        _add_poly(_dgn_rect_pts(car_cx, car_bot + ch * 0.37, cw, ch * 0.42), fill_c=fg_col)
        # Side mirrors
        _add_poly(_dgn_rect_pts(car_cx - cw * 0.515, car_bot + ch * 0.575, cw * 0.11, ch * 0.09), fill_c=fg_col)
        _add_poly(_dgn_rect_pts(car_cx + cw * 0.515, car_bot + ch * 0.575, cw * 0.11, ch * 0.09), fill_c=fg_col)
        # Upper cabin trapezoid
        _add_poly([
            (car_cx - cw * 0.42, car_bot + ch * 0.54),
            (car_cx + cw * 0.42, car_bot + ch * 0.54),
            (car_cx + cw * 0.30, car_bot + ch * 1.00),
            (car_cx - cw * 0.30, car_bot + ch * 1.00),
        ], fill_c=fg_col)
        # White rear windshield, taillights, and license plate cutouts
        _add_poly([
            (car_cx - cw * 0.33, car_bot + ch * 0.59),
            (car_cx + cw * 0.33, car_bot + ch * 0.59),
            (car_cx + cw * 0.23, car_bot + ch * 0.91),
            (car_cx - cw * 0.23, car_bot + ch * 0.91),
        ], fill_c=col_white)
        _add_poly(_dgn_rect_pts(car_cx - cw * 0.33, car_bot + ch * 0.385, cw * 0.18, ch * 0.11), fill_c=col_white)
        _add_poly(_dgn_rect_pts(car_cx + cw * 0.33, car_bot + ch * 0.385, cw * 0.18, ch * 0.11), fill_c=col_white)
        _add_poly(_dgn_rect_pts(car_cx, car_bot + ch * 0.36, cw * 0.20, ch * 0.10), fill_c=col_white)

        # Double-headed horizontal clearance arrow in center
        mid_y = car_bot + ch * 0.46
        ax_l = -w_uor * 0.085
        ax_r = w_uor * 0.085
        ah_w = w_uor * 0.055
        ah_h = s * 0.055
        _add_bar(ax_l + ah_w * 0.75, mid_y, ax_r - ah_w * 0.75, mid_y, s * 0.032, col=fg_col)
        _add_poly([(ax_l, mid_y), (ax_l + ah_w, mid_y + ah_h), (ax_l + ah_w, mid_y - ah_h)], fill_c=fg_col)
        _add_poly([(ax_r, mid_y), (ax_r - ah_w, mid_y + ah_h), (ax_r - ah_w, mid_y - ah_h)], fill_c=fg_col)

        # Bicycle on right
        _add_bike(w_uor * 0.255, car_bot + ch * 0.48, w_uor * 0.26, h_uor * 0.20, col=fg_col)
        return True

    if sym in ("ped_push_walk", "ped_push_cross"):
        # Official MUTCD R10-3b/c/d/e & R10-4b pedestrian push-button symbols:
        # Walking person (+ upraised hand for R10-3b/c/d/e) in middle, right arrow at bottom
        def _add_walker_dgn(wcx, wcy, wh):
            hr = wh * 0.115
            t = wh * 0.095
            _add_poly(_dgn_circle_pts(wcx + wh * 0.02, wcy + wh * 0.36, hr, 12), fill_c=fg_col)
            _add_bar(wcx, wcy + wh * 0.22, wcx - wh * 0.03, wcy - wh * 0.06, t * 1.15, col=fg_col)
            _add_bar(wcx - wh * 0.01, wcy + wh * 0.14, wcx + wh * 0.16, wcy + wh * 0.02, t * 0.85, col=fg_col)
            _add_bar(wcx - wh * 0.01, wcy + wh * 0.14, wcx - wh * 0.17, wcy + wh * 0.01, t * 0.85, col=fg_col)
            _add_bar(wcx - wh * 0.03, wcy - wh * 0.06, wcx + wh * 0.15, wcy - wh * 0.42, t * 0.95, col=fg_col)
            _add_bar(wcx - wh * 0.03, wcy - wh * 0.06, wcx - wh * 0.17, wcy - wh * 0.42, t * 0.95, col=fg_col)

        def _add_hand_dgn(hcx, hcy, hh):
            # Palm
            _add_poly(_dgn_rect_pts(hcx, hcy - hh * 0.18, hh * 0.44, hh * 0.42), fill_c=fg_col)
            # 4 upright fingers + thumb
            fw_h = hh * 0.085
            for fx, fh_f in [(-0.17, 0.34), (-0.06, 0.40), (0.05, 0.39), (0.16, 0.31)]:
                _add_poly(_dgn_rect_pts(hcx + hh * fx, hcy + hh * (fh_f * 0.5 - 0.02), fw_h, hh * (fh_f + 0.04)), fill_c=fg_col)
            _add_poly(_dgn_rect_pts(hcx - hh * 0.27, hcy - hh * 0.12, hh * 0.14, hh * 0.22), fill_c=fg_col)

        sym_y = -h_uor * 0.08
        if sym == "ped_push_walk":
            _add_walker_dgn(0.0, sym_y, h_uor * 0.26)
        else:
            _add_walker_dgn(-w_uor * 0.19, sym_y, h_uor * 0.22)
            _add_hand_dgn(w_uor * 0.19, sym_y, h_uor * 0.21)

        # Bottom horizontal right-pointing arrow
        ay = -h_uor * 0.33
        ax_l, ax_r = -w_uor * 0.25, w_uor * 0.25
        ah_w, ah_h = w_uor * 0.15, h_uor * 0.06
        _add_bar(ax_l, ay, ax_r - ah_w * 0.75, ay, h_uor * 0.032, col=fg_col)
        _add_poly([(ax_r, ay), (ax_r - ah_w, ay + ah_h), (ax_r - ah_w, ay - ah_h)], fill_c=fg_col)
        return True

    if sym == "ev_charging":
        cy_ev = -h_uor * 0.22 if len(sign.legend or "") > 4 else -h_uor * 0.08
        bh = s * 0.32
        _add_poly([
            (bh * 0.08, cy_ev + bh * 0.55),
            (-bh * 0.32, cy_ev - bh * 0.05),
            (-bh * 0.02, cy_ev - bh * 0.05),
            (-bh * 0.14, cy_ev - bh * 0.55),
            (bh * 0.32, cy_ev + bh * 0.08),
            (bh * 0.02, cy_ev + bh * 0.08),
        ], fill_c=fg_col)
        return True

    if sym == "no_phone":
        cy_p = -h_uor * 0.22
        r = s * 0.20
        _add_poly(_dgn_rect_pts(0.0, cy_p, r * 0.72, r * 1.18), fill_c=fg_col)
        _add_poly(_dgn_rect_pts(0.0, cy_p + r * 0.05, r * 0.46, r * 0.70), fill_c=col_white)
        _add_ring(0.0, cy_p, r, r * 0.78, col=col_red, segs=20)
        d = r * 0.68
        _add_bar(-d, cy_p + d, d, cy_p - d, r * 0.22, col=col_red)
        return True

    if sym == "speed_feedback":
        cy_led = -h_uor * 0.19
        _add_poly(_dgn_rect_pts(0.0, cy_led, w_uor * 0.68, h_uor * 0.34), fill_c=col_black)
        t_led = _create_text_child("35", 0.0, cy_led, origin, angle_rad, h_uor * 0.20, col_amber, dgn_model)
        if t_led is not None:
            NormalCellHeaderHandler.AddChildElement(cell_eeh, t_led)
        return True

    if sym == "bike":
        if has_legend:
            if sign.shape == "diamond":
                _add_bike(0.0, -h_uor * 0.17, w_uor * 0.28, h_uor * 0.16, col=fg_col)
            else:
                _add_bike(0.0, -h_uor * 0.22, s * 0.44, h_uor * 0.24, col=fg_col)
        else:
            _add_bike(0.0, 0.0, s * 0.54, s * 0.36, col=fg_col)
        return True

    if sym == "truck":
        if sign.code == "W7-1":
            # Official MUTCD W7-1 Hill: steep wedge + tilted truck with cab, windshield & wheels on slope
            _add_poly([(-s * 0.27, -s * 0.17), (s * 0.27, -s * 0.17), (-s * 0.27, s * 0.025)], fill_c=fg_col)
            ang = math.atan2(-0.195, 0.54)
            ca, sa = math.cos(ang), math.sin(ang)
            def _rot_pts(pts, ox=0.0, oy=-0.0725 * s):
                return [(ox + x * ca - y * sa, oy + x * sa + y * ca) for x, y in pts]
            _add_poly(_rot_pts(_dgn_rect_pts(-s * 0.075, s * 0.12, s * 0.22, s * 0.125)), fill_c=fg_col)
            _add_poly(_rot_pts(_dgn_rect_pts(s * 0.01, s * 0.048, s * 0.30, s * 0.024)), fill_c=fg_col)
            _add_poly(_rot_pts([
                (s * 0.052, s * 0.048), (s * 0.165, s * 0.048), (s * 0.165, s * 0.105),
                (s * 0.125, s * 0.155), (s * 0.052, s * 0.155),
            ]), fill_c=fg_col)
            _add_poly(_rot_pts([
                (s * 0.075, s * 0.105), (s * 0.145, s * 0.105),
                (s * 0.120, s * 0.142), (s * 0.075, s * 0.142),
            ]), fill_c=bg_col, stroke_c=bg_col, weight=0)
            _add_poly(_rot_pts(_dgn_circle_pts(-s * 0.125, s * 0.032, s * 0.031, 14)), fill_c=fg_col)
            _add_poly(_rot_pts(_dgn_circle_pts(s * 0.115, s * 0.032, s * 0.031, 14)), fill_c=fg_col)
            return True
        if has_legend:
            if sign.shape == "diamond":
                _add_truck(0.0, -h_uor * 0.17, w_uor * 0.30, h_uor * 0.16, col=fg_col)
            else:
                _add_truck(0.0, -h_uor * 0.20, s * 0.46, h_uor * 0.24, col=fg_col)
        else:
            _add_truck(0.0, 0.0, s * 0.56, s * 0.34, col=fg_col)
        return True

    if sym == "interstate":
        # Official MUTCD M1-1 red top crown clipped cleanly inside the inner shield contour
        hw_in = (w_uor * 0.5) * 0.92
        hh_in = (h_uor * 0.5) * 0.92
        crown_pts, div_y, div_x = _interstate_crown_local(hw_in, hh_in)
        _add_poly(crown_pts, fill_c=col_red, stroke_c=col_red, weight=0)
        # White horizontal divider bar between red crown and blue body
        _add_bar(-div_x, div_y, div_x, div_y, max(h_uor * 0.022, 1.0), col=col_white)
        # Re-stroke inner white border on top so it cleanly frames both red crown and blue body
        inner_pts = _shape_vertices_local("shield", w_uor, h_uor, 0.92)
        _add_poly(inner_pts, fill_c=None, stroke_c=col_white, weight=2)
        return True

    if sym in _FHWA_PERSON_SILHOUETTES:
        sc = s * (0.86 if sign.shape == "pentagon" else 0.94)
        yo = -h_uor * (0.03 if sign.shape == "pentagon" else 0.0)
        for is_hole, poly_pts in _FHWA_PERSON_SILHOUETTES[sym]:
            col = bg_col if is_hole else fg_col
            _add_poly([(x * sc, yo + y * sc) for x, y in poly_pts], fill_c=col, stroke_c=col, weight=0)
        return True

    if sym == "deer":
        yo = -h_uor * 0.16 if has_legend else 0.0
        sc = s * (0.65 if has_legend else 1.00)
        _add_poly([(x * sc, yo + y * sc) for x, y in _DEER_SILHOUETTE_PTS], fill_c=fg_col)
        return True

    if sym == "low_clearance":
        _add_poly(_dgn_arrow_pts(0.0, s * 0.26, s * 0.24, s * 0.20, "arrow_down"))
        _add_poly(_dgn_arrow_pts(0.0, -s * 0.26, s * 0.24, s * 0.20, "arrow_up"))
        return True

    if sym in ("hm_green", "hm_no", "truck_green"):
        ring_c = col_red if sym == "hm_no" else _get_dgn_color(COL_GREEN, dgn_file)
        _add_ring(0.0, 0.0, s * 0.40, s * 0.315, col=ring_c, segs=28)
        if sym == "truck_green":
            _add_truck(0.0, 0.0, s * 0.44, s * 0.26, col=fg_col)
        if sym == "hm_no":
            d = s * 0.255
            _add_bar(-d, d, d, -d, s * 0.082, col=col_red)
        return True

    if sym == "airplane":
        _add_poly([
            (0.0, s * 0.36), (s * 0.06, s * 0.24), (s * 0.06, s * 0.08),
            (s * 0.36, -s * 0.06), (s * 0.36, -s * 0.14), (s * 0.06, -s * 0.06),
            (s * 0.05, -s * 0.24), (s * 0.16, -s * 0.32), (s * 0.16, -s * 0.36),
            (0.0, -s * 0.32), (-s * 0.16, -s * 0.36), (-s * 0.16, -s * 0.32),
            (-s * 0.05, -s * 0.24), (-s * 0.06, -s * 0.06), (-s * 0.36, -s * 0.14),
            (-s * 0.36, -s * 0.06), (-s * 0.06, s * 0.08), (-s * 0.06, s * 0.24),
        ], fill_c=fg_col)
        return True

    if sym == "tent":
        _add_poly([(0.0, s * 0.30), (s * 0.36, -s * 0.28), (-s * 0.36, -s * 0.28)], fill_c=fg_col)
        _add_poly([(0.0, -s * 0.02), (s * 0.12, -s * 0.28), (-s * 0.12, -s * 0.28)], fill_c=bg_col)
        return True

    if sym == "first_aid":
        _add_poly(_dgn_rect_pts(0.0, 0.0, s * 0.20, s * 0.64), fill_c=fg_col)
        _add_poly(_dgn_rect_pts(0.0, 0.0, s * 0.64, s * 0.20), fill_c=fg_col)
        return True

    if sym == "picnic":
        t = s * 0.07
        _add_bar(-s * 0.28, s * 0.12, s * 0.28, s * 0.12, t)
        _add_bar(-s * 0.34, -s * 0.06, s * 0.34, -s * 0.06, t)
        _add_bar(-s * 0.16, s * 0.12, -s * 0.28, -s * 0.26, t)
        _add_bar(s * 0.16, s * 0.12, s * 0.28, -s * 0.26, t)
        return True

    if sym == "restroom":
        _add_poly(_dgn_rect_pts(0.0, 0.0, s * 0.05, s * 0.60), fill_c=fg_col)
        for ox, is_w in ((-s * 0.20, False), (s * 0.20, True)):
            _add_poly(_dgn_circle_pts(ox, s * 0.22, s * 0.065, 12), fill_c=fg_col)
            if is_w:
                _add_poly([(ox, s * 0.12), (ox + s * 0.12, -s * 0.14), (ox - s * 0.12, -s * 0.14)], fill_c=fg_col)
            else:
                _add_poly(_dgn_rect_pts(ox, 0.0, s * 0.14, s * 0.24), fill_c=fg_col)
            _add_poly(_dgn_rect_pts(ox - s * 0.04, -s * 0.22, s * 0.045, s * 0.18), fill_c=fg_col)
            _add_poly(_dgn_rect_pts(ox + s * 0.04, -s * 0.22, s * 0.045, s * 0.18), fill_c=fg_col)
        return True

    if sym == "wheelchair":
        # Official MUTCD International Symbol of Accessibility (ISA):
        # Solid head, torso + forward arm, seat + angled lower leg + foot, open C-arc wheel
        has_leg = bool((sign.legend or "").strip())
        cy_w = -h_uor * 0.19 if has_leg else 0.0
        sw = s * 0.62 if has_leg else s
        w_col = fg_col
        if has_leg:
            col_blue = _get_dgn_color(COL_BLUE, dgn_file)
            _add_poly(_dgn_rect_pts(0.0, cy_w, sw * 0.92, sw * 0.92), fill_c=col_blue)
            w_col = col_white
        # Open C-arc wheel ribbon (122 deg CCW to 338 deg)
        wcx, wcy = -sw * 0.065, cy_w - sw * 0.140
        r_out, r_in = sw * 0.215, sw * 0.155
        n_arc = 22
        arc_pts = []
        for i in range(n_arc + 1):
            a = math.radians(122.0 + 216.0 * i / n_arc)
            arc_pts.append((wcx + r_out * math.cos(a), wcy + r_out * math.sin(a)))
        for i in range(n_arc, -1, -1):
            a = math.radians(122.0 + 216.0 * i / n_arc)
            arc_pts.append((wcx + r_in * math.cos(a), wcy + r_in * math.sin(a)))
        _add_poly(arc_pts, fill_c=w_col)
        # Solid head
        _add_poly(_dgn_circle_pts(-sw * 0.075, cy_w + sw * 0.295, sw * 0.072, 16), fill_c=w_col)
        # Torso, forward arm, seat, lower leg, foot + rounded joint caps
        t = sw * 0.068
        _add_bar(-sw * 0.075, cy_w + sw * 0.195, -sw * 0.075, cy_w - sw * 0.055, t, col=w_col)
        _add_bar(-sw * 0.075, cy_w + sw * 0.075, sw * 0.115, cy_w + sw * 0.075, sw * 0.058, col=w_col)
        _add_bar(-sw * 0.075, cy_w - sw * 0.055, sw * 0.165, cy_w - sw * 0.055, t, col=w_col)
        _add_bar(sw * 0.165, cy_w - sw * 0.055, sw * 0.250, cy_w - sw * 0.295, t, col=w_col)
        _add_bar(sw * 0.250, cy_w - sw * 0.295, sw * 0.315, cy_w - sw * 0.270, sw * 0.060, col=w_col)
        for jx, jy, jr in [
            (-sw * 0.075, cy_w + sw * 0.195, t * 0.5),
            (-sw * 0.075, cy_w - sw * 0.055, t * 0.5),
            (sw * 0.115, cy_w + sw * 0.075, sw * 0.029),
            (sw * 0.165, cy_w - sw * 0.055, t * 0.5),
            (sw * 0.250, cy_w - sw * 0.295, t * 0.48),
            (sw * 0.315, cy_w - sw * 0.270, sw * 0.030),
        ]:
            _add_poly(_dgn_circle_pts(jx, jy, jr, 10), fill_c=w_col)
        return True

    if sym == "anchor":
        t = s * 0.065
        _add_ring(0.0, s * 0.26, s * 0.08, s * 0.04, col=fg_col, segs=14)
        _add_bar(0.0, s * 0.20, 0.0, -s * 0.28, t)
        _add_bar(-s * 0.18, s * 0.08, s * 0.18, s * 0.08, t)
        arc = [(s * 0.26 * math.cos(math.radians(a)), -s * 0.08 + s * 0.20 * math.sin(math.radians(a))) for a in range(200, 345, 20)]
        _add_path(arc, t)
        return True

    if sym == "fish":
        _add_poly(_dgn_circle_pts(-s * 0.05, 0.0, s * 0.22, 18), fill_c=fg_col)
        _add_poly([(s * 0.14, 0.0), (s * 0.34, s * 0.16), (s * 0.34, -s * 0.16)], fill_c=fg_col)
        return True

    if sym in ("om_dots_yellow", "om_dots_red", "om_dots_v"):
        dot_c = col_yellow if sym != "om_dots_red" else col_red
        if sym == "om_dots_v":
            r = min(w_uor, h_uor) * 0.22
            for oy in (-h_uor * 0.28, 0.0, h_uor * 0.28):
                _add_poly(_dgn_circle_pts(0.0, oy, r, 14), fill_c=dot_c, stroke_c=col_black)
        else:
            r = s * 0.075
            step = s * 0.18
            for dx in (-step, 0.0, step):
                for dy in (-step, 0.0, step):
                    if abs(dx) + abs(dy) <= step * 1.5:
                        _add_poly(_dgn_circle_pts(dx, dy, r, 14), fill_c=dot_c, stroke_c=col_black)
        return True

    if sym == "pm_yield":
        for ox in (-w_uor * 0.28, 0.0, w_uor * 0.28):
            _add_poly([
                (ox - w_uor * 0.10, h_uor * 0.26),
                (ox + w_uor * 0.10, h_uor * 0.26),
                (ox, -h_uor * 0.28),
            ], fill_c=fg_col)
        return True

    if sym == "pm_hump":
        t = s * 0.08
        for oy in (-h_uor * 0.16, h_uor * 0.16):
            _add_path([(-w_uor * 0.28, oy - h_uor * 0.14), (0.0, oy + h_uor * 0.14), (w_uor * 0.28, oy - h_uor * 0.14)], t)
        return True

    return False


TED_LEVEL_PROPOSED = "TRAF_GN_DES_SI"
TED_LEVEL_EXISTING = "TRAF_EX_DES_SI"


def resolve_or_create_ted_level(level_token: str, dgn_file=None):
    """
    Find an existing DGN level whose name contains `level_token` (case-insensitive,
    preferring exact match), or create it in the active DGN FileLevelCache.
    Returns (level_id, resolved_level_name) or (None, level_token) if unavailable.
    """
    if not HAS_MICROSTATION or not level_token:
        return None, level_token or ""
    try:
        dfile = dgn_file or ISessionMgr.GetActiveDgnFile()
        if dfile is None:
            return None, level_token
        lc = dfile.GetLevelCache()
        token_u = level_token.upper()
        partial_match = None
        for lvl in lc:
            name = str(lvl.GetName() or "")
            name_u = name.upper()
            if name_u == token_u:
                return lvl.GetLevelId(), name
            if partial_match is None and token_u in name_u:
                partial_match = (lvl.GetLevelId(), name)
        if partial_match is not None:
            return partial_match
        new_lvl = lc.CreateLevel(level_token, LEVEL_NULL_CODE, LEVEL_NULL_ID)
        if new_lvl is not None and new_lvl.IsValid():
            lc.Write()
            return new_lvl.GetLevelId(), str(new_lvl.GetName() or level_token)
    except Exception as ex:
        print(f"[SignLibrary] TED level resolve warning ({level_token}): {ex}")
    return None, level_token


def assign_selected_to_ted_level(level_token: str):
    """
    Move all currently selected elements in MicroStation to the TED signing level
    matching `level_token` (creating it if needed) and set it as the active level.
    Returns (updated_count, resolved_level_name).
    """
    if not HAS_MICROSTATION:
        return 0, level_token
    lvl_id, lvl_name = resolve_or_create_ted_level(level_token)
    if lvl_id is None:
        return 0, lvl_name
    try:
        PyCadInputQueue.SendKeyin(f'LV="{lvl_name}"')
    except Exception:
        pass
    updated = 0
    try:
        ssm = SelectionSetManager.GetManager()
        n_sel = int(ssm.NumSelected())
        if n_sel > 0:
            ps = ElementPropertiesSetter()
            ps.SetLevel(lvl_id)
            for i in range(n_sel):
                eh = ElementHandle()
                if ssm.GetElement(i, eh) == BentleyStatus.eSUCCESS and eh.IsValid():
                    eeh = EditElementHandle(eh.GetElementRef(), eh.GetModelRef())
                    if eeh.IsValid():
                        if ps.Apply(eeh):
                            eeh.ReplaceInModel(eh.GetElementRef())
                            updated += 1
    except Exception as ex:
        print(f"[SignLibrary] Assign TED level error: {ex}")
    return updated, lvl_name


def build_sign_cell(
    sign: SignDefinition,
    origin,
    scale_factor: float = 1.0,
    rotation_deg: float = 0.0,
    custom_legend: str = "",
    unit_mode: str = "feet",
    dgn_model_ref=None,
    use_clearview: bool = False,
    level_token: str = "",
):
    """
    Construct a MicroStation Orphan Cell EditElementHandle representing the traffic sign
    with true MUTCD/VDOT colors, filled plate, inner border, vector symbol, and legend text.
    """
    if not HAS_MICROSTATION:
        return None

    model_ref = dgn_model_ref or ISessionMgr.GetActiveDgnModelRef()
    if model_ref is None:
        return None
    dgn_model = model_ref.GetDgnModel()
    dgn_file = ISessionMgr.GetActiveDgnFile()
    is3d = model_ref.Is3d()

    mi = dgn_model.GetModelInfo()
    uor_per_meter = float(mi.GetUorPerMeter())
    # Exact physical scale using model UORs per meter (1 inch = 0.0254 m)
    # Works accurately across US Survey Feet, International Feet, Meters, and Millimeters.
    uor_per_inch = 0.0254 * uor_per_meter
    if unit_mode == "meters":
        uor_per_inch = 0.0254 * uor_per_meter
    elif unit_mode == "inches":
        uor_per_inch = float(mi.GetUorPerStorage())

    w_uor = sign.width_in * uor_per_inch * max(0.05, scale_factor)
    h_uor = sign.height_in * uor_per_inch * max(0.05, scale_factor)
    angle_rad = math.radians(rotation_deg)

    bg_col = _get_dgn_color(sign.bg_color, dgn_file)
    fg_col = _get_dgn_color(sign.fg_color, dgn_file)
    border_col = _get_dgn_color(sign.border_color, dgn_file)

    safe_code = "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in sign.code)
    cell_name = f"SIGN_{safe_code}"

    cell_eeh = EditElementHandle()
    NormalCellHeaderHandler.CreateOrphanCellElement(cell_eeh, cell_name, is3d, dgn_model)

    # 1. Outer filled plate
    if sign.shape == "shield" and sign.symbol == "us_route":
        # Cutout U.S. Route shield: white outer margin + thick black inner border band + white field
        col_blk = _get_dgn_color(COL_BLACK, dgn_file)
        col_wht = _get_dgn_color(COL_WHITE, dgn_file)
        us_outer = _us_shield_vertices_local(w_uor * 0.5, h_uor * 0.5)
        us_blk = _us_shield_vertices_local(w_uor * 0.5 * 0.935, h_uor * 0.5 * 0.935)
        us_inner = _us_shield_vertices_local(w_uor * 0.5 * 0.855, h_uor * 0.5 * 0.855)
        for pts_layer, sc_col, fl_col, wt in (
            (us_outer, col_blk, col_wht, 1),
            (us_blk, col_blk, col_blk, 0),
            (us_inner, col_wht, col_wht, 0),
        ):
            sh_layer = _create_poly_shape(pts_layer, origin, angle_rad, is3d, dgn_model, sc_col, fl_col, weight=wt)
            if sh_layer is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, sh_layer)
    else:
        margin_in, border_in, radius_in = get_shs_outline_spec(sign)
        u_scale = uor_per_inch * max(0.05, scale_factor)
        margin_u = margin_in * u_scale
        border_u = border_in * u_scale
        radius_u = radius_in * u_scale

        if sign.shape in ("rect", "diamond", "octagon", "circle"):
            # Exact FHWA SHS outer plate + exact-width border band (margin_in + border_in + radius_in)
            outer_pts = _shape_vertices_local(sign.shape, w_uor, h_uor, inset_uor=0.0, corner_r_uor=radius_u)
            outer_shape = _create_poly_shape(outer_pts, origin, angle_rad, is3d, dgn_model, border_col, bg_col, weight=1)
            if outer_shape is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, outer_shape)

            brd_outer_pts = _shape_vertices_local(sign.shape, w_uor, h_uor, inset_uor=margin_u, corner_r_uor=radius_u)
            brd_outer_shape = _create_poly_shape(brd_outer_pts, origin, angle_rad, is3d, dgn_model, border_col, border_col, weight=0)
            if brd_outer_shape is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, brd_outer_shape)

            brd_inner_pts = _shape_vertices_local(sign.shape, w_uor, h_uor, inset_uor=margin_u + border_u, corner_r_uor=radius_u)
            brd_inner_shape = _create_poly_shape(brd_inner_pts, origin, angle_rad, is3d, dgn_model, bg_col, bg_col, weight=0)
            if brd_inner_shape is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, brd_inner_shape)
        elif sign.shape == "yield":
            # Exact FHWA regulatory.pdf Page 2 YIELD: outer white margin (B), thick red band (C),
            # inner white triangle centered on the equilateral triangle incenter (y ≈ +0.293*hh).
            hw_y = w_uor * 0.5
            hh_y = h_uor * 0.5
            cy_in = hh_y * 0.293
            base_tri = [(-hw_y, hh_y * 0.90), (hw_y, hh_y * 0.90), (0.0, -hh_y * 0.92)]
            def _inset_tri(k: float):
                return [(px * k, cy_in + (py - cy_in) * k) for (px, py) in base_tri]
            for pts_t, s_col, f_col, wt in (
                (base_tri, border_col, bg_col, 1),
                (_inset_tri(0.93), border_col, border_col, 0),
                (_inset_tri(0.56), bg_col, bg_col, 0),
            ):
                sh_t = _create_poly_shape(pts_t, origin, angle_rad, is3d, dgn_model, s_col, f_col, weight=wt)
                if sh_t is not None:
                    NormalCellHeaderHandler.AddChildElement(cell_eeh, sh_t)
        elif sign.shape == "marker_striped":
            # MUTCD 2C.70 Type 3 Object Markers (12x36): alternating 3" 45-deg black/yellow stripes
            # OM3-L: \ (downward to right), OM3-R: / (downward to left), OM3-C: ^ (chevron downward to both sides)
            hw_m = w_uor * 0.5
            hh_m = h_uor * 0.5
            col_blk_m = _get_dgn_color(COL_BLACK, dgn_file)
            plate_pts = [(-hw_m, -hh_m), (hw_m, -hh_m), (hw_m, hh_m), (-hw_m, hh_m)]
            plate_sh = _create_poly_shape(plate_pts, origin, angle_rad, is3d, dgn_model, col_blk_m, bg_col, weight=1)
            if plate_sh is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, plate_sh)

            def _clip_rect_pts(poly_pts, min_x, max_x, min_y, max_y):
                pts = list(poly_pts)
                for edge in range(4):
                    if len(pts) < 3:
                        return []
                    out = []
                    sx, sy = pts[-1]
                    for ex, ey in pts:
                        if edge == 0:
                            s_in, e_in = sx >= min_x, ex >= min_x
                        elif edge == 1:
                            s_in, e_in = sx <= max_x, ex <= max_x
                        elif edge == 2:
                            s_in, e_in = sy >= min_y, ey >= min_y
                        else:
                            s_in, e_in = sy <= max_y, ey <= max_y
                        if s_in != e_in:
                            if edge == 0:
                                t = (min_x - sx) / (ex - sx)
                                out.append((min_x, sy + t * (ey - sy)))
                            elif edge == 1:
                                t = (max_x - sx) / (ex - sx)
                                out.append((max_x, sy + t * (ey - sy)))
                            elif edge == 2:
                                t = (min_y - sy) / (ey - sy)
                                out.append((sx + t * (ex - sx), min_y))
                            else:
                                t = (max_y - sy) / (ey - sy)
                                out.append((sx + t * (ex - sx), max_y))
                        if e_in:
                            out.append((ex, ey))
                        sx, sy = ex, ey
                    pts = out
                return pts

            band_y = w_uor * 0.35355339
            period_y = 2.0 * band_y
            k_max = int((h_uor + w_uor) / period_y) + 2
            code_u = sign.code.upper()
            for k in range(-k_max, k_max + 1):
                y0 = k * period_y
                y1 = y0 + band_y
                if "OM3-C" in code_u:
                    halves = [
                        ([(-hw_m, y0 - hw_m), (0.0, y0), (0.0, y1), (-hw_m, y1 - hw_m)], -hw_m, 0.0),
                        ([(0.0, y0), (hw_m, y0 - hw_m), (hw_m, y1 - hw_m), (0.0, y1)], 0.0, hw_m),
                    ]
                elif "OM3-R" in code_u:
                    halves = [([(-hw_m, y0 - hw_m), (hw_m, y0 + hw_m), (hw_m, y1 + hw_m), (-hw_m, y1 - hw_m)], -hw_m, hw_m)]
                else:
                    halves = [([(-hw_m, y0 + hw_m), (hw_m, y0 - hw_m), (hw_m, y1 - hw_m), (-hw_m, y1 + hw_m)], -hw_m, hw_m)]
                for raw_p, rx0, rx1 in halves:
                    cp = _clip_rect_pts(raw_p, rx0, rx1, -hh_m, hh_m)
                    if len(cp) >= 3:
                        st_sh = _create_poly_shape(cp, origin, angle_rad, is3d, dgn_model, col_blk_m, col_blk_m, weight=0)
                        if st_sh is not None:
                            NormalCellHeaderHandler.AddChildElement(cell_eeh, st_sh)
            border_sh = _create_poly_shape(plate_pts, origin, angle_rad, is3d, dgn_model, col_blk_m, None, weight=2)
            if border_sh is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, border_sh)
        else:
            outer_pts = _shape_vertices_local(sign.shape, w_uor, h_uor, 1.0)
            outer_shape = _create_poly_shape(outer_pts, origin, angle_rad, is3d, dgn_model, border_col, bg_col, weight=2)
            if outer_shape is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, outer_shape)

            # 2. Inner MUTCD border outline
            inner_scale = 0.92 if sign.shape == "shield" else 0.90
            inner_pts = _shape_vertices_local(sign.shape, w_uor, h_uor, inner_scale)
            inner_shape = _create_poly_shape(inner_pts, origin, angle_rad, is3d, dgn_model, border_col, None, weight=2)
            if inner_shape is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, inner_shape)

    # 3. Vector MUTCD/VDOT symbol (if applicable)
    sym_drawn = (sign.shape == "marker_striped") or _add_dgn_symbol(
        cell_eeh, sign, origin, angle_rad, w_uor, h_uor, is3d, dgn_model, dgn_file, fg_col, bg_col
    )

    # 4. Legend text (MUTCD 11th Ed. FHWA Standard Alphabets + IA-5 Clearview rules)
    # Only fall back to sign.code when NO vector symbol was drawn!
    _, font_spec, use_mixed_case, _ = get_sign_font_spec(sign, use_clearview=use_clearview)
    raw_legend = (custom_legend or sign.legend or ("" if sym_drawn else sign.code)).strip()
    legend_text = format_sign_legend_case(raw_legend, use_mixed_case) if raw_legend else ""
    lines = [ln.strip() for ln in legend_text.split("\n") if ln.strip()]
    if lines:
        # When both a symbol and text appear on the same sign (e.g. M4-V3, W9-5, R4-7, R5-1, R3-8xa, R16-15),
        # fit the legend directly against the REAL outer shape polygon in its non-overlapping zone
        # so text can NEVER collide with the symbol or overflow diamond slopes.
        sym = (sign.symbol or "").strip()
        txt_col = _get_dgn_color(COL_BLACK, dgn_file) if sym in ("one_way_left", "one_way_right") else fg_col
        line_heights = []

        if sign.shape == "crossbuck":
            # Official MUTCD R15-1 Crossbuck: "RAIL" / "ROAD" on \ blade (-45°), "CROSSING" on / blade (+45°)
            s_min = min(w_uor, h_uor)
            cb_h = s_min * 0.11
            off = s_min * 0.21
            cb_items = [
                ("RAIL", -off, off, -math.pi / 4.0),
                ("ROAD", off, -off, -math.pi / 4.0),
                ("CROSSING", 0.0, 0.0, math.pi / 4.0),
            ]
            for word, lx, ly, erot in cb_items:
                t_eeh = _create_text_child(
                    word, lx, ly, origin, angle_rad, cb_h, txt_col, dgn_model,
                    font_spec=font_spec, extra_rot_rad=erot,
                )
                if t_eeh is not None:
                    NormalCellHeaderHandler.AddChildElement(cell_eeh, t_eeh)
            lines = []
            positions = []
        elif sym_drawn and sym == "interstate":
            # Official MUTCD M1-1: white "INTERSTATE" in red crown + centered route numeral in blue field
            txt_col = _get_dgn_color(COL_WHITE, dgn_file)
            hdr_spec = FHWA_SERIES_SPECS.get("Series C", font_spec)
            hdr_eeh = _create_text_child(
                "INTERSTATE", 0.0, h_uor * 0.315, origin, angle_rad, min(w_uor, h_uor) * 0.088,
                txt_col, dgn_model, font_spec=hdr_spec,
            )
            if hdr_eeh is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, hdr_eeh)
            num_txt = lines[-1]
            lines = [num_txt]
            text_h = min(w_uor, h_uor) * (0.29 if len(num_txt) >= 3 else 0.35)
            positions = [(0.0, -h_uor * 0.11)]
        elif sym == "us_route":
            # Cutout U.S. Route shield: bold black "US" at top + bold black route numeral centered in lower belly
            txt_col = _get_dgn_color(COL_BLACK, dgn_file)
            us_hdr_spec = FHWA_SERIES_SPECS.get("Series D", font_spec)
            us_hdr_eeh = _create_text_child(
                "US", 0.0, h_uor * 0.25, origin, angle_rad, min(w_uor, h_uor) * 0.16,
                txt_col, dgn_model, font_spec=us_hdr_spec,
            )
            if us_hdr_eeh is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, us_hdr_eeh)
            num_txt = lines[-1]
            lines = [num_txt]
            text_h = min(w_uor, h_uor) * (0.31 if len(num_txt) >= 3 else 0.37)
            positions = [(0.0, -h_uor * 0.11)]
        elif sym_drawn and sym == "do_not_enter":
            # White "DO NOT" above the white bar, "ENTER" below the white bar inside the red circle
            s_min = min(w_uor, h_uor)
            txt_col = _get_dgn_color(COL_WHITE, dgn_file)
            shs_dne = get_regulatory_text_spec(sign, len(lines))
            if shs_dne is not None:
                dne_heights, dne_ser = shs_dne
                font_spec = FHWA_SERIES_SPECS.get(dne_ser, font_spec)
                text_h = min(dne_heights[0] * uor_per_inch * max(0.05, scale_factor), s_min * 0.118)
            else:
                text_h = s_min * 0.115
            positions = [(0.0, s_min * 0.205), (0.0, -s_min * 0.205)][:len(lines)]
            line_heights = [text_h] * len(lines)
        elif sym_drawn and sym == "rr":
            # Official MUTCD W10-1: "R" cleanly in left and right quadrants of the X
            s_min = min(w_uor, h_uor)
            text_h = s_min * 0.22
            lines = ["R", "R"]
            positions = [(-s_min * 0.26, 0.0), (s_min * 0.26, 0.0)]
            line_heights = [text_h] * len(lines)
        elif sym_drawn and sym == "bike_lane_control":
            # White "BIKE / LANE" inside lower half of the left black box
            txt_col = _get_dgn_color(COL_WHITE, dgn_file)
            text_h = min(w_uor, h_uor) * 0.105
            bx = -w_uor * 0.21
            if len(lines) >= 2:
                positions = [(bx, -h_uor * 0.10), (bx, -h_uor * 0.24)][:len(lines)]
            else:
                positions = [(bx, -h_uor * 0.17)]
            line_heights = [text_h] * len(lines)
        elif sym_drawn and sym in ("one_way_left", "one_way_right"):
            # Black "ONE WAY" centered cleanly inside the wide white arrow shaft
            txt_col = _get_dgn_color(COL_BLACK, dgn_file)
            shs_ow = get_regulatory_text_spec(sign, len(lines))
            if shs_ow is not None:
                ow_heights, ow_ser = shs_ow
                font_spec = FHWA_SERIES_SPECS.get(ow_ser, font_spec)
                text_h = min(ow_heights[0] * uor_per_inch * max(0.05, scale_factor), h_uor * 0.42)
            else:
                text_h = h_uor * 0.30
            tx_off = w_uor * 0.12 if sym == "one_way_left" else -w_uor * 0.12
            positions = [(tx_off, 0.0)]
            line_heights = [text_h] * len(lines)
        elif sym_drawn and sym in ("keep_right", "keep_left", "no_parking_top", "two_way_left_only"):
            # Symbol in upper half, text in lower half
            text_h, positions = _fit_lines_in_shape(
                sign.shape, w_uor, h_uor, lines, dgn_model,
                font_spec=font_spec,
                y_center_override=-h_uor * 0.26,
                y_min_limit=-h_uor * 0.42,
            )
            line_heights = [text_h] * len(lines)
        elif sym_drawn and sym == "two_way_left_center" and len(lines) >= 3:
            # R3-9b: top lines (CENTER / LANE) above middle curved arrows, last line (ONLY) below
            th_c = h_uor * 0.105
            positions = [(0.0, h_uor * 0.355), (0.0, h_uor * 0.225), (0.0, -h_uor * 0.315)]
            line_heights = [th_c, th_c, h_uor * 0.115]
            lines = lines[:3]
        elif sym_drawn and sym in ("ped_push_walk", "ped_push_cross"):
            text_h, positions = _fit_lines_in_shape(
                sign.shape, w_uor * 0.70, h_uor, lines, dgn_model,
                font_spec=font_spec,
                y_center_override=h_uor * 0.24,
                y_min_limit=h_uor * 0.08,
            )
        elif sym_drawn and sym in (
            "bike", "bike_passing", "ev_charging", "no_phone", "speed_feedback",
            "truck", "deer", "wheelchair",
            "arrow_right", "arrow_left", "arrow_up", "arrow_down",
            "arrow_diag_up", "arrow_diag_down", "arrow_adv_diag", "double_arrow_horiz",
            "turn_right", "turn_left", "curve_right", "curve_left",
        ):
            if sign.shape == "diamond":
                text_h, positions = _fit_lines_in_shape(
                    sign.shape, w_uor, h_uor, lines, dgn_model,
                    font_spec=font_spec,
                    y_center_override=h_uor * 0.11,
                    y_min_limit=-h_uor * 0.04,
                )
            else:
                text_h, positions = _fit_lines_in_shape(
                    sign.shape, w_uor, h_uor, lines, dgn_model,
                    font_spec=font_spec,
                    y_center_override=h_uor * 0.20,
                    y_min_limit=h_uor * 0.04,
                )
            line_heights = [text_h] * len(lines)
        else:
            shs_spec = get_regulatory_text_spec(sign, len(lines))
            if shs_spec is not None and not sym_drawn:
                shs_heights_in, shs_series = shs_spec
                font_spec = FHWA_SERIES_SPECS.get(shs_series, font_spec)
                w_scale = float(font_spec.get("width_ratio", 0.72))
                raw_uor = [h_in * uor_per_inch * max(0.05, scale_factor) for h_in in shs_heights_in]
                # Preserve exact official FHWA SHS letter heights for catalog legends;
                # only apply the horizontal overflow guard when the user enters a custom legend.
                is_custom_leg = bool(custom_legend and custom_legend.strip() and custom_legend.strip() != (sign.legend or "").strip())
                avail_w = w_uor * (0.86 if sign.shape == "octagon" else (0.72 if sign.shape in ("yield", "circle", "diamond") else 0.86))
                avail_h = h_uor * (0.62 if sign.shape == "yield" else 0.84)
                line_heights = []
                for ln, lh in zip(lines, raw_uor):
                    if is_custom_leg:
                        est_w = max(1, len(ln)) * lh * w_scale * 0.82
                        if est_w > avail_w and est_w > 0:
                            lh = lh * (avail_w / est_w)
                    line_heights.append(lh)
                gap_u = min(line_heights) * 0.38 if line_heights else 0.0
                total_h = sum(line_heights) + gap_u * max(0, len(line_heights) - 1)
                if total_h > avail_h and total_h > 0:
                    if is_custom_leg:
                        k_v = avail_h / total_h
                        line_heights = [lh * k_v for lh in line_heights]
                        gap_u *= k_v
                    elif len(line_heights) > 1:
                        # Compress inter-line spacing first so official SHS letter heights stay exact
                        rem_h = avail_h - sum(line_heights)
                        gap_u = max(0.0, rem_h / float(len(line_heights) - 1))
                    total_h = sum(line_heights) + gap_u * max(0, len(line_heights) - 1)
                y_center = h_uor * 0.22 if sign.shape == "yield" else 0.0
                y_cur = y_center + total_h / 2.0
                positions = []
                for lh in line_heights:
                    positions.append((0.0, y_cur - lh / 2.0))
                    y_cur -= (lh + gap_u)
            else:
                text_h, positions = _fit_lines_in_shape(sign.shape, w_uor, h_uor, lines, dgn_model, font_spec=font_spec)
                line_heights = [text_h] * len(lines)

        m_in_t, b_in_t, _ = get_shs_outline_spec(sign)
        u_sc_t = uor_per_inch * max(0.05, scale_factor)
        clear_w = max(w_uor * 0.4, w_uor - 2.0 * (m_in_t + b_in_t) * u_sc_t)
        for idx_l, (line, (lx, ly)) in enumerate(zip(lines, positions)):
            lh = line_heights[idx_l] if idx_l < len(line_heights) else text_h
            # Compute exact clear horizontal span at this line's Y so width never overflows the border
            if sign.shape == "diamond":
                frac_y = min(0.72, (abs(ly) + lh * 0.45) / max(1e-6, h_uor * 0.5))
                line_max_w = clear_w * max(0.24, 1.0 - frac_y) * 0.88
            elif sign.shape == "yield":
                line_max_w = w_uor * 0.40
            elif sign.shape == "circle":
                r_c = clear_w * 0.5
                y_c = min(r_c * 0.92, abs(ly) + lh * 0.35)
                line_max_w = 2.0 * math.sqrt(max(0.0, r_c * r_c - y_c * y_c)) * 0.88
            elif sign.shape == "octagon":
                line_max_w = clear_w * 0.88
            else:
                line_max_w = clear_w * 0.86
            t_eeh = _create_text_child(
                line, lx, ly, origin, angle_rad, lh, txt_col, dgn_model,
                font_spec=font_spec, max_width_uor=line_max_w,
            )
            if t_eeh is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, t_eeh)

    NormalCellHeaderHandler.AddChildComplete(cell_eeh)
    return cell_eeh


def _ensure_item_type_library(dgn_file):
    """Create or upgrade the SignLibrary -> TrafficSign ItemType definition in the active DGN."""
    lib = ItemTypeLibrary.FindByName(ITEM_LIB_NAME, dgn_file)
    dirty = False
    if lib is None:
        lib = ItemTypeLibrary(ITEM_LIB_NAME, dgn_file, False)
        dirty = True

    item_type = lib.GetItemTypeByName(ITEM_TYPE_NAME)
    if item_type is None:
        item_type = lib.AddItemType(ITEM_TYPE_NAME, False)
        dirty = True

    props_spec = [
        ("Code", CustomProperty.Type1.eString),
        ("Description", CustomProperty.Type1.eString),
        ("Standard", CustomProperty.Type1.eString),
        ("Edition", CustomProperty.Type1.eString),
        ("Category", CustomProperty.Type1.eString),
        ("Size", CustomProperty.Type1.eString),
        ("WidthIn", CustomProperty.Type1.eDouble),
        ("HeightIn", CustomProperty.Type1.eDouble),
        ("Shape", CustomProperty.Type1.eString),
        ("LegendText", CustomProperty.Type1.eString),
        ("FontSeries", CustomProperty.Type1.eString),
        ("Section", CustomProperty.Type1.eString),
        ("CustomName", CustomProperty.Type1.eString),
        ("ShowInManifest", CustomProperty.Type1.eBoolean),
        ("ShowInLegend", CustomProperty.Type1.eBoolean),
        ("Scale", CustomProperty.Type1.eDouble),
        ("SheetScale", CustomProperty.Type1.eString),
        ("RotationDeg", CustomProperty.Type1.eDouble),
        ("SheetingType", CustomProperty.Type1.eString),
        ("MountType", CustomProperty.Type1.eString),
        ("SignStatus", CustomProperty.Type1.eString),
        ("Notes", CustomProperty.Type1.eString),
    ]
    for pname, ptype in props_spec:
        existing = item_type.GetPropertyByName(pname)
        if existing is None:
            prop = item_type.AddProperty(pname, False)
            if prop is not None:
                prop.SetType(ptype)
                dirty = True
    if dirty:
        lib.Write()
    return item_type


def _make_ec_value(val):
    """Create a properly typed MicroStation ECValue (avoids Python bool->int overload trap)."""
    v = ECValue()
    if isinstance(val, bool):
        v.SetBoolean(val)
    elif isinstance(val, int):
        v.SetInteger(val)
    elif isinstance(val, float):
        v.SetDouble(val)
    else:
        v.SetString(str(val) if val is not None else "")
    return v


def attach_sign_metadata(eeh, metadata: Dict):
    """Attach RapidPlan-style SignLibrary ItemType properties to a placed DGN element."""
    if not HAS_MICROSTATION or eeh is None:
        return False
    try:
        dgn_file = ISessionMgr.GetActiveDgnFile()
        item_type = _ensure_item_type_library(dgn_file)
        if item_type is None:
            return False
        host = CustomItemHost(eeh, False)
        inst = host.ApplyCustomItem(item_type)
        if inst is None:
            return False
        for key, val in metadata.items():
            try:
                inst.SetValue(key, _make_ec_value(val))
            except Exception:
                pass
        inst.WriteChanges()
        return True
    except Exception as ex:
        print(f"[SignLibrary] Metadata attach warning: {ex}")
        return False


def scan_placed_signs() -> List[Dict]:
    """Scan the active DGN model for placed traffic signs and return manifest entries."""
    if not HAS_MICROSTATION:
        return []
    results: List[Dict] = []
    try:
        model_ref = ISessionMgr.GetActiveDgnModelRef()
        if model_ref is None:
            return []
        dgn_model = model_ref.GetDgnModel()
        for elem_ref in dgn_model.GetGraphicElements():
            eeh = EditElementHandle(elem_ref, dgn_model)
            host = CustomItemHost(eeh, False)
            inst = host.GetCustomItem(ITEM_LIB_NAME, ITEM_TYPE_NAME)
            if inst is None:
                continue
            row = {"element_id": int(eeh.GetElementId())}
            for field_name in ("Code", "Description", "Standard", "Category", "Size",
                               "Section", "CustomName", "ShowInManifest", "ShowInLegend"):
                v = ECValue()
                if inst.GetValue(v, field_name) == ECObjectsStatus.eECOBJECTS_STATUS_Success:
                    if field_name in ("ShowInManifest", "ShowInLegend"):
                        row[field_name] = bool(v.GetBoolean()) if not v.IsNull() else True
                    else:
                        row[field_name] = str(v.GetString()) if not v.IsNull() else ""
                else:
                    row[field_name] = True if field_name in ("ShowInManifest", "ShowInLegend") else ""
            results.append(row)
    except Exception as ex:
        print(f"[SignLibrary] Scan warning: {ex}")
    return results


def select_elements_by_ids(element_ids: List[int]) -> int:
    """Highlight/select placed signs in the active MicroStation model by ElementId."""
    if not HAS_MICROSTATION or not element_ids:
        return 0
    try:
        model_ref = ISessionMgr.GetActiveDgnModelRef()
        dgn_model = model_ref.GetDgnModel()
        sel_mgr = SelectionSetManager.GetManager()
        sel_mgr.EmptyAll()
        count = 0
        for eid in element_ids:
            elem_ref = dgn_model.FindElementByID(eid)
            if elem_ref is not None:
                eh = EditElementHandle(elem_ref, model_ref)
                if eh.IsValid():
                    sel_mgr.AddElement(eh.GetElementRef(), model_ref)
                    count += 1
        return count
    except Exception:
        return 0


_CATALOG_BY_CODE_CACHE: Optional[Dict[str, SignDefinition]] = None


def _lookup_sign_definition(code: str) -> Optional[SignDefinition]:
    """Look up a SignDefinition by its official MUTCD/VDOT code (cached)."""
    global _CATALOG_BY_CODE_CACHE
    if _CATALOG_BY_CODE_CACHE is None:
        _CATALOG_BY_CODE_CACHE = {s.code.upper(): s for s in build_sign_catalog()}
    if not code:
        return None
    return _CATALOG_BY_CODE_CACHE.get(code.strip().upper())


def _create_line_child(x1: float, y1: float, x2: float, y2: float, origin, is3d: bool, dgn_model, color_idx: int, weight: int = 0):
    seg = DSegment3d(
        DPoint3d(origin.x + x1, origin.y + y1, origin.z),
        DPoint3d(origin.x + x2, origin.y + y2, origin.z),
    )
    eeh = EditElementHandle()
    if LineHandler.CreateLineElement(eeh, None, seg, is3d, dgn_model) != BentleyStatus.eSUCCESS:
        return None
    props = ElementPropertiesSetter()
    props.SetColor(color_idx)
    props.SetWeight(weight)
    props.Apply(eeh)
    return eeh


def build_sign_manifest_cell(
    manifest_rows: List[Dict],
    origin,
    unit_mode: str = "feet",
    scale_factor: float = 1.0,
) -> Optional[object]:
    """Build a formatted Sign Schedule / Manifest table cell with sign thumbnails and a TOTAL row,
    anchored at its top-left corner (`origin`)."""
    if not HAS_MICROSTATION or not manifest_rows:
        return None
    try:
        model_ref = ISessionMgr.GetActiveDgnModelRef()
        dgn_model = model_ref.GetDgnModel()
        dgn_file = ISessionMgr.GetActiveDgnFile()
        is3d = model_ref.Is3d()
        uor_per_meter = float(dgn_model.GetModelInfo().GetUorPerMeter())
        uor_per_in = uor_per_meter * 0.0254
        scale_u = uor_per_meter * 0.3048 * max(0.5, float(scale_factor))  # 1 foot in model UORs * sheet scale

        # Group counts by (DisplayCode, BaseCode, Description, Standard, Size)
        grouped: Dict[Tuple[str, str, str, str, str], int] = {}
        for r in manifest_rows:
            if not r.get("ShowInManifest", True):
                continue
            base_code = (r.get("Code") or "").strip()
            raw_custom = (r.get("CustomName") or "").strip()
            # Guard against a stale CustomName that matches a different catalog sign's code
            if raw_custom and raw_custom.upper() != base_code.upper() and _lookup_sign_definition(raw_custom) is not None:
                disp_code = base_code
            else:
                disp_code = raw_custom or base_code
            key = (
                disp_code,
                base_code,
                r.get("Description", ""),
                r.get("Standard", ""),
                r.get("Size", ""),
            )
            grouped[key] = grouped.get(key, 0) + 1

        if not grouped:
            return None

        cell_eeh = EditElementHandle()
        NormalCellHeaderHandler.CreateOrphanCellElement(cell_eeh, "SIGN_MANIFEST", is3d, dgn_model)

        col_white = _get_dgn_color("#FFFFFF", dgn_file)
        col_dark = _get_dgn_color("#1A1D2B", dgn_file)
        col_row_alt = _get_dgn_color("#23283B", dgn_file)
        col_hdr_bg = _get_dgn_color("#2D334A", dgn_file)
        col_ftr_bg = _get_dgn_color("#252A3D", dgn_file)
        col_border = _get_dgn_color("#6C63FF", dgn_file)
        col_grid = _get_dgn_color("#475569", dgn_file)
        col_accent_txt = _get_dgn_color("#A5B4FC", dgn_file)

        # Column widths (total = 64.0 * scale_u)
        col_labels = ["SIGN", "CODE", "STD", "SIZE", "QTY", "DESCRIPTION"]
        col_widths = [w * scale_u for w in (5.5, 8.5, 7.5, 7.5, 5.0, 30.0)]
        col_x = []
        acc_x = 0.0
        for w in col_widths:
            col_x.append(acc_x)
            acc_x += w
        table_w = acc_x

        title_h = 2.2 * scale_u
        hdr_h = 1.8 * scale_u
        row_h = 3.2 * scale_u
        ftr_h = 2.2 * scale_u
        sorted_items = sorted(grouped.items(), key=lambda kv: (kv[0][0], kv[0][4], kv[0][2]))
        total_qty = sum(grouped.values())
        table_h = title_h + hdr_h + len(sorted_items) * row_h + ftr_h

        tl_origin = DPoint3d(origin.x, origin.y, origin.z)

        # 1. Outer background + border
        bg_pts = [(0.0, 0.0), (table_w, 0.0), (table_w, -table_h), (0.0, -table_h)]
        bg_shape = _create_poly_shape(bg_pts, tl_origin, 0.0, is3d, dgn_model, col_border, col_dark, weight=2)
        if bg_shape is not None:
            NormalCellHeaderHandler.AddChildElement(cell_eeh, bg_shape)

        # 2. Title banner
        title_pts = [(0.0, 0.0), (table_w, 0.0), (table_w, -title_h), (0.0, -title_h)]
        title_bg = _create_poly_shape(title_pts, tl_origin, 0.0, is3d, dgn_model, col_border, col_ftr_bg, weight=2)
        if title_bg is not None:
            NormalCellHeaderHandler.AddChildElement(cell_eeh, title_bg)
        t_title = _create_text_child(
            "SIGN MANIFEST SCHEDULE",
            table_w * 0.5, -title_h * 0.5, tl_origin, 0.0, 0.95 * scale_u, col_white, dgn_model
        )
        if t_title is not None:
            NormalCellHeaderHandler.AddChildElement(cell_eeh, t_title)

        # 3. Column header row
        y_hdr_top = -title_h
        y_hdr_bot = y_hdr_top - hdr_h
        hdr_pts = [(0.0, y_hdr_top), (table_w, y_hdr_top), (table_w, y_hdr_bot), (0.0, y_hdr_bot)]
        hdr_bg = _create_poly_shape(hdr_pts, tl_origin, 0.0, is3d, dgn_model, col_grid, col_hdr_bg, weight=1)
        if hdr_bg is not None:
            NormalCellHeaderHandler.AddChildElement(cell_eeh, hdr_bg)
        for ci, lbl in enumerate(col_labels):
            cx = col_x[ci] + col_widths[ci] * 0.5
            cy = (y_hdr_top + y_hdr_bot) * 0.5
            t_col = _create_text_child(lbl, cx, cy, tl_origin, 0.0, 0.68 * scale_u, col_accent_txt, dgn_model)
            if t_col is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, t_col)

        # 4. Data rows with vector sign thumbnails
        y_cur = y_hdr_bot
        for idx, ((disp_code, base_code, desc, std, sz), qty) in enumerate(sorted_items):
            y_next = y_cur - row_h
            y_mid = (y_cur + y_next) * 0.5

            if idx % 2 == 1:
                row_pts = [(0.0, y_cur), (table_w, y_cur), (table_w, y_next), (0.0, y_next)]
                r_bg = _create_poly_shape(row_pts, tl_origin, 0.0, is3d, dgn_model, col_grid, col_row_alt, weight=0)
                if r_bg is not None:
                    NormalCellHeaderHandler.AddChildElement(cell_eeh, r_bg)

            # Horizontal divider line at bottom of row
            h_line = _create_line_child(0.0, y_next, table_w, y_next, tl_origin, is3d, dgn_model, col_grid, weight=0)
            if h_line is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, h_line)

            # Col 0: Embedded vector sign image thumbnail
            sign_def = _lookup_sign_definition(base_code) or _lookup_sign_definition(disp_code)
            if sign_def is not None:
                max_w = col_widths[0] * 0.78
                max_h = row_h * 0.80
                thumb_scale = min(
                    max_w / max(1.0, float(sign_def.width_in) * uor_per_in),
                    max_h / max(1.0, float(sign_def.height_in) * uor_per_in),
                )
                thumb_origin = DPoint3d(
                    tl_origin.x + col_x[0] + col_widths[0] * 0.5,
                    tl_origin.y + y_mid,
                    tl_origin.z,
                )
                sign_thumb = build_sign_cell(
                    sign=sign_def,
                    origin=thumb_origin,
                    scale_factor=thumb_scale,
                    rotation_deg=0.0,
                    custom_legend="",
                    unit_mode=unit_mode,
                    use_clearview=False,
                )
                if sign_thumb is not None:
                    NormalCellHeaderHandler.AddChildElement(cell_eeh, sign_thumb)

            # Cols 1..5: Text fields
            desc_clean = desc if len(desc) <= 48 else (desc[:45] + "...")
            row_vals = [disp_code, std, sz, str(qty), desc_clean]
            for ci_offset, val in enumerate(row_vals, start=1):
                cx = col_x[ci_offset] + col_widths[ci_offset] * 0.5
                if ci_offset == 5:
                    txt_h = 0.52 * scale_u if len(val) > 36 else (0.58 * scale_u if len(val) > 26 else 0.66 * scale_u)
                else:
                    txt_h = 0.66 * scale_u
                t_val = _create_text_child(val, cx, y_mid, tl_origin, 0.0, txt_h, col_white, dgn_model)
                if t_val is not None:
                    NormalCellHeaderHandler.AddChildElement(cell_eeh, t_val)

            y_cur = y_next

        # 5. Vertical column divider lines (from header top to data bottom)
        for ci in range(1, len(col_x)):
            vx = col_x[ci]
            v_line = _create_line_child(vx, y_hdr_top, vx, y_cur, tl_origin, is3d, dgn_model, col_grid, weight=0)
            if v_line is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, v_line)

        # 6. TOTAL footer row
        y_ftr_bot = y_cur - ftr_h
        y_ftr_mid = (y_cur + y_ftr_bot) * 0.5
        ftr_pts = [(0.0, y_cur), (table_w, y_cur), (table_w, y_ftr_bot), (0.0, y_ftr_bot)]
        ftr_bg = _create_poly_shape(ftr_pts, tl_origin, 0.0, is3d, dgn_model, col_border, col_ftr_bg, weight=2)
        if ftr_bg is not None:
            NormalCellHeaderHandler.AddChildElement(cell_eeh, ftr_bg)

        # Vertical dividers around QTY in footer
        for vx in (col_x[4], col_x[5]):
            v_ftr = _create_line_child(vx, y_cur, vx, y_ftr_bot, tl_origin, is3d, dgn_model, col_border, weight=1)
            if v_ftr is not None:
                NormalCellHeaderHandler.AddChildElement(cell_eeh, v_ftr)

        t_tot_lbl = _create_text_child(
            "TOTAL SIGNS",
            col_x[4] * 0.5, y_ftr_mid, tl_origin, 0.0, 0.80 * scale_u, col_accent_txt, dgn_model
        )
        if t_tot_lbl is not None:
            NormalCellHeaderHandler.AddChildElement(cell_eeh, t_tot_lbl)

        t_tot_qty = _create_text_child(
            str(total_qty),
            col_x[4] + col_widths[4] * 0.5, y_ftr_mid, tl_origin, 0.0, 0.85 * scale_u, col_white, dgn_model
        )
        if t_tot_qty is not None:
            NormalCellHeaderHandler.AddChildElement(cell_eeh, t_tot_qty)

        type_word = "Sign Type" if len(sorted_items) == 1 else "Sign Types"
        t_tot_desc = _create_text_child(
            f"{len(sorted_items)} {type_word}  ({total_qty} Total)",
            col_x[5] + col_widths[5] * 0.5, y_ftr_mid, tl_origin, 0.0, 0.68 * scale_u, col_accent_txt, dgn_model
        )
        if t_tot_desc is not None:
            NormalCellHeaderHandler.AddChildElement(cell_eeh, t_tot_desc)

        NormalCellHeaderHandler.AddChildComplete(cell_eeh)
        return cell_eeh
    except Exception as ex:
        print(f"[SignLibrary] Manifest cell build error: {ex}")
        return None


def place_sign_manifest_in_model(manifest_rows: List[Dict], unit_mode: str = "feet", scale_factor: float = 1.0, origin=None) -> bool:
    """Place a formatted Sign Schedule / Manifest table at `origin` (or active viewport center)."""
    if not HAS_MICROSTATION or not manifest_rows:
        return False
    try:
        if origin is None:
            origin = DPoint3d(0.0, 0.0, 0.0)
            try:
                vp = IViewManager.GetActiveViewSet().GetSelectedViewport()
                if vp is not None:
                    vi = vp.GetViewInfo()
                    vo = vi.GetOrigin()
                    vd = vi.GetDelta()
                    origin = DPoint3d(vo.x + vd.x * 0.5, vo.y + vd.y * 0.5, 0.0)
            except Exception:
                pass
        cell_eeh = build_sign_manifest_cell(manifest_rows, origin, unit_mode=unit_mode, scale_factor=scale_factor)
        if cell_eeh is None:
            return False
        return cell_eeh.AddToModel() in (BentleyStatus.eSUCCESS, 0)
    except Exception as ex:
        print(f"[SignLibrary] Manifest placement error: {ex}")
        return False


if HAS_MICROSTATION:
    class SignPlacementTool(DgnPrimitiveTool):
        """
        Interactive MicroStation DgnPrimitiveTool for placing traffic signs with live
        cursor dynamics, scale, rotation, and automatic ItemType metadata attachment.
        Caches the sign cell at the origin and applies a fast translation transform on
        every dynamic frame for smooth, zero-lag cursor tracking.
        """
        _active_instance = None

        def __init__(self, get_state_fn: Callable[[], Dict], on_placed_fn: Optional[Callable[[Dict], None]] = None):
            DgnPrimitiveTool.__init__(self, 1, 1)
            self._get_state = get_state_fn
            self._on_placed = on_placed_fn
            self._cached_key = None
            self._cached_eeh = None
            self.m_self = self

        def _GetToolName(self, name):
            return WString("Place Traffic Sign")

        def _get_cached_cell(self, state: Dict):
            sign: Optional[SignDefinition] = state.get("sign")
            if sign is None:
                return None
            scale = float(state.get("scale", 1.0))
            rot = float(state.get("rotation", 0.0))
            custom_legend = state.get("custom_legend", "")
            unit_mode = state.get("unit_mode", "feet")
            use_clearview = bool(state.get("use_clearview", False))
            key = (
                sign.code,
                round(float(sign.width_in), 3),
                round(float(sign.height_in), 3),
                round(scale, 6),
                round(rot, 4),
                custom_legend,
                unit_mode,
                use_clearview,
            )
            if key != self._cached_key or self._cached_eeh is None:
                # Build pure in-memory preview cell at origin (no FileLevelCache writes during dynamics)
                self._cached_eeh = build_sign_cell(
                    sign=sign,
                    origin=DPoint3d(0.0, 0.0, 0.0),
                    scale_factor=scale,
                    rotation_deg=rot,
                    custom_legend=custom_legend,
                    unit_mode=unit_mode,
                    use_clearview=use_clearview,
                )
                self._cached_key = key if self._cached_eeh is not None else None
            return self._cached_eeh

        def _OnPostInstall(self):
            AccuSnap.GetInstance().EnableSnap(True)
            DgnPrimitiveTool._OnPostInstall(self)
            try:
                self._get_cached_cell(self._get_state())
            except Exception:
                pass
            try:
                vset = IViewManager.GetActiveViewSet()
                if vset is not None:
                    for v_idx in range(8):
                        vp = vset.GetViewport(v_idx)
                        if vp is not None:
                            vi = vp.GetViewInfo()
                            vf = vi.GetViewFlags()
                            if not vf.Fill:
                                vf.Fill = True
                                vp.SynchWithViewInfo(True, True)
            except Exception:
                pass
            self._BeginDynamics()
            MessageCenter.ShowInfoMessage(
                "Sign Library: Left-click in view to place sign. Right-click to finish.",
                "", False
            )

        def _OnRestartTool(self):
            SignPlacementTool.InstallNewInstance(self._get_state, self._on_placed)

        def _OnDynamicFrame(self, ev):
            try:
                eeh = self._get_cached_cell(self._get_state())
                if eeh is None:
                    return
                # Keep Transform and RedrawElems strictly stack-local so C++ TransformCP never dangles
                tr = Transform.From(ev.GetPoint())
                redraw = RedrawElems()
                redraw.SetDynamicsViews(IViewManager.GetActiveViewSet(), ev.GetViewport())
                redraw.SetDrawMode(eDRAW_MODE_TempDraw)
                redraw.SetDrawPurpose(DrawPurpose.eDynamics)
                redraw.SetTransform(tr)
                redraw.DoRedraw(eeh)
            except Exception as ex:
                print(f"[SignLibrary] Dynamics error: {ex}")

        def _OnDataButton(self, ev):
            try:
                state = self._get_state()
                sign: Optional[SignDefinition] = state.get("sign")
                if sign is None:
                    return False
                use_cv = bool(state.get("use_clearview", False))
                level_token = state.get("ted_level_token", "")
                sign_status = state.get("sign_status", "Proposed")
                eeh = build_sign_cell(
                    sign=sign,
                    origin=ev.GetPoint(),
                    scale_factor=state.get("scale", 1.0),
                    rotation_deg=state.get("rotation", 0.0),
                    custom_legend=state.get("custom_legend", ""),
                    unit_mode=state.get("unit_mode", "feet"),
                    use_clearview=use_cv,
                )
                if eeh is not None and eeh.AddToModel() in (BentleyStatus.eSUCCESS, 0):
                    if level_token:
                        lvl_id, _ = resolve_or_create_ted_level(level_token)
                        if lvl_id is not None:
                            ref = eeh.GetElementRef()
                            if ref is not None:
                                lvl_eeh = EditElementHandle(ref, eeh.GetModelRef())
                                if lvl_eeh.IsValid():
                                    ps = ElementPropertiesSetter()
                                    ps.SetLevel(lvl_id)
                                    if ps.Apply(lvl_eeh):
                                        lvl_eeh.ReplaceInModel(ref)
                                        eeh = lvl_eeh
                    _, fspec, use_mixed, _ = get_sign_font_spec(sign, use_clearview=use_cv)
                    raw_leg = (state.get("custom_legend") or sign.legend or sign.code).strip()
                    fmt_leg = format_sign_legend_case(raw_leg, use_mixed).replace("\n", " / ")
                    meta = {
                        "Code": state.get("code_override") or sign.code,
                        "Description": state.get("description") or sign.name,
                        "Standard": sign.standard,
                        "Edition": sign.edition or ("VDOT VWAPM 2026" if "VDOT" in sign.standard else "MUTCD 11th Ed."),
                        "Category": sign.category,
                        "Size": sign.size_label,
                        "WidthIn": float(sign.width_in),
                        "HeightIn": float(sign.height_in),
                        "Shape": sign.shape,
                        "LegendText": fmt_leg,
                        "FontSeries": fspec["label"],
                        "Section": sign.section,
                        "CustomName": state.get("custom_name") or sign.code,
                        "ShowInManifest": bool(state.get("show_in_manifest", True)),
                        "ShowInLegend": bool(state.get("show_in_legend", False)),
                        "Scale": float(state.get("scale", 1.0)),
                        "SheetScale": state.get("sheet_scale", "1:1 (Full Size)"),
                        "RotationDeg": float(state.get("rotation", 0.0)),
                        "SheetingType": "Type XI Retroreflective",
                        "MountType": "Ground Post",
                        "SignStatus": sign_status,
                        "Notes": "",
                    }
                    attach_sign_metadata(eeh, meta)
                    if self._on_placed is not None:
                        self._on_placed(meta)
                return True
            except Exception as ex:
                MessageCenter.ShowErrorMessage(f"Sign Library placement error: {ex}", "", False)
                print(f"[SignLibrary] Placement error: {ex}")
                return False

        def _OnResetButton(self, ev):
            self._ExitTool()
            return True

        def _OnCleanup(self):
            self._cached_eeh = None
            self._cached_key = None
            if SignPlacementTool._active_instance is self:
                SignPlacementTool._active_instance = None

        @staticmethod
        def InstallNewInstance(get_state_fn: Callable[[], Dict], on_placed_fn: Optional[Callable[[Dict], None]] = None):
            tool = SignPlacementTool(get_state_fn, on_placed_fn)
            SignPlacementTool._active_instance = tool
            tool.InstallTool()
            return tool

    class ManifestTablePlacementTool(DgnPrimitiveTool):
        """
        Interactive MicroStation DgnPrimitiveTool that attaches the Sign Manifest table
        to the cursor with live dynamics and places it wherever the user left-clicks.
        """
        _active_instance = None

        def __init__(self, get_state_fn: Callable[[], Dict], on_placed_fn: Optional[Callable[[], None]] = None):
            DgnPrimitiveTool.__init__(self, 2, 1)
            self._get_state = get_state_fn
            self._on_placed = on_placed_fn
            self._cached_key = None
            self._cached_eeh = None
            self.m_self = self

        def _get_cached_table(self, state: Dict):
            rows = state.get("rows") or []
            if not rows:
                return None
            unit_mode = state.get("unit_mode", "feet")
            scale = float(state.get("scale", 1.0))
            key = (len(rows), unit_mode, round(scale, 6))
            if key != self._cached_key or self._cached_eeh is None:
                self._cached_eeh = build_sign_manifest_cell(
                    manifest_rows=rows,
                    origin=DPoint3d(0.0, 0.0, 0.0),
                    unit_mode=unit_mode,
                    scale_factor=scale,
                )
                self._cached_key = key if self._cached_eeh is not None else None
            return self._cached_eeh

        def _GetToolName(self, name):
            return WString("Place Sign Manifest Table")

        def _OnPostInstall(self):
            AccuSnap.GetInstance().EnableSnap(True)
            DgnPrimitiveTool._OnPostInstall(self)
            try:
                self._get_cached_table(self._get_state())
            except Exception:
                pass
            self._BeginDynamics()
            MessageCenter.ShowInfoMessage(
                "Sign Manifest: Left-click anywhere in view to place table. Right-click to cancel.",
                "", False
            )

        def _OnRestartTool(self):
            ManifestTablePlacementTool.InstallNewInstance(self._get_state, self._on_placed)

        def _OnDynamicFrame(self, ev):
            try:
                eeh = self._get_cached_table(self._get_state())
                if eeh is None:
                    return
                tr = Transform.From(ev.GetPoint())
                redraw = RedrawElems()
                redraw.SetDynamicsViews(IViewManager.GetActiveViewSet(), ev.GetViewport())
                redraw.SetDrawMode(eDRAW_MODE_TempDraw)
                redraw.SetDrawPurpose(DrawPurpose.eDynamics)
                redraw.SetTransform(tr)
                redraw.DoRedraw(eeh)
            except Exception as ex:
                print(f"[SignLibrary] Manifest dynamics error: {ex}")

        def _OnDataButton(self, ev):
            try:
                state = self._get_state()
                rows = state.get("rows") or []
                if not rows:
                    return False
                eeh = build_sign_manifest_cell(
                    manifest_rows=rows,
                    origin=ev.GetPoint(),
                    unit_mode=state.get("unit_mode", "feet"),
                    scale_factor=state.get("scale", 1.0),
                )
                if eeh is not None and eeh.AddToModel() in (BentleyStatus.eSUCCESS, 0):
                    if self._on_placed is not None:
                        self._on_placed()
                    self._ExitTool()
                    return True
                return False
            except Exception as ex:
                MessageCenter.ShowErrorMessage(f"Sign Manifest placement error: {ex}", "", False)
                print(f"[SignLibrary] Manifest placement error: {ex}")
                return False

        def _OnResetButton(self, ev):
            self._ExitTool()
            return True

        def _OnCleanup(self):
            self._cached_eeh = None
            self._cached_key = None
            if ManifestTablePlacementTool._active_instance is self:
                ManifestTablePlacementTool._active_instance = None

        @staticmethod
        def InstallNewInstance(get_state_fn: Callable[[], Dict], on_placed_fn: Optional[Callable[[], None]] = None):
            tool = ManifestTablePlacementTool(get_state_fn, on_placed_fn)
            ManifestTablePlacementTool._active_instance = tool
            tool.InstallTool()
            return tool
else:
    class SignPlacementTool:
        @staticmethod
        def InstallNewInstance(get_state_fn, on_placed_fn=None):
            return None

    class ManifestTablePlacementTool:
        @staticmethod
        def InstallNewInstance(get_state_fn, on_placed_fn=None):
            return None

# ==============================================================================
# SECTION 4: MODERN PYQT5 SIGN LIBRARY UI & ENTRY POINT
# ==============================================================================

FAVORITES_PATH = os.path.join(SCRIPT_DIR, "favorites.json")
SETTINGS_PATH = os.path.join(SCRIPT_DIR, "settings.json")
ASSETS_DIR = os.path.join(SCRIPT_DIR, "assets")


DARK_QSS = """
QMainWindow, QDialog {
    background-color: #13151E;
    color: #E8ECF4;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 12px;
}
QWidget {
    color: #E8ECF4;
}
#HeaderBar {
    background-color: #1A1D2B;
    border-bottom: 1px solid #2A2F45;
}
#CategoryBar {
    background-color: #161925;
    border-bottom: 1px solid #262B40;
}
#TitleLabel {
    font-size: 16px;
    font-weight: 700;
    color: #FFFFFF;
}
#MutedLabel {
    color: #94A3B8;
    font-size: 11px;
}
#SignCodeLabel {
    font-weight: 700;
    font-size: 11px;
    color: #FFFFFF;
}
#SignNameLabel {
    font-size: 9px;
    color: #94A3B8;
}
QStatusBar {
    background-color: #1A1D2B;
    color: #94A3B8;
}
QSplitter::handle {
    background-color: #2A2F42;
}
QSplitter::handle:hover {
    background-color: #6C63FF;
    border-top: 1px solid #2A2F45;
}
#StatusBadgeConnected {
    background-color: #153B2B;
    color: #4ADE80;
    border: 1px solid #22C55E;
    border-radius: 10px;
    padding: 2px 10px;
    font-size: 11px;
    font-weight: 600;
}
#StatusBadgePreview {
    background-color: #3A2E14;
    color: #FBBF24;
    border: 1px solid #F59E0B;
    border-radius: 10px;
    padding: 2px 10px;
    font-size: 11px;
    font-weight: 600;
}
QLineEdit, QComboBox, QDoubleSpinBox {
    background-color: #1F2335;
    border: 1px solid #323854;
    border-radius: 6px;
    padding: 6px 10px;
    color: #F1F5F9;
    selection-background-color: #6366F1;
}
QLineEdit:focus, QComboBox:focus, QDoubleSpinBox:focus {
    border: 1px solid #7C7EFF;
}
QComboBox::drop-down {
    border: none;
    width: 24px;
}
QComboBox QAbstractItemView {
    background-color: #1F2335;
    color: #F1F5F9;
    border: 1px solid #323854;
    selection-background-color: #5B5CE6;
}
QPushButton {
    background-color: #252A40;
    border: 1px solid #363D5C;
    border-radius: 6px;
    padding: 6px 12px;
    color: #E2E8F0;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #2F3654;
    border-color: #6366F1;
}
QPushButton:pressed {
    background-color: #1E2235;
}
QPushButton:checked {
    background-color: #5B5CE6;
    border-color: #7C7EFF;
    color: #FFFFFF;
}
#PrimaryPlaceBtn {
    background-color: #5B5CE6;
    border: 1px solid #7C7EFF;
    border-radius: 8px;
    padding: 10px 16px;
    color: #FFFFFF;
    font-size: 13px;
    font-weight: 700;
}
#PrimaryPlaceBtn:hover {
    background-color: #6D6EF2;
}
#PrimaryPlaceBtn:pressed {
    background-color: #494AD4;
}
#CategoryPill {
    background-color: #1C2030;
    border: 1px solid #2D334D;
    border-radius: 14px;
    padding: 4px 12px;
    font-size: 11px;
    font-weight: 600;
    color: #B4BDD0;
}
#CategoryPill:hover {
    border-color: #6366F1;
    color: #FFFFFF;
}
#CategoryPill:checked {
    background-color: #5B5CE6;
    border-color: #7C7EFF;
    color: #FFFFFF;
}
#SignCard {
    background-color: #1B1F2E;
    border: 1px solid #2A3047;
    border-radius: 10px;
}
#SignCard:hover {
    background-color: #22273B;
    border-color: #6366F1;
}
#SignCard[selected="true"] {
    background-color: #262A45;
    border: 2px solid #7C7EFF;
}
#InspectorPanel {
    background-color: #181B28;
    border-left: 1px solid #2A2F45;
}
#PreviewBox {
    background-color: #12141D;
    border: 1px solid #2A3047;
    border-radius: 10px;
}
#SectionHeader {
    color: #94A3B8;
    font-size: 11px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.8px;
}
#BadgeMUTCD {
    background-color: #1E3A5F;
    color: #7DD3FC;
    border-radius: 4px;
    padding: 1px 5px;
    font-size: 9px;
    font-weight: 700;
}
#BadgeVDOT {
    background-color: #4A2511;
    color: #FDBA74;
    border-radius: 4px;
    padding: 1px 5px;
    font-size: 9px;
    font-weight: 700;
}
#Badge11th {
    background-color: #123B2B;
    color: #6EE7B7;
    border-radius: 4px;
    padding: 1px 5px;
    font-size: 9px;
    font-weight: 700;
}
QTabWidget::pane {
    border: none;
    background-color: #181B28;
}
QTabBar::tab {
    background-color: #141722;
    color: #94A3B8;
    min-width: 110px;
    padding: 9px 18px;
    border-bottom: 2px solid transparent;
    font-weight: 600;
}
QTabBar::tab:selected {
    color: #FFFFFF;
    border-bottom: 2px solid #6366F1;
    background-color: #1C2032;
}
QScrollArea {
    border: none;
    background-color: transparent;
}
QScrollBar:vertical {
    background: #13151E;
    width: 12px;
    margin: 0;
}
QScrollBar::handle:vertical {
    background: #4F587A;
    border-radius: 5px;
    min-height: 30px;
    margin: 2px;
}
QScrollBar::handle:vertical:hover {
    background: #7C7EFF;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
}
QScrollBar:horizontal {
    background: #13151E;
    height: 6px;
}
QScrollBar::handle:horizontal {
    background: #333A56;
    border-radius: 3px;
}
QTableWidget {
    background-color: #141722;
    alternate-background-color: #1A1E2E;
    gridline-color: #262C42;
    border: 1px solid #2A3047;
    border-radius: 6px;
}
QHeaderView::section {
    background-color: #1E2235;
    color: #CBD5E1;
    padding: 6px;
    border: none;
    border-bottom: 1px solid #323854;
    font-weight: 600;
}
QCheckBox {
    spacing: 8px;
}
QCheckBox::indicator {
    width: 16px;
    height: 16px;
    border-radius: 4px;
    border: 1px solid #475072;
    background-color: #1F2335;
}
QCheckBox::indicator:checked {
    background-color: #5B5CE6;
    border-color: #7C7EFF;
}
"""


LIGHT_QSS = """
QMainWindow, QDialog {
    background-color: #F1F5F9;
    color: #0F172A;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 12px;
}
QWidget {
    color: #0F172A;
}
#HeaderBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #CBD5E1;
}
#CategoryBar {
    background-color: #F8FAFC;
    border-bottom: 1px solid #CBD5E1;
}
#TitleLabel {
    font-size: 16px;
    font-weight: 700;
    color: #0F172A;
}
#MutedLabel {
    color: #475569;
    font-size: 11px;
}
#SignCodeLabel {
    font-weight: 700;
    font-size: 11px;
    color: #0F172A;
}
#SignNameLabel {
    font-size: 9px;
    color: #475569;
}
QStatusBar {
    background-color: #FFFFFF;
    color: #475569;
}
QSplitter::handle {
    background-color: #CBD5E1;
}
QSplitter::handle:hover {
    background-color: #4F46E5;
    border-top: 1px solid #CBD5E1;
}
#StatusBadgeConnected {
    background-color: #DCFCE7;
    color: #15803D;
    border: 1px solid #86EFAC;
    border-radius: 10px;
    padding: 2px 10px;
    font-size: 11px;
    font-weight: 600;
}
#StatusBadgePreview {
    background-color: #FEF3C7;
    color: #B45309;
    border: 1px solid #FCD34D;
    border-radius: 10px;
    padding: 2px 10px;
    font-size: 11px;
    font-weight: 600;
}
QLineEdit, QComboBox, QDoubleSpinBox {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 6px 10px;
    color: #0F172A;
    selection-background-color: #4F46E5;
    selection-color: #FFFFFF;
}
QLineEdit:focus, QComboBox:focus, QDoubleSpinBox:focus {
    border: 1px solid #4F46E5;
}
QComboBox::drop-down {
    border: none;
    width: 24px;
}
QComboBox QAbstractItemView {
    background-color: #FFFFFF;
    color: #0F172A;
    border: 1px solid #CBD5E1;
    selection-background-color: #4F46E5;
    selection-color: #FFFFFF;
}
QPushButton {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 6px 12px;
    color: #1E293B;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #F1F5F9;
    border-color: #4F46E5;
}
QPushButton:pressed {
    background-color: #E2E8F0;
}
QPushButton:checked {
    background-color: #4F46E5;
    border-color: #4338CA;
    color: #FFFFFF;
}
#PrimaryPlaceBtn {
    background-color: #4F46E5;
    border: 1px solid #4338CA;
    border-radius: 8px;
    padding: 10px 16px;
    color: #FFFFFF;
    font-size: 13px;
    font-weight: 700;
}
#PrimaryPlaceBtn:hover {
    background-color: #4338CA;
}
#PrimaryPlaceBtn:pressed {
    background-color: #3730A3;
}
#CategoryPill {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 14px;
    padding: 4px 12px;
    font-size: 11px;
    font-weight: 600;
    color: #334155;
}
#CategoryPill:hover {
    border-color: #4F46E5;
    color: #0F172A;
}
#CategoryPill:checked {
    background-color: #4F46E5;
    border-color: #4338CA;
    color: #FFFFFF;
}
#SignCard {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 10px;
}
#SignCard:hover {
    background-color: #F8FAFC;
    border-color: #4F46E5;
}
#SignCard[selected="true"] {
    background-color: #EEF2FF;
    border: 2px solid #4F46E5;
}
#InspectorPanel {
    background-color: #FFFFFF;
    border-left: 1px solid #CBD5E1;
}
#PreviewBox {
    background-color: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 10px;
}
#SectionHeader {
    color: #475569;
    font-size: 11px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.8px;
}
#BadgeMUTCD {
    background-color: #DBEAFE;
    color: #1D4ED8;
    border-radius: 4px;
    padding: 1px 5px;
    font-size: 9px;
    font-weight: 700;
}
#BadgeVDOT {
    background-color: #FFEDD5;
    color: #C2410C;
    border-radius: 4px;
    padding: 1px 5px;
    font-size: 9px;
    font-weight: 700;
}
#Badge11th {
    background-color: #D1FAE5;
    color: #047857;
    border-radius: 4px;
    padding: 1px 5px;
    font-size: 9px;
    font-weight: 700;
}
QTabWidget::pane {
    border: none;
    background-color: #FFFFFF;
}
QTabBar::tab {
    background-color: #F8FAFC;
    color: #475569;
    min-width: 110px;
    padding: 9px 18px;
    border-bottom: 2px solid transparent;
    font-weight: 600;
}
QTabBar::tab:selected {
    color: #0F172A;
    border-bottom: 2px solid #4F46E5;
    background-color: #FFFFFF;
}
QScrollArea {
    border: none;
    background-color: transparent;
}
QScrollBar:vertical {
    background: #E2E8F0;
    width: 12px;
    margin: 0;
}
QScrollBar::handle:vertical {
    background: #94A3B8;
    border-radius: 5px;
    min-height: 30px;
    margin: 2px;
}
QScrollBar::handle:vertical:hover {
    background: #4F46E5;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
}
QScrollBar:horizontal {
    background: #F1F5F9;
    height: 6px;
}
QScrollBar::handle:horizontal {
    background: #CBD5E1;
    border-radius: 3px;
}
QTableWidget {
    background-color: #FFFFFF;
    alternate-background-color: #F8FAFC;
    gridline-color: #E2E8F0;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
}
QHeaderView::section {
    background-color: #F1F5F9;
    color: #334155;
    padding: 6px;
    border: none;
    border-bottom: 1px solid #CBD5E1;
    font-weight: 600;
}
QCheckBox {
    spacing: 8px;
}
QCheckBox::indicator {
    width: 16px;
    height: 16px;
    border-radius: 4px;
    border: 1px solid #94A3B8;
    background-color: #FFFFFF;
}
QCheckBox::indicator:checked {
    background-color: #4F46E5;
    border-color: #4338CA;
}
"""

THEMES = {
    "dark": DARK_QSS,
    "light": LIGHT_QSS,
}
MODERN_QSS = DARK_QSS


class ReferenceChartDialog(QDialog):
    """Zoomable viewer for the attached MUTCD Sign Chart Left & Right PNGs."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("MUTCD Reference Sign Charts")
        self.resize(980, 760)
        self._zoom = 1.0
        self._orig_pixmaps: Dict[str, QPixmap] = {}

        layout = QVBoxLayout(self)
        top = QHBoxLayout()
        self.chart_combo = QComboBox()
        self.chart_combo.addItems(["MUTCD Sign Chart — Left (Regulatory / Recreational / Markers)",
                                   "MUTCD Sign Chart — Right (Warning / TTC / School / Guide)"])
        self.chart_combo.currentIndexChanged.connect(self._load_current_chart)
        top.addWidget(self.chart_combo, 1)

        btn_out = QPushButton("Zoom -")
        btn_in = QPushButton("Zoom +")
        btn_fit = QPushButton("Fit Width")
        btn_out.clicked.connect(lambda: self._set_zoom(self._zoom * 0.8))
        btn_in.clicked.connect(lambda: self._set_zoom(self._zoom * 1.25))
        btn_fit.clicked.connect(self._fit_width)
        top.addWidget(btn_out)
        top.addWidget(btn_in)
        top.addWidget(btn_fit)
        layout.addLayout(top)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(False)
        self.scroll.setAlignment(Qt.AlignHCenter | Qt.AlignTop)
        self.img_label = QLabel("Loading chart...")
        self.img_label.setAlignment(Qt.AlignCenter)
        self.scroll.setWidget(self.img_label)
        layout.addWidget(self.scroll, 1)

        self._load_current_chart()

    def showEvent(self, ev):
        super().showEvent(ev)
        QTimer.singleShot(0, self._fit_width)

    def _chart_path(self, idx: int) -> str:
        fname = "MUTCD_Sign_Chart_Left.png" if idx == 0 else "MUTCD_Sign_Chart_Right.png"
        search_dirs = [
            ASSETS_DIR,
            os.path.join(SCRIPT_DIR, "assets"),
            os.path.join(os.path.expanduser("~"), "Desktop", "SignLibrary", "assets"),
        ]
        for d in search_dirs:
            p = os.path.join(d, fname)
            if os.path.isfile(p):
                return p
        return os.path.join(ASSETS_DIR, fname)

    def _load_current_chart(self):
        idx = self.chart_combo.currentIndex()
        path = self._chart_path(idx)
        if path not in self._orig_pixmaps and os.path.isfile(path):
            pm = QPixmap(path)
            if not pm.isNull():
                self._orig_pixmaps[path] = pm
        if path not in self._orig_pixmaps:
            self.img_label.setPixmap(QPixmap())
            self.img_label.setText(f"Chart image not found:\n{path}")
            self.img_label.adjustSize()
            return
        self._fit_width()

    def _fit_width(self):
        idx = self.chart_combo.currentIndex()
        pm = self._orig_pixmaps.get(self._chart_path(idx))
        if pm and not pm.isNull():
            vw = self.scroll.viewport().width()
            avail = max(600, (vw if vw > 200 else self.width() - 40) - 24)
            self._zoom = avail / float(pm.width())
            self._render()

    def _set_zoom(self, z: float):
        self._zoom = max(0.25, min(4.0, z))
        self._render()

    def _render(self):
        idx = self.chart_combo.currentIndex()
        pm = self._orig_pixmaps.get(self._chart_path(idx))
        if pm and not pm.isNull():
            w = max(100, int(pm.width() * self._zoom))
            h = max(100, int(pm.height() * self._zoom))
            scaled = pm.scaled(w, h, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            self.img_label.setText("")
            self.img_label.setPixmap(scaled)
            self.img_label.setFixedSize(scaled.size())


class SignGridModel(QAbstractListModel):
    """Lightweight virtualized list model backing the sign card grid."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._signs: List[SignDefinition] = []
        self._code_to_row: Dict[str, int] = {}

    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return len(self._signs)

    def data(self, index: QModelIndex, role: int = Qt.DisplayRole):
        if not index.isValid():
            return None
        row = index.row()
        if row < 0 or row >= len(self._signs):
            return None
        sign = self._signs[row]
        if role == Qt.UserRole:
            return sign
        if role == Qt.ToolTipRole:
            return f"{sign.code} — {sign.name}\n{sign.standard} | {sign.size_label}\nDouble-click to place in DGN"
        return None

    def set_signs(self, signs: List[SignDefinition]):
        self.beginResetModel()
        self._signs = list(signs)
        self._code_to_row = {s.code: i for i, s in enumerate(self._signs)}
        self.endResetModel()

    def sign_at(self, row: int) -> Optional[SignDefinition]:
        if 0 <= row < len(self._signs):
            return self._signs[row]
        return None

    def row_for_code(self, code: str) -> int:
        return self._code_to_row.get(code, -1)

    def notify_code_changed(self, code: str):
        row = self._code_to_row.get(code, -1)
        if row >= 0:
            idx = self.index(row, 0)
            self.dataChanged.emit(idx, idx)


class SignCardDelegate(QStyledItemDelegate):
    """Custom painted card delegate — only renders cards currently visible in the viewport."""

    CARD_W = 128
    CARD_H = 146

    _PALETTES = {
        "dark": {
            "bg": QColor("#1B1F2E"),
            "border": QColor("#2A3047"),
            "hover_bg": QColor("#22273B"),
            "hover_border": QColor("#6366F1"),
            "sel_bg": QColor("#262A45"),
            "sel_border": QColor("#7C7EFF"),
            "code": QColor("#FFFFFF"),
            "name": QColor("#94A3B8"),
            "badge_vdot": (QColor("#4A2511"), QColor("#FDBA74")),
            "badge_11th": (QColor("#123B2B"), QColor("#6EE7B7")),
            "badge_mutcd": (QColor("#1E3A5F"), QColor("#7DD3FC")),
        },
        "light": {
            "bg": QColor("#FFFFFF"),
            "border": QColor("#E2E8F0"),
            "hover_bg": QColor("#F8FAFC"),
            "hover_border": QColor("#4F46E5"),
            "sel_bg": QColor("#EEF2FF"),
            "sel_border": QColor("#4F46E5"),
            "code": QColor("#0F172A"),
            "name": QColor("#475569"),
            "badge_vdot": (QColor("#FFEDD5"), QColor("#C2410C")),
            "badge_11th": (QColor("#D1FAE5"), QColor("#047857")),
            "badge_mutcd": (QColor("#DBEAFE"), QColor("#1D4ED8")),
        },
    }

    def __init__(self, favorites_ref: Set[str], parent=None):
        super().__init__(parent)
        self._favorites = favorites_ref
        self._theme = "dark"
        self._use_clearview = False
        self._selected_code: Optional[str] = None

        self._font_badge = QFont("Segoe UI", 7)
        self._font_badge.setPixelSize(9)
        self._font_badge.setBold(True)
        self._font_star = QFont("Segoe UI", 10)
        self._font_star.setPixelSize(13)
        self._font_code = QFont("Segoe UI", 8)
        self._font_code.setPixelSize(11)
        self._font_code.setBold(True)
        self._font_name = QFont("Segoe UI", 7)
        self._font_name.setPixelSize(9)
        self._fm_badge = QFontMetrics(self._font_badge)
        self._fm_name = QFontMetrics(self._font_name)
        self._col_fav_on = QColor("#FBBF24")
        self._col_fav_off = QColor("#64748B")

    def set_theme(self, theme: str):
        self._theme = theme if theme in self._PALETTES else "dark"

    def set_use_clearview(self, use_cv: bool):
        self._use_clearview = bool(use_cv)

    def set_selected_code(self, code: Optional[str]):
        self._selected_code = code

    @classmethod
    def card_rect(cls, item_rect: QRect) -> QRect:
        x = item_rect.x() + (item_rect.width() - cls.CARD_W) // 2
        y = item_rect.y() + (item_rect.height() - cls.CARD_H) // 2
        return QRect(x, y, cls.CARD_W, cls.CARD_H)

    @classmethod
    def star_hit_rect(cls, item_rect: QRect) -> QRect:
        cr = cls.card_rect(item_rect)
        return QRect(cr.right() - 28, cr.top(), 28, 26)

    def sizeHint(self, option, index) -> QSize:
        return QSize(self.CARD_W, self.CARD_H)

    def paint(self, painter: QPainter, option, index):
        sign: Optional[SignDefinition] = index.data(Qt.UserRole)
        if sign is None:
            return

        pal = self._PALETTES[self._theme]
        is_sel = (sign.code == self._selected_code)
        is_hover = bool(option.state & QStyle.State_MouseOver)
        is_fav = sign.code in self._favorites

        cr = self.card_rect(option.rect)

        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)

        # Card background & border
        if is_sel:
            bg, border, bw = pal["sel_bg"], pal["sel_border"], 2.0
        elif is_hover:
            bg, border, bw = pal["hover_bg"], pal["hover_border"], 1.0
        else:
            bg, border, bw = pal["bg"], pal["border"], 1.0

        card_rf = QRectF(cr).adjusted(bw * 0.5, bw * 0.5, -bw * 0.5, -bw * 0.5)
        painter.setBrush(QBrush(bg))
        painter.setPen(QPen(border, bw))
        painter.drawRoundedRect(card_rf, 10.0, 10.0)

        # Top-left standard badge
        if sign.standard == "VDOT VWAPM":
            b_txt = "VDOT"
            b_bg, b_fg = pal["badge_vdot"]
        elif sign.edition == "11th Ed. New":
            b_txt = "11TH ED"
            b_bg, b_fg = pal["badge_11th"]
        else:
            b_txt = "MUTCD"
            b_bg, b_fg = pal["badge_mutcd"]

        bw_px = self._fm_badge.horizontalAdvance(b_txt) + 10
        badge_rect = QRectF(cr.left() + 6, cr.top() + 5, bw_px, 15)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QBrush(b_bg))
        painter.drawRoundedRect(badge_rect, 4.0, 4.0)
        painter.setFont(self._font_badge)
        painter.setPen(b_fg)
        painter.drawText(badge_rect, Qt.AlignCenter, b_txt)

        # Top-right favorite star
        star_rect = QRectF(cr.right() - 24, cr.top() + 2, 20, 20)
        painter.setFont(self._font_star)
        painter.setPen(self._col_fav_on if is_fav else self._col_fav_off)
        painter.drawText(star_rect, Qt.AlignCenter, "★" if is_fav else "☆")

        # Sign graphic thumbnail (lazily rendered & cached in _PIXMAP_CACHE)
        pm = render_sign_pixmap(sign, 76, 76, use_clearview=self._use_clearview)
        px = cr.left() + (cr.width() - pm.width()) // 2
        py = cr.top() + 24 + (78 - pm.height()) // 2
        painter.drawPixmap(px, py, pm)

        # Sign code
        code_rect = QRectF(cr.left() + 6, cr.top() + 105, cr.width() - 12, 16)
        painter.setFont(self._font_code)
        painter.setPen(pal["code"])
        painter.drawText(code_rect, Qt.AlignCenter, sign.code)

        # Elided sign name
        name_rect = QRectF(cr.left() + 6, cr.top() + 123, cr.width() - 12, 16)
        painter.setFont(self._font_name)
        painter.setPen(pal["name"])
        elided = self._fm_name.elidedText(sign.name, Qt.ElideRight, cr.width() - 12)
        painter.drawText(name_rect, Qt.AlignCenter, elided)

        painter.restore()


class SignGridView(QListView):
    """Virtualized IconMode sign card grid with instant reflow and star hit-testing."""

    sign_clicked = pyqtSignal(object)
    sign_double_clicked = pyqtSignal(object)
    favorite_toggled = pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setViewMode(QListView.IconMode)
        self.setResizeMode(QListView.Adjust)
        self.setMovement(QListView.Static)
        self.setLayoutMode(QListView.SinglePass)
        self.setUniformItemSizes(True)
        self.setWrapping(True)
        self.setSpacing(5)
        self.setGridSize(QSize(138, 156))
        self.setMouseTracking(True)
        self.setSelectionMode(QListView.SingleSelection)
        self.setVerticalScrollMode(QListView.ScrollPerPixel)
        self.verticalScrollBar().setSingleStep(40)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOn)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setFrameShape(QFrame.NoFrame)
        self.setCursor(Qt.PointingHandCursor)
        self.setStyleSheet(
            "QListView { background: transparent; border: none; outline: none; }"
            "QListView::item { background: transparent; border: none; }"
        )

    def wheelEvent(self, ev):
        delta = ev.angleDelta().y()
        if delta != 0:
            sb = self.verticalScrollBar()
            step = int(-delta / 120.0 * 110)
            sb.setValue(sb.value() + step)
            ev.accept()
            return
        super().wheelEvent(ev)

    def mousePressEvent(self, ev):
        if ev.button() == Qt.LeftButton:
            idx = self.indexAt(ev.pos())
            if idx.isValid():
                sign = idx.data(Qt.UserRole)
                if sign is not None:
                    if SignCardDelegate.star_hit_rect(self.visualRect(idx)).contains(ev.pos()):
                        self.favorite_toggled.emit(sign.code)
                        ev.accept()
                        return
                    self.sign_clicked.emit(sign)
        super().mousePressEvent(ev)

    def mouseDoubleClickEvent(self, ev):
        if ev.button() == Qt.LeftButton:
            idx = self.indexAt(ev.pos())
            if idx.isValid():
                sign = idx.data(Qt.UserRole)
                if sign is not None:
                    if SignCardDelegate.star_hit_rect(self.visualRect(idx)).contains(ev.pos()):
                        ev.accept()
                        return
                    self.sign_double_clicked.emit(sign)
        super().mouseDoubleClickEvent(ev)


class SignLibraryWindow(QMainWindow):
    """Main modern Sign Library window for MicroStation 2026."""

    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"Sign Library — MUTCD & VDOT VWAPM  |  {APP_CREDIT}")
        self.setMinimumSize(680, 500)
        w, h = self._load_window_size()
        self.resize(w, h)

        self.all_signs: List[SignDefinition] = build_sign_catalog()
        self.filtered_signs: List[SignDefinition] = list(self.all_signs)
        self.selected_sign: Optional[SignDefinition] = self.all_signs[0] if self.all_signs else None
        self.favorites: Set[str] = self._load_favorites()
        self.theme: str = self._load_theme()
        self.current_category: str = "All"
        self.session_placed: List[Dict] = []

        self._search_timer = QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.setInterval(75)
        self._search_timer.timeout.connect(self._apply_filters)

        self._build_ui()
        self._apply_theme(self.theme)
        self._apply_filters()
        if self.selected_sign:
            self._select_sign(self.selected_sign)
        self._refresh_manifest()

    # ------------------------------------------------------------------
    # Theme & Favorites persistence
    # ------------------------------------------------------------------
    def _load_window_size(self) -> Tuple[int, int]:
        try:
            if os.path.isfile(SETTINGS_PATH):
                with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
                    data = json.load(f)
                w = int(data.get("window_width", 1160))
                h = int(data.get("window_height", 760))
                return max(680, w), max(500, h)
        except Exception:
            pass
        return 1160, 760

    def _save_window_size(self):
        try:
            if self.isMaximized() or self.isMinimized():
                return
            data = {}
            if os.path.isfile(SETTINGS_PATH):
                with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
                    data = json.load(f)
            data["window_width"] = self.width()
            data["window_height"] = self.height()
            with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2)
        except Exception:
            pass

    def closeEvent(self, event):
        self._save_window_size()
        super().closeEvent(event)

    def _load_theme(self) -> str:
        try:
            if os.path.isfile(SETTINGS_PATH):
                with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
                    t = json.load(f).get("theme", "dark")
                    if t in THEMES:
                        return t
        except Exception:
            pass
        return "dark"

    def _save_theme(self):
        try:
            data = {}
            if os.path.isfile(SETTINGS_PATH):
                with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
                    data = json.load(f)
            data["theme"] = self.theme
            with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2)
        except Exception:
            pass

    def _apply_theme(self, theme: str):
        self.theme = theme if theme in THEMES else "dark"
        app = QApplication.instance()
        if app is not None:
            app.setStyleSheet(THEMES[self.theme])
        else:
            self.setStyleSheet(THEMES[self.theme])
        if hasattr(self, "theme_btn"):
            self.theme_btn.setText("☀ Light" if self.theme == "dark" else "🌙 Dark")
            self.theme_btn.setToolTip(
                "Switch to Light Mode" if self.theme == "dark" else "Switch to Dark Mode"
            )
        if hasattr(self, "grid_delegate"):
            self.grid_delegate.set_theme(self.theme)
            self.grid_view.viewport().update()

    def _toggle_theme(self):
        self._apply_theme("light" if self.theme == "dark" else "dark")
        self._save_theme()
    def _load_favorites(self) -> Set[str]:
        try:
            if os.path.isfile(FAVORITES_PATH):
                with open(FAVORITES_PATH, "r", encoding="utf-8") as f:
                    return set(json.load(f))
        except Exception:
            pass
        return {"R1-1", "W20-1", "W20-7", "W11-10", "R2-V1", "W20-V26"}

    def _save_favorites(self):
        try:
            with open(FAVORITES_PATH, "w", encoding="utf-8") as f:
                json.dump(sorted(self.favorites), f, indent=2)
        except Exception:
            pass

    def _toggle_favorite(self, code: str):
        if code in self.favorites:
            self.favorites.remove(code)
        else:
            self.favorites.add(code)
        self._save_favorites()
        if hasattr(self, "fav_filter_btn") and self.fav_filter_btn.isChecked():
            self._apply_filters()
        elif hasattr(self, "grid_model"):
            self.grid_model.notify_code_changed(code)

    # ------------------------------------------------------------------
    # UI Construction
    # ------------------------------------------------------------------
    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # ---- Top Header Bar ----
        header = QFrame()
        header.setObjectName("HeaderBar")
        header.setFixedHeight(64)
        hlay = QHBoxLayout(header)
        hlay.setContentsMargins(14, 8, 14, 8)
        hlay.setSpacing(10)

        # Embedded VDOT Logo Badge (crisp in both Dark & Light modes)
        vdot_pm = QPixmap()
        if vdot_pm.loadFromData(base64.b64decode(VDOT_LOGO_PNG), "PNG"):
            logo_lbl = QLabel()
            logo_lbl.setPixmap(vdot_pm.scaledToHeight(34, Qt.SmoothTransformation))
            logo_lbl.setStyleSheet(
                "background-color: #FFFFFF; border-radius: 6px; padding: 4px 8px;"
            )
            logo_lbl.setToolTip("Virginia Department of Transportation (VDOT)")
            hlay.addWidget(logo_lbl)

        title_col = QVBoxLayout()
        title_col.setContentsMargins(0, 0, 0, 0)
        title_col.setSpacing(1)
        title = QLabel("Sign Library")
        title.setObjectName("TitleLabel")
        title_col.addWidget(title)
        credit_lbl = QLabel(APP_CREDIT)
        credit_lbl.setObjectName("MutedLabel")
        credit_lbl.setStyleSheet("font-size: 10px;")
        title_col.addWidget(credit_lbl)
        hlay.addLayout(title_col)

        status_badge = QLabel("● MicroStation Active" if HAS_MICROSTATION else "● Standalone Preview")
        status_badge.setObjectName("StatusBadgeConnected" if HAS_MICROSTATION else "StatusBadgePreview")
        hlay.addWidget(status_badge)

        hlay.addSpacing(6)

        # Standard Switcher (MUTCD / VDOT VWAPM / All)
        self.std_combo = QComboBox()
        self.std_combo.addItems(STANDARDS_ORDER)
        self.std_combo.setMinimumWidth(145)
        self.std_combo.setToolTip("Filter by Standard (MUTCD / VDOT VWAPM)")
        self.std_combo.currentTextChanged.connect(self._apply_filters)
        hlay.addWidget(self.std_combo)

        # Category Dropdown
        self.cat_combo = QComboBox()
        self.cat_combo.addItems(CATEGORIES_ORDER)
        self.cat_combo.setMinimumWidth(185)
        self.cat_combo.setMaxVisibleItems(16)
        self.cat_combo.setToolTip("Filter by Sign Category")
        self.cat_combo.currentTextChanged.connect(self._set_category)
        hlay.addWidget(self.cat_combo)

        # Live Search Bar (debounced for smooth typing)
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("Search signs by code, name, legend, or VWAPM section (e.g. W20-1, R2-V1, flagger)...")
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(lambda _txt: self._search_timer.start())
        hlay.addWidget(self.search_edit, 1)

        # Favorites Filter
        self.fav_filter_btn = QPushButton("★ Favorites")
        self.fav_filter_btn.setCheckable(True)
        self.fav_filter_btn.toggled.connect(self._apply_filters)
        hlay.addWidget(self.fav_filter_btn)

        # Reference Charts Viewer
        charts_btn = QPushButton("Reference Charts")
        charts_btn.clicked.connect(self._open_reference_charts)
        hlay.addWidget(charts_btn)

        # Light / Dark Theme Toggle
        self.theme_btn = QPushButton("☀ Light" if self.theme == "dark" else "🌙 Dark")
        self.theme_btn.clicked.connect(self._toggle_theme)
        hlay.addWidget(self.theme_btn)

        root.addWidget(header)

        # VDOT orange accent bar
        vdot_bar = QFrame()
        vdot_bar.setFixedHeight(3)
        vdot_bar.setStyleSheet("background-color: #F58025;")
        root.addWidget(vdot_bar)

        # ---- Main Splitter: Left Sign Grid + Right Inspector ----
        self.splitter = QSplitter(Qt.Horizontal)
        self.splitter.setHandleWidth(6)
        self.splitter.setChildrenCollapsible(False)
        root.addWidget(self.splitter, 1)

        # Left pane: count bar + virtualized scrollable grid
        left_pane = QWidget()
        left_pane.setMinimumWidth(280)
        left_lay = QVBoxLayout(left_pane)
        left_lay.setContentsMargins(12, 8, 12, 8)
        left_lay.setSpacing(6)

        self.count_lbl = QLabel("Showing 0 signs")
        self.count_lbl.setObjectName("MutedLabel")
        left_lay.addWidget(self.count_lbl)

        self.grid_model = SignGridModel(self)
        self.grid_delegate = SignCardDelegate(self.favorites, self)
        self.grid_delegate.set_theme(self.theme)
        self.grid_view = SignGridView(self)
        self.grid_view.setModel(self.grid_model)
        self.grid_view.setItemDelegate(self.grid_delegate)
        self.grid_view.sign_clicked.connect(self._select_sign)
        self.grid_view.sign_double_clicked.connect(self._on_card_double_click)
        self.grid_view.favorite_toggled.connect(self._toggle_favorite)
        left_lay.addWidget(self.grid_view, 1)

        self.splitter.addWidget(left_pane)

        # Right pane: Properties + Manifest tabs (RapidOnline-inspired)
        inspector = QFrame()
        inspector.setObjectName("InspectorPanel")
        inspector.setMinimumWidth(300)
        insp_lay = QVBoxLayout(inspector)
        insp_lay.setContentsMargins(0, 0, 0, 0)

        self.right_tabs = QTabWidget()
        self.right_tabs.setDocumentMode(True)
        self.right_tabs.setUsesScrollButtons(False)
        self.right_tabs.tabBar().setExpanding(True)
        insp_lay.addWidget(self.right_tabs)

        # --- Tab 1: Properties & Place ---
        prop_scroll = QScrollArea()
        prop_scroll.setWidgetResizable(True)
        prop_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOn)
        prop_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        prop_scroll.verticalScrollBar().setSingleStep(32)
        prop_widget = QWidget()
        prop_widget.setMinimumWidth(0)
        pl = QVBoxLayout(prop_widget)
        pl.setContentsMargins(14, 12, 14, 14)
        pl.setSpacing(10)

        # Large preview card
        preview_box = QFrame()
        preview_box.setObjectName("PreviewBox")
        pbl = QVBoxLayout(preview_box)
        pbl.setContentsMargins(10, 10, 10, 10)
        self.preview_img = QLabel()
        self.preview_img.setAlignment(Qt.AlignCenter)
        self.preview_img.setFixedHeight(150)
        pbl.addWidget(self.preview_img)

        self.preview_meta = QLabel("")
        self.preview_meta.setObjectName("MutedLabel")
        self.preview_meta.setAlignment(Qt.AlignCenter)
        self.preview_meta.setWordWrap(True)
        pbl.addWidget(self.preview_meta)
        pl.addWidget(preview_box)

        # Sign Properties section (matches RapidOnline Properties panel)
        sec1 = QLabel("Sign Properties")
        sec1.setObjectName("SectionHeader")
        pl.addWidget(sec1)

        form1 = QGridLayout()
        form1.setSpacing(6)
        form1.addWidget(QLabel("Code"), 0, 0)
        self.prop_code = QLineEdit()
        form1.addWidget(self.prop_code, 0, 1)

        form1.addWidget(QLabel("Description"), 1, 0)
        self.prop_desc = QLineEdit()
        form1.addWidget(self.prop_desc, 1, 1)

        form1.addWidget(QLabel("Custom Legend"), 2, 0)
        self.prop_legend = QLineEdit()
        self.prop_legend.setPlaceholderText("Optional text override (use \\n for lines)")
        self.prop_legend.textChanged.connect(self._update_large_preview)
        form1.addWidget(self.prop_legend, 2, 1)
        pl.addLayout(form1)

        # MUTCD Sign Size (Conventional Road / Minimum / Oversized)
        sec_sz = QLabel("MUTCD Sign Size")
        sec_sz.setObjectName("SectionHeader")
        pl.addWidget(sec_sz)

        self._mutcd_size_class = MUTCD_SIZE_CLASS_CONV
        sz_row = QHBoxLayout()
        sz_row.setSpacing(4)
        self.sz_conv_btn = QPushButton("Conv. Road")
        self.sz_conv_btn.setCheckable(True)
        self.sz_conv_btn.setChecked(True)
        self.sz_conv_btn.setToolTip("MUTCD Conventional Road standard sign size")
        self.sz_conv_btn.clicked.connect(lambda: self._select_mutcd_size(MUTCD_SIZE_CLASS_CONV))

        self.sz_min_btn = QPushButton("Minimum")
        self.sz_min_btn.setCheckable(True)
        self.sz_min_btn.setChecked(False)
        self.sz_min_btn.setToolTip("MUTCD Minimum sign size (low-speed / constrained roadways)")
        self.sz_min_btn.clicked.connect(lambda: self._select_mutcd_size(MUTCD_SIZE_CLASS_MIN))

        self.sz_over_btn = QPushButton("Oversized")
        self.sz_over_btn.setCheckable(True)
        self.sz_over_btn.setChecked(False)
        self.sz_over_btn.setToolTip("MUTCD Oversized sign size (high-speed / multi-lane / expressway)")
        self.sz_over_btn.clicked.connect(lambda: self._select_mutcd_size(MUTCD_SIZE_CLASS_OVER))

        for _b in (self.sz_conv_btn, self.sz_min_btn, self.sz_over_btn):
            _b.setMinimumWidth(0)
            _b.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        sz_row.addWidget(self.sz_conv_btn)
        sz_row.addWidget(self.sz_min_btn)
        sz_row.addWidget(self.sz_over_btn)
        pl.addLayout(sz_row)

        self.mutcd_size_lbl = QLabel("")
        self.mutcd_size_lbl.setObjectName("MutedLabel")
        self.mutcd_size_lbl.setWordWrap(True)
        pl.addWidget(self.mutcd_size_lbl)

        # Manifest / Legend options (matches RapidOnline Manifest section)
        sec2 = QLabel("Manifest & Legend")
        sec2.setObjectName("SectionHeader")
        pl.addWidget(sec2)

        self.chk_manifest = QCheckBox("Show in manifest")
        self.chk_manifest.setChecked(True)
        self.chk_legend = QCheckBox("Show in legend")
        self.chk_legend.setChecked(False)
        pl.addWidget(self.chk_manifest)
        pl.addWidget(self.chk_legend)

        form2 = QGridLayout()
        form2.setSpacing(6)
        form2.addWidget(QLabel("Entry name"), 0, 0)
        self.entry_mode_combo = QComboBox()
        self.entry_mode_combo.addItems(["Auto", "Custom"])
        self.entry_mode_combo.currentTextChanged.connect(self._on_entry_mode_changed)
        form2.addWidget(self.entry_mode_combo, 0, 1)

        form2.addWidget(QLabel("Custom name"), 1, 0)
        self.prop_custom_name = QLineEdit()
        self.prop_custom_name.setEnabled(False)
        form2.addWidget(self.prop_custom_name, 1, 1)
        pl.addLayout(form2)

        # Placement Controls (Units, VDOT Sheet Scale, Custom Scale, Rotation)
        sec3 = QLabel("MicroStation Placement")
        sec3.setObjectName("SectionHeader")
        pl.addWidget(sec3)

        form3 = QGridLayout()
        form3.setSpacing(6)
        form3.addWidget(QLabel("Master Units"), 0, 0)
        self.unit_combo = QComboBox()
        self.unit_combo.addItems(["feet", "meters", "inches"])
        form3.addWidget(self.unit_combo, 0, 1)

        form3.addWidget(QLabel("VDOT Sheet Scale"), 1, 0)
        self.sheet_scale_combo = QComboBox()
        self.sheet_scale_combo.addItems([
            "1:1 (Full Size)",
            'VDOT 25 Scale (1" = 25\')',
            'VDOT 50 Scale (1" = 50\')',
            'VDOT 100 Scale (1" = 100\')',
            "Custom Scale",
        ])
        self.sheet_scale_combo.currentTextChanged.connect(self._on_sheet_scale_changed)
        form3.addWidget(self.sheet_scale_combo, 1, 1)

        form3.addWidget(QLabel("Scale Factor"), 2, 0)
        self.scale_spin = QDoubleSpinBox()
        self.scale_spin.setRange(0.1, 500.0)
        self.scale_spin.setDecimals(2)
        self.scale_spin.setSingleStep(0.25)
        self.scale_spin.setValue(1.0)
        self.scale_spin.valueChanged.connect(self._on_scale_spin_changed)
        form3.addWidget(self.scale_spin, 2, 1)

        form3.addWidget(QLabel("Rotation (°)"), 3, 0)
        self.rot_spin = QDoubleSpinBox()
        self.rot_spin.setRange(-360.0, 360.0)
        self.rot_spin.setSingleStep(15.0)
        self.rot_spin.setValue(0.0)
        form3.addWidget(self.rot_spin, 3, 1)
        pl.addLayout(form3)

        # Quick VDOT Sheet Scale presets (25, 50, 100 scale)
        sec_sheet_sizes = QLabel("VDOT Sheet Sizes")
        sec_sheet_sizes.setObjectName("SectionHeader")
        pl.addWidget(sec_sheet_sizes)

        scale_row = QHBoxLayout()
        for lbl, combo_txt in (
            ("1:1", "1:1 (Full Size)"),
            ('1"=25\'', 'VDOT 25 Scale (1" = 25\')'),
            ('1"=50\'', 'VDOT 50 Scale (1" = 50\')'),
            ('1"=100\'', 'VDOT 100 Scale (1" = 100\')'),
        ):
            sb = QPushButton(lbl)
            sb.setMinimumWidth(0)
            sb.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
            sb.setToolTip(f"Set VDOT plan sheet scale to {combo_txt}")
            sb.clicked.connect(lambda checked, t=combo_txt: self.sheet_scale_combo.setCurrentText(t))
            scale_row.addWidget(sb)
        pl.addLayout(scale_row)

        self.scale_info_lbl = QLabel("")
        self.scale_info_lbl.setObjectName("MutedLabel")
        self.scale_info_lbl.setWordWrap(True)
        pl.addWidget(self.scale_info_lbl)

        self.chk_clearview = QCheckBox("Use ClearviewHwy 5-W (IA-5 Guide Signs Only)")
        self.chk_clearview.setToolTip(
            "MUTCD IA-5: Permitted only on positive-contrast Guide signs (white on green/blue/brown).\n"
            "Strictly prohibited on Regulatory, Warning, School, Work Zone, and Route Shield signs."
        )
        self.chk_clearview.setChecked(False)
        self.chk_clearview.toggled.connect(self._on_clearview_toggled)
        pl.addWidget(self.chk_clearview)

        # Quick rotation presets
        rot_row = QHBoxLayout()
        for deg in (0, 90, 180, 270):
            rb = QPushButton(f"{deg}°")
            rb.clicked.connect(lambda checked, d=deg: self.rot_spin.setValue(float(d)))
            rot_row.addWidget(rb)
        pl.addLayout(rot_row)

        # Traffic Engineering Signing Levels (TED)
        sec_ted = QLabel("Traffic Engineering Signing Levels (TED)")
        sec_ted.setObjectName("SectionHeader")
        pl.addWidget(sec_ted)

        self._ted_level_token = TED_LEVEL_PROPOSED
        self._ted_sign_status = "Proposed"

        ted_row = QHBoxLayout()
        self.ted_prop_btn = QPushButton("Proposed\n(TRAF_GN_DES_SI)")
        self.ted_prop_btn.setCheckable(True)
        self.ted_prop_btn.setChecked(True)
        self.ted_prop_btn.setMinimumWidth(0)
        self.ted_prop_btn.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        self.ted_prop_btn.setToolTip(
            "Proposed / General Signing Design — places signs on level containing TRAF_GN_DES_SI"
        )
        self.ted_prop_btn.clicked.connect(lambda: self._select_ted_level(TED_LEVEL_PROPOSED, "Proposed"))

        self.ted_exist_btn = QPushButton("Existing\n(TRAF_EX_DES_SI)")
        self.ted_exist_btn.setCheckable(True)
        self.ted_exist_btn.setChecked(False)
        self.ted_exist_btn.setMinimumWidth(0)
        self.ted_exist_btn.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        self.ted_exist_btn.setToolTip(
            "Existing Signing — places signs on level containing TRAF_EX_DES_SI"
        )
        self.ted_exist_btn.clicked.connect(lambda: self._select_ted_level(TED_LEVEL_EXISTING, "Existing"))
        ted_row.addWidget(self.ted_prop_btn)
        ted_row.addWidget(self.ted_exist_btn)
        pl.addLayout(ted_row)

        self.ted_apply_btn = QPushButton("Put Selected on TED Level (TRAF_GN_DES_SI)")
        self.ted_apply_btn.setToolTip(
            "Sets the active MicroStation level and moves any currently selected sign(s) onto the chosen TED signing level."
        )
        self.ted_apply_btn.clicked.connect(self._apply_ted_level_to_selected)
        pl.addWidget(self.ted_apply_btn)

        # Primary Place Button
        self.place_btn = QPushButton("Place Sign in DGN  (Click in View)")
        self.place_btn.setObjectName("PrimaryPlaceBtn")
        self.place_btn.clicked.connect(self._start_placement_tool)
        pl.addWidget(self.place_btn)

        # Prevent combos/spinboxes inside Properties from hijacking scroll-wheel events
        for _w in (
            self.entry_mode_combo,
            self.unit_combo,
            self.sheet_scale_combo,
            self.scale_spin,
            self.rot_spin,
        ):
            _w.setFocusPolicy(Qt.StrongFocus)
            _w.wheelEvent = lambda ev, _obj=_w: ev.ignore()

        pl.addStretch()
        prop_scroll.setWidget(prop_widget)
        self.right_tabs.addTab(prop_scroll, "Properties")

        # --- Tab 2: Manifest ---
        man_widget = QWidget()
        ml = QVBoxLayout(man_widget)
        ml.setContentsMargins(10, 10, 10, 10)
        ml.setSpacing(8)

        btn_row = QHBoxLayout()
        scan_btn = QPushButton("Scan DGN")
        scan_btn.clicked.connect(self._refresh_manifest)
        place_sched_btn = QPushButton("Place Table")
        place_sched_btn.clicked.connect(self._place_manifest_table)
        export_btn = QPushButton("Export CSV")
        export_btn.clicked.connect(self._export_manifest_csv)
        self.clear_manifest_btn = QPushButton("Clear")
        self.clear_manifest_btn.setToolTip("Clear the manifest list (does not delete signs in the DGN)")
        self.clear_manifest_btn.clicked.connect(self._clear_manifest)
        btn_row.addWidget(scan_btn)
        btn_row.addWidget(place_sched_btn)
        btn_row.addWidget(export_btn)
        btn_row.addWidget(self.clear_manifest_btn)
        ml.addLayout(btn_row)

        self.manifest_table = QTableWidget(0, 6)
        self.manifest_table.setHorizontalHeaderLabels(["Sign", "Code", "Size", "Qty", "Standard", "Description"])
        self.manifest_table.setIconSize(QSize(34, 34))
        self.manifest_table.verticalHeader().setDefaultSectionSize(42)
        self.manifest_table.setColumnWidth(0, 44)
        self.manifest_table.setColumnWidth(1, 66)
        self.manifest_table.setColumnWidth(2, 68)
        self.manifest_table.setColumnWidth(3, 38)
        self.manifest_table.setColumnWidth(4, 68)
        self.manifest_table.horizontalHeader().setSectionResizeMode(5, QHeaderView.Stretch)
        self.manifest_table.setAlternatingRowColors(True)
        self.manifest_table.setSelectionBehavior(QTableWidget.SelectRows)
        self.manifest_table.setEditTriggers(QTableWidget.NoEditTriggers)
        ml.addWidget(self.manifest_table, 1)

        self.manifest_total_lbl = QLabel("Total Signs: 0  (0 sign types)")
        self.manifest_total_lbl.setStyleSheet("font-weight: 700; padding: 4px 2px;")
        ml.addWidget(self.manifest_total_lbl)

        sel_btn = QPushButton("Select Highlighted Signs in DGN")
        sel_btn.clicked.connect(self._select_manifest_row_in_dgn)
        ml.addWidget(sel_btn)

        self.right_tabs.addTab(man_widget, "Manifest")

        self.splitter.addWidget(inspector)
        self.splitter.setStretchFactor(0, 3)
        self.splitter.setStretchFactor(1, 2)
        self.splitter.setSizes([720, 440])

        # Status bar
        self.statusBar().showMessage(
            "Ready — Select a sign or double-click any card to place it interactively in MicroStation."
        )

    # ------------------------------------------------------------------
    # Filtering & Grid Rendering
    # ------------------------------------------------------------------
    def _set_category(self, category: str):
        self.current_category = category
        self._apply_filters()

    def _apply_filters(self):
        std = self.std_combo.currentText()
        query = self.search_edit.text().strip()
        only_favs = self.fav_filter_btn.isChecked()

        matched: List[SignDefinition] = []
        for s in self.all_signs:
            if std == "MUTCD 11th Ed. (New)":
                if s.edition != "11th Ed. New":
                    continue
            elif std != "All Standards" and s.standard != std:
                continue
            if self.current_category != "All" and s.category != self.current_category:
                continue
            if only_favs and s.code not in self.favorites:
                continue
            if not s.matches(query):
                continue
            matched.append(s)

        self.filtered_signs = matched
        self.count_lbl.setText(f"Showing {len(matched)} of {len(self.all_signs)} signs")
        self._rebuild_grid()

    def _rebuild_grid(self):
        use_cv = self.chk_clearview.isChecked() if hasattr(self, "chk_clearview") else False
        self.grid_delegate.set_use_clearview(use_cv)
        self.grid_delegate.set_selected_code(self.selected_sign.code if self.selected_sign else None)
        self.grid_model.set_signs(self.filtered_signs)

    # ------------------------------------------------------------------
    # Selection & Properties Inspector
    # ------------------------------------------------------------------
    def _select_sign(self, sign: SignDefinition):
        old_code = self.selected_sign.code if self.selected_sign else None
        self.selected_sign = sign
        self.grid_delegate.set_selected_code(sign.code)
        if old_code and old_code != sign.code:
            self.grid_model.notify_code_changed(old_code)
        self.grid_model.notify_code_changed(sign.code)

        self.prop_code.setText(sign.code)
        self.prop_desc.setText(sign.name)
        self.prop_legend.blockSignals(True)
        self.prop_legend.setText("")
        self.prop_legend.blockSignals(False)
        # Always reset Entry name to Auto when switching signs so a custom name
        # from one sign never accidentally stamps onto another sign.
        self.entry_mode_combo.blockSignals(True)
        self.entry_mode_combo.setCurrentText("Auto")
        self.entry_mode_combo.blockSignals(False)
        self.prop_custom_name.setEnabled(False)
        self.prop_custom_name.setText(sign.code)

        self._update_large_preview()
        self.statusBar().showMessage(f"Selected: {sign.code} — {sign.name} ({sign.standard}, {sign.size_label})")

    def _on_card_double_click(self, sign: SignDefinition):
        self._select_sign(sign)
        self._start_placement_tool()

    def _on_clearview_toggled(self, checked: bool):
        _PIXMAP_CACHE.clear()
        self.grid_delegate.set_use_clearview(checked)
        self._update_large_preview()
        self.grid_view.viewport().update()

    def _get_effective_sign(self) -> Optional[SignDefinition]:
        if not self.selected_sign:
            return None
        return sign_with_mutcd_size(self.selected_sign, getattr(self, "_mutcd_size_class", MUTCD_SIZE_CLASS_CONV))

    def _select_mutcd_size(self, size_class: str):
        self._mutcd_size_class = size_class
        self.sz_conv_btn.setChecked(size_class == MUTCD_SIZE_CLASS_CONV)
        self.sz_min_btn.setChecked(size_class == MUTCD_SIZE_CLASS_MIN)
        self.sz_over_btn.setChecked(size_class == MUTCD_SIZE_CLASS_OVER)
        self._update_large_preview()
        eff = self._get_effective_sign()
        if eff:
            ref = get_mutcd_size_table_ref(self.selected_sign)
            self.statusBar().showMessage(
                f"MUTCD Size: {size_class} — {eff.size_label} ({eff.code}, MUTCD {ref})"
            )

    def _update_large_preview(self):
        if not self.selected_sign:
            return
        base_s = self.selected_sign
        size_class = getattr(self, "_mutcd_size_class", MUTCD_SIZE_CLASS_CONV)
        sizes = get_mutcd_sign_sizes(base_s)
        s = sign_with_mutcd_size(base_s, size_class)
        use_cv = self.chk_clearview.isChecked()
        custom_txt = self.prop_legend.text().replace("\\n", "\n").strip()
        pm = render_sign_pixmap(s, 140, 140, custom_legend=custom_txt, use_clearview=use_cv)
        self.preview_img.setPixmap(pm)

        cw, ch = sizes[MUTCD_SIZE_CLASS_CONV]
        mw, mh = sizes[MUTCD_SIZE_CLASS_MIN]
        ow, oh = sizes[MUTCD_SIZE_CLASS_OVER]
        if hasattr(self, "sz_conv_btn"):
            self.sz_conv_btn.setText(f'Conv. Road\n{int(round(cw))}"×{int(round(ch))}"')
            self.sz_min_btn.setText(f'Minimum\n{int(round(mw))}"×{int(round(mh))}"')
            self.sz_over_btn.setText(f'Oversized\n{int(round(ow))}"×{int(round(oh))}"')
            ref = get_mutcd_size_table_ref(base_s)
            self.mutcd_size_lbl.setText(f"Active: {size_class} ({s.size_label}) • MUTCD {ref}")

        _, fspec, _, fnote = get_sign_font_spec(s, use_clearview=use_cv)
        parts = [f"<b>{s.code}</b> — {s.name}", f"{s.standard} • {s.category}"]
        parts.append(
            f'Conv: {int(round(cw))}"×{int(round(ch))}" | '
            f'Min: {int(round(mw))}"×{int(round(mh))}" | '
            f'Over: {int(round(ow))}"×{int(round(oh))}"'
        )
        parts.append(f"Font: <b>{fspec['label']}</b> ({fnote})")
        if s.section:
            parts.append(f"Ref: {s.section}")
        self.preview_meta.setText("<br>".join(parts))
        self._update_scale_info()

    def _on_sheet_scale_changed(self, text: str):
        # VDOT plan sheet scales: plots a 36" sign at 0.50" on full-size (0.25" half-size)
        # 1"=25' -> 25/6 = 4.17x (12.5' model), 1"=50' -> 50/6 = 8.33x (25' model), 1"=100' -> 100/6 = 16.67x (50' model)
        presets = {
            "1:1 (Full Size)": 1.0,
            'VDOT 25 Scale (1" = 25\')': round(25.0 / 6.0, 2),
            'VDOT 50 Scale (1" = 50\')': round(50.0 / 6.0, 2),
            'VDOT 100 Scale (1" = 100\')': round(100.0 / 6.0, 2),
        }
        if text in presets:
            self.scale_spin.blockSignals(True)
            self.scale_spin.setValue(presets[text])
            self.scale_spin.blockSignals(False)
        self._update_scale_info()

    def _on_scale_spin_changed(self, val: float):
        preset_vals = {
            1.0: "1:1 (Full Size)",
            round(25.0 / 6.0, 2): 'VDOT 25 Scale (1" = 25\')',
            round(50.0 / 6.0, 2): 'VDOT 50 Scale (1" = 50\')',
            round(100.0 / 6.0, 2): 'VDOT 100 Scale (1" = 100\')',
        }
        matched = None
        for pv, label in preset_vals.items():
            if abs(val - pv) < 0.015:
                matched = label
                break
        target = matched or "Custom Scale"
        if self.sheet_scale_combo.currentText() != target:
            self.sheet_scale_combo.blockSignals(True)
            self.sheet_scale_combo.setCurrentText(target)
            self.sheet_scale_combo.blockSignals(False)
        self._update_scale_info()

    def _update_scale_info(self):
        if not hasattr(self, "scale_info_lbl") or not self.selected_sign:
            return
        s = self._get_effective_sign()
        sf = self.scale_spin.value()
        mw_ft = (s.width_in / 12.0) * sf
        mh_ft = (s.height_in / 12.0) * sf
        mode = self.sheet_scale_combo.currentText()
        sheet_denom = 25.0 if "25 Scale" in mode else (50.0 if "50 Scale" in mode else (100.0 if "100 Scale" in mode else None))
        if sheet_denom:
            pw_in = mw_ft / sheet_denom
            ph_in = mh_ft / sheet_denom
            self.scale_info_lbl.setText(
                f"Model: {mw_ft:.1f}' × {mh_ft:.1f}'  |  Sheet (1\"={int(sheet_denom)}'): {pw_in:.2f}\" × {ph_in:.2f}\""
            )
        else:
            self.scale_info_lbl.setText(f"Model: {mw_ft:.2f}' × {mh_ft:.2f}'  (Scale {sf:.2f}×)")

    def _on_entry_mode_changed(self, mode: str):
        is_custom = (mode == "Custom")
        self.prop_custom_name.setEnabled(is_custom)
        if not is_custom and self.selected_sign:
            self.prop_custom_name.setText(self.selected_sign.code)

    def _select_ted_level(self, token: str, status: str):
        self._ted_level_token = token
        self._ted_sign_status = status
        self.ted_prop_btn.setChecked(token == TED_LEVEL_PROPOSED)
        self.ted_exist_btn.setChecked(token == TED_LEVEL_EXISTING)
        self.ted_apply_btn.setText(f"Put Selected on TED Level ({token})")
        if HAS_MICROSTATION:
            _, lvl_name = resolve_or_create_ted_level(token)
            try:
                PyCadInputQueue.SendKeyin(f'LV="{lvl_name}"')
            except Exception:
                pass
            self.statusBar().showMessage(f"TED Level set to {status}: {lvl_name}")
        else:
            self.statusBar().showMessage(f"TED Level set to {status}: {token}")

    def _apply_ted_level_to_selected(self):
        token = getattr(self, "_ted_level_token", TED_LEVEL_PROPOSED)
        status = getattr(self, "_ted_sign_status", "Proposed")
        if not HAS_MICROSTATION:
            self.statusBar().showMessage(
                f"[Preview Mode] Would assign selected elements to TED level {token} ({status})."
            )
            return
        cnt, lvl_name = assign_selected_to_ted_level(token)
        if cnt > 0:
            self.statusBar().showMessage(
                f"Moved {cnt} selected element(s) to TED {status} level: {lvl_name}"
            )
        else:
            self.statusBar().showMessage(
                f"Active TED {status} level set to {lvl_name} (select elements first to move them)."
            )

    def _get_placement_state(self) -> Dict:
        eff_sign = self._get_effective_sign()
        return {
            "sign": eff_sign,
            "size_class": getattr(self, "_mutcd_size_class", MUTCD_SIZE_CLASS_CONV),
            "code_override": self.prop_code.text().strip(),
            "description": self.prop_desc.text().strip(),
            "custom_legend": self.prop_legend.text().replace("\\n", "\n").strip(),
            "show_in_manifest": self.chk_manifest.isChecked(),
            "show_in_legend": self.chk_legend.isChecked(),
            "custom_name": self.prop_custom_name.text().strip() if self.entry_mode_combo.currentText() == "Custom" else "",
            "unit_mode": self.unit_combo.currentText(),
            "scale": self.scale_spin.value(),
            "sheet_scale": self.sheet_scale_combo.currentText(),
            "rotation": self.rot_spin.value(),
            "use_clearview": self.chk_clearview.isChecked(),
            "ted_level_token": getattr(self, "_ted_level_token", TED_LEVEL_PROPOSED),
            "sign_status": getattr(self, "_ted_sign_status", "Proposed"),
        }

    # ------------------------------------------------------------------
    # MicroStation Tool Actions
    # ------------------------------------------------------------------
    def _start_placement_tool(self):
        if not self.selected_sign:
            return
        if not HAS_MICROSTATION:
            # Record simulated placement in preview mode so manifest workflow can be tested
            st = self._get_placement_state()
            eff = st["sign"] or self.selected_sign
            self.session_placed.append({
                "element_id": len(self.session_placed) + 1,
                "Code": st["code_override"] or eff.code,
                "Description": st["description"] or eff.name,
                "Standard": eff.standard,
                "Category": eff.category,
                "Size": eff.size_label,
                "ShowInManifest": st["show_in_manifest"],
                "ShowInLegend": st["show_in_legend"],
                "CustomName": st["custom_name"] or eff.code,
            })
            self._refresh_manifest()
            self.statusBar().showMessage(
                f"[Preview Mode] Simulated placement of {self.selected_sign.code}. Run inside MicroStation 2026 to place in DGN."
            )
            return

        SignPlacementTool.InstallNewInstance(self._get_placement_state, self._on_sign_placed)
        self.statusBar().showMessage(
            f"Placement Active: {self.selected_sign.code} — Left-click in MicroStation view to place, Right-click to stop."
        )

    def _on_sign_placed(self, meta: Dict):
        self.session_placed.append(meta)
        self.statusBar().showMessage(f"Placed {meta.get('Code')} in active DGN model.")
        QTimer.singleShot(50, self._refresh_manifest)

    # ------------------------------------------------------------------
    # Manifest & Export
    # ------------------------------------------------------------------
    def _refresh_manifest(self):
        rows = scan_placed_signs() if HAS_MICROSTATION else list(self.session_placed)
        self._manifest_raw = rows

        grouped: Dict[str, Dict] = {}
        for r in rows:
            if not r.get("ShowInManifest", True):
                continue
            base_code = (r.get("Code") or "").strip()
            raw_custom = (r.get("CustomName") or "").strip()
            if raw_custom and raw_custom.upper() != base_code.upper() and _lookup_sign_definition(raw_custom) is not None:
                code = base_code
            else:
                code = raw_custom or base_code
            size_txt = (r.get("Size") or "").strip()
            if not size_txt:
                s_def = _lookup_sign_definition(base_code) or _lookup_sign_definition(code)
                if s_def is not None:
                    size_txt = f'{int(s_def.width_in)}"x{int(s_def.height_in)}"'
            key = f"{code}||{size_txt}||{r.get('Standard', '')}||{r.get('Description', '')}"
            if key not in grouped:
                grouped[key] = {
                    "code": code,
                    "base_code": base_code,
                    "size": size_txt,
                    "std": r.get("Standard", ""),
                    "desc": r.get("Description", ""),
                    "qty": 0,
                    "ids": [],
                }
            grouped[key]["qty"] += 1
            if "element_id" in r:
                grouped[key]["ids"].append(r["element_id"])

        self._manifest_grouped = sorted(grouped.values(), key=lambda it: (it["code"], it["size"]))
        total_qty = sum(item["qty"] for item in self._manifest_grouped)
        type_cnt = len(self._manifest_grouped)
        self.manifest_table.setRowCount(type_cnt)
        for i, item in enumerate(self._manifest_grouped):
            icon_item = QTableWidgetItem()
            sign_def = _lookup_sign_definition(item["base_code"]) or _lookup_sign_definition(item["code"])
            if sign_def is not None:
                pm = render_sign_pixmap(sign_def, width=34, height=34)
                icon_item.setIcon(QIcon(pm))
            self.manifest_table.setItem(i, 0, icon_item)
            self.manifest_table.setItem(i, 1, QTableWidgetItem(item["code"]))
            size_item = QTableWidgetItem(item["size"])
            size_item.setTextAlignment(Qt.AlignCenter)
            self.manifest_table.setItem(i, 2, size_item)
            qty_item = QTableWidgetItem(str(item["qty"]))
            qty_item.setTextAlignment(Qt.AlignCenter)
            self.manifest_table.setItem(i, 3, qty_item)
            self.manifest_table.setItem(i, 4, QTableWidgetItem(item["std"]))
            self.manifest_table.setItem(i, 5, QTableWidgetItem(item["desc"]))

        type_word = "sign type" if type_cnt == 1 else "sign types"
        self.manifest_total_lbl.setText(f"Total Signs: {total_qty}  ({type_cnt} {type_word})")

    def _clear_manifest(self):
        self._manifest_raw = []
        self._manifest_grouped = []
        self.session_placed.clear()
        self.manifest_table.setRowCount(0)
        self.manifest_total_lbl.setText("Total Signs: 0  (0 sign types)")
        self.statusBar().showMessage("Cleared Sign Manifest list. Click 'Scan DGN' to reload placed signs.")

    def _select_manifest_row_in_dgn(self):
        row = self.manifest_table.currentRow()
        if row < 0 or row >= len(getattr(self, "_manifest_grouped", [])):
            return
        ids = self._manifest_grouped[row]["ids"]
        if HAS_MICROSTATION:
            cnt = select_elements_by_ids(ids)
            self.statusBar().showMessage(f"Selected {cnt} sign element(s) in active DGN model.")
        else:
            self.statusBar().showMessage("Element selection requires an active MicroStation session.")

    def _get_manifest_placement_state(self) -> Dict:
        return {
            "rows": list(getattr(self, "_manifest_raw", [])),
            "unit_mode": self.unit_combo.currentText(),
            "scale": self.scale_spin.value(),
        }

    def _on_manifest_placed(self):
        self.statusBar().showMessage("Placed Sign Manifest table in active DGN model.")

    def _place_manifest_table(self):
        if not HAS_MICROSTATION:
            QMessageBox.information(self, "MicroStation Required",
                                    "Run sign_library.py inside MicroStation 2026 to place the Sign Manifest table into the DGN.")
            return
        self._refresh_manifest()
        rows = [r for r in getattr(self, "_manifest_raw", []) if r.get("ShowInManifest", True)]
        if not rows:
            QMessageBox.warning(self, "Sign Manifest", "No placed signs found with 'Show in manifest' enabled.")
            return
        ManifestTablePlacementTool.InstallNewInstance(
            self._get_manifest_placement_state,
            self._on_manifest_placed,
        )
        self.statusBar().showMessage(
            "Manifest Table Placement Active — Left-click anywhere in MicroStation view to place, Right-click to cancel."
        )

    def _export_manifest_csv(self):
        items = getattr(self, "_manifest_grouped", [])
        if not items:
            QMessageBox.information(self, "Export CSV", "No signs in the manifest to export.")
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export Sign Manifest", "sign_manifest.csv", "CSV Files (*.csv)")
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["Code", "Size", "Quantity", "Standard", "Description"])
            total_qty = 0
            for it in items:
                total_qty += int(it["qty"])
                writer.writerow([it["code"], it.get("size", ""), it["qty"], it["std"], it["desc"]])
            writer.writerow(["TOTAL", "", total_qty, "", f"{len(items)} Sign Type(s)"])
        self.statusBar().showMessage(f"Exported manifest to {path}")

    def _open_reference_charts(self):
        dlg = ReferenceChartDialog(self)
        dlg.exec_()




def main():
    app = QApplication.instance()
    owns_app = app is None
    if owns_app:
        app = QApplication(sys.argv)

    win = SignLibraryWindow()
    win.show()

    if HAS_MICROSTATION:
        # Non-blocking MicroStation message pump (official Bentley Qt integration pattern)
        ms_timer = QTimer()
        ms_timer.timeout.connect(PyCadInputQueue.PythonMainLoop)
        ms_timer.start(10)
        app.exec_()
        ms_timer.stop()
    else:
        sys.exit(app.exec_())


if __name__ == "__main__":
    main()
