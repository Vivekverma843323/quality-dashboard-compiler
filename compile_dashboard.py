"""
╔══════════════════════════════════════════════════════════════╗
║        DAILY QUALITY DASHBOARD COMPILER  v5  (FIXED)         ║
║        Reads plant subfolders → fills master dashboard       ║
╚══════════════════════════════════════════════════════════════╝

FOLDER STRUCTURE:
  C:\QualityDashboard\
    compile_dashboard.py
    Daily_Q-Dashboard_format.xlsx   <- blank master template
    plant_files\
      Califonix\      <- drop any .xlsx here (filename doesn't matter)
      SAWM-C2\
      DTILT\
      ... (all plant folders)
    output\           <- compiled file appears here daily
"""
#hello world
import os, re, shutil
from datetime import date, datetime
# ── AUTOMATION (uncomment when ready) ─────────────────────────
# import smtplib, ssl
# from email.mime.multipart import MIMEMultipart
# from email.mime.base import MIMEBase
# from email.mime.text import MIMEText
# from email import encoders
# ──────────────────────────────────────────────────────────────
from openpyxl import load_workbook
from openpyxl.styles import Alignment, PatternFill, Font

# ─────────────────────────────────────────────────────────────
#  1.  PATHS  —  edit if needed
# ─────────────────────────────────────────────────────────────
INPUT_FOLDER  = r"C:\QualityDashboard\plant_files"
TEMPLATE_FILE = r"C:\QualityDashboard\Daily_Q-Dashboard_format.xlsx"
OUTPUT_FOLDER = r"C:\QualityDashboard\output"
TARGET_DATE   = date(2026, 5, 20)   # None = today, or e.g. date(2026, 4, 22)

# ── AUTOMATION: email config (uncomment when ready) ───────────
# EMAIL_ENABLED  = True
# EMAIL_FROM     = "vatsalvivek0407@gmail.com"
# EMAIL_PASSWORD = "xxxx xxxx xxxx xxxx"   # Gmail App Password (16 chars)
# EMAIL_TO       = ["vatsalvivek0407@gmail.com"]
# EMAIL_CC       = []
# ──────────────────────────────────────────────────────────────

# Name of the sheet to write into inside the master dashboard
# Change this to match the exact sheet tab name you want to fill
MASTER_SHEET_NAME = "DATE April "   # ← update to your active sheet tab name

# ─────────────────────────────────────────────────────────────
#  2.  PLANT MAP
#      folder_name  = exact subfolder name under plant_files\
#      master       = text in Column B of master dashboard
#                     *** THESE MUST MATCH THE DASHBOARD EXACTLY ***
#      cols         = 0-based column indices in the plant file
# ─────────────────────────────────────────────────────────────
_STD  = {"iqc_lar":1, "iqc_lrn":2, "pqc_part":3, "pqc_proc":4, "smt":5, "oqc":6, "cc":7}
# HP file has an extra "Model" column at index 1, so metrics start one column later
_HP   = {"iqc_lar":2, "iqc_lrn":3, "pqc_part":4, "pqc_proc":5, "smt":6, "oqc":7, "cc":8}
# Acer Laptop has no SMT Rej column; OQC sits one position earlier
_ACER = {"iqc_lar":1, "iqc_lrn":2, "pqc_part":3, "pqc_proc":4, "smt":None, "oqc":5, "cc":6}

PLANT_ROW_MAP = {
    "DTILT":          {"master": "TV - DTILT",                "cols": _STD},
    "FATL":           {"master": "FATL",                      "cols": _STD},
    "SAWM-C2":        {"master": "SAWM-C2",                   "cols": _STD},
    "SAWM-C8":        {"master": "SAWM-C8",                   "cols": _STD},
    "Lightanium":     {"master": "Lightanium",                "cols": _STD},
    "Dixon1050":      {"master": "Lighting-Dixon 1050",       "cols": _STD},
    "DixonSolutions": {"master": "Lighting-Dixon Solutions",  "cols": _STD},
    "Rexxam":         {"master": "Rexxam",                    "cols": _STD},
    "Sec60":          {"master": "Padget-Sec-60",             "cols": _STD},
    "Sec58":          {"master": "Padget-Sec-58",             "cols": _STD},
    "OPPO":           {"master": "OPPO Mobile",               "cols": _STD},
    "Itel":           {"master": "Itel Mobile",               "cols": _STD},
    "Xiaomi":         {"master": "Xiaomi Mobile",             "cols": _STD},
    "JioMobile":      {"master": "Jio Mobile",                "cols": _STD},
    "MotoSMT":        {"master": "Moto SMT",                  "cols": _STD},
    "Lenovo":         {"master": "Lenovo Laptop",             "cols": _STD},
    "Samsung":        {"master": "Samsung Mobile",            "cols": _STD},
    "Nokia":          {"master": "Nokia Mobile",              "cols": _STD},
    "Califonix":      {"master": "Califonix",                 "cols": _STD},
    "Sec85":          {"master": "DEAPL (Sec-85)",            "cols": _STD},
    "Ludhiana":       {"master": "DEAPL-Ludhiana",            "cols": _STD},
    "DEMPL":          {"master": "DEMPL",                     "cols": _STD},
    "HP-Chennai":     {"master": "HP-AIO",                    "cols": _HP,  "hp_sheet": True},
    "ASUS":           {"master": "ASUS",                      "cols": _STD},
    "AcerLaptop":     {"master": "Acer Laptop",               "cols": _ACER},
    "LTPL":           {"master": "LTPL",                      "cols": _STD},
}

# Master dashboard column positions (0-based)
MASTER_COLS = {
    "iqc_lar":  3,   # D
    "iqc_lrn":  4,   # E
    "pqc_part": 5,   # F
    "pqc_proc": 6,   # G
    "smt":      7,   # H
    "oqc":      8,   # I
    "cc":       9,   # J
}

MASTER_RCA_COLS = {
    # Each key maps to TWO columns: (RCA_col_0based, CAPA_col_0based)
    # Master now has 24 cols: A–X
    # Col 11=K IQC Lot RCA,  12=L IQC Lot CAPA
    # Col 13=M IQC Line RCA, 14=N IQC Line CAPA
    # Col 15=O PQC Part RCA, 16=P PQC Part CAPA
    # Col 17=Q PQC Proc RCA, 18=R PQC Proc CAPA
    # Col 19=S SMT RCA,      20=T SMT CAPA
    # Col 21=U OQC Lot RCA,  22=V OQC Lot CAPA
    # Col 23=W CC Remarks,   24=X CC CAPA
    "iqc_lot_rca":   10,   # K  (0-based)
    "iqc_lot_capa":  11,   # L
    "iqc_line_rca":  12,   # M
    "iqc_line_capa": 13,   # N
    "pqc_part_rca":  14,   # O
    "pqc_part_capa": 15,   # P
    "pqc_proc_rca":  16,   # Q
    "pqc_proc_capa": 17,   # R
    "pqc_smt_rca":   18,   # S
    "pqc_smt_capa":  19,   # T
    "oqc_lot_rca":   20,   # U
    "oqc_lot_capa":  21,   # V
    "cc_remarks":    22,   # W
    "cc_capa":       23,   # X
}

PLANT_RCA_MAP = {
    # Plant file cols (0-based):
    # I=8  IQC Lot RCA,   J=9  IQC Lot CAPA
    # K=10 IQC Line RCA,  L=11 IQC Line CAPA
    # M=12 PQC Part RCA,  N=13 PQC Part CAPA  (was single col — now split)
    # N=13 PQC Proc RCA,  O=14 PQC Proc CAPA
    # P=15 SMT RCA,       Q=16 SMT CAPA
    # R=17 OQC Lot RCA,   S=18 OQC Lot CAPA
    # T=19 CC Remarks,    U=20 CC CAPA
    "iqc_lot_rca":   [8],
    "iqc_lot_capa":  [9],
    "iqc_line_rca":  [10],
    "iqc_line_capa": [11],
    "pqc_part_rca":  [12],
    "pqc_part_capa": [13],
    "pqc_proc_rca":  [14],
    "pqc_proc_capa": [15],
    "pqc_smt_rca":   [16],
    "pqc_smt_capa":  [17],
    "oqc_lot_rca":   [18],
    "oqc_lot_capa":  [19],
    "cc_remarks":    [20],
    "cc_capa":       [21],
}

# Formatting constants
RED_FILL         = PatternFill("solid", fgColor="FF0000")
YEL_FILL         = PatternFill("solid", fgColor="FFFF00")
WHITE_FONT       = Font(color="FFFFFF", bold=True)
WHITE_FONT_PLAIN = Font(color="FFFFFF")
RED_BOLD_FONT    = Font(color="FF0000", bold=True)

# Cell-level conditional colouring
RED_CELL_FILL  = PatternFill("solid", fgColor="FF0000")
RED_CELL_FONT  = Font(name="Arial", color="FFFFFF", bold=True, size=10)
NORM_CELL_FONT = Font(name="Arial", color="000000", size=10)

# ─────────────────────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────────────────────

def parse_date(v):
    if v is None: return None
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    s = str(v).strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%Y.%m.%d"):  # ← add this
        try: return datetime.strptime(s, fmt).date()
        except: pass
    return None


def clean(v):
    if v is None: return None
    if isinstance(v, str):
        v = v.strip()
        if v in ('', '_'): return None
    return v


def normalise_value(v):
    if v is None: return None
    if isinstance(v, str):
        return v.strip()
    if isinstance(v, (int, float)):
        return v
    return v


def collect_rca_sections(data_row, rca_map=None):
    """Extract RCA/CAPA text from plant data row.
    Each key in rca_map maps to a list of ONE plant column index.
    Returns dict: { master_rca_key: text_or_None }
    """
    if rca_map is None:
        rca_map = PLANT_RCA_MAP
    result = {}
    for master_key, plant_cols in rca_map.items():
        parts = []
        for c in plant_cols:
            if c < len(data_row):
                v = data_row[c]
                if v and str(v).strip() not in ('', '_', '-', 'NA', 'NP'):
                    parts.append(str(v).strip())
        result[master_key] = "\n".join(parts) if parts else None
    return result


def build_rca_map(header_map):
    def find_col(required, must_contain=None):
        """Return index of first header containing ALL required keywords,
        and optionally must_contain one of a list (for RCA vs CAPA split)."""
        for k, idx in header_map.items():
            if all(w in k for w in required):
                if must_contain:
                    if any(m in k for m in must_contain):
                        return idx
                else:
                    return idx
        return None

    def find_any(keywords):
        for k, idx in header_map.items():
            if any(w in k for w in keywords):
                return idx
        return None

    dynamic = {
        "iqc_lot_rca":   find_col(["iqc", "lot"],      ["rca"]) or find_col(["iqc", "lot"]),
        "iqc_lot_capa":  find_col(["iqc", "lot"],      ["capa"]),
        "iqc_line_rca":  find_col(["iqc", "line"],     ["rca"]) or find_col(["iqc", "line"]),
        "iqc_line_capa": find_col(["iqc", "line"],     ["capa"]),
        "pqc_part_rca":  find_col(["pqc", "part"],     ["rca"]) or find_col(["pqc", "part"]),
        "pqc_part_capa": find_col(["pqc", "part"],     ["capa"]),
        "pqc_proc_rca":  find_col(["pqc", "process"],  ["rca"]) or find_col(["pqc", "process"]),
        "pqc_proc_capa": find_col(["pqc", "process"],  ["capa"]),
        "pqc_smt_rca":   find_col(["smt"],             ["rca"]) or find_col(["smt", "rej"]),
        "pqc_smt_capa":  find_col(["smt"],             ["capa"]),
        "oqc_lot_rca":   find_col(["oqc"],             ["rca"]) or find_col(["oqc"]),
        "oqc_lot_capa":  find_col(["oqc"],             ["capa"]),
        "cc_remarks":    find_col(["cc"],              ["remark"]) or find_any(["cc", "customer", "complaint"]),
        "cc_capa":       find_col(["cc"],              ["capa"]),
    }

    # Fall back to PLANT_RCA_MAP hardcoded single-index for any miss
    result = {}
    for key, col_idx in dynamic.items():
        if col_idx is not None:
            result[key] = [col_idx]
        elif key in PLANT_RCA_MAP:
            result[key] = PLANT_RCA_MAP[key]
        else:
            result[key] = []
    return result


def check_and_colour(ws, row_idx, target_row_idx):
    """
    Compare Achieved row values against Target row values.
    Colour cell red+white-bold if performance is worse than target.
    Customer Complaint (col J, 1-based col 10) is always red bold if > 0.
    """
    # (name, col0-based, direction, is_pct)
    # is_pct=True: both sides normalized to decimal 0-1 before compare,
    # because write_row stores % metrics as decimals but template targets
    # may be entered as raw numbers (e.g. 99.5 instead of 0.995).
    checks = [
        ("iqc_lar",  3, "less", True),   # D — LAR: achieved < target is bad
        ("iqc_lrn",  4, "more", True),   # E — LRN: achieved > target is bad
        ("pqc_part", 5, "more", False),  # F — Part Rej PPM: more is bad
        ("pqc_proc", 6, "more", False),  # G — Process Rej: more is bad
        ("smt",      7, "more", False),  # H — SMT Rej: more is bad
        ("oqc",      8, "less", True),   # I — OQC LAR: achieved < target is bad
    ]

    for _, col0, direction, is_pct in checks:
        col = col0 + 1  # 1-based
        target_cell   = ws.cell(row=target_row_idx, column=col)
        achieved_cell = ws.cell(row=row_idx,        column=col)

        try:
            t = float(str(target_cell.value).replace("%", "").strip())
            a = float(str(achieved_cell.value).replace("%", "").strip())
        except (TypeError, ValueError):
            continue

        # Normalize percentage metrics: write_row always stores as decimal (0-1).
        # If a template target was entered as a raw number (e.g. 99.5 not 0.995),
        # divide it so both sides are on the same 0-1 scale.
        if is_pct:
            if t > 1:
                t /= 100
            if a > 1:
                a /= 100

        is_bad = (a < t) if direction == "less" else (a > t)

        if is_bad:
            achieved_cell.fill      = RED_CELL_FILL
            achieved_cell.font      = RED_CELL_FONT
            achieved_cell.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        else:
            achieved_cell.font = NORM_CELL_FONT

    # Customer Complaint col J (1-based col 10) — always red bold if > 0
    cc_cell = ws.cell(row=row_idx, column=MASTER_COLS["cc"] + 1)
    try:
        cc_val = float(str(cc_cell.value).strip())
        if cc_val > 0:
            cc_cell.fill      = RED_CELL_FILL
            cc_cell.font      = RED_CELL_FONT
            cc_cell.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    except (TypeError, ValueError):
        pass


def find_plant_file(plant_folder):
    if not os.path.isdir(plant_folder): return None
    for fname in sorted(os.listdir(plant_folder)):
        if fname.lower().endswith(('.xlsx', '.xls')):
            return os.path.join(plant_folder, fname)
    return None


def read_plant_data(filepath, target_date, col_cfg):
    try:
        wb = load_workbook(filepath, read_only=True, data_only=True)
    except Exception as e:
        print(f"         ❌ Cannot open: {e}")
        return None

    ws = wb.active
    all_rows = list(ws.iter_rows(values_only=True))

    if not all_rows:
        wb.close()
        return None

    # Detect header row
    header_row_idx = None
    header_row = None
    for i, row in enumerate(all_rows):
        if any(row):
            header_row = row
            header_row_idx = i
            break

    if header_row is None:
        wb.close()
        return None

    header_map = {}
    for idx, val in enumerate(header_row):
        if val:
            header_map[str(val).strip().lower()] = idx

    def find_col_all(keywords):
        for k, idx in header_map.items():
            if all(word in k for word in keywords):
                return idx
        return None

    def find_col_any(keywords):
        for k, idx in header_map.items():
            if any(word in k for word in keywords):
                return idx
        return None

    def fb(dynamic, cfg_key):
        return dynamic if dynamic is not None else col_cfg.get(cfg_key)

    col_iqc_lar  = fb(find_col_all(["iqc", "lar"]),     "iqc_lar")
    col_iqc_lrn  = fb(find_col_all(["iqc", "lrn"]),     "iqc_lrn")
    col_pqc_part = fb(find_col_all(["pqc", "part"]),    "pqc_part")
    col_pqc_proc = fb(find_col_all(["pqc", "process"]), "pqc_proc")
    col_smt      = fb(find_col_any(["smt"]),             "smt")
    col_oqc      = fb(find_col_any(["oqc"]),             "oqc")
    col_cc       = fb(find_col_any(["customer", "complaint", "cc"]), "cc")

    rca_map = build_rca_map(header_map)

    for i, row in enumerate(all_rows):
        if i == header_row_idx:
            continue
        if not row:
            continue

        row_date = None
        for cell in row:
            parsed = parse_date(cell)
            if parsed:
                row_date = parsed
                break

        if row_date != target_date:
            continue

        def g(idx):
            try:
                return clean(row[idx]) if idx is not None else None
            except:
                return None

        result = {
            "iqc_lar":  normalise_value(g(col_iqc_lar)),
            "iqc_lrn":  normalise_value(g(col_iqc_lrn)),
            "pqc_part": normalise_value(g(col_pqc_part)),
            "pqc_proc": normalise_value(g(col_pqc_proc)),
            "smt":      normalise_value(g(col_smt)),
            "oqc":      normalise_value(g(col_oqc)),
            "cc":       normalise_value(g(col_cc)),
            "rca":      collect_rca_sections(row, rca_map),
        }
        wb.close()
        return result

    wb.close()
    return None


def read_hp_data(filepath, target_date, col_cfg):
    try:
        wb = load_workbook(filepath, read_only=True, data_only=True)
    except Exception as e:
        print(f"         ❌ Cannot open: {e}")
        return None, None

    ws = wb.active
    all_rows = list(ws.iter_rows(values_only=True))
    aio_data = None
    nb_data  = None

    if not all_rows:
        wb.close()
        return None, None

    # ── Find header row ──────────────────────────────────────────
    header_row_idx = None
    header_map = {}
    for i, row in enumerate(all_rows):
        if any(row):
            header_row_idx = i
            for idx, val in enumerate(row):
                if val:
                    header_map[str(val).strip().lower()] = idx
            break

    # ── Locate the Model column ──────────────────────────────────
    model_col = None
    for k, idx in header_map.items():
        if "model" in k:
            model_col = idx
            break

    # ── Detect metric columns (header-first, then fall back to _HP) ─
    def find_col_all(keywords):
        for k, idx in header_map.items():
            if all(word in k for word in keywords):
                return idx
        return None

    def find_col_any(keywords):
        for k, idx in header_map.items():
            if any(word in k for word in keywords):
                return idx
        return None

    def fb(dynamic, cfg_key):
        return dynamic if dynamic is not None else col_cfg.get(cfg_key)

    col_iqc_lar  = fb(find_col_all(["iqc", "lar"]),                          "iqc_lar")
    col_iqc_lrn  = fb(find_col_all(["iqc", "lrn"]),                          "iqc_lrn")
    col_pqc_part = fb(find_col_all(["pqc", "part"]),                          "pqc_part")
    col_pqc_proc = fb(find_col_all(["pqc", "process"]),                       "pqc_proc")
    col_smt      = fb(find_col_any(["smt"]),                                   "smt")
    col_oqc      = fb(find_col_any(["oqc"]),                                   "oqc")
    col_cc       = fb(find_col_any(["customer", "complaint", "cc"]),           "cc")

    rca_map = build_rca_map(header_map)

    # ── Iterate rows, carrying the last seen date forward ────────
    # (merged date cells appear as None in subsequent rows under openpyxl)
    current_date = None

    for i, row in enumerate(all_rows):
        if i == header_row_idx:
            continue
        if not row or all(v is None for v in row):
            continue

        # Update running date whenever col A has a parseable value
        date_val = row[0] if row else None
        parsed   = parse_date(date_val)
        if parsed:
            current_date = parsed

        if current_date != target_date:
            continue

        # ── Identify AIO vs NB from the Model column ────────────
        model_val = ""
        if model_col is not None and model_col < len(row):
            model_val = str(row[model_col] or "").strip().lower()

        def g(idx):
            try:
                return clean(row[idx]) if idx is not None else None
            except IndexError:
                return None

        data = {
            "iqc_lar":  normalise_value(g(col_iqc_lar)),
            "iqc_lrn":  normalise_value(g(col_iqc_lrn)),
            "pqc_part": normalise_value(g(col_pqc_part)),
            "pqc_proc": normalise_value(g(col_pqc_proc)),
            "smt":      normalise_value(g(col_smt)),
            "oqc":      normalise_value(g(col_oqc)),
            "cc":       normalise_value(g(col_cc)),
            "rca":      collect_rca_sections(row, rca_map),
        }

        # Skip rows where every metric is empty
        metric_keys = ["iqc_lar", "iqc_lrn", "pqc_part", "pqc_proc", "smt", "oqc", "cc"]
        if all(data.get(k) is None for k in metric_keys):
            continue

        if "nb" in model_val or "notebook" in model_val:
            nb_data = data
        elif "aio" in model_val:
            aio_data = data
        else:
            # No model label: fill whichever slot is still empty
            if aio_data is None:
                aio_data = data
            elif nb_data is None:
                nb_data = data

    wb.close()
    return aio_data, nb_data


# ─────────────────────────────────────────────────────────────
#  FIX 1: find_achieved_row — normalise newlines + whitespace
#          so names like "TV - DTILT" match reliably
# ─────────────────────────────────────────────────────────────
def normalise_str(s):
    """Strip, collapse internal whitespace, remove newlines — for safe comparison."""
    if s is None:
        return ""
    return re.sub(r'\s+', ' ', str(s).strip().lower())


def find_achieved_row(ws, dept_keyword):
    """
    Find the Target row for dept_keyword in col B, return 1-based index of the
    Achieved row (= Target row + 1).
    Uses normalised comparison to survive extra spaces, newlines, or minor
    punctuation differences.
    Returns None if not found.
    """
    kw = normalise_str(dept_keyword)
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        b = normalise_str(row[1] if row else None)
        if b == kw:
            return i + 1
    return None


def write_row(ws, row_idx, data):
    """Write metrics into cols D–J and RCA/CAPA into individual cols K–X."""

    # ── Metric columns D–J ────────────────────────────────────────────────
    for field, col0 in MASTER_COLS.items():
        val = data.get(field)
        if val is None:
            continue
        cell = ws.cell(row=row_idx, column=col0 + 1)
        is_percent = field in ["iqc_lar", "iqc_lrn", "oqc"]
        if isinstance(val, str):
            v = val.strip().lower()
            if v in ("na", "np", "-", ""):
                cell.value = val
                continue
        try:
            if isinstance(val, str) and "%" in val:
                num = float(val.replace("%", ""))
                cell.value = num / 100 if is_percent else num
            elif isinstance(val, (int, float)):
                cell.value = val / 100 if (is_percent and val > 1) else val
            else:
                cell.value = val
        except:
            cell.value = val
        cell.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")

    # ── RCA & CAPA columns K–X (one key → one column) ────────────────────
    rca = data.get("rca", {})
    for master_key, col0 in MASTER_RCA_COLS.items():
        text = rca.get(master_key) if rca else None
        if text:
            cell = ws.cell(row=row_idx, column=col0 + 1)
            cell.value = text
            cell.alignment = Alignment(wrap_text=True, horizontal="left", vertical="center")


def mark_not_received(ws, row_idx):
    start_col = MASTER_COLS["iqc_lar"] + 1
    end_col   = MASTER_COLS["oqc"] + 1
    try:
        ws.merge_cells(
            start_row=row_idx, start_column=start_col,
            end_row=row_idx,   end_column=end_col
        )
    except Exception:
        pass   # already merged — skip
    cell = ws.cell(row=row_idx, column=start_col)
    cell.value = "NOT RECEIVED"
    cell.font  = WHITE_FONT
    cell.fill  = RED_FILL
    cell.alignment = Alignment(horizontal="center", vertical="center")


def mark_no_plan(ws, row_idx):
    start_col = MASTER_COLS["iqc_lar"] + 1
    end_col   = MASTER_COLS["oqc"] + 1
    try:
        ws.merge_cells(
            start_row=row_idx, start_column=start_col,
            end_row=row_idx,   end_column=end_col
        )
    except Exception:
        pass   # already merged — skip
    cell = ws.cell(row=row_idx, column=start_col)
    cell.value     = "NO PLAN"
    cell.font      = RED_BOLD_FONT
    cell.fill      = YEL_FILL
    cell.alignment = Alignment(horizontal="center", vertical="center")


# ─────────────────────────────────────────────────────────────
#  FIX 2: get_master_sheet — select sheet by name, with fallback
# ─────────────────────────────────────────────────────────────
def get_master_sheet(wb):
    """
    Return the correct worksheet from the master workbook.
    Priority:
      1. Sheet whose name matches MASTER_SHEET_NAME (exact, then partial)
      2. First sheet as fallback
    Prints a warning if falling back.
    """
    # Exact match
    if MASTER_SHEET_NAME in wb.sheetnames:
        return wb[MASTER_SHEET_NAME]

    # Case-insensitive / partial match
    target = MASTER_SHEET_NAME.strip().lower()
    for name in wb.sheetnames:
        if target in name.strip().lower() or name.strip().lower() in target:
            print(f"  ⚠️  Sheet '{MASTER_SHEET_NAME}' not found; using '{name}' instead.")
            return wb[name]

    # Fallback to first sheet
    print(f"  ⚠️  Sheet '{MASTER_SHEET_NAME}' not found; falling back to first sheet '{wb.sheetnames[0]}'.")
    return wb.worksheets[0]


# ─────────────────────────────────────────────────────────────
#  FIX 3: audit helper — print all Col-B names found in master
#          Run once to verify your PLANT_ROW_MAP matches exactly
# ─────────────────────────────────────────────────────────────
def audit_master_names(ws):
    print("\n  📋  Column B names found in master dashboard:")
    print("  " + "─" * 50)
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if row and row[1] and str(row[1]).strip() not in ("Dept.", "Parameter", "Unit", ""):
            print(f"      Row {i:>4}  │  {repr(row[1])}")
    print("  " + "─" * 50 + "\n")


# ── AUTOMATION: email sender (uncomment when ready) ───────────
# def send_email(out_path, run_date, stats):
#     if not EMAIL_ENABLED:
#         return
#     if not os.path.isfile(out_path):
#         print("  ⚠️  Email skipped — output file not found.")
#         return
#     date_label = run_date.strftime("%d %b %Y")
#     subject    = f"Daily Quality Dashboard – {date_label}"
#     body = (
#         f"Hi,\n\n"
#         f"Please find attached the Daily Quality Dashboard for {date_label}.\n\n"
#         f"Summary:\n"
#         f"  Plants filled       : {stats['filled']}\n"
#         f"  No data / date miss : {stats['not_received']}\n"
#         f"  File missing        : {stats['no_file']}\n"
#         f"  Not in master       : {stats['no_master_row']}\n\n"
#         f"This mail was sent automatically.\n"
#     )
#     msg = MIMEMultipart()
#     msg["From"]    = EMAIL_FROM
#     msg["To"]      = ", ".join(EMAIL_TO)
#     if EMAIL_CC:
#         msg["Cc"]  = ", ".join(EMAIL_CC)
#     msg["Subject"] = subject
#     msg.attach(MIMEText(body, "plain"))
#     with open(out_path, "rb") as f:
#         part = MIMEBase("application", "octet-stream")
#         part.set_payload(f.read())
#     encoders.encode_base64(part)
#     part.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(out_path)}"')
#     msg.attach(part)
#     all_recipients = EMAIL_TO + EMAIL_CC
#     try:
#         context = ssl.create_default_context()
#         with smtplib.SMTP("smtp.gmail.com", 587) as server:
#             server.ehlo()
#             server.starttls(context=context)
#             server.login(EMAIL_FROM, EMAIL_PASSWORD)
#             server.sendmail(EMAIL_FROM, all_recipients, msg.as_string())
#         print(f"  📧  Email sent  →  {', '.join(all_recipients)}")
#     except Exception as e:
#         print(f"  ❌  Email failed: {e}")
# ──────────────────────────────────────────────────────────────


# ─────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────

def main():
    run_date     = TARGET_DATE or date.today()
    date_label   = run_date.strftime("%d.%m.%Y")
    date_display = run_date.strftime("%d %b %Y")

    print(f"\n{'═'*62}")
    print(f"  Daily Q Dashboard Compiler  v5  –  {date_display}")
    print(f"{'═'*62}\n")

    errors = []
    if not os.path.isdir(INPUT_FOLDER):
        errors.append(f"INPUT_FOLDER not found:  {INPUT_FOLDER}")
    if not os.path.isfile(TEMPLATE_FILE):
        errors.append(f"TEMPLATE_FILE not found: {TEMPLATE_FILE}")
    if errors:
        for e in errors: print(f"  ❌ {e}")
        print("\n  Fix the paths at the top of this script and re-run.\n")
        return

    os.makedirs(OUTPUT_FOLDER, exist_ok=True)

    # Auto-create plant subfolders
    for folder_name in PLANT_ROW_MAP:
        os.makedirs(os.path.join(INPUT_FOLDER, folder_name), exist_ok=True)

    out_name = f"Quality_Dashboard_{run_date.strftime('%d_%b_%Y')}.xlsx"
    out_path = os.path.join(OUTPUT_FOLDER, out_name)
    shutil.copy2(TEMPLATE_FILE, out_path)
    print(f"  📋 Template copied  →  {out_name}\n")

    wb = load_workbook(out_path)
    ws = get_master_sheet(wb)
    print(f"  📄 Writing to sheet: '{ws.title}'\n")

    # ── AUDIT MODE: uncomment the next line to print all Col-B names ──────
    # audit_master_names(ws)

    stats = {"filled": 0, "not_received": 0, "no_file": 0, "no_master_row": 0}

    for folder_name, cfg in PLANT_ROW_MAP.items():
        master_kw = cfg["master"]
        col_cfg   = cfg["cols"]
        is_hp     = cfg.get("hp_sheet", False)

        print(f"  🏭  {master_kw}")

        plant_folder = os.path.join(INPUT_FOLDER, folder_name)
        fpath = find_plant_file(plant_folder)

        if not fpath:
            print(f"       ⚠️  No file in plant_files\\{folder_name}\\  →  NOT RECEIVED\n")
            row_idx = find_achieved_row(ws, master_kw)
            if row_idx:
                mark_not_received(ws, row_idx)
            if is_hp:
                nb_row = find_achieved_row(ws, "HP-NB")
                if nb_row:
                    mark_not_received(ws, nb_row)
            stats["no_file"] += 1
            continue

        print(f"       📂  {os.path.basename(fpath)}")

        # ── HP-AIO / HP-NB ────────────────────────────────────
        if is_hp:
            aio_data, nb_data = read_hp_data(fpath, run_date, col_cfg)

            aio_row = find_achieved_row(ws, "HP-AIO")
            if aio_data and aio_row:
                write_row(ws, aio_row, aio_data)
                print(f"       ✅  HP-AIO row {aio_row} filled")
                stats["filled"] += 1
            elif aio_row:
                mark_not_received(ws, aio_row)
                stats["not_received"] += 1

            nb_row = find_achieved_row(ws, "HP-NB")
            if nb_data and nb_row:
                write_row(ws, nb_row, nb_data)
                print(f"       ✅  HP-NB  row {nb_row} filled")
                stats["filled"] += 1
            elif nb_row:
                mark_not_received(ws, nb_row)
                stats["not_received"] += 1
            print()
            continue

        # ── Standard plant ────────────────────────────────────
        data = read_plant_data(fpath, run_date, col_cfg)

        if data is None:
            print(f"       ⚠️  No row for {date_label}  →  NOT RECEIVED\n")
            row_idx = find_achieved_row(ws, master_kw)
            if row_idx:
                mark_not_received(ws, row_idx)
            stats["not_received"] += 1
            continue

        metric_keys = ["iqc_lar", "iqc_lrn", "pqc_part", "pqc_proc", "smt", "oqc", "cc"]
        if all(data.get(k) is None for k in metric_keys):
            print(f"       ⚠️  Date found but all cells empty  →  NOT RECEIVED\n")
            row_idx = find_achieved_row(ws, master_kw)
            if row_idx:
                mark_not_received(ws, row_idx)
            stats["not_received"] += 1
            continue

        all_vals = [data.get(f) for f in ["iqc_lar","iqc_lrn","pqc_part","pqc_proc","smt","oqc"]]
        no_plan_strings = {"no plan", "noplan", "no production", "holiday"}
        is_no_plan = any(
            str(v).strip().lower() in no_plan_strings
            for v in all_vals if v is not None
        )

        row_idx = find_achieved_row(ws, master_kw)
        if row_idx is None:
            print(f"       ❌  '{master_kw}' not found in master Col-B  →  skipped")
            print(f"           Tip: run audit_master_names() to see exact names in master.\n")
            stats["no_master_row"] += 1
            continue

        if is_no_plan:
            mark_no_plan(ws, row_idx)
            print(f"       🟡  Row {row_idx}: NO PLAN\n")
            stats["filled"] += 1
        else:
            write_row(ws, row_idx, data)
            check_and_colour(ws, row_idx, row_idx - 1)
            stats["filled"] += 1
            print(f"       ✅  Row {row_idx}:")
            print(f"           IQC  LAR={data['iqc_lar']}  LRN={data['iqc_lrn']}")
            print(f"           PQC  Part={data['pqc_part']}  Process={data['pqc_proc']}  SMT={data['smt']}")
            print(f"           OQC={data['oqc']}  CC={data['cc']}")
            rca = data.get("rca", {})
            filled_rca = [k for k, v in rca.items() if v]
            if filled_rca:
                print(f"           RCA sections: {', '.join(filled_rca)}")
            print()

    wb.save(out_path)

    print(f"{'═'*62}")
    print(f"  ✅  Done!")
    print(f"      Plants filled        : {stats['filled']}")
    print(f"      No data / date miss  : {stats['not_received']}")
    print(f"      File missing         : {stats['no_file']}")
    print(f"      Not in master        : {stats['no_master_row']}")
    print(f"\n  📊  Saved  →  {out_path}")
    print(f"{'═'*62}\n")

    # send_email(out_path, run_date, stats)  # AUTOMATION: uncomment when ready


if __name__ == "__main__":
    main()
