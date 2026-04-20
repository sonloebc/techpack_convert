"""
Demo data for VietVuong MVP (style 11001 TIBURON PANT):
- PO quantities from actual SBD Excel (PO002056 + PO002017 + PO002088)
- Fabric consumption rates extracted from INH MỨC PDF files
"""
from datetime import date

STYLE_INFO = {
    "number": 11001,
    "name": "TIBURON PANT",
    "season": "2021",
    "factory": "VIET VUONG",
    "buyer": "KUIU",
}

# Colorway order matches SBD Excel column order
COLORWAYS = ["BU", "BC", "GM", "SN", "MB", "LD", "KH", "VC", "V2", "VL"]
COLORWAY_NAMES = {
    "BU": "Bourbon",
    "BC": "Buckskin",
    "GM": "Gunmetal",
    "SN": "Stone",
    "MB": "Major Brown",
    "LD": "Loden",
    "KH": "Khaki",
    "VC": "Vias",
    "V2": "Verde",
    "VL": "Valo",
}
# Map from KUIU BOM abbreviations → our internal abbreviations
KUIU_TO_VV = {
    "VC": "VC", "V2": "V2", "VL": "VL", "BL": "BL",
    "GM": "GM", "SN": "SN", "MB": "MB", "LD": "LD",
    "KH": "KH", "BU": "BU",
}

# ── PO Quantities (from SBD Excel — all 3 POs) ───────────────────────────────
# Format per PO: {"po_number", "etd", "groups": {group: {size: {cw: qty}}}}
# PO002056 — main batch, ETD 2022-06-01
_PO056_REG = {
    "30": {"BU":  5, "BC": 0, "GM":  57, "SN": 28, "MB": 0, "LD": 0, "KH":  31, "VC":  65, "V2":  41, "VL":  50},
    "32": {"BU":127, "BC": 0, "GM": 165, "SN":130, "MB": 0, "LD": 0, "KH": 104, "VC": 143, "V2": 141, "VL": 170},
    "34": {"BU":211, "BC": 0, "GM": 471, "SN":216, "MB": 0, "LD": 0, "KH": 220, "VC": 243, "V2": 246, "VL": 262},
    "36": {"BU":168, "BC": 0, "GM": 364, "SN":199, "MB": 0, "LD": 0, "KH": 203, "VC": 219, "V2": 206, "VL": 229},
    "38": {"BU": 53, "BC": 0, "GM": 213, "SN":102, "MB": 0, "LD": 0, "KH": 132, "VC": 140, "V2": 167, "VL": 153},
    "40": {"BU": 32, "BC": 0, "GM":  91, "SN": 67, "MB": 0, "LD": 0, "KH":  50, "VC":  52, "V2":  77, "VL":  88},
    "42": {"BU":  5, "BC": 0, "GM":  55, "SN": 21, "MB": 0, "LD": 0, "KH":  35, "VC":  45, "V2":  57, "VL":  51},
}
_PO056_SHO = {
    "30S": {"BU": 11, "BC": 0, "GM": 38, "SN": 27, "MB": 0, "LD": 0, "KH": 23, "VC": 33, "V2":  31, "VL": 26},
    "32S": {"BU": 63, "BC": 0, "GM": 80, "SN": 76, "MB": 0, "LD": 0, "KH": 85, "VC": 79, "V2":  85, "VL": 75},
    "34S": {"BU":106, "BC": 0, "GM":129, "SN": 98, "MB": 0, "LD": 0, "KH":125, "VC":138, "V2": 144, "VL":104},
    "36S": {"BU":106, "BC": 0, "GM":136, "SN": 76, "MB": 0, "LD": 0, "KH": 90, "VC": 88, "V2": 111, "VL": 92},
    "38S": {"BU": 53, "BC": 0, "GM": 62, "SN": 40, "MB": 0, "LD": 0, "KH": 77, "VC": 46, "V2":  51, "VL": 63},
}
_PO056_TAL = {
    "34T": {"BU": 26, "BC": 0, "GM": 76, "SN": 59, "MB": 0, "LD": 0, "KH": 75, "VC": 93, "V2": 66, "VL": 55},
    "36T": {"BU": 58, "BC": 0, "GM": 75, "SN": 67, "MB": 0, "LD": 0, "KH": 71, "VC": 79, "V2": 59, "VL": 62},
    "38T": {"BU": 26, "BC": 0, "GM": 67, "SN": 33, "MB": 0, "LD": 0, "KH": 20, "VC": 47, "V2": 44, "VL": 43},
    "40T": {"BU":  5, "BC": 0, "GM": 26, "SN": 31, "MB": 0, "LD": 0, "KH": 21, "VC": 26, "V2": 27, "VL": 16},
    "42T": {"BU":  3, "BC": 0, "GM": 11, "SN":  0, "MB": 0, "LD": 0, "KH": 10, "VC": 15, "V2":  0, "VL": 15},
}

# PO002017 — supplemental Bourbon-only order, same ETD
_PO017_REG = {
    "30": {"BU":  4, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "32": {"BU": 89, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "34": {"BU":148, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "36": {"BU":118, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "38": {"BU": 37, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "40": {"BU": 22, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "42": {"BU":  4, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
}
_PO017_SHO = {
    "30S": {"BU":  7, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "32S": {"BU": 45, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "34S": {"BU": 75, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "36S": {"BU": 75, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "38S": {"BU": 37, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
}
_PO017_TAL = {
    "34T": {"BU": 19, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "36T": {"BU": 41, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "38T": {"BU": 19, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "40T": {"BU":  4, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
    "42T": {"BU":  2, "BC": 0, "GM": 0, "SN": 0, "MB": 0, "LD": 0, "KH": 0, "VC": 0, "V2": 0, "VL": 0},
}

# PO002088 — second batch, ETD 2022-06-15, all colorways incl. Buckskin + Loden
_PO088_REG = {
    "30": {"BU":  5, "BC": 77, "GM": 54, "SN": 23, "MB": 37, "LD": 32, "KH": 43, "VC":  0, "V2":  61, "VL": 31},
    "32": {"BU":254, "BC":259, "GM":157, "SN":116, "MB":133, "LD": 79, "KH": 57, "VC":155, "V2": 211, "VL":194},
    "34": {"BU":421, "BC":549, "GM":456, "SN":178, "MB": 69, "LD": 95, "KH":304, "VC":241, "V2": 370, "VL":264},
    "36": {"BU":335, "BC":505, "GM":346, "SN":157, "MB":105, "LD":242, "KH":280, "VC":219, "V2": 309, "VL":229},
    "38": {"BU":106, "BC":329, "GM":201, "SN": 85, "MB": 69, "LD":397, "KH":133, "VC":140, "V2": 251, "VL":153},
    "40": {"BU": 67, "BC":147, "GM": 87, "SN": 53, "MB": 65, "LD": 84, "KH": 82, "VC": 52, "V2": 115, "VL":101},
    "42": {"BU": 11, "BC": 89, "GM": 52, "SN": 11, "MB": 46, "LD": 79, "KH": 49, "VC": 45, "V2":  86, "VL": 31},
}
_PO088_SHO = {
    "30S": {"BU": 28, "BC": 59, "GM": 26, "SN": 22, "MB": 12, "LD": 10, "KH": 32, "VC": 16, "V2":  47, "VL":  0},
    "32S": {"BU":127, "BC":213, "GM": 76, "SN": 63, "MB": 28, "LD": 63, "KH":210, "VC": 93, "V2": 128, "VL": 90},
    "34S": {"BU":212, "BC":299, "GM":123, "SN": 85, "MB": 59, "LD":117, "KH":166, "VC":155, "V2": 201, "VL":109},
    "36S": {"BU":212, "BC":266, "GM":130, "SN": 63, "MB": 45, "LD":111, "KH":125, "VC":109, "V2": 167, "VL": 92},
    "38S": {"BU":102, "BC":147, "GM": 61, "SN": 33, "MB": 42, "LD": 50, "KH": 95, "VC": 62, "V2":  77, "VL": 63},
}
_PO088_TAL = {
    "34T": {"BU": 53, "BC":166, "GM": 72, "SN": 53, "MB": 42, "LD": 95, "KH":152, "VC": 93, "V2":  99, "VL": 62},
    "36T": {"BU":117, "BC":185, "GM": 71, "SN": 56, "MB": 47, "LD": 70, "KH":102, "VC": 93, "V2":  89, "VL": 76},
    "38T": {"BU": 53, "BC": 96, "GM": 64, "SN": 28, "MB": 22, "LD": 24, "KH": 38, "VC": 62, "V2":  67, "VL": 43},
    "40T": {"BU": 11, "BC": 53, "GM": 25, "SN": 32, "MB": 14, "LD": 32, "KH": 29, "VC": 19, "V2":  41, "VL":  0},
    "42T": {"BU":  5, "BC": 40, "GM": 10, "SN":  0, "MB": 12, "LD":  5, "KH": 22, "VC":  0, "V2":  15, "VL": 15},
}

# All POs in display order
ALL_POS = [
    {"po_number": "PO002056", "etd": date(2022, 6,  1),
     "groups": {"Regular": _PO056_REG, "Short": _PO056_SHO, "Tall": _PO056_TAL}},
    {"po_number": "PO002017", "etd": date(2022, 6,  1),
     "groups": {"Regular": _PO017_REG, "Short": _PO017_SHO, "Tall": _PO017_TAL}},
    {"po_number": "PO002088", "etd": date(2022, 6, 15),
     "groups": {"Regular": _PO088_REG, "Short": _PO088_SHO, "Tall": _PO088_TAL}},
]

# Legacy flat views (used by generate_bom / fabric calc — aggregate all POs)
def _merge_groups(*group_dicts):
    merged = {}
    for gd in group_dicts:
        for size, cws in gd.items():
            if size not in merged:
                merged[size] = {cw: 0 for cw in COLORWAYS}
            for cw, qty in cws.items():
                merged[size][cw] = merged[size].get(cw, 0) + qty
    return merged

ALL_PO_GROUPS = {
    "Regular": _merge_groups(_PO056_REG, _PO017_REG, _PO088_REG),
    "Short":   _merge_groups(_PO056_SHO, _PO017_SHO, _PO088_SHO),
    "Tall":    _merge_groups(_PO056_TAL, _PO017_TAL, _PO088_TAL),
}

# ── Fabric consumption rates (m/pc, already +1% waste) ───────────────────────
# Source: INH MỨC PDF files for style 11001 (PO001739, batch C2+C3-X4)
# Rates for Regular group; Short ≈ ×0.960, Tall ≈ ×1.042
CONSUMPTION_RATES = {
    "DA1804DWRMK": {          # Fabric A — outer shell (directional print)
        139.5: {"30": 1.40390, "32": 1.49480, "34": 1.54025,
                "36": 1.61095, "38": 1.67660, "40": 1.71195, "42": 1.80285},
        138.0: {"30": 1.41905, "32": 1.51248, "34": 1.55288,
                "36": 1.62610, "38": 1.69680, "40": 1.74730, "42": 1.82810},
    },
    "MTC78": {                 # Fabric B — lightweight mesh lining
        148.0: {"30": 0.31941, "32": 0.33330, "34": 0.34845,
                "36": 0.36108, "38": 0.36739, "40": 0.37749, "42": 0.37749},
    },
    "1025S": {                 # Interlining 1 — waistband, fly flap
        99.0:  {"30": 0.26639, "32": 0.27523, "34": 0.28785,
                "36": 0.29795, "38": 0.30805, "40": 0.31689, "42": 0.32825},
    },
    "1045H": {                 # Interlining 2 — buttonhole reinforcement
        99.0:  {"30": 0.01067, "32": 0.01067, "34": 0.01067,
                "36": 0.01067, "38": 0.01067, "40": 0.01067, "42": 0.01067},
    },
}

# Correction factors for Short/Tall vs Regular
LENGTH_FACTORS = {"Regular": 1.000, "Short": 0.960, "Tall": 1.042}

FABRIC_MATERIAL_NOS = set(CONSUMPTION_RATES.keys())


def base_size(size_str: str) -> str:
    """'34S' → '34', '36T' → '36'"""
    return size_str.rstrip("ST")


def total_po_qty(colorway_abbr: str = None) -> int:
    """Sum all PO quantities across all groups/sizes. Filter by colorway if given."""
    total = 0
    for group in ALL_PO_GROUPS.values():
        for size_data in group.values():
            if colorway_abbr:
                total += size_data.get(colorway_abbr, 0)
            else:
                total += sum(size_data.values())
    return total


def fabric_total_meters(material_no: str, width_cm: float, group_name: str) -> float:
    """Calculate total meters needed for a fabric across a PO group."""
    rates = CONSUMPTION_RATES.get(material_no, {}).get(width_cm)
    if not rates:
        return 0.0
    factor = LENGTH_FACTORS.get(group_name, 1.0)
    po_group = ALL_PO_GROUPS[group_name]
    total = 0.0
    for size_str, color_qtys in po_group.items():
        base = base_size(size_str)
        rate = rates.get(base, 0) * factor
        qty = sum(color_qtys.values())
        total += qty * rate
    return round(total, 3)
