"""
Generate BOM "CÂN ĐỐI ĐẶT HÀNG" Excel from extracted PDF data.

Sheet layout:
  - Fixed cols: MATERIAL | SUPPLIER | MATERIAL NO. | DESCRIPTION | SIZE | USE POINTS
  - Colorway cols: one per colorway (color/spec value)
  - Summary cols: QTY/PC | TOTAL NEEDED | UNIT | NOTES
  - Fabric rows: show total meters from consumption calc
  - Trim rows:   show total pieces = sum_all_qty × qty_pc × buffer
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date

from data import (
    COLORWAYS, COLORWAY_NAMES, FABRIC_MATERIAL_NOS,
    total_po_qty, fabric_total_meters, ALL_PO_GROUPS,
    CONSUMPTION_RATES,
)


# ── Styles ────────────────────────────────────────────────────────────────────
def _fill(h): return PatternFill("solid", fgColor=h)
def _font(color="000000", bold=False, size=10):
    return Font(color=color, bold=bold, size=size)

FILLS = {
    "header":   _fill("1F4E79"),
    "fabric":   _fill("D9E1F2"),      # blue tint — fabric rows
    "interlining": _fill("DCE6F1"),   # slightly lighter
    "trim":     _fill("E2EFDA"),      # green tint — trim rows
    "total":    _fill("FFF2CC"),      # yellow — calculated totals
    "changed":  _fill("FFB3C1"),      # pink — highlight changed items
    "pending":  _fill("FFFF99"),      # yellow — pending items
}
thin = Side(style="thin")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def _c(ws, row, col, value=None, fill=None, font=None,
       align="center", wrap=False, num_fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    if fill: c.fill = fill
    c.font = font or _font()
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    c.border = BORDER
    if num_fmt: c.number_format = num_fmt
    return c


# ── Column indices (1-based) ──────────────────────────────────────────────────
N_FIXED = 6   # MATERIAL, SUPPLIER, MATERIAL_NO, DESCRIPTION, SIZE, USE_POINTS
N_CW    = len(COLORWAYS)
C_QTY_PC    = N_FIXED + N_CW + 1
C_TOTAL     = N_FIXED + N_CW + 2
C_UNIT      = N_FIXED + N_CW + 3
C_NOTES     = N_FIXED + N_CW + 4
LAST_COL    = C_NOTES


def _category(mat_name: str, mat_no: str) -> str:
    n = mat_name.upper()
    if "FABRIC" in n:         return "fabric"
    if "INTERLINING" in n:    return "interlining"
    return "trim"


def _fabric_total_display(mat_no: str) -> str:
    """Build a summary string for fabric total meters across all groups."""
    if mat_no not in CONSUMPTION_RATES:
        return "→ see INH MỨC"
    widths = list(CONSUMPTION_RATES[mat_no].keys())
    w = widths[0]   # use first available width
    parts = []
    grand = 0.0
    for gname in ALL_PO_GROUPS:
        m = fabric_total_meters(mat_no, w, gname)
        grand += m
        parts.append(f"{gname}: {m:.1f}m")
    return f"{grand:.1f} m  ({', '.join(parts)})  @{w}cm"


def write_bom(bom_data: dict, output_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "BOM-CÂN ĐỐI"

    style     = bom_data["style"]
    materials = bom_data["materials"]
    cw_list   = bom_data.get("colorways", [])
    # Use colorways from extracted data if available, else fall back to defaults
    cw_abbrs  = [c["abbr"] for c in cw_list] if cw_list else COLORWAYS
    cw_names  = {c["abbr"]: c["name"] for c in cw_list} if cw_list else COLORWAY_NAMES

    total_pcs = total_po_qty()

    # ── Title block (rows 1-4) ────────────────────────────────────────────────
    last_col_letter = get_column_letter(LAST_COL)

    def merge_title(row, value, font_kwargs, height=18):
        ws.merge_cells(f"A{row}:{last_col_letter}{row}")
        c = ws.cell(row=row, column=1, value=value)
        c.font = Font(**font_kwargs)
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[row].height = height

    merge_title(1,
        f"KUIU  ·  Style {style.get('number')} {style.get('name')}  ·  Season {style.get('season')}",
        dict(bold=True, size=14, color="1F4E79"), height=24)
    merge_title(2,
        f"Factory: {style.get('factory')}   Date: {style.get('date')}   Generated: {date.today()}",
        dict(italic=True, size=10, color="595959"))
    merge_title(3,
        f"DEV STATUS: {style.get('dev_status', '')}   ·   BOM STATUS: {style.get('bom_status', '')}",
        dict(bold=True, size=10))
    merge_title(4,
        f"TOTAL PO QTY (ALL COLORS + ALL SIZES): {total_pcs:,} PCS",
        dict(bold=True, size=11, color="C00000"), height=20)

    ws.row_dimensions[5].height = 6  # spacer

    # ── Column headers (row 6) ────────────────────────────────────────────────
    HDR_ROW = 6
    fixed_headers = ["MATERIAL", "SUPPLIER / COUNTRY", "MATERIAL NO.",
                     "DESCRIPTION", "SIZE", "USE POINTS"]
    cw_headers    = [cw_names.get(a, a) for a in cw_abbrs]
    tail_headers  = ["QTY/PC", "TOTAL NEEDED", "UNIT", "NOTES"]

    for col, h in enumerate(fixed_headers + cw_headers + tail_headers, 1):
        _c(ws, HDR_ROW, col, h,
           fill=FILLS["header"], font=_font("FFFFFF", bold=True), wrap=True)
    ws.row_dimensions[HDR_ROW].height = 32

    # Column widths
    col_widths = [16, 20, 16, 24, 6, 34] + [16]*len(cw_abbrs) + [9, 22, 7, 24]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = f"G{HDR_ROW + 1}"

    # ── Material rows ─────────────────────────────────────────────────────────
    DATA_ROW = HDR_ROW + 1
    row = DATA_ROW

    for mat in materials:
        mat_name = mat.get("material", "")
        mat_no   = mat.get("material_no", "")
        cat      = _category(mat_name, mat_no)
        row_fill = FILLS.get(cat, FILLS["trim"])

        qty_pc   = mat.get("qty_per_garment")
        is_fabric = mat_no in FABRIC_MATERIAL_NOS or cat in ("fabric", "interlining")

        # Fixed columns
        _c(ws, row, 1, mat_name,               fill=row_fill, font=_font(bold=True), align="left")
        _c(ws, row, 2, mat.get("supplier",""), fill=row_fill, align="left")
        _c(ws, row, 3, mat_no,                 fill=row_fill)
        _c(ws, row, 4, mat.get("description",""), fill=row_fill, align="left", wrap=True)
        _c(ws, row, 5, mat.get("size",""),     fill=row_fill)
        _c(ws, row, 6, mat.get("use_points",""), fill=row_fill, align="left", wrap=True)

        # Colorway columns
        mat_colors = mat.get("colors", {})
        for col_i, abbr in enumerate(cw_abbrs, N_FIXED + 1):
            val = mat_colors.get(abbr, "")
            _c(ws, row, col_i, val, fill=row_fill, align="left", wrap=True)

        # Summary columns
        _c(ws, row, C_QTY_PC, qty_pc, fill=row_fill)

        if is_fabric:
            fabric_summary = _fabric_total_display(mat_no)
            _c(ws, row, C_TOTAL, fabric_summary,
               fill=FILLS["total"], font=_font(bold=True), align="left", wrap=True)
            _c(ws, row, C_UNIT, "MET", fill=row_fill)
        elif qty_pc is not None and isinstance(qty_pc, (int, float)):
            needed = int(total_pcs * qty_pc * 1.03)  # +3% trim buffer
            _c(ws, row, C_TOTAL, needed,
               fill=FILLS["total"], font=_font(bold=True), num_fmt="#,##0")
            _c(ws, row, C_UNIT, "PCS", fill=row_fill)
        else:
            _c(ws, row, C_TOTAL, None, fill=FILLS["total"])
            _c(ws, row, C_UNIT, "",   fill=row_fill)

        _c(ws, row, C_NOTES, "", fill=row_fill)
        ws.row_dimensions[row].height = 28
        row += 1

    # ── Footer legend ─────────────────────────────────────────────────────────
    row += 1
    ws.merge_cells(f"A{row}:{last_col_letter}{row}")
    legend = ws.cell(row=row, column=1,
        value="LEGEND:  🔵 Fabric/Interlining rows (meter-based)  ·  "
              "🟢 Trim/Accessory rows (piece-based)  ·  "
              "Fabric totals calculated from INH MỨC consumption rates  ·  "
              "Trim total = sum all PO qty × qty/pc × 1.03 buffer")
    legend.font = Font(italic=True, size=9, color="595959")
    legend.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 28

    row += 1
    ws.merge_cells(f"A{row}:{last_col_letter}{row}")
    ws.cell(row=row, column=1,
            value="PINK = CHANGED FROM PROTO  |  YELLOW = PENDING / OPEN TO RE-SOURCING").font = \
        Font(italic=True, size=9, color="595959")

    wb.save(output_path)
    print(f"  Saved: {output_path}")
