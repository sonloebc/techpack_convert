"""
Generate SBD (Size Breakdown) Excel — mirrors VietVuong's actual SBD format.
Columns: STYLE | ETD | PO No. | Size | [colorways...] | TOTAL
Rows:    one per size, grouped into Regular / Short / Tall with subtotals.
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date

from data import STYLE_INFO, COLORWAYS, COLORWAY_NAMES, ALL_POS


# ── Styles ────────────────────────────────────────────────────────────────────
def _fill(hex_color): return PatternFill("solid", fgColor=hex_color)
def _font(color="000000", bold=False, size=11):
    return Font(color=color, bold=bold, size=size)

FILLS = {
    "header":    _fill("1F4E79"),   # dark blue
    "sub_head":  _fill("2E75B6"),   # medium blue
    "regular":   _fill("DEEAF1"),   # very light blue
    "short":     _fill("E2EFDA"),   # light green
    "tall":      _fill("FFF2CC"),   # light yellow
    "total":     _fill("00B0F0"),   # cyan
    "grand":     _fill("C00000"),   # deep red
    "blank":     _fill("F2F2F2"),
}
thin = Side(style="thin")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def _cell(ws, row, col, value=None, fill=None, font=None,
          align="center", wrap=False, num_fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    if fill:     c.fill = fill
    if font:     c.font = font
    else:        c.font = Font(size=10)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    c.border = BORDER
    if num_fmt:  c.number_format = num_fmt
    return c


# ── Column layout ─────────────────────────────────────────────────────────────
FIXED = ["STYLE", "ETD", "PO No.", "Size / Colors"]
N_FIXED = len(FIXED)
N_CW    = len(COLORWAYS)
COL_TOTAL = N_FIXED + N_CW + 1   # 1-based


def write_sbd(output_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = f"SBD{STYLE_INFO['number']}"
    ws.freeze_panes = f"{get_column_letter(N_FIXED + 1)}5"

    # ── Row 1-2: title block ──────────────────────────────────────────────────
    ws.merge_cells(f"A1:{get_column_letter(COL_TOTAL)}1")
    title_cell = ws["A1"]
    title_cell.value = (
        f"KUIU  ·  Style {STYLE_INFO['number']} {STYLE_INFO['name']}  ·  "
        f"Season {STYLE_INFO['season']}  ·  Factory: {STYLE_INFO['factory']}"
    )
    title_cell.font = Font(bold=True, size=13, color="1F4E79")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    ws.merge_cells(f"A2:{get_column_letter(COL_TOTAL)}2")
    po_nos = ", ".join(po["po_number"] for po in ALL_POS)
    ws["A2"].value = f"PO: {po_nos}  ·  Generated: {date.today()}"
    ws["A2"].font = Font(italic=True, size=10, color="595959")
    ws["A2"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 16

    ws.row_dimensions[3].height = 6   # spacer

    # ── Row 4: column headers ─────────────────────────────────────────────────
    headers = FIXED + [f"{COLORWAY_NAMES[c]} ({c})" for c in COLORWAYS] + ["TOTAL"]
    for col, h in enumerate(headers, 1):
        _cell(ws, 4, col, h, fill=FILLS["header"],
              font=_font("FFFFFF", bold=True), wrap=True)
    ws.row_dimensions[4].height = 28

    # Column widths
    widths = [8, 12, 12, 14] + [10] * N_CW + [10]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    c_first = get_column_letter(N_FIXED + 1)
    c_last  = get_column_letter(N_FIXED + N_CW)

    # ── Write groups: for each group, write one row per PO per size ───────────
    current_row = 5
    all_total_rows = []   # collect every TOTAL row for grand total

    # Determine group names from first PO
    group_names = list(ALL_POS[0]["groups"].keys())

    for group_name in group_names:
        group_fill = FILLS[group_name.lower()]

        # All sizes across all POs for this group (same set per PO)
        sizes = sorted(ALL_POS[0]["groups"][group_name].keys(),
                       key=lambda s: int(s.rstrip("ST")))

        data_start = current_row

        for size in sizes:
            for po in ALL_POS:
                qty = po["groups"][group_name].get(size, {})
                _cell(ws, current_row, 1, STYLE_INFO["number"], fill=group_fill)
                _cell(ws, current_row, 2, po["etd"],            fill=group_fill,
                      num_fmt="YYYY-MM-DD")
                _cell(ws, current_row, 3, po["po_number"],      fill=group_fill)
                _cell(ws, current_row, 4, size,                 fill=group_fill,
                      font=_font(bold=True))

                for col_i, cw in enumerate(COLORWAYS, N_FIXED + 1):
                    v = qty.get(cw, 0)
                    _cell(ws, current_row, col_i,
                          v if v else None, fill=group_fill)

                _cell(ws, current_row, COL_TOTAL,
                      f"=SUM({c_first}{current_row}:{c_last}{current_row})",
                      fill=group_fill, font=_font(bold=True))
                current_row += 1

        data_end = current_row - 1

        # TOTAL row for this group
        _cell(ws, current_row, 4, "TOTAL",
              fill=FILLS["total"], font=_font(bold=True))
        for col_i in range(N_FIXED + 1, COL_TOTAL + 1):
            col_l = get_column_letter(col_i)
            _cell(ws, current_row, col_i,
                  f"=SUM({col_l}{data_start}:{col_l}{data_end})",
                  fill=FILLS["total"], font=_font(bold=True))
        ws.row_dimensions[current_row].height = 16
        all_total_rows.append(current_row)
        current_row += 1

    # ── Grand total ───────────────────────────────────────────────────────────
    _cell(ws, current_row, 4, "GRAND TOTAL",
          fill=FILLS["grand"], font=_font("FFFFFF", bold=True, size=11))
    for col_i in range(N_FIXED + 1, COL_TOTAL + 1):
        col_l = get_column_letter(col_i)
        refs  = "+".join(f"{col_l}{r}" for r in all_total_rows)
        _cell(ws, current_row, col_i, f"={refs}",
              fill=FILLS["grand"], font=_font("FFFFFF", bold=True))
    ws.row_dimensions[current_row].height = 20

    wb.save(output_path)
    print(f"  Saved: {output_path}")
