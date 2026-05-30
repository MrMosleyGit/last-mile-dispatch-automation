"""
Dispatch Planning and Launch Readiness Automation
=================================================

Transforms a raw "Day of Ops Plan" route export into a clean, leader-ready
dispatch workbook with three views:

  1. Dispatch Summary  -> Pad / Wave / Vans / DSPs  (the launch-readiness view)
  2. Route Detail      -> every route with full metadata
  3. DSP Summary       -> per-partner rollup with route and package counts

Business rules applied automatically:
  * In-station virtual partners (ISVP) are filtered out of all on-road outputs.
  * Staging letters are mapped to physical pads.
  * Aggregations use live Excel formulas so the workbook recalculates if edited.

This is an original demonstration project built on fully synthetic data.
Usage: python build_dispatch_sheet.py sample_day_of_ops_plan.xlsx
"""

import sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---- Configuration -------------------------------------------------------

VIRTUAL_DSPS = {"ISVP"}  # in-station only, never dispatched on-road

PAD_MAP = {
    "A": "West Pad 1", "B": "West Pad 1", "C": "West Pad 1",
    "D": "West Pad 2", "E": "West Pad 2", "F": "West Pad 2",
    "G": "West Pad 3", "H": "West Pad 3", "J": "West Pad 3",
    "K": "East Pad 1", "L": "East Pad 1", "M": "East Pad 1",
    "N": "East Pad 2", "P": "East Pad 2", "Q": "East Pad 2",
    "R": "East Pad 3", "S": "East Pad 3", "T": "East Pad 3",
}
PAD_ORDER = ["West Pad 1", "West Pad 2", "West Pad 3",
             "East Pad 1", "East Pad 2", "East Pad 3"]

# Palette (intentionally generic, not tied to any employer brand)
TITLE_BG = "1B3A4B"
HEADER_BG = "2C7A7B"
ALT_ROW = "E6F4F1"
WHITE = "FFFFFF"
FONT = "Arial"

thin = Side(style="thin", color="BFC9CC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


# ---- Parse ---------------------------------------------------------------

def parse_ops_plan(path):
    """Read the raw route grid out of the messy ops-plan export."""
    df = pd.read_excel(path, sheet_name="Ops Plan", skiprows=6)
    df = df.dropna(subset=["Route Code", "DSP", "Wave"])
    routes = df.to_dict("records")
    # Apply the business rule: drop in-station virtual partners
    routes = [r for r in routes if str(r["DSP"]).strip() not in VIRTUAL_DSPS]
    return routes


def pad_for(staging):
    letter = str(staging)[:1].upper()
    return PAD_MAP.get(letter, f"Unmapped ({letter})")


# ---- Styling helpers -----------------------------------------------------

def style_title(ws, text, ncols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(row=1, column=1, value=text)
    c.font = Font(name=FONT, bold=True, size=14, color=WHITE)
    c.fill = PatternFill("solid", fgColor=TITLE_BG)
    c.alignment = CENTER
    ws.row_dimensions[1].height = 26


def style_headers(ws, headers, row=2):
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=col, value=h)
        c.font = Font(name=FONT, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=HEADER_BG)
        c.alignment = CENTER
        c.border = BORDER
    ws.row_dimensions[row].height = 22


def style_body(ws, first_data_row, last_data_row, ncols, left_cols=()):
    for r in range(first_data_row, last_data_row + 1):
        shade = ALT_ROW if (r - first_data_row) % 2 else WHITE
        for col in range(1, ncols + 1):
            c = ws.cell(row=r, column=col)
            c.fill = PatternFill("solid", fgColor=shade)
            c.border = BORDER
            c.font = Font(name=FONT, size=10)
            c.alignment = LEFT if col in left_cols else CENTER


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ---- Build ---------------------------------------------------------------

def build(routes, out_path):
    wb = Workbook()

    # ---------- Route Detail (built first; other tabs reference it) --------
    rd = wb.active
    rd.title = "Route Detail"
    rd_headers = ["Pad", "Wave", "Route Code", "DSP", "Staging Pad",
                  "Packages", "Zones", "Duration (hrs)", "Service Type"]
    detail = []
    for r in routes:
        detail.append({
            "Pad": pad_for(r["Staging"]),
            "Wave": str(r["Wave"]),
            "Route Code": r["Route Code"],
            "DSP": str(r["DSP"]).strip(),
            "Staging Pad": r["Staging"],
            "Packages": int(r["Packages"]),
            "Zones": int(r["Zones"]),
            "Duration (hrs)": float(r["Planned Duration (hrs)"]),
            "Service Type": r["Service Type"],
        })
    detail.sort(key=lambda d: (d["Wave"], d["Staging Pad"]))

    style_title(rd, "Route Detail", len(rd_headers))
    style_headers(rd, rd_headers)
    for i, d in enumerate(detail):
        rd.append([d[h] for h in rd_headers])
    first = 3
    last = first + len(detail) - 1
    style_body(rd, first, last, len(rd_headers), left_cols=(1, 3, 9))
    set_widths(rd, [13, 9, 12, 8, 12, 11, 8, 14, 16])
    rd.freeze_panes = "A3"

    # Column letters in Route Detail for cross-sheet formulas
    PAD_C, WAVE_C, DSP_C, PKG_C = "A", "B", "D", "F"
    rng = lambda col: f"'Route Detail'!${col}${first}:${col}${last}"

    # ---------- Dispatch Summary -------------------------------------------
    ds = wb.create_sheet("Dispatch Summary")
    ds_headers = ["Pad", "Wave", "Vans", "DSPs"]

    # group by (pad, wave)
    groups = {}
    for d in detail:
        groups.setdefault((d["Pad"], d["Wave"]), []).append(d)

    def pad_sort_key(pad):
        return PAD_ORDER.index(pad) if pad in PAD_ORDER else len(PAD_ORDER)

    ordered = sorted(groups.keys(), key=lambda k: (pad_sort_key(k[0]), k[1]))

    style_title(ds, "Dispatch Summary: Launch Readiness", len(ds_headers))
    style_headers(ds, ds_headers)

    row = 3
    for pad, wave in ordered:
        members = groups[(pad, wave)]
        # van count per DSP within this pad+wave
        by_dsp = {}
        for m in members:
            by_dsp[m["DSP"]] = by_dsp.get(m["DSP"], 0) + 1
        if len(by_dsp) == 1:
            dsp_label = next(iter(by_dsp))
        else:
            dsp_label = ", ".join(f"{k} ({v})" for k, v in sorted(by_dsp.items()))
        ds.cell(row=row, column=1, value=pad)
        ds.cell(row=row, column=2, value=wave)
        # live formula for van count
        ds.cell(row=row, column=3,
                value=(f'=COUNTIFS({rng(PAD_C)},$A{row},{rng(WAVE_C)},$B{row})'))
        ds.cell(row=row, column=4, value=dsp_label)
        row += 1
    last_ds = row - 1
    style_body(ds, 3, last_ds, len(ds_headers), left_cols=(1, 4))
    # total row
    ds.cell(row=row, column=1, value="TOTAL")
    ds.cell(row=row, column=3, value=f"=SUM(C3:C{last_ds})")
    for col in range(1, len(ds_headers) + 1):
        c = ds.cell(row=row, column=col)
        c.font = Font(name=FONT, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=TITLE_BG)
        c.border = BORDER
        c.alignment = CENTER
    set_widths(ds, [14, 10, 9, 30])
    ds.freeze_panes = "A3"

    # ---------- DSP Summary ------------------------------------------------
    sp = wb.create_sheet("DSP Summary")
    sp_headers = ["DSP", "Routes", "Packages", "Avg Pkg/Route", "Wave Range"]
    style_title(sp, "DSP Summary", len(sp_headers))
    style_headers(sp, sp_headers)

    dsps = sorted({d["DSP"] for d in detail})
    row = 3
    for dsp in dsps:
        waves = sorted({d["Wave"] for d in detail if d["DSP"] == dsp})
        wave_range = waves[0] if len(waves) == 1 else f"{waves[0]} to {waves[-1]}"
        sp.cell(row=row, column=1, value=dsp)
        sp.cell(row=row, column=2, value=f'=COUNTIF({rng(DSP_C)},$A{row})')
        sp.cell(row=row, column=3,
                value=f'=SUMIF({rng(DSP_C)},$A{row},{rng(PKG_C)})')
        sp.cell(row=row, column=4, value=f'=IFERROR(C{row}/B{row},0)')
        sp.cell(row=row, column=4).number_format = "0.0"
        sp.cell(row=row, column=5, value=wave_range)
        row += 1
    last_sp = row - 1
    style_body(sp, 3, last_sp, len(sp_headers), left_cols=(1, 5))
    # total row
    sp.cell(row=row, column=1, value="TOTAL")
    sp.cell(row=row, column=2, value=f"=SUM(B3:B{last_sp})")
    sp.cell(row=row, column=3, value=f"=SUM(C3:C{last_sp})")
    sp.cell(row=row, column=4, value=f"=IFERROR(C{row}/B{row},0)")
    sp.cell(row=row, column=4).number_format = "0.0"
    for col in range(1, len(sp_headers) + 1):
        c = sp.cell(row=row, column=col)
        c.font = Font(name=FONT, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=TITLE_BG)
        c.border = BORDER
        c.alignment = CENTER
    set_widths(sp, [10, 9, 11, 15, 18])
    sp.freeze_panes = "A3"

    # order tabs: Summary first, then Route Detail, then DSP Summary
    wb._sheets = [wb["Dispatch Summary"], wb["Route Detail"], wb["DSP Summary"]]
    wb.active = 0
    wb.save(out_path)
    return len(detail), len(dsps), last_ds - 2


if __name__ == "__main__":
    src = sys.argv[1] if len(sys.argv) > 1 else "sample_day_of_ops_plan.xlsx"
    routes = parse_ops_plan(src)
    n_routes, n_dsps, n_groups = build(routes, "Dispatch_Sheet_Demo.xlsx")
    print(f"Built Dispatch_Sheet_Demo.xlsx: {n_routes} routes, "
          f"{n_dsps} DSPs, {n_groups} pad/wave groups")
