"""Build the starter workbook for the VBA version: an Ops Plan data sheet
(including virtual rows the macro will filter) plus a Read Me First sheet.
All data is synthetic. Same seed as the Python demo for consistency."""

import random
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(7)
DSPS = ["SMDC", "VNGD", "RVSC", "PNCL", "CRSC", "BCRP"]
WAVES = ["09:45", "10:15", "10:45", "11:15", "11:45"]
STAGING_LETTERS = list("ABCDEFGHJKLMNPQRST")
SERVICE_TYPES = ["Standard", "Standard", "Standard", "Same-Day", "Subscribe & Save"]

rows, seq = [], 1000
for wave in WAVES:
    for _ in range(random.randint(10, 16)):
        seq += 1
        rows.append([f"CX-{seq}", random.choice(DSPS), wave,
                     f"{random.choice(STAGING_LETTERS)}{random.randint(1,8)}",
                     random.randint(140, 320), random.randint(1, 4),
                     round(random.uniform(7.5, 10.5), 1),
                     random.choice(SERVICE_TYPES)])
for _ in range(4):
    seq += 1
    rows.append([f"IS-{seq}", "ISVP", random.choice(WAVES), "Z0",
                 random.randint(20, 60), 0, 0.0, "In-Station"])
random.shuffle(rows)

wb = Workbook()
ops = wb.active
ops.title = "Ops Plan"
headers = ["Route Code", "DSP", "Wave", "Staging", "Packages",
           "Zones", "Planned Duration (hrs)", "Service Type"]
ops.append(headers)
for c in range(1, len(headers) + 1):
    cell = ops.cell(row=1, column=c)
    cell.font = Font(name="Arial", bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="2C7A7B")
    cell.alignment = Alignment(horizontal="center")
ops.column_dimensions["C"].number_format = "@"
for row in rows:
    ops.append(row)
# keep wave column as text so "09:45" stays a string
for r in range(2, len(rows) + 2):
    ops.cell(row=r, column=3).number_format = "@"
    ops.cell(row=r, column=3).value = str(ops.cell(row=r, column=3).value)
widths = [12, 8, 9, 10, 11, 8, 20, 16]
for i, w in enumerate(widths, 1):
    ops.column_dimensions[get_column_letter(i)].width = w
ops.freeze_panes = "A2"

# Read Me First sheet
rm = wb.create_sheet("Read Me First", 0)
rm.column_dimensions["A"].width = 3
rm.column_dimensions["B"].width = 100
steps = [
    ("Dispatch Planning and Launch Readiness Automation (VBA)", "title"),
    ("", ""),
    ("This workbook regenerates its own dispatch tabs from the Ops Plan sheet, entirely inside Excel.", "body"),
    ("All data here is synthetic and built for portfolio demonstration.", "body"),
    ("", ""),
    ("One time setup (about 20 seconds):", "h2"),
    ("1. Press Alt + F11 to open the Visual Basic editor.", "body"),
    ("2. Choose File, then Import File, and select DispatchAutomation.bas.", "body"),
    ("3. Close the editor. Press Ctrl + S and save this file as type Excel Macro-Enabled Workbook (.xlsm).", "body"),
    ("", ""),
    ("Run it:", "h2"),
    ("Press Alt + F8, select RebuildDispatch, and click Run.", "body"),
    ("Or add a button: Insert, Shapes, draw a rectangle, right click, Assign Macro, pick RebuildDispatch.", "body"),
    ("", ""),
    ("What it produces:", "h2"),
    ("Dispatch Summary  (Pad, Wave, Vans, DSPs) as the launch readiness view, shown first.", "body"),
    ("Route Detail  (every route with full metadata, sorted by wave then staging).", "body"),
    ("DSP Summary  (per partner routes, packages, average, and wave range, formula driven).", "body"),
    ("", ""),
    ("Business rules applied automatically:", "h2"),
    ("In station virtual partners (ISVP) are filtered out of every output and total.", "body"),
    ("Staging positions are mapped to physical pads.", "body"),
    ("Van, route, and package totals are written as live Excel formulas.", "body"),
    ("", ""),
    ("Edit the Ops Plan sheet and run RebuildDispatch again to refresh everything.", "body"),
]
r = 1
for text, kind in steps:
    cell = rm.cell(row=r, column=2, value=text)
    if kind == "title":
        cell.font = Font(name="Arial", bold=True, size=15, color="1B3A4B")
    elif kind == "h2":
        cell.font = Font(name="Arial", bold=True, size=11, color="2C7A7B")
    else:
        cell.font = Font(name="Arial", size=10)
    r += 1
rm.sheet_view.showGridLines = False

wb.save("DispatchSheet_Starter.xlsx")
print(f"Wrote DispatchSheet_Starter.xlsx with {len(rows)} ops-plan rows")
