# Dispatch Planning and Launch Readiness Automation

A tool that converts a raw day of operations route export into a clean, leader ready dispatch workbook for a high volume last mile delivery station. It turns messy planning data into three connected views that a dispatch lead can scan in seconds before vehicles roll.

This repo ships the project two ways: a **Python pipeline** and a **self rebuilding VBA workbook** that does the same job entirely inside Excel. A one page **case study** is included for portfolio use.

> All data in this project is synthetic. The company, facility, delivery partners, route codes, and package counts are invented for demonstration. No proprietary or employer specific information is included.

## The problem

In a last mile delivery operation, the day of operations plan arrives as a wide, unsorted export. A dispatch lead needs to know, quickly and accurately, before vehicles roll: which pad each wave stages at, how many vans go out per wave, and which delivery partners cover what. Reading that off a raw grid is slow and error prone, especially under launch time pressure.

## What the tool produces

A formatted workbook with three tabs:

1. **Dispatch Summary (Launch Readiness):** one row per pad and wave, showing van count and the delivery partners covering it, with per partner van counts when more than one partner shares a wave. This is the view a lead uses at launch.
2. **Route Detail:** every route with full metadata (pad, wave, route code, partner, staging position, packages, zones, planned duration, service type), sorted by wave then staging.
3. **DSP Summary:** a per partner rollup with route count, total packages, average packages per route, and the wave range each partner operates across.

## Screenshots

Dispatch Summary, the launch readiness view:

![Dispatch Summary](screenshots/dispatch_summary.png)

Route Detail, every route with full metadata:

![Route Detail](screenshots/route_detail.png)

DSP Summary, the per partner rollup:

![DSP Summary](screenshots/dsp_summary.png)

Portfolio case study page (`case_study.html`):

![Case study](screenshots/case_study_full.png)

## Business rules applied automatically

* **Virtual partner filtering.** In station only partners (for example, internal pickup pseudo partners) are removed from every on road output and from all totals, so van and route counts reflect what actually dispatches.
* **Staging to pad mapping.** Raw staging positions are mapped to physical pads so the summary reflects the floor layout rather than raw codes.
* **Live aggregation.** Van counts, route counts, package totals, and averages are written as Excel formulas (COUNTIFS, COUNTIF, SUMIF) that reference the detail tab, so the workbook recalculates correctly if a planner edits the underlying data.

## Two builds, same logic

### Build A: Python pipeline

```
raw day of ops export  ->  parse and clean  ->  apply business rules  ->  formatted workbook
   (.xlsx, messy grid)      (pandas)            (filter + pad map)         (openpyxl, 3 tabs)
```

Run it:

```bash
python build_dispatch_sheet.py sample_day_of_ops_plan.xlsx
```

That reads the raw plan, drops virtual partners, maps staging to pads, sorts the routes, builds the three tabs with formula driven summaries, and writes `Dispatch_Sheet_Demo.xlsx`.

### Build B: self rebuilding VBA workbook

A single Excel workbook that regenerates its own dispatch tabs from a built in data sheet, with no Python and no external files. The macro logic is a direct port of the Python build.

One time setup (about 20 seconds):

1. Open `DispatchSheet_Starter.xlsx` and press `Alt + F11` to open the Visual Basic editor.
2. Choose `File`, then `Import File`, and select `DispatchAutomation.bas`.
3. Close the editor, then save the file as type Excel Macro-Enabled Workbook (`.xlsm`).

Run it with `Alt + F8`, select `RebuildDispatch`, and click Run. You can also assign the macro to a button (Insert, Shapes, right click, Assign Macro). Edit the Ops Plan sheet and run again to refresh everything.

The macro is shipped as readable `.bas` source on purpose: the logic is transparent for review, and Excel writes a guaranteed valid `.xlsm` once you save after import.

## Portfolio case study

`case_study.html` is a self contained one page case study (problem, approach, the three views, business rules, and tech) suitable for dropping into a portfolio site or hosting as is. It uses no external assets beyond web fonts and carries the synthetic data disclaimer.

## Files in this repo

| File | Purpose |
|------|---------|
| `build_dispatch_sheet.py` | Build A: the Python automation (parse, clean, transform, format) |
| `generate_sample_ops_plan.py` | Creates the synthetic raw input for the Python build |
| `sample_day_of_ops_plan.xlsx` | Example raw day of ops export (fictional) |
| `Dispatch_Sheet_Demo.xlsx` | The finished workbook produced by Build A |
| `DispatchAutomation.bas` | Build B: the self rebuilding VBA macro module |
| `DispatchSheet_Starter.xlsx` | Build B: starter workbook with data and setup instructions |
| `generate_starter_workbook.py` | Recreates the Build B starter workbook |
| `case_study.html` | One page portfolio case study |
| `screenshots/` | Rendered images of the workbook tabs and the case study |
| `LICENSE` | MIT License |

## Tech

Python, pandas for parsing and cleaning, openpyxl for formula construction and Excel formatting, VBA for the in Excel build, and HTML and CSS for the case study. The output workbook is a standard `.xlsx` with styled headers, alternating row shading, frozen panes, and zero formula errors.

## What this demonstrates

Taking unstructured operational data and turning it into a usable execution tool, encoding real business rules into a repeatable process, and building formula driven outputs that stay correct when the data changes. Delivering the same logic as both a scripted pipeline and a self contained Excel tool shows the work can meet a team where it already operates. It connects technical automation to an operational outcome: faster, more accurate launch readiness with less manual sorting.

## License

Released under the MIT License. See `LICENSE` for details.
