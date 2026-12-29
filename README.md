# VDOT Permanent SWM Basin Generator for MicroStation

Generates a **3D permanent stormwater management (SWM) basin** in MicroStation and checks it
against **VDOT Drainage Manual Chapter 11 (July 2026)** and the VDOT Road & Bridge Standards.

**Website:** https://robertratliff-bentley.github.io/VDOT_SWM_Basin_Generator/

Two equivalent editions are included. They share the same UI, the same calculations and the same output:

| Edition | File | Runs in |
|---|---|---|
| Python (MSPy + PyQt5) | [`python/VDOT_SWM_Basin_Generator.py`](python/VDOT_SWM_Basin_Generator.py) | MicroStation 2023+ PowerPlatformPython |
| Native VBA | [`vba/VDOT_SWM_Basin_Generator.mvba`](vba/VDOT_SWM_Basin_Generator.mvba) | MicroStation VBA (64-bit) |

![Python UI](docs/img/python_ui.png)

![Plan sheet](docs/img/plan_sheet.png)

![Plan sheet as a DGN sheet model in MicroStation](docs/img/sheet_model.png)

## Features

- 3D meshes for the basin floor, interior slopes, safety bench, embankment, daylight to existing ground, cutoff trench, SWM-1 (rectangular) or SWM-DR (circular) riser with an HDPE or galvanized SWM-DR trash rack and optional anti-vortex plate, RCP barrel with anti-seep collars and an SWM-DR cradle, emergency (auxiliary) spillway, outlet riprap, and transparent WQ / Design / Q100 water surfaces.
- Existing ground from **contours in the file (TIN)** (the default): pick an AOI shape and the tool reads contour linework on levels containing `CONT`, plus terrain models, then builds the basin on that ground.
- A live compliance panel (PASS / WARN / FAIL), cross section, dimensions, stage-storage, and a calculation table that can be placed in the DGN.
- Proposed and existing contours with labels.
- Item types on the water surfaces, contours and cutoff trench (elevation and related calculation).
- Export a PDF design report with the plan, section and calculation-table images plus every calculation, check and the stage-storage table.
- Build a **VDOT plan sheet** (*Plan Sheet...* button): plan, Sections A-A and B-B with WQV / 10-yr / 100-yr water surfaces, the Basin Data table, legend, notes and scale bars. The plan is always drawn north-up (matching the design file), whatever the basin rotation. Output is a PDF and/or a DGN sheet model that uses the VDOT border in `VDOT_Plan_Sheet_Border.dgn` (keep it beside the script or `.mvba`).
- Save, load and reset designs as `.json` files, and set the basin origin with *Pick Origin Point* (no AOI shape needed).
- Out-of-order stage elevations get a red border and a tooltip. Override fields show **Auto** when computed.
- Click a PASS / WARN / FAIL chip to filter the compliance list. Double-click a check to jump to its input.
- **Suggest fixes** for any FAIL / WARN check: the tool tries candidate input changes (for example moving the emergency spillway onto natural ground, armouring it with riprap, widening the top, raising the embankment, adding the cradle), re-runs the design for each, and lists only the verified ones with the resulting status. Apply one with a click, or use **Fix All FAILs** to apply the first verified fix for every FAIL after a confirmation.
- *Delete All* removes every 3D basin, calculation table and plan-sheet model placed this session in one click, after a confirmation that lists them (it switches off an active sheet first), then resets every input to its default and clears the picked AOI / contour ground.
- Light and dark modes.

## VDOT Chapter 11 criteria checked

| Criterion | Requirement |
|---|---|
| Freeboard | ≥ 1.0 ft above the 100-yr WSEL with an emergency spillway; ≥ 2.0 ft without one |
| Side slopes | 3H:1V or flatter inside and outside (2H:1V only with geotechnical approval) |
| Spillway capacity | Principal + emergency spillways pass the 100-yr storm without overtopping; the emergency spillway is in natural ground or a vegetated channel |
| Principal spillway | VDOT SWM-1 (rectangular) or SWM-DR (circular 30-96 in.) precast or cast-in-place concrete riser |
| Trash rack | SWM-DR HDPE / galvanized tables (A-E, weight), 8 - 1/2 x 6 in. adhesive bolts on E, lockable 2 x 2 ft access door when required, optional anti-vortex plate |
| Barrel | RCP with rubber-gasket joints, anti-seep collars / seepage control, and an SWM-DR concrete cradle |
| Embankment | Top width ≥ 10 ft, cutoff trench, seepage / slope-stability documentation |

## SWM level matrix (all ByLevel)

| Level | Weight | Elements |
|---|---|---|
| HYD_SWM_CONTOUR_PROP | 1 | Proposed basin contours and tie-in grading |
| HYD_SWM_CONTOUR_EXIST | 1 | Existing terrain contours within the footprint |
| HYD_SWM_RISER | 4 | Principal spillway riser, weir notches, intake, trash rack, anti-vortex plate |
| HYD_SWM_PIPE | 4 | Outlet barrel, collars, cradle, underdrain |
| HYD_SWM_EMBANKMENT | 2 | Dam crest, berms, slopes, cutoff trench |
| HYD_SWM_SPILLWAY | 2 | Emergency spillway, control section, riprap |
| HYD_SWM_TEXT | 2 | WQV / 10-yr / 100-yr labels and dimensions |
| HYD_SWM_WATER_POOL | 1 | Permanent pool water surface (wet ponds) |
| HYD_SWM_WATER_WQ / _DESIGN / _Q100 | 1 | Transparent water surfaces, turned off by default; item types carry the elevation and its calculation |
| HYD_SWM_ORIGIN | 2 | 3D origin symbol at the basin insertion point (X/Y/Z axis arrows, node, ring); turn the level off to hide it |
| HYD_SWM_GRADING_LIMITS | 1 | Grading limits (toe of slope / daylight line) on the plan sheet, red dashed |
| HYD_SWM_SHEET_WSEL | 1 | Plan sheet water surface elevation lines, labels and symbols, blue |

## Running

**Python**
1. Copy `VDOT_SWM_Basin_Generator.py` into a folder of your choice (for example your workspace `Standards\Macros`).
2. In MicroStation: **Utilities → Python Manager → Load → Run**, or use the key-in `python load "C:\path\VDOT_SWM_Basin_Generator.py"`.
3. Keep `VDOT_Plan_Sheet_Border.dgn` in the same folder for the plan-sheet border.
4. PyQt5 must be available in MicroStation's Python. Outside MicroStation the script opens in preview-only mode.

**VBA**
1. Copy `VDOT_SWM_Basin_Generator.mvba` into a macro folder on `MS_VBASEARCHDIRECTORIES`.
2. Keep `VDOT_Plan_Sheet_Border.dgn` in the same folder (a copy is in `python/`).
3. Use the key-ins `vba load VDOT_SWM_Basin_Generator` and then `vba run [VDOT_SWM_Basin_Generator]modMain.Main`.

`vba/src/` holds the exported modules and classes so you can review and diff them. The `.mvba` file is the ready-to-run project.

## Disclaimer

This is a design-assist tool. All results must be reviewed and sealed by a licensed professional engineer against the current VDOT Drainage Manual, Road & Bridge Standards, and Virginia DEQ regulations.

Created by Robert Ratliff.
