# VDOT SWM Basin Generator: VBA port contract

Source of truth: `..\VDOT_SWM_Basin_Generator.py` (Python / MSPy / PyQt5, ~4,700 lines).
Target: a native MicroStation 2026 VBA project `VDOT_SWM_Basin_Generator` (.mvba) that behaves and
looks like the Python tool. Every module below is a text file in this folder, imported into the VBA
project by a build script (`VBComponents.Import` for .bas/.cls, a form created with
`VBComponents.Add(3)` whose code module is filled from `frmSWM.txt` via `CodeModule.AddFromFile`).

## General VBA rules (all modules)
- First lines: `.bas` → `Attribute VB_Name = "modX"`; `.cls` →
  ```
  VERSION 1.0 CLASS
  BEGIN
    MultiUse = -1  'True
  END
  Attribute VB_Name = "clsX"
  Attribute VB_GlobalNameSpace = False
  Attribute VB_Creatable = False
  Attribute VB_PredeclaredId = False
  Attribute VB_Exposed = False
  ```
  then `Option Explicit`. `frmSWM.txt` has NO header: it starts with `Option Explicit`.
- VBA7 64-bit: every `Declare` must be `Declare PtrSafe` and handles are `LongPtr`.
- Identifiers cannot start with `_`: Python `_foo` → `foo` (or `PFoo` if it would collide).
- **VBA is case-insensitive.** `D` and `d`, `R` and `r`, `L` and `l`, `W` and `w` are the SAME name.
  Rename locals that would collide with members, parameters or module functions (e.g. Python
  `r = self.r` and member `R0` are fine, but a local `d` inside a class with member `D` is NOT;
  use `dd`, `rr`, `LL`, `WW`, etc.). Never name a variable like a VBA keyword/function
  (`Len`, `Left`, `Right`, `Mid`, `Int`, `Fix`, `Sgn`, `Abs`, `Atn`, `Log`, `Exp`, `Sqr`, `Val`,
  `Str`, `Date`, `Time`, `Name`, `Type`, `Property`, `Step`, `To`, `Is`, `Mod`, `And`, `Or`, `Not`,
  `Xor`, `Eqv`, `Imp`, `Me`, `Next`, `Loop`, `Rem`, `Error`, `Stop`, `End`, `Get`, `Let`, `Set`,
  `Open`, `Close`, `Print`, `Line`, `Input`, `Width`, `Seek`, `Lock`, `Shared`, `Option`,
  `Point`, `Point3d`, `Level`, `Element`, `Color`) etc.
- No `IIf` with side effects. VBA does not short-circuit `And`/`Or`: guard array/Nothing access
  with nested `If`s.
- Math: `Pi = 3.14159265358979`, `Atn2` must be implemented (`modGeom.Atan2(y, x)`),
  `Sqr`, `Log` (natural), `Abs`, `Sgn`. `Int()` floors toward -inf; Python `int()` truncates →
  use `Fix()`. Python `round(x, n)` → `modGeom.RoundN(x, n)` (half away from zero is fine).
  Python `math.ceil` → `modGeom.Ceil`, `math.floor` → `modGeom.Floor`, `max/min` →
  `modGeom.MaxD(a, b)` / `MinD(a, b)`; `math.radians/degrees` → `Rad`, `Deg`;
  `math.hypot` → `Hypot`; `math.acos/asin` → `ACos`/`ASin` (clamped); `atan` → `Atn`.
- Strings: Python `"%.2f" % x` → `Format$(x, "0.00")`; `"%,.0f"` → `Format$(x, "#,##0")`.
  Provide `modGeom.F(x, dec)` = fixed decimals with "-" sign, and `modGeom.FC(x, dec)` = with
  thousands separators. Unicode characters (×, ≥, ≤, °, ², ³, ±, —) must be built with
  `ChrW(&H...)`; the VBA editor is ANSI. Use `modConst.U_GE`, `U_LE`, `U_DEG`, `U_SQ`, `U_CU`,
  `U_TIMES`, `U_MDASH`, `U_PLUSMN`, `U_ARROW` (→), `U_CHECK` (✓) constants
  (defined as Public functions returning `ChrW(...)` because constants cannot call ChrW).
- Errors: engine code should not use `On Error Resume Next` blanket-style; UI/writer code may
  trap errors and report them in the status line.

## Data representation
| Python | VBA |
|---|---|
| point `(x, y, z)` or `(x, y)` | `Variant` holding `Double(0 To 2)`; 2-D points use z = 0. Build with `modGeom.P3(x, y, z)` / `P2(x, y)`. Access `p(0)`, `p(1)`, `p(2)`. |
| polyline / ring / polygon (list of points) | 0-based `Variant` array of points (`Variant(0 To n-1)`). Empty list = `Empty` (test `modGeom.NPts(a) = 0`; `NPts` returns 0 for Empty/uninitialised). |
| other lists (faces, checks, parts, contours, rows...) | `Collection` (1-based!). |
| list of numbers | `Variant` array of Double, or `Double()` where convenient. |
| tuple | `Array(...)` (0-based Variant array). |
| dict | `Scripting.Dictionary` created with `CreateObject("Scripting.Dictionary")`, declared `As Object`. Keys are case-sensitive strings (set `.CompareMode = 0`, the default). |
| `None` | `Empty` for values, `Nothing` for objects, `Null` only where stated. |
| lambda / callback | not available: restructure (e.g. pass a mode code and parameters, or use a `Select Case` dispatcher inside the class). |

Helpers in `modGeom` for building arrays: `PtList` = Collection of points → `ColToArr(col)` returns a
0-based Variant array (Empty when the collection is empty). `ArrRev(a)`, `ArrSlice(a, i0, i1)`,
`ArrConcat(a, b)`, `ArrAppend(a, pt)` (returns new array).

## Modules and ownership
| File | Contents | Python lines | Owner |
|---|---|---|---|
| `modConst.bas` | constants, `DefaultParams()`, choice lists, item-type defs, `LEVEL_REFS`, table colours, unicode helpers | 119–312, 760–862, 2080–2090 | engine |
| `modGeom.bas` | vector/polygon helpers, frame/pipe helpers, poly utilities, `Atan2`, `F`, `FC`, `RoundN`, array helpers | 313–455, 499–647 | engine |
| `clsMeshPart.cls` | MeshPart | 460–498 | engine |
| `clsGroundTIN.cls` | GroundTIN with own Delaunay (Bowyer–Watson) + grid + plane fallback | 648–765 | engine |
| `clsBasinDesign.cls` | BasinDesign (everything) | 865–2075 | engine |
| `modTable.bas` | `tbl_wrap`, TableLayout (as a small class `clsTableLayout.cls` or arrays), `round_rect_pts`, `short_ref`, `calc_table_layout`, `part_plan_area` | 2076–2303 | engine |
| `modWriter.bas` | MstnWriter + MstnGround + level display helpers | 2304–2940 | io |
| `clsPickShape.cls` | element locate (ILocateCommandEvents) for the AOI shape | 2941–2985 | io |
| `clsPickPoint.cls` | data-point pick (IPrimitiveCommandEvents) for the calc-table corner | 2986–3021 | io |
| `modPreview.bas` | GDI rendering of plan / section / dims / table previews to a BMP file; theme colours | 3022–3670 | preview |
| `modReport.bas` | PDF design report (HTML/SVG → headless Edge / Chrome `--print-to-pdf`, HTML fallback) | report section | io |
| `clsSheetBuilder.cls` | Python `SheetBuilder`: plan-sheet primitive list + leader placement grid | plan sheet section | sheet |
| `modSheet.bas` | Python plan sheet: `text_box`, `clip_polyline_rect`, `sheet_border_builtin`, `build_plan_sheet` and helpers, `plan_sheet_svg`, `write_plan_sheet_pdf`, `sheet_border_path`, `write_plan_sheet_dgn` (DGN part in `modWriter.W_WriteSheet`) | "Plan sheet - VDOT ..." banner to `_mstn_pump` | sheet |
| `modFix.bas` | Python `fix_candidates`, `suggest_fixes`, `auto_fix` (compliance fix suggestions; each candidate verified on a light trial design) | after `stage_conflicts` | engine |
| `frmSWM.txt` | UserForm code (controls created at runtime), `clsCtl.cls` event sink | 3672–4707 | ui |
| `modMain.bas` | `Sub Main()` shows `frmSWM` modeless; callback entry points for pick classes | 4708–4730 | ui |

## Public API (names are fixed — everyone codes against these)

### modConst
- `Public Const APP_TITLE = "VDOT Permanent SWM Basin Generator"`, `APP_AUTHOR`, `BUILD_DATE`,
  `REF_MANUAL = "VDOT Drainage Manual Ch. 11 (Jul 2026)"`, `G_ACC = 32.2`, `EPS = 1e-9`.
- `Public Const ST_PASS = "PASS"`, `ST_WARN = "WARN"`, `ST_FAIL = "FAIL"`, `ST_INFO = "INFO"`.
- `Function DefaultParams() As Object` → Dictionary with EXACTLY the Python `DEFAULTS` keys/values
  (Double for numbers, Long for ints like `corner_seg`, `ct_major`, `n_collars`, Boolean for bools,
  String for strings).
- `Function BASIN_TYPES()`, `PIPE_MATERIALS()`, `SEEPAGE_TYPES()`, `ES_LININGS()`,
  `UNIT_CHOICES()`, `GROUND_SOURCES()`, `TERRAIN_Z_MODES()`, `CT_LABEL_MODES()`, `ES_SIDES()`
  (`"+Y side"`, `"-Y side"` — check the Python UI for the exact list), `LEVELS_OFF()`, `LEVEL_SWITCHES()` (LEVELS_OFF + HYD_SWM_ORIGIN), `ELEV_KEYS()`
  → 0-based Variant arrays of String.
- `ITEM_LIB`, `ITEM_TYPE`, `CONTOUR_ITEM_TYPE` constants; `Function ITEM_PROPS()` → array of
  `Array(name, "s"|"d")`; `Function WATER_ITEM_TYPES() As Object` → Dictionary level →
  `Array(typeName, propsArray)`; `Function LEVEL_REFS() As Object`.
- `TBL_LEVEL`, `Function TBL_RGB(name) As Variant` (→ `Array(r, g, b)`), `Function
  TBL_STATUS_RGB(status)`, `TBL_CW = 0.66`.
- Unicode helper functions listed above.

### modGeom (Python name → VBA name, same semantics)
`v_add, v_sub, v_mul, v_dot, v_cross, v_len, v_unit, lerp3, poly_area_xy, line_intersect_2d,
offset_ring, fillet_poly, clip_halfplane_x, bisect, frame_point, pipe_frame, add_extruded_profile,
add_annular_tube, add_cylinder, poly_area_centroid, point_in_poly, dist_to_poly_edges,
resample_polyline, min_area_rect_axis` keep their Python names (VBA allows underscores inside names).
Functions taking callbacks (`offset_ring`, `fillet_poly`, `bisect`) get VBA-specific signatures
chosen by the engine owner (documented in the module header) — only the engine uses them.
`poly_area_centroid(poly)` returns `Array(area, cx, cy)`; `min_area_rect_axis(poly)` returns the same
tuple as Python as a Variant array.

### clsMeshPart
Public fields: `Name As String`, `LevelName As String`, `Rgb As Variant` (`Array(r, g, b)` Longs),
`Transparency As Double` (0..1), `Weight As Long`, `Elev As Variant` (Empty = None),
`Faces As Collection` (each item = Variant array of 3-D points, ≥ 3 vertices, planar or near-planar).
Methods: `Init(name, levelName, rgb, Optional transparency = 0, Optional weight = 0)`,
`AddFace(pts)` (= Python `add`, with the same duplicate/degenerate filtering),
`AddBox(xmin, xmax, ymin, ymax, zmin, zmax)`, `AddPlanPrism(plan, zbot, ztop)`.

### clsGroundTIN
`Init(contours As Collection, aoi As Variant, source As String)` — contours = Collection of point
arrays in design-file feet (world X, Y, Z); raises an error (`Err.Raise vbObjectError + 1, , msg`)
with the Python message when < 3 distinct points. Public: `Contours As Collection`, `Aoi As Variant`,
`Source As String`, `NPts As Long`, `ZMin As Double`, `ZMax As Double`. Methods: `Z(x, y) As Double`,
`PlaneZ(x, y)`, `Inside(x, y) As Boolean`, `FindTri(x, y)` (Python `find`). Delaunay must handle
8,000 points in a few seconds (Bowyer–Watson with a grid/walk accelerator, or incremental with
triangle walk). Same cache behaviour is optional.

### clsBasinDesign
- `Sub Init(params As Object, ground As clsGroundTIN)` — copies `DefaultParams()`, overlays
  `params`, runs compute + checks (Python `__init__`). `ground` may be `Nothing`.
- Public fields named like Python attributes: `P As Object` (dict), `R As Object` (dict of results
  with exactly the Python `r` keys), `Checks As Collection` (items `Array(status, title, detail,
  ref)`), `Notes As Collection` (strings), `Tin As clsGroundTIN`, plus every other attribute the UI,
  writer or preview reads: `R0, E, NV, z_out, z_top, has_bench, z_bench, bench_in, bench_out,
  z_sp` (Variant; `Null` when Python has None), `es_geom` (Empty or `Array(c, d_e, n_e, B, m)`),
  `wet, crest_cl, crest_out, R_top_in, toe, tw, inv_out, OD, Dia` (Python `D` – renamed to avoid
  clashes), `riser_x, x_start, x_end, ext_sp, fill_v, grade_rings, has_berm, n_interior, rin_g,
  edge_es` and any others the Python preview/writer/UI uses (grep `d\.` in Python lines
  2091–4707 for the complete list and expose ALL of them as Public).
- Methods with Python names: `to_world(x, y)` → `Array(X, Y)`, `to_local(X, Y)`, `zg(x, y)`,
  `ring_in(z)`, `water_poly(z)`, `area(z)`, `volume_between(z1, z2, Optional dz = 0.05)`,
  `x_wet(z)`, `z_ch(x, y)`, `ea(e)`, `eb(e)`, `emid(ring, e)`, `build_parts() As Collection`
  (of clsMeshPart), `water_items() As Object`, `item_data(basinId As String) As Object`,
  `section_profile()` (point array of `P2(x, z)`), `proposed_contours() As Collection` (items
  `Array(z, isMajor, pts)`), `contour_annotation()` → `Array(lines As Collection, labels As
  Collection)` with lines items `Array(z, major, pts)` and labels items
  `Array(x, y, z, angDeg, txt, major)`, `summary_rows() As Collection` (items `Array(label, value)`),
  `chk(status, title, detail, ref)`.
- `Light As Boolean` (set before `Init`; Python `light=True`): skips the stage-storage volume sweep so trial designs for fix suggestions are fast. Checks are still computed.
- Counts: `CountStatus(st As String) As Long` convenience (number of checks with that status).
- Lists such as `stage_storage` inside `R` → Collection of `Array(z, area, vol)` (same tuple order as
  Python).

### modFix (compliance fix suggestions)
- `SuggestFixes(vals, ground, title, Optional limit = 4) As Collection` ? items `Array(label, changesDict, status)`;
  every candidate is re-run as a `Light` trial design and offered only if the check's rank drops (FAIL?WARN/PASS,
  WARN?PASS) without adding a FAIL elsewhere. PASS results first.
- `AutoFix(vals, ground, done As Collection, left_ As Collection) As Object` ? dictionary of input changes that
  clears as many FAIL checks as possible (`done` = applied labels, `left_` = titles still failing).
- Check titles and candidate labels match the Python edition exactly.

### modTable
`calc_table_layout(d As clsBasinDesign, Optional basinId As String = "", Optional placed As Variant)`
→ `Array(prims As Collection, W As Double, H As Double)`; prim items:
`Array("rect", x0, y0, x1, y1, fill, edge, r)` / `Array("line", x0, y0, x1, y1, rgb, weight)` /
`Array("text", x, y, s, size, rgb, just, bold)` (rgb/fill/edge = `Array(r, g, b)` or Empty).
Also `round_rect_pts(...)`, `tbl_wrap(txt, width, size) As Collection`, `part_plan_area(part)`.

### modWriter (io owner)
- `Function W_Init(unitName As String) As Boolean` — sets up unit factor (feet → master units of the
  active model), checks 3-D, caches levels/colours. Module-level state replaces the Python object;
  `Public W_ItemData As Object` (Nothing = do not attach), `Public W_WaterData As Object`,
  `Public W_ItemErrors As Long`, `Public W_ItemOk As Long`.
- `Function W_Write(parts As Collection, x0, y0, rotDeg, gg As Long) As Collection` → IDs
  (element IDs as `DLong` → store as String via `DLongToString`, or the Element objects; owner
  decides, but `W_Delete(ids)` must accept what it returns). Each MeshPart → ONE cell
  (named after the part) of planar 3-D shape elements (one per face, faces with > 5000 vertices
  split), with level, colour (RGB → nearest/added colour table index or true colour), weight,
  transparency (`Element.Transparency` if available) and graphic group `gg`.
- `W_WriteContours(lines, labels, x0, y0, rotDeg, gg, textH) As Collection`
- `W_WriteTable(prims As Collection, X0, Y0, Z0, h, gg) As Collection`
- `W_Delete(ids As Collection) As Long`
- `W_SetLevelsDisplay(names As Variant, onOff As Boolean) As Long`,
  `W_GetLevelDisplay(name As String) As Variant` (True/False, or Null if the level doesn't exist).
- Item types exactly as Python (`ITEM_LIB`, `ITEM_TYPE`, `CONTOUR_ITEM_TYPE`, `WATER_ITEM_TYPES`;
  contours carry only `Elevation`; water levels and trench carry only their own type).
- Ground: `G_ShapeFromSelection() As Variant` (AOI point array in feet, or Empty),
  `G_ShapeFromElement(el As Element) As Variant`,
  `G_ReadContours(aoi, levelFilter As String, bufferFt As Double, spacingFt As Double,
  Optional maxPts As Long = 8000) As Variant` → `Array(contours As Collection, statusText As String)`
  scanning the active model + attached references (with their transforms) for linear elements
  whose level name contains `levelFilter` (case-insensitive, `*`/`;` handling as in Python), and
  terrain-model elements if they can be read (document limitation otherwise).
- Pick tools: `Sub StartPickShape()` (starts `clsPickShape`; on accept calls
  `frmSWM.OnShapePicked el` / on failure `frmSWM.OnPickFailed msg`), `Sub StartPickPoint(prompt)`
  (calls `frmSWM.OnPointPicked x, y, z` with feet coordinates, or `frmSWM.OnPickFailed`).
  `frmSWM` here means the single running form instance `modMain.gForm`.

### modPreview (preview owner)
Renders with GDI (CreateDIBSection 24-bit, `Polygon`, `Polyline`, `LineTo`, `TextOutW`,
`CreateFontW` "Segoe UI", alpha emulation by blending where Python uses translucent brushes) into a
BMP file and returns its path; the form loads it with `LoadPicture`.
- `Public gDark As Boolean` (theme), `Function TC(hexDark As String) As Long` (theme colour → BGR
  Long using the Python `LIGHT_MAP`), `Function HexToRGB(hex) As Long`.
- `Function RenderPreview(mode As String, d As clsBasinDesign, wPx As Long, hPx As Long,
  zoom As Double, panX As Double, panY As Double, Optional tin As clsGroundTIN) As String` —
  `mode` ∈ `"plan"`, `"section"`, `"dims"`, `"table"`. Draws exactly what the Python
  `PreviewWidget` / `TablePreview` paint (same colours, legend, labels, dimensions) and returns the
  temp BMP path (`Environ$("TEMP") & "\swm_prev_<mode>.bmp"`, alternate between two filenames per
  mode so LoadPicture never reads a stale cached file).
- `RenderLogo(wPx, hPx) As String` — VDOT-style logo bitmap for the header (draw the text logo with
  GDI if the SVG can't be rendered; if `VDOT_logo.png`/`.bmp` sits next to the .mvba, use it).

### Plan sheet (sheet owner: `modSheet.bas`, `clsSheetBuilder.cls`, `modWriter.W_WriteSheet`)
Port of the Python "Plan sheet - VDOT SWM BASIN #n DETAIL SHEET" section; same layout numbers,
text, leaders, scales (plan S, section H / V) and primitive order, so the PDFs match the Python ones.
- Primitives (sheet inches, origin lower-left of the 35" x 23" sheet), items of `clsSheetBuilder.Prims`:
  `Array("pl", pts, w, style, layer, closed, fill)` (pts = 0-based array of `Array(x, y)`; fill
  Empty / `"solid"` / `"white"`), `Array("tx", x, y, s, h, rot, just, layer, font)` (one item per
  text line; just = Python two-letter code, e.g. `"LB"`, `"CC"`, `"RT"`),
  `Array("el", cx, cy, rx, ry, w, layer, fill)`.
  Layers are the level names (`LV_SHEET`, `LV_SHEET_GRID`, the `HYD_SWM_*` levels; `"WATER"` →
  `HYD_SWM_SHEET_WSEL` (blue) in the DGN).
- `clsSheetBuilder`: `pl`, `Seg` (Python `line`), `rect`, `tx`, `TextBox` / `BoxOf`, `el`, `arrow`,
  `leader`, `PlaceLeader` (occupancy grid + box list, same candidate order as Python), `hatch`, `dots`.
- `modSheet`: `SheetInfo(p)` (= `sheet_info_defaults`, trimmed `sh_*` strings),
  `BuildPlanSheet(d, info, contentOut, borderOut) As Object` (meta dict `S`, `H`, `V`, `n`),
  `SheetBorderBuiltin(b)`, `ClipPolylineRect`, `PlanSheetSvg(prims, pageW, pageH)`,
  `WritePlanSheetPdf(prims, pdfPath, sizeName, okPdf) As String` (SVG in HTML → `modReport.HtmlToPdf`
  at the `SHEET_PAGE(sh_size)` page size; returns the PDF, else the `.html` beside it),
  `SheetAllPrims(content, border)` (border first), `SheetBorderPath(p)` (`sh_border`, else
  `SHEET_BORDER_FILE` = `VDOT_Plan_Sheet_Border.dgn` in the folder of the .mvba),
  `WritePlanSheetDgn(content, border, meta, p, unitName, modelName, note) As Long`.
- `clsBasinDesign` helpers used by the sheet: `contour_annotation_ex(cts, mode, textH, labelSp)`
  (generalised `_contour_annotation`), `grade_faces()` (grading mesh faces for `_grade_sampler`),
  `slice_tris(tx, ty, tz, nT, iv, maj)` (contours of a triangle set).
- `modConst`: `LV_SHEET = "HYD_SWM_SHEET"`, `LV_SHEET_GRID = "HYD_SWM_SHEET_GRID"`, the `sh_*`
  defaults (`sh_basin_no`, `sh_size`, `sh_output`, `sh_border`, `sh_route`, `sh_project`,
  `sh_sheet_no`, `sh_pm`, `sh_survey`, `sh_design`, `sh_sue`), `SHEET_SIZES()`, `SHEET_PAGE(size)`,
  `SHEET_OUTPUTS()`.
- `modWriter.W_WriteSheet(content, border, S, borderPath, unitName, baseName, nameOut, noteOut)`
  (Python `SheetDgnWriter`): adds a unique sheet model `"SWM Basin n Sheet"` (`msdModelTypeSheet`,
  falling back to a normal model), activates it (Create* elements take the active model's 2D/3D),
  copies the border DGN (`OpenDesignFileForProgram`, `CopyElement`, then the Python `copy_border`
  scale/offset transform: plot-shape origin `BORDER_ORIGIN_FT`, 1" = 100' → 1" = S'), else writes
  the built-in border primitives; then the content (shapes/linestrings/ellipses/text ByLevel with the
  primitive weight, line style and fill; text justification maps the Python baseline codes `LB` /
  `CB` / `RB` to the Bottom variants). The caller runs `MODEL ACTIVE "name"` and
  `FIT VIEW EXTENDED`.

### frmSWM / modMain (ui owner)
- `modMain.Main` creates `Public gForm As frmSWM`, shows it `vbModeless`.
- Form public callbacks: `OnShapePicked(el As Element)`, `OnPointPicked(x, y, z)`,
  `OnPickFailed(msg As String)`.
- Same layout as Python: header (logo, title, subtitle, PASS/WARN/FAIL chips, dark-mode toggle),
  left MultiPage of input tabs (Site, Geometry, Embankment, Hydraulics, Outlet Works, Options,
  Plan Sheet —
  match the Python tab names/groups/order exactly), right MultiPage of previews (Preview, Cross
  Section, Dimensions (editable grid), Compliance, Summary, Calc Table) with zoom +/−/fit buttons,
  footer status + buttons (Export Report, Plan Sheet..., Place Calc Table, Delete All, Generate 3D
  Basin, Close).
- Plan Sheet tab: groups Sheet (`sh_basin_no`, `sh_size`, `sh_output`, `sh_border` + browse button),
  Title block (`sh_route`, `sh_project`, `sh_sheet_no`), Header (`sh_pm`, `sh_survey`, `sh_design`,
  `sh_sue`) and Contents (description). Text fields are kind `"t"` with placeholder labels
  (`mPh`), so they flow through `GetValues` / save / load / reset like every other input. The
  footer "Plan Sheet..." button runs `ExportPlanSheet` (Python `export_plan_sheet`): PDF save
  dialog when the output includes a PDF, DGN sheet model when it includes DGN, status
  `"Plan sheet: ..."`, opens the PDF.
  Resizable (use `Declare PtrSafe` `GetWindowLongPtr/SetWindowLongPtr` WS_THICKFRAME|WS_MAXIMIZEBOX
  on the form hwnd from `FindWindow("ThunderDFrame", caption)` and relayout in
  `UserForm_Resize`). Theme colours from `modPreview.TC`. Settings (theme, window size) persisted
  with `SaveSetting "VDOT", "SWM Basin Generator", ...`.
- Recompute is debounced with `Application.OnTime`-style alternative: MicroStation VBA has no
  OnTime, so recompute directly on change events (guard re-entrancy with a flag).

## Compiler limits and gotchas (read before writing code)
- Max 24 line continuations (`_`) per statement; procedure compiled size < 64 KB (split very long
  Subs like `compute`, `checks`, `build_parts`, `calc_table_layout`, the form's build routine into
  several private Subs); max ~255 arguments; no nested functions.
- Access dictionary members explicitly: `d.P.Item("L")`, `d.R.Item("Qp")` (never `d.P("L")`).
  Inside the class: `P.Item("L")` or a typed local copy (`Dim pL As Double: pL = P.Item("L")`).
- Use `Set` for object assignment; Variant items that may hold objects need `IsObject` checks.
- `Collection` items cannot be modified in place; rebuild or store arrays.
- Arrays inside Variants: `a(i)(0)` works for reading nested arrays; to modify a nested
  element, copy out, modify, write back.
- Use `CDbl` when reading numeric values out of the dictionary into arithmetic that might see
  `Empty`.
- Declare every variable (`Option Explicit`); prefer `Double` / `Long`.
- VBA names are case-insensitive: a local or parameter named like a module-level variable or a
  function (e.g. `ua` vs. array `uA`, `maxd` vs. `MaxD()`) silently shadows it; keyword-like names
  (`dO` = `Do`) do not compile. Module-level declarations must precede every procedure.
- Elements built with `CreateLineElement2` / `CreateTextElement1` / ... take the dimension of the
  ACTIVE model; activate a 2D sheet model before adding elements to it (else msdError 32768).
- MicroStation VBA type library (MicroStationDGN) reference is available, along with Scripting,
  MSForms, stdole. Members can be listed with
  `powershell -NoProfile -ExecutionPolicy Bypass -File "\\?\C:\Users\Robert.Ratliff\.copilot\chats\2026-12-14\create-a-python-script-that-works-in-mic-88f75db4\tl.ps1" -Type <InterfaceName> -Filter <regex>`
  (read-only; e.g. `-Type _Application -Filter Create`).
- Reference VBA code for MicroStation in this workspace (good idioms, locate class, GDI, forms):
  `C:\ProgramData\Bentley\MicroStation 2026\Configuration\WorkSpaces\Test\WorkSets\Test\Standards\macros\USGS_StreamStats_VDOT*.bas|.cls|.frm`.
