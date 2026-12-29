Attribute VB_Name = "modConst"
' ==========================================================================
'  VDOT Permanent SWM Basin Generator - constants, defaults, choice lists
'  (port of VDOT_SWM_Basin_Generator.py lines 119-312, 760-862, 2076-2090)
' ==========================================================================
Option Explicit

Public Const APP_TITLE As String = "VDOT Permanent SWM Basin Generator"
Public Const APP_AUTHOR As String = "Robert Ratliff"
Public Const BUILD_DATE As String = "2026-12-29"
Public Const REF_MANUAL As String = "VDOT Drainage Manual Ch. 11 (Jul 2026)"
Public Const G_ACC As Double = 32.2
Public Const EPS As Double = 0.000000001
Public Const PI_D As Double = 3.14159265358979
' Stand-in for Python float("inf") (VBA cannot hold IEEE infinity safely). modGeom.F prints "inf".
Public Const INF_D As Double = 1E+308

Public Const ST_PASS As String = "PASS"
Public Const ST_WARN As String = "WARN"
Public Const ST_FAIL As String = "FAIL"
Public Const ST_INFO As String = "INFO"

Public Const ITEM_LIB As String = "VDOT SWM Basin"
Public Const ITEM_TYPE As String = "SWM Basin Element"
' Proposed contour lines carry only their elevation
Public Const CONTOUR_ITEM_TYPE As String = "SWM Proposed Contour"

Public Const TBL_LEVEL As String = "SWM-Calc-Table"
Public Const TBL_CW As Double = 0.66          ' average character width / text height (TrueType, conservative)

' VDOT SWM level matrix (Hydraulics level filter). Every element is placed ByLevel (color, style,
' weight). Levels come from the attached level library (Levels_element-templates_features.dgnlib)
' when available; otherwise they are created with the ByLevel defaults in SWM_LEVEL_SPEC.
Public Const LV_PROP As String = "HYD_SWM_CONTOUR_PROP"
Public Const LV_EXIST As String = "HYD_SWM_CONTOUR_EXIST"
Public Const LV_RISER As String = "HYD_SWM_RISER"
Public Const LV_PIPE As String = "HYD_SWM_PIPE"
Public Const LV_EMB As String = "HYD_SWM_EMBANKMENT"
Public Const LV_SPILL As String = "HYD_SWM_SPILLWAY"
Public Const LV_TEXT As String = "HYD_SWM_TEXT"
Public Const LV_POOL As String = "HYD_SWM_WATER_POOL"
Public Const LV_WQ As String = "HYD_SWM_WATER_WQ"
Public Const LV_DES As String = "HYD_SWM_WATER_DESIGN"
Public Const LV_Q100 As String = "HYD_SWM_WATER_Q100"
Public Const LV_SHEET As String = "HYD_SWM_SHEET"
Public Const LV_SHEET_GRID As String = "HYD_SWM_SHEET_GRID"
Public Const LV_ORIGIN As String = "HYD_SWM_ORIGIN"
Public Const LV_LIMIT As String = "HYD_SWM_GRADING_LIMITS"
Public Const LV_SHEET_WSEL As String = "HYD_SWM_SHEET_WSEL"

' Array(Array(r, g, b), weight, purpose) for a HYD_SWM level, or Empty
Public Function SWM_LEVEL_SPEC(ByVal nm As String) As Variant
    Select Case nm
        Case LV_PROP: SWM_LEVEL_SPEC = Array(Array(150, 92, 40), 1, "Proposed SWM basin contours & tie-in slope grading")
        Case LV_EXIST: SWM_LEVEL_SPEC = Array(Array(128, 128, 128), 1, "Existing terrain DTM contours within basin footprint")
        Case LV_RISER: SWM_LEVEL_SPEC = Array(Array(190, 190, 186), 4, "Principal spillway risers, weir notches, intake boxes")
        Case LV_PIPE: SWM_LEVEL_SPEC = Array(Array(214, 212, 204), 4, "Outlet barrels, spillway conduits, underdrain leads")
        Case LV_EMB: SWM_LEVEL_SPEC = Array(Array(104, 150, 72), 2, "Dam crest alignment, berms, embankment slope limits")
        Case LV_SPILL: SWM_LEVEL_SPEC = Array(Array(120, 120, 118), 2, "Emergency spillway crest, control section, riprap lining")
        Case LV_TEXT: SWM_LEVEL_SPEC = Array(Array(150, 92, 40), 2, "WQV/10-Yr/100-Yr elevation labels & dimensions")
        Case LV_POOL: SWM_LEVEL_SPEC = Array(Array(38, 98, 160), 1, "Permanent pool water surface")
        Case LV_WQ: SWM_LEVEL_SPEC = Array(Array(120, 200, 235), 1, "Water-quality volume water surface")
        Case LV_DES: SWM_LEVEL_SPEC = Array(Array(70, 150, 220), 1, "Design-storm water surface")
        Case LV_Q100: SWM_LEVEL_SPEC = Array(Array(35, 95, 200), 1, "100-yr water surface")
        Case LV_ORIGIN: SWM_LEVEL_SPEC = Array(Array(230, 0, 230), 2, "Basin origin symbol (insertion point, local X/Y/Z axes)")
        Case LV_LIMIT: SWM_LEVEL_SPEC = Array(Array(255, 0, 0), 1, "Grading limits (toe of slope / daylight line), red")
        Case LV_SHEET: SWM_LEVEL_SPEC = Array(0, 1, "Plan sheet border, frames, titles, data table, notes, scale bars")
        Case LV_SHEET_GRID: SWM_LEVEL_SPEC = Array(Array(170, 170, 170), 0, "Plan sheet section grid and grid labels")
        Case LV_SHEET_WSEL: SWM_LEVEL_SPEC = Array(Array(0, 0, 255), 1, "Plan sheet water surface elevation lines, labels and symbols, blue")
        Case Else: SWM_LEVEL_SPEC = Empty
    End Select
End Function

' Component key (clsMeshPart.LevelName) -> HYD_SWM level actually used in the design file
Public Function PhysLevel(ByVal key As String) As String
    Select Case key
        Case "SWM-Proposed-Grade", "SWM-Contour-Major", "SWM-Contour-Minor": PhysLevel = LV_PROP
        Case "SWM-Contour-Existing": PhysLevel = LV_EXIST
        Case "SWM-Riser-SWM1", "SWM-Orifice", "SWM-Trash-Rack", "SWM-Anti-Vortex": PhysLevel = LV_RISER
        Case "SWM-Barrel-RCP", "SWM-Cradle-SWMDR", "SWM-Seepage-Control": PhysLevel = LV_PIPE
        Case "SWM-Embankment", "SWM-Cutoff-Trench", "SWM-Forebay": PhysLevel = LV_EMB
        Case "SWM-Emergency-Spillway", "SWM-Riprap": PhysLevel = LV_SPILL
        Case "SWM-Contour-Text", "SWM-Calc-Table": PhysLevel = LV_TEXT
        Case "SWM-Water-PermanentPool": PhysLevel = LV_POOL
        Case "SWM-Water-WQ": PhysLevel = LV_WQ
        Case "SWM-Water-Design": PhysLevel = LV_DES
        Case "SWM-Water-Q100": PhysLevel = LV_Q100
        Case "SWM-Origin": PhysLevel = LV_ORIGIN
        Case Else: PhysLevel = key
    End Select
End Function

' --------------------------------------------------------------------------
'  Unicode helpers (the VBA editor is ANSI; constants cannot call ChrW)
' --------------------------------------------------------------------------
Public Function U_GE() As String
    U_GE = ChrW(&H2265)
End Function

Public Function U_LE() As String
    U_LE = ChrW(&H2264)
End Function

Public Function U_DEG() As String
    U_DEG = ChrW(&HB0)
End Function

Public Function U_SQ() As String
    U_SQ = ChrW(&HB2)
End Function

Public Function U_CU() As String
    U_CU = ChrW(&HB3)
End Function

Public Function U_TIMES() As String
    U_TIMES = ChrW(&HD7)
End Function

Public Function U_MDASH() As String
    U_MDASH = ChrW(&H2014)
End Function

Public Function U_NDASH() As String
    U_NDASH = ChrW(&H2013)
End Function

Public Function U_MIDDOT() As String
    U_MIDDOT = ChrW(&HB7)
End Function

Public Function U_PLUSMN() As String
    U_PLUSMN = ChrW(&HB1)
End Function

Public Function U_ARROW() As String
    U_ARROW = ChrW(&H2192)
End Function

Public Function U_CHECK() As String
    U_CHECK = ChrW(&H2713)
End Function

' --------------------------------------------------------------------------
'  Design inputs (defaults = a passing example design)  - Python DEFAULTS
' --------------------------------------------------------------------------
Public Function DefaultParams() As Object
    Dim dct As Object
    Set dct = CreateObject("Scripting.Dictionary")
    ' Site
    dct.Add "x0", 0#
    dct.Add "y0", 0#
    dct.Add "rotation", 0#
    dct.Add "units", "US Survey Foot"
    dct.Add "z_eg", 100#
    dct.Add "gx", 3#
    dct.Add "gy", 0#
    dct.Add "ground_src", "Contours in file (TIN)"
    dct.Add "cont_filter", "CONT"
    dct.Add "aoi_buffer", 150#
    dct.Add "cont_spacing", 5#
    dct.Add "aoi_place", True
    dct.Add "terrain_z", "As displayed (match contours in view)"
    ' Basin
    dct.Add "basin_type", "Dry Extended Detention"
    dct.Add "L", 150#
    dct.Add "W", 60#
    dct.Add "inlet_ratio", 0.6
    dct.Add "z_bot", 96#
    dct.Add "s_bot", 1#
    dct.Add "corner_r", 10#
    dct.Add "corner_seg", CLng(8)
    dct.Add "m_in", 3#
    dct.Add "m_ex", 3#
    dct.Add "geotech_ok", False
    dct.Add "bench", True
    dct.Add "z_bench", 99#
    dct.Add "bench_w", 6#
    dct.Add "z_pool", 99#
    ' Embankment
    dct.Add "top_w", 10#
    dct.Add "z_top_override", 0#
    dct.Add "soils_ok", True
    dct.Add "trench", True
    dct.Add "trench_d", 4#
    dct.Add "trench_bw", 4#
    dct.Add "stability_ok", False
    ' Hydrology / spillways
    dct.Add "z_wq", 98#
    dct.Add "z_des", 99.5
    dct.Add "z_100", 101.5
    dct.Add "q100", 60#
    dct.Add "es", True
    dct.Add "fb_es", 1#
    dct.Add "fb_noes", 2#
    dct.Add "z_es_override", 0#
    dct.Add "es_w_override", 0#
    dct.Add "es_min_w", 8#
    dct.Add "m_es", 3#
    dct.Add "es_side", "+Y side"
    dct.Add "es_offset", -35#
    dct.Add "es_lining", "Vegetated (natural ground)"
    dct.Add "es_full_q100", True
    ' Outlet works
    dct.Add "riser_li", 4#
    dct.Add "riser_wi", 4#
    dct.Add "riser_t", 0.667
    dct.Add "z_riser", 98.5
    dct.Add "base_t", 1.5
    dct.Add "base_proj", 1#
    dct.Add "wq_orifice_in", 1.75
    dct.Add "riser_shape", "Rectangular (Std. SWM-1)"
    dct.Add "riser_id", "48"
    dct.Add "rack_mat", "HDPE"
    dct.Add "anti_vortex", False
    dct.Add "barrel_d_in", 24#
    dct.Add "barrel_s", 1#
    dct.Add "inv_in", 95.5
    dct.Add "pipe_mat", "RCP - rubber gasket joints (AASHTO PP-63, App. List 14)"
    dct.Add "cradle", True
    dct.Add "cradle_side", 0.5
    dct.Add "cradle_base", 0.5
    dct.Add "seepage", "Anti-seep collars"
    dct.Add "n_collars", CLng(0)
    dct.Add "collar_p", 2#
    dct.Add "collar_t", 1#
    dct.Add "apron", True
    dct.Add "apron_t", 1.5
    ' Options
    dct.Add "forebay", True
    dct.Add "fb_berm_h", 1.5
    dct.Add "water", True
    dct.Add "trash_rack", True
    dct.Add "levels_off", True
    dct.Add "item_type", True
    ' Proposed contours
    dct.Add "contours", True
    dct.Add "ct_int", 1#
    dct.Add "ct_major", CLng(5)
    dct.Add "ct_label", "All contours"
    dct.Add "ct_text_h", 2#
    dct.Add "ct_label_sp", 100#
    dct.Add "ct_exist", True
    ' Calculation table placed in the drawing
    dct.Add "tbl_text_h", 2#
    dct.Add "tbl_checks", True
    dct.Add "tbl_storage", True
    ' Plan sheet
    dct.Add "sh_basin_no", "1"
    dct.Add "sh_route", ""
    dct.Add "sh_project", ""
    dct.Add "sh_sheet_no", ""
    dct.Add "sh_pm", ""
    dct.Add "sh_survey", ""
    dct.Add "sh_design", ""
    dct.Add "sh_sue", ""
    dct.Add "sh_size", SHEET_SIZES()(0)
    dct.Add "sh_output", SHEET_OUTPUTS()(0)
    dct.Add "sh_border", ""
    Set DefaultParams = dct
End Function

' Plan sheet page sizes / outputs (Python SHEET_SIZES, SHEET_PAGES, SHEET_OUTPUTS)
Public Function SHEET_SIZES() As Variant
    SHEET_SIZES = Array("Full size 35 x 23 in", "Half size 17.5 x 11.5 in", "11 x 17 in (fit to page)")
End Function

Public Function SHEET_PAGE(ByVal sizeName As String) As Variant
    Select Case sizeName
        Case SHEET_SIZES()(1): SHEET_PAGE = Array(17.5, 11.5)
        Case SHEET_SIZES()(2): SHEET_PAGE = Array(17#, 11#)
        Case Else: SHEET_PAGE = Array(35#, 23#)
    End Select
End Function

Public Function SHEET_OUTPUTS() As Variant
    SHEET_OUTPUTS = Array("PDF + DGN sheet model", "PDF only", "DGN sheet model only")
End Function

' --------------------------------------------------------------------------
'  Choice lists (0-based Variant arrays of String)
' --------------------------------------------------------------------------
Public Function CT_LABEL_MODES() As Variant
    CT_LABEL_MODES = Array("All contours", "Major contours only", "No labels")
End Function

' Levels whose display is turned off after the basin is placed (elements are still created)
Public Function LEVELS_OFF() As Variant
    LEVELS_OFF = Array(LV_Q100, LV_DES, LV_WQ)
End Function

' Levels with a live on/off switch on the Output tab
Public Function LEVEL_SWITCHES() As Variant
    LEVEL_SWITCHES = Array(LV_Q100, LV_DES, LV_WQ, LV_ORIGIN)
End Function

Public Function BASIN_TYPES() As Variant
    BASIN_TYPES = Array("Dry Extended Detention", "Wet Pond (permanent pool)")
End Function

Public Function RISER_SHAPES() As Variant
    RISER_SHAPES = Array("Rectangular (Std. SWM-1)", "Circular (Std. SWM-DR)")
End Function

Public Function RISER_DIAS() As Variant
    RISER_DIAS = Array("30", "36", "48", "60", "72", "84", "96")
End Function

Public Function RACK_MATS() As Variant
    RACK_MATS = Array("HDPE", "Galvanized steel")
End Function

Public Function RACK_HARDWARE() As String
    RACK_HARDWARE = "1/2"" dia. x 6"" adhesive bolts, flat washers & self-locking nuts, 8 equally spaced on bolt circle E"
End Function

' VDOT Std. SWM-DR circular riser trash racks (inches) - Python trash_rack_spec.
' Dictionary: id, od, A, B, C, D, E, wt (0 = not listed), door, mat
Public Function TrashRackSpec(ByVal riserId As String, ByVal material As String) As Object
    Dim rid As Long, galv As Boolean, row As Variant, dct As Object
    rid = CLng(Val(riserId))
    galv = (Left$(material, 4) = "Galv")
    If galv Then
        ' no weights in the standard; 36 in. riser O.D. listed as 50 / 58 in. (50 used)
        Select Case rid
            Case 30: row = Array(44, 42, 28.5, 10.5, 7, 27, 0)
            Case 36: row = Array(50, 48, 41.5, 13, 13, 40, 0)
            Case 60: row = Array(74, 72, 67.5, 17, 25, 66, 0)
            Case 72: row = Array(86, 84, 80.5, 17, 22, 79, 0)
            Case 84: row = Array(100, 96, 93.5, 22, 27, 92, 0)
            Case 96: row = Array(114, 108, 105.5, 22, 27, 105, 0)
            Case Else: rid = 48: row = Array(62, 60, 54.5, 13, 23, 53, 0)
        End Select
    Else
        Select Case rid
            Case 30: row = Array(44, 45, 30, 9.75, 6, 27, 46)
            Case 36: row = Array(50, 51, 36, 9.75, 9, 40, 82)
            Case 60: row = Array(74, 75, 60, 12, 12, 66, 169)
            Case 72: row = Array(86, 87, 72, 12, 12, 79, 227)
            Case 84: row = Array(100, 101, 84, 12, 15, 92, 290)
            Case 96: row = Array(114, 115, 96, 12, 15, 105, 341)
            Case Else: rid = 48: row = Array(62, 63, 48, 12, 9, 53, 120)
        End Select
    End If
    Set dct = CreateObject("Scripting.Dictionary")
    dct.Add "id", CDbl(rid)
    dct.Add "od", CDbl(row(0))
    dct.Add "A", CDbl(row(1))
    dct.Add "B", CDbl(row(2))
    dct.Add "C", CDbl(row(3))
    dct.Add "D", CDbl(row(4))
    dct.Add "E", CDbl(row(5))
    dct.Add "wt", CDbl(row(6))
    ' metal: door when 36 in. dia. and larger or >= 75 lb; HDPE: door when 48 in. dia. and larger
    If galv Then
        dct.Add "door", (rid >= 36 Or CDbl(row(6)) >= 75#)
        dct.Add "mat", "Galvanized steel"
    Else
        dct.Add "door", (rid >= 48)
        dct.Add "mat", "HDPE"
    End If
    Set TrashRackSpec = dct
End Function

Public Function PIPE_MATERIALS() As Variant
    PIPE_MATERIALS = Array("RCP - rubber gasket joints (AASHTO PP-63, App. List 14)", _
                           "RCP - mortar / non-gasketed joints", "HDPE", "CMP")
End Function

Public Function SEEPAGE_TYPES() As Variant
    SEEPAGE_TYPES = Array("Anti-seep collars", "Filter diaphragm")
End Function

Public Function ES_LININGS() As Variant
    ES_LININGS = Array("Vegetated (natural ground)", "Riprap (Class AI/I)", "Concrete / EC-3 lining")
End Function

Public Function UNIT_CHOICES() As Variant
    UNIT_CHOICES = Array("US Survey Foot", "International Foot")
End Function

Public Function GROUND_SOURCES() As Variant
    GROUND_SOURCES = Array("Planar (typed values)", "Contours in file (TIN)")
End Function

Public Function TERRAIN_Z_MODES() As Variant
    TERRAIN_Z_MODES = Array("As displayed (match contours in view)", "Auto-correct m/ft unit mismatch")
End Function

' Python UI: self.combo("es_side", ["+Y side", "-Y side"])
Public Function ES_SIDES() As Variant
    ES_SIDES = Array("+Y side", "-Y side")
End Function

' Shifted together when snapping to ground
Public Function ELEV_KEYS() As Variant
    ELEV_KEYS = Array("z_bot", "z_bench", "z_pool", "z_wq", "z_des", "z_100", "z_riser", "inv_in", _
                      "z_es_override", "z_top_override")
End Function

' --------------------------------------------------------------------------
'  Item types
' --------------------------------------------------------------------------
Public Function ITEM_PROPS() As Variant
    ITEM_PROPS = Array(Array("Component", "s"), Array("Level", "s"), Array("BasinID", "s"), _
        Array("BasinType", "s"), Array("VDOTReference", "s"), Array("Elevation", "d"), _
        Array("BasinFloor", "d"), Array("RiserCrest", "d"), Array("WQ_WSEL", "d"), _
        Array("Design_WSEL", "d"), Array("Q100_WSEL", "d"), Array("TopOfEmbankment", "d"), _
        Array("Storage100_cf", "d"), Array("Barrel", "s"), Array("Area_sf", "d"), Array("Area_ac", "d"), _
        Array("AOI_Area_sf", "d"), Array("AOI_Area_ac", "d"))
End Function

Private Function WaterBase(extra As Variant) As Variant
    ' Python _WATER_BASE + extra
    Dim base As Variant, outA() As Variant, i As Long, n As Long, nx As Long
    base = Array(Array("Elevation", "d"), Array("Depth_ft", "d"), Array("SurfaceArea_sf", "d"), _
                 Array("SurfaceArea_ac", "d"), Array("Volume_cf", "d"), Array("Volume_acft", "d"))
    n = UBound(base) + 1
    nx = 0
    If IsArray(extra) Then nx = UBound(extra) - LBound(extra) + 1
    ReDim outA(0 To n + nx - 1)
    For i = 0 To n - 1
        outA(i) = base(i)
    Next i
    For i = 0 To nx - 1
        outA(n + i) = extra(LBound(extra) + i)
    Next i
    WaterBase = outA
End Function

' Water-surface levels get their own item type holding only that surface's elevation + calcs.
' Dictionary: level name -> Array(typeName, propsArray)
Public Function WATER_ITEM_TYPES() As Object
    Dim dct As Object
    Set dct = CreateObject("Scripting.Dictionary")
    dct.Add "SWM-Water-WQ", Array("SWM Water Quality WSEL", _
        WaterBase(Array(Array("Drawdown_hr", "d"), Array("WQOrifice_in", "d"))))
    dct.Add "SWM-Water-Design", Array("SWM Design Storm WSEL", WaterBase(Empty))
    dct.Add "SWM-Water-Q100", Array("SWM 100-yr WSEL", _
        WaterBase(Array(Array("Freeboard_ft", "d"), Array("TopOfEmbankment", "d"))))
    dct.Add "SWM-Cutoff-Trench", Array("SWM Cutoff Trench", Array( _
        Array("Depth_ft", "d"), Array("BottomWidth_ft", "d"), Array("TopWidth_ft", "d"), _
        Array("SideSlope", "s"), Array("Length_ft", "d"), Array("BottomElev_min", "d"), _
        Array("BottomElev_max", "d"), Array("Excavation_cy", "d"), Array("MinDepthReq_ft", "d"), _
        Array("DepthCheck", "s"), Array("VDOTReference", "s")))
    dct.Add "SWM-Trash-Rack", Array("SWM Trash Rack", Array( _
        Array("Standard", "s"), Array("Material", "s"), Array("RiserID_in", "d"), Array("RiserOD_in", "d"), _
        Array("TopDia_A_in", "d"), Array("FrameDia_B_in", "d"), Array("SkirtHeight_C_in", "d"), _
        Array("OpeningDepth_D_in", "d"), Array("BoltCircle_E_in", "d"), Array("Weight_lb", "d"), _
        Array("MountingHardware", "s"), Array("AccessDoor", "s"), Array("AntiVortexPlate", "s"), _
        Array("VDOTReference", "s")))
    Set WATER_ITEM_TYPES = dct
End Function

Public Function LEVEL_REFS() As Object
    Dim dct As Object
    Set dct = CreateObject("Scripting.Dictionary")
    dct.Add "SWM-Riser-SWM1", "VDOT Std. SWM-1 / SWM-DR riser"
    dct.Add "SWM-Trash-Rack", "VDOT Std. SWM-DR trash rack"
    dct.Add "SWM-Anti-Vortex", "VDOT Std. SWM-DR anti-vortex plate assembly"
    dct.Add "SWM-Cradle-SWMDR", "VDOT Std. SWM-DR concrete cradle"
    dct.Add "SWM-Barrel-RCP", "RCP barrel, rubber gasket joints (Sec. 11.6.4)"
    dct.Add "SWM-Seepage-Control", "Seepage control (Sec. 11.6.4)"
    dct.Add "SWM-Cutoff-Trench", "Cutoff / core trench (Sec. 11.6.4)"
    dct.Add "SWM-Embankment", "Embankment (Sec. 11.6.4)"
    dct.Add "SWM-Emergency-Spillway", "Auxiliary spillway (Sec. 11.6)"
    Set LEVEL_REFS = dct
End Function

' --------------------------------------------------------------------------
'  Calculation-table colours (Python TBL / TBL_STATUS) -> Array(r, g, b)
' --------------------------------------------------------------------------
Public Function TBL_RGB(ByVal nm As String) As Variant
    Select Case nm
        Case "navy": TBL_RGB = Array(0&, 56&, 101&)
        Case "accent": TBL_RGB = Array(232&, 119&, 34&)
        Case "ink": TBL_RGB = Array(31&, 35&, 40&)
        Case "muted": TBL_RGB = Array(87&, 96&, 106&)
        Case "faint": TBL_RGB = Array(125&, 135&, 146&)
        Case "rule": TBL_RGB = Array(216&, 222&, 229&)
        Case "edge": TBL_RGB = Array(176&, 188&, 202&)
        Case "band": TBL_RGB = Array(229&, 237&, 246&)
        Case "head": TBL_RGB = Array(242&, 245&, 249&)
        Case "zebra": TBL_RGB = Array(248&, 250&, 252&)
        Case "white": TBL_RGB = Array(255&, 255&, 255&)
        Case "sub": TBL_RGB = Array(196&, 218&, 238&)
        Case "tile": TBL_RGB = Array(244&, 247&, 251&)
        Case "text": TBL_RGB = Array(0&, 0&, 0&)
        Case Else: TBL_RGB = Empty
    End Select
End Function

Public Function TBL_STATUS_RGB(ByVal status As String) As Variant
    Select Case status
        Case ST_PASS: TBL_STATUS_RGB = Array(26&, 127&, 55&)
        Case ST_WARN: TBL_STATUS_RGB = Array(181&, 118&, 0&)
        Case ST_FAIL: TBL_STATUS_RGB = Array(207&, 34&, 46&)
        Case ST_INFO: TBL_STATUS_RGB = Array(9&, 105&, 218&)
        Case Else: TBL_STATUS_RGB = Empty
    End Select
End Function

' Python current_login(): Bentley CONNECT (MicroStation) sign-in e-mail from the CONNECTION Client, else the Windows user.
Public Function CurrentLogin() As String
    Dim v As String
    On Error Resume Next
    v = Trim$(CStr(CreateObject("WScript.Shell").RegRead("HKCU\Software\Bentley\CONNECTIONclient\IMSUserEmail")))
    Err.Clear
    On Error GoTo 0
    If Len(v) = 0 Then v = Environ$("USERNAME")
    If Len(v) = 0 Then v = "unknown"
    CurrentLogin = v
End Function
