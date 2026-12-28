Attribute VB_Name = "modWriter"
Option Explicit

' ==========================================================================
'  MicroStation writer / ground reader / pick tools  (Python MstnWriter, MstnGround,
'  ShapePickTool, PointPickTool)
'
'  Coordinates: the engine works in design-file feet.  MicroStation VBA works in master
'  units of the active model, measured from the global origin, so a point in feet is
'  converted with a single factor  k = master units per foot  (Python: UORs per foot plus
'  the global origin, which VBA already applies).
'
'  Element IDs are returned as Strings (DLongToString(el.ID)); W_Delete accepts them.
'
'  MicroStation VBA has no mesh API: each MeshPart becomes one named cell of planar 3-D
'  shapes (one per face).
' ==========================================================================

' ---- public state (Python writer attributes) ----
Public W_ItemData As Object         ' Scripting.Dictionary of basin-wide values; Nothing = no item types
Public W_WaterData As Object        ' level -> Dictionary of values for the water / trench item types
Public W_ItemErrors As Long
Public W_ItemOk As Long
Public W_LastItemError As String   ' first item-type failure (tooltip of the status line)
Public W_LastError As String        ' message when W_Init returns False
Public W_LastPickKind As String     ' "shape" or "point" - the pick tool that was started last

' ---- ground-reader statistics (Python read_contours stats) ----
Public G_Elements As Long           ' st["elements"]
Public G_Models As Long             ' st["models"]
Public G_Spacing As Double          ' st["spacing"]
Public G_RawPts As Long             ' st["raw_pts"]
Public G_TerrainSkipped As Long     ' terrain-model elements (type 106) that could not be read
Public G_TerrainZScale As Double    ' st["terrain_zscale"]
Public G_TerrainZDetected As Double ' st["terrain_zscale_detected"]
Public G_Levels As Collection       ' st["levels"] (sorted level names)

' ---- module state ----
Private mInit As Boolean
Private mK As Double                ' master units per design-file foot
Private mLevels As Object           ' level name -> Level
Private mColors As Object           ' "r,g,b" -> colour value
Private mITypes As Object           ' item type name -> ItemType
Private mILib As ItemTypeLibrary    ' keep the library alive while its item types are used
Private mPickShape As clsPickShape  ' keep the running pick tools alive
Private mPickPoint As clsPickPoint

' ---- read_contours context ----
Private mAoi As Variant
Private mBx0 As Double, mBy0 As Double, mBx1 As Double, mBy1 As Double
Private mBuf As Double
Private mFilt As String
Private mTol As Double
Private mRaw As Collection
Private mLvSet As Object
Private mTerrRuns As Collection     ' terrain contour runs: Array(firstZ of whole curve, run points)
Private mTerrFirstZ As Collection   ' first Z of every terrain curve (unit detection)
Private mTerrBoxZ As Collection     ' terrain element range Z (low, high) in feet

Private Const MAX_SHAPE_VERTS As Long = 5000
Private Const CHAIN_VERTS As Long = 4000
Private Const SURVEY_FT_PER_M As Double = 3937# / 1200#

' ==========================================================================
'  Setup
' ==========================================================================
Public Function W_Init(unitName As String) As Boolean
    Dim mu As MeasurementUnit, ftM As Double, perM As Double
    On Error GoTo Failed
    W_LastError = ""
    If Not ActiveModelReference.Is3D Then
        Err.Raise vbObjectError + 1, , "The active model is 2D. Open or create a 3D design model."
    End If
    If Left$(unitName, 2) = "US" Then
        ftM = 1200# / 3937#
    Else
        ftM = 0.3048
    End If
    perM = 0#
    mu = ActiveModelReference.MasterUnit
    If mu.Base = msdMeasurementBaseMeter Then
        If mu.UnitsPerBaseDenominator <> 0 Then perM = mu.UnitsPerBaseNumerator / mu.UnitsPerBaseDenominator
    End If
    If perM <= 0# Then perM = 1# / ftM          ' unitless master units: treat them as the chosen foot
    mK = ftM * perM
    If Abs(mK - 1#) < 0.000000001 Then mK = 1#
    Set mLevels = CreateObject("Scripting.Dictionary")
    Set mColors = CreateObject("Scripting.Dictionary")
    Set mITypes = CreateObject("Scripting.Dictionary")
    Set mILib = Nothing
    Set W_ItemData = Nothing
    Set W_WaterData = Nothing
    W_ItemErrors = 0
    W_ItemOk = 0
    W_LastItemError = ""
    mInit = True
    W_Init = True
    Exit Function
Failed:
    W_LastError = Err.Description
    mInit = False
    W_Init = False
End Function

' Master units per design-file foot (Python writer.k without the UOR scale).
Public Function W_K() As Double
    If mK <= 0# Then mK = 1#
    W_K = mK
End Function

Private Sub wrEnsureInit()
    If Not mInit Then
        If mK <= 0# Then mK = 1#
        If mLevels Is Nothing Then Set mLevels = CreateObject("Scripting.Dictionary")
        If mColors Is Nothing Then Set mColors = CreateObject("Scripting.Dictionary")
        If mITypes Is Nothing Then Set mITypes = CreateObject("Scripting.Dictionary")
    End If
End Sub

' ==========================================================================
'  Levels / colours / element properties
' ==========================================================================
Private Function wrFindLevel(ByVal nm As String) As Level
    Dim lv As Level
    Set lv = Nothing
    On Error Resume Next
    Set lv = ActiveDesignFile.Levels.Find(nm, Nothing)
    If lv Is Nothing Then
        Err.Clear
        Set lv = ActiveDesignFile.Levels(nm)
    End If
    Err.Clear
    On Error GoTo 0
    Set wrFindLevel = lv
End Function

Private Function wrLevel(ByVal key As String) As Level
    Dim lv As Level, nm As String, spec As Variant, created As Boolean
    wrEnsureInit
    nm = PhysLevel(key)
    If mLevels.Exists(nm) Then
        Set wrLevel = mLevels.Item(nm)
        Exit Function
    End If
    ' file levels + attached level libraries (a library level is imported on first use)
    Set lv = wrFindLevel(nm)
    If lv Is Nothing Then
        Set lv = ActiveDesignFile.AddNewLevel(nm)
        created = True
        spec = SWM_LEVEL_SPEC(nm)
        If IsArray(spec) Then
            On Error Resume Next
            If IsArray(spec(0)) Then lv.ElementColor = wrColor(spec(0)) Else lv.ElementColor = CLng(spec(0))
            lv.ElementLineWeight = CLng(spec(1))
            Set lv.ElementLineStyle = ActiveDesignFile.LineStyles("0")
            lv.Description = CStr(spec(2))
            Err.Clear
            On Error GoTo 0
        End If
        ActiveDesignFile.Levels.Rewrite
    End If
    mLevels.Add nm, lv
    Set wrLevel = lv
End Function

Private Function wrColor(col As Variant) As Long
    Dim key As String, v As Long, rgbL As Long, ok As Boolean
    wrEnsureInit
    If Not IsArray(col) Then col = TBL_RGB("ink")
    key = CStr(col(0)) & "," & CStr(col(1)) & "," & CStr(col(2))
    If mColors.Exists(key) Then
        wrColor = mColors.Item(key)
        Exit Function
    End If
    rgbL = VBA.RGB(CLng(col(0)), CLng(col(1)), CLng(col(2)))
    ok = False
    On Error Resume Next
    v = ActiveModelReference.InternalColorFromRGBColor(rgbL)      ' true colour
    If Err.Number = 0 Then ok = True
    Err.Clear
    If Not ok Then
        v = ActiveDesignFile.ExtractColorTable.FindClosestColor(rgbL)   ' nearest colour-table index
        If Err.Number <> 0 Then v = 0
        Err.Clear
    End If
    On Error GoTo 0
    mColors.Add key, v
    wrColor = v
End Function

Private Sub wrStyle(ByVal el As Element, lv As Level, ByVal colorV As Long, ByVal wt As Long, ByVal gg As Long)
    Set el.Level = lv
    el.Color = colorV
    el.LineWeight = wt
    On Error Resume Next
    el.GraphicGroup = gg
    Err.Clear
    On Error GoTo 0
End Sub

' Level + ByLevel colour / weight / line style (VDOT SWM level matrix)
Private Sub wrStyleBL(ByVal el As Element, lv As Level, ByVal gg As Long)
    Set el.Level = lv
    On Error Resume Next
    el.Color = -1
    el.LineWeight = -1
    Set el.LineStyle = ByLevelLineStyle
    el.GraphicGroup = gg
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub wrAdd(ByVal el As Element, ids As Collection)
    ActiveModelReference.AddElement el
    ids.Add DLongToString(el.ID)
End Sub

' Design feet (local basin frame) -> master-unit Point3d (Python to_uor).
Private Function wrWorld(q As Variant, ByVal x0 As Double, ByVal y0 As Double, _
                         ByVal c As Double, ByVal s As Double) As Point3d
    Dim X As Double, Y As Double, qz As Double
    X = x0 + q(0) * c - q(1) * s
    Y = y0 + q(0) * s + q(1) * c
    qz = 0#
    If UBound(q) >= 2 Then qz = q(2)
    wrWorld = Point3dFromXYZ(X * mK, Y * mK, qz * mK)
End Function

Private Function wrInArr(arr As Variant, ByVal s As String) As Boolean
    Dim i As Long
    For i = LBound(arr) To UBound(arr)
        If CStr(arr(i)) = s Then
            wrInArr = True
            Exit Function
        End If
    Next i
    wrInArr = False
End Function

' ==========================================================================
'  Item types (Python item_type / attach_typed / attach_water_item / attach_item)
' ==========================================================================
Private Function wrItemType(ByVal tname As String, props As Variant) As ItemType
    Dim libs As ItemTypeLibraries, lib As ItemTypeLibrary, it As ItemType, pr As ItemTypeProperty
    Dim i As Long, nm As String, changed As Boolean
    wrEnsureInit
    If mITypes.Exists(tname) Then
        Set wrItemType = mITypes.Item(tname)
        Exit Function
    End If
    Set libs = ActiveDesignFile.ItemTypeLibraries
    Set lib = Nothing
    On Error Resume Next
    Set lib = libs.FindByName(ITEM_LIB)
    Err.Clear
    On Error GoTo 0
    If lib Is Nothing Then
        Set lib = libs.CreateLib(ITEM_LIB, False)
        changed = True
    End If
    Set it = Nothing
    On Error Resume Next
    Set it = lib.GetItemTypeByName(tname)
    Err.Clear
    On Error GoTo 0
    If it Is Nothing Then
        Set it = lib.AddItemType(tname, False)
        changed = True
    End If
    For i = LBound(props) To UBound(props)
        nm = CStr(props(i)(0))
        Set pr = Nothing
        On Error Resume Next
        Set pr = it.GetPropertyByName(nm)
        Err.Clear
        On Error GoTo 0
        If pr Is Nothing Then
            If props(i)(1) = "d" Then
                it.AddProperty nm, ItemPropertyTypeDouble, False
            Else
                it.AddProperty nm, ItemPropertyTypeString, False
            End If
            changed = True
        End If
    Next i
    If changed Then
        lib.Write
        Set it = Nothing
        Set lib = Nothing
        On Error Resume Next
        Set lib = libs.FindByName(ITEM_LIB)
        If Not lib Is Nothing Then Set it = lib.GetItemTypeByName(tname)
        Err.Clear
        On Error GoTo 0
        ' earlier ItemType handles belong to the replaced library object
        mITypes.RemoveAll
    End If
    If it Is Nothing Then Err.Raise vbObjectError + 2, , "item type library could not be created"
    Set mILib = lib
    mITypes.Add tname, it
    Set wrItemType = it
End Function

' Attach item type tname (props) with values vals to an element that is already in the model.
Private Sub wrAttachTyped(ByVal el As Element, ByVal tname As String, props As Variant, vals As Object)
    Dim it As ItemType, h As ItemTypePropertyHandler, i As Long, nm As String
    If W_ItemData Is Nothing Then Exit Sub
    If vals Is Nothing Then Exit Sub
    If W_ItemErrors >= 25 Then Exit Sub
    On Error GoTo Failed
    Set it = wrItemType(tname, props)
    Set h = it.AttachItem(el)
    If h Is Nothing Then Err.Raise vbObjectError + 3, , "AttachItem returned Nothing"
    For i = LBound(props) To UBound(props)
        nm = CStr(props(i)(0))
        If vals.Exists(nm) Then
            If props(i)(1) = "d" Then
                h.SetPropertyValue nm, CDbl(vals.Item(nm))
            Else
                h.SetPropertyValue nm, CStr(vals.Item(nm))
            End If
        End If
    Next i
    el.Rewrite
    W_ItemOk = W_ItemOk + 1
    Exit Sub
Failed:
    wrItemFailed tname
End Sub

' Count an item-type failure and keep the first message for troubleshooting.
Private Sub wrItemFailed(ByVal tname As String)
    W_ItemErrors = W_ItemErrors + 1
    If Len(W_LastItemError) = 0 Then W_LastItemError = tname & ": " & Err.Description & " (#" & CStr(Err.Number) & ")"
End Sub

' Water-surface / trench item: only that element's own values.
Private Sub wrAttachWater(ByVal el As Element, ByVal lvName As String)
    Dim wt As Object, spec As Variant, vals As Object
    Set wt = WATER_ITEM_TYPES()
    spec = wt.Item(lvName)
    Set vals = Nothing
    If Not W_WaterData Is Nothing Then
        If W_WaterData.Exists(lvName) Then
            If IsObject(W_WaterData.Item(lvName)) Then Set vals = W_WaterData.Item(lvName)
        End If
    End If
    wrAttachTyped el, CStr(spec(0)), spec(1), vals
End Sub

' Basin item type (ITEM_TYPE / ITEM_PROPS) with the basin-wide values plus per-element ones.
Private Sub wrAttachItem(ByVal el As Element, ByVal component As String, ByVal lvName As String, _
                         elev As Variant, extra As Object)
    Dim vals As Object, refs As Object, props As Variant, kk As Variant, i As Long, nm As String
    Dim it As ItemType, h As ItemTypePropertyHandler
    If W_ItemData Is Nothing Then Exit Sub
    If W_ItemErrors >= 25 Then Exit Sub
    On Error GoTo Failed
    props = ITEM_PROPS()
    Set it = wrItemType(ITEM_TYPE, props)
    Set h = it.AttachItem(el)
    If h Is Nothing Then Err.Raise vbObjectError + 3, , "AttachItem returned Nothing"
    Set vals = CreateObject("Scripting.Dictionary")
    For Each kk In W_ItemData.Keys
        vals.Item(kk) = W_ItemData.Item(kk)
    Next kk
    Set refs = LEVEL_REFS()
    vals.Item("Component") = component
    vals.Item("Level") = lvName
    If refs.Exists(lvName) Then
        vals.Item("VDOTReference") = refs.Item(lvName)
    Else
        vals.Item("VDOTReference") = "VDOT Drainage Manual Ch. 11"
    End If
    If Not IsEmpty(elev) Then
        If Not IsNull(elev) Then vals.Item("Elevation") = RoundN(CDbl(elev), 3)
    End If
    If Not extra Is Nothing Then
        For Each kk In extra.Keys
            vals.Item(kk) = extra.Item(kk)
        Next kk
    End If
    For i = LBound(props) To UBound(props)
        nm = CStr(props(i)(0))
        If vals.Exists(nm) Then
            If props(i)(1) = "d" Then
                h.SetPropertyValue nm, CDbl(vals.Item(nm))
            Else
                h.SetPropertyValue nm, CStr(vals.Item(nm))
            End If
        End If
    Next i
    el.Rewrite
    W_ItemOk = W_ItemOk + 1
    Exit Sub
Failed:
    wrItemFailed ITEM_TYPE
End Sub

' ==========================================================================
'  Level display (Python set_levels_display)
' ==========================================================================
Public Function W_SetLevelsDisplay(names As Variant, onOff As Boolean) As Long
    Dim v As Variant, lv As Level, n As Long
    n = 0
    For Each v In names
        Set lv = wrFindLevel(CStr(v))
        If Not lv Is Nothing Then
            lv.IsDisplayed = onOff
            n = n + 1
        End If
    Next v
    If n > 0 Then
        On Error Resume Next
        ActiveDesignFile.Levels.Rewrite
        RedrawAllViews msdDrawingModeNormal
        Err.Clear
        On Error GoTo 0
    End If
    W_SetLevelsDisplay = n
End Function

Public Function W_GetLevelDisplay(name As String) As Variant
    Dim lv As Level
    Set lv = wrFindLevel(name)
    If lv Is Nothing Then
        W_GetLevelDisplay = Null
    Else
        W_GetLevelDisplay = CBool(lv.IsDisplayed)
    End If
End Function

' ==========================================================================
'  Basin parts (Python write)
' ==========================================================================
Public Function W_Write(parts As Collection, x0, y0, rotDeg, gg As Long) As Collection
    Dim ids As New Collection, part As clsMeshPart, fac As Variant
    Dim c As Double, s As Double, lv As Level, colorV As Long
    Dim els() As Element, nEl As Long, e As Element, cel As CellElement
    Dim org As Point3d, haveOrg As Boolean, a As Double, extra As Object
    Dim wt As Object, offLv As Variant
    wrEnsureInit
    c = Cos(Rad(CDbl(rotDeg)))
    s = Sin(Rad(CDbl(rotDeg)))
    Set wt = WATER_ITEM_TYPES()
    offLv = LEVELS_OFF()
    For Each part In parts
        Set lv = wrLevel(part.LevelName)
        nEl = 0
        haveOrg = False
        Erase els
        For Each fac In part.Faces
            If NPts(fac) >= 3 Then
                If Not haveOrg Then
                    org = wrWorld(fac(LBound(fac)), CDbl(x0), CDbl(y0), c, s)
                    haveOrg = True
                End If
                Set e = wrFaceElement(fac, CDbl(x0), CDbl(y0), c, s)
                If Not e Is Nothing Then
                    wrStyleBL e, lv, gg
                    If part.Transparency > 0 Then
                        On Error Resume Next
                        e.Transparency = part.Transparency
                        Err.Clear
                        On Error GoTo 0
                    End If
                    ReDim Preserve els(0 To nEl)
                    Set els(nEl) = e
                    nEl = nEl + 1
                End If
            End If
        Next fac
        If nEl = 0 Then Err.Raise vbObjectError + 4, , "Mesh creation failed for '" & part.Name & "'"
        Set cel = CreateCellElement1(part.Name, els, org, False)
        If cel Is Nothing Then Err.Raise vbObjectError + 4, , "Mesh creation failed for '" & part.Name & "'"
        wrStyleBL cel, lv, gg
        If part.Transparency > 0 Then
            On Error Resume Next
            cel.Transparency = part.Transparency
            Err.Clear
            On Error GoTo 0
        End If
        wrAdd cel, ids
        If wt.Exists(part.LevelName) Then
            wrAttachWater cel, part.LevelName
        ElseIf wrInArr(offLv, PhysLevel(part.LevelName)) Then
            a = part_plan_area(part)
            Set extra = CreateObject("Scripting.Dictionary")
            extra.Item("Area_sf") = RoundN(a, 1)
            extra.Item("Area_ac") = RoundN(a / 43560#, 4)
            wrAttachItem cel, part.Name, part.LevelName, part.Elev, extra
        End If
    Next part
    Set W_Write = ids
End Function

' One planar face -> shape (<= 5000 vertices) or a closed complex shape of chained line strings.
Private Function wrFaceElement(fac As Variant, ByVal x0 As Double, ByVal y0 As Double, _
                               ByVal c As Double, ByVal s As Double) As Element
    Dim n As Long, i As Long, j As Long, i0 As Long, i1 As Long, lo As Long
    Dim v() As Point3d, chain() As ChainableElement, nc As Long
    n = NPts(fac)
    lo = LBound(fac)
    If n <= MAX_SHAPE_VERTS Then
        ReDim v(0 To n - 1)
        For i = 0 To n - 1
            v(i) = wrWorld(fac(lo + i), x0, y0, c, s)
        Next i
        Set wrFaceElement = CreateShapeElement1(Nothing, v, msdFillModeNotFilled)
        Exit Function
    End If
    ' closed vertex loop 0..n-1,0 chained in pieces of at most CHAIN_VERTS + 1 vertices
    nc = 0
    i0 = 0
    Do While i0 < n
        i1 = i0 + CHAIN_VERTS
        If i1 > n Then i1 = n
        ReDim v(0 To i1 - i0)
        For j = i0 To i1
            v(j - i0) = wrWorld(fac(lo + (j Mod n)), x0, y0, c, s)
        Next j
        ReDim Preserve chain(0 To nc)
        Set chain(nc) = CreateLineElement1(Nothing, v)
        nc = nc + 1
        i0 = i1
    Loop
    Set wrFaceElement = CreateComplexShapeElement1(chain, msdFillModeNotFilled)
End Function

' ==========================================================================
'  Proposed contours (Python write_contours)
' ==========================================================================
Public Function W_WriteContours(lines, labels, x0, y0, rotDeg, gg, textH, Optional levelKey As String = "") As Collection
    Dim ids As New Collection, ln As Variant, lb As Variant, pts As Variant
    Dim c As Double, s As Double, z As Double, major As Boolean
    Dim lvName As String, colArr As Variant, wtL As Long, n As Long, i0 As Long, i1 As Long, j As Long
    Dim v() As Point3d, e As Element, t As TextElement, th As Double, org As Point3d
    Dim vals As Object, cProps As Variant, wasOn As Boolean, ggL As Long
    Dim errN As Long, errS As String, errD As String
    wrEnsureInit
    ggL = CLng(gg)
    c = Cos(Rad(CDbl(rotDeg)))
    s = Sin(Rad(CDbl(rotDeg)))
    cProps = Array(Array("Elevation", "d"))
    If IsObject(lines) Then
      If Not lines Is Nothing Then
        For Each ln In lines
            z = CDbl(ln(0))
            major = CBool(ln(1))
            pts = ln(2)
            If Len(levelKey) > 0 Then
                lvName = levelKey
            ElseIf major Then
                lvName = "SWM-Contour-Major"
            Else
                lvName = "SWM-Contour-Minor"
            End If
            n = NPts(pts)
            For i0 = 0 To n - 2 Step CHAIN_VERTS        ' line strings hold max 5000 vertices
                i1 = i0 + CHAIN_VERTS
                If i1 > n - 1 Then i1 = n - 1
                If i1 - i0 >= 1 Then
                    ReDim v(0 To i1 - i0)
                    For j = i0 To i1
                        v(j - i0) = wrWorld(pts(LBound(pts) + j), CDbl(x0), CDbl(y0), c, s)
                    Next j
                    Set e = Nothing
                    On Error Resume Next
                    Set e = CreateLineElement1(Nothing, v)
                    Err.Clear
                    On Error GoTo 0
                    If Not e Is Nothing Then
                        wrStyleBL e, wrLevel(lvName), ggL
                        wrAdd e, ids
                        Set vals = CreateObject("Scripting.Dictionary")
                        vals.Item("Elevation") = RoundN(z, 2)
                        wrAttachTyped e, CONTOUR_ITEM_TYPE, cProps, vals
                    End If
                End If
            Next i0
        Next ln
      End If
    End If
    If IsObject(labels) Then
      If Not labels Is Nothing Then
        If labels.Count > 0 Then
            th = CDbl(textH) * mK
            wasOn = ActiveSettings.AnnotationScaleEnabled
            ActiveSettings.AnnotationScaleEnabled = False
            On Error GoTo LabelFailed
            For Each lb In labels
                org = wrWorld(Array(CDbl(lb(0)), CDbl(lb(1)), CDbl(lb(2))), CDbl(x0), CDbl(y0), c, s)
                Set t = wrMakeText(CStr(lb(4)), org, Rad(CDbl(lb(3)) + CDbl(rotDeg)), th, _
                                   msdTextJustificationCenterCenter, False)
                If Not t Is Nothing Then
                    wrStyleBL t, wrLevel("SWM-Contour-Text"), ggL
                    wrAdd t, ids
                End If
            Next lb
            ActiveSettings.AnnotationScaleEnabled = wasOn
        End If
      End If
    End If
    Set W_WriteContours = ids
    Exit Function
LabelFailed:
    errN = Err.Number
    errS = Err.Source
    errD = Err.Description
    ActiveSettings.AnnotationScaleEnabled = wasOn
    Err.Raise errN, errS, errD
End Function

' TrueType font (like Python's DgnFontManager.GetDefaultTrueTypeFont) so Unicode dashes/dots render.
Private Function wrTrueTypeFont() As Font
    Static cached As Font, tried As Boolean
    If tried Then
        Set wrTrueTypeFont = cached
        Exit Function
    End If
    tried = True
    Dim nm As Variant
    On Error Resume Next
    For Each nm In Array("Arial", "Segoe UI", "Calibri", "Tahoma")
        Set cached = Nothing
        Set cached = ActiveDesignFile.Fonts.Find(msdFontTypeWindowsTrueType, CStr(nm))
        If Not cached Is Nothing Then Exit For
    Next
    Err.Clear
    On Error GoTo 0
    Set wrTrueTypeFont = cached
End Function

' Text element at org (master units), rotated about Z by angRad, height th, given justification.
Private Function wrMakeText(ByVal txt As String, org As Point3d, ByVal angRad As Double, ByVal th As Double, _
                            ByVal just As MsdTextJustification, ByVal bold As Boolean) As TextElement
    Dim t As TextElement, rot As Matrix3d
    If Abs(angRad) > 0.000000000001 Then
        rot = Matrix3dFromAxisAndRotationAngle(2, angRad)
    Else
        rot = Matrix3dIdentity
    End If
    Set t = CreateTextElement1(Nothing, txt, org, rot)
    If t Is Nothing Then
        Set wrMakeText = Nothing
        Exit Function
    End If
    Dim ttf As Font
    Set ttf = wrTrueTypeFont()
    If Not ttf Is Nothing Then
        On Error Resume Next
        Set t.TextStyle.Font = ttf
        Err.Clear
        On Error GoTo 0
    End If
    t.TextStyle.Height = th
    t.TextStyle.Width = th
    t.TextStyle.Justification = just
    If bold Then
        On Error Resume Next
        t.TextStyle.IsBold = True
        Err.Clear
        On Error GoTo 0
    End If
    t.Origin = org          ' keep the justification point on org after the style change
    Set wrMakeText = t
End Function

' ==========================================================================
'  Calculation table (Python write_table)
' ==========================================================================
Public Function W_WriteTable(prims As Collection, X0, Y0, Z0, h, gg) As Collection
    Dim ids As New Collection, pr As Variant, kind As String, lv As Level
    Dim hh As Double, lift As Double, rr As Variant, i As Long, n As Long
    Dim v() As Point3d, sh As ShapeElement, e As Element, t As TextElement
    Dim fillC As Variant, edgeC As Variant, colArr As Variant, just As MsdTextJustification
    Dim wasOn As Boolean, ggL As Long, th As Double, tpt As Point3d
    Dim errN As Long, errS As String, errD As String
    wrEnsureInit
    hh = CDbl(h)
    ggL = CLng(gg)
    lift = 0.002 * hh
    Set lv = wrLevel(TBL_LEVEL)
    wasOn = ActiveSettings.AnnotationScaleEnabled
    ActiveSettings.AnnotationScaleEnabled = False
    On Error GoTo Failed
    For Each pr In prims
        kind = CStr(pr(0))
        If kind = "rect" Then
            fillC = pr(5)
            edgeC = pr(6)
            rr = round_rect_pts(CDbl(pr(1)), CDbl(pr(2)), CDbl(pr(3)), CDbl(pr(4)), CDbl(pr(7)))
            n = NPts(rr)
            If n >= 3 Then
                ReDim v(0 To n - 1)
                For i = 0 To n - 1
                    v(i) = wrTablePt(X0, Y0, Z0, hh, rr(LBound(rr) + i)(0), rr(LBound(rr) + i)(1), 0#)
                Next i
                If IsArray(fillC) Then
                    Set sh = CreateShapeElement1(Nothing, v, msdFillModeFilled)
                    On Error Resume Next
                    sh.FillColor = wrColor(fillC)
                    Err.Clear
                    On Error GoTo Failed
                Else
                    Set sh = CreateShapeElement1(Nothing, v, msdFillModeNotFilled)
                End If
                If IsArray(edgeC) Then
                    colArr = edgeC
                ElseIf IsArray(fillC) Then
                    colArr = fillC
                Else
                    colArr = TBL_RGB("edge")
                End If
                wrStyle sh, lv, wrColor(colArr), 0, ggL
                wrAdd sh, ids
            End If
        ElseIf kind = "line" Then
            ReDim v(0 To 1)
            v(0) = wrTablePt(X0, Y0, Z0, hh, pr(1), pr(2), lift)
            v(1) = wrTablePt(X0, Y0, Z0, hh, pr(3), pr(4), lift)
            Set e = CreateLineElement1(Nothing, v)
            wrStyle e, lv, wrColor(pr(5)), CLng(pr(6)), ggL
            wrAdd e, ids
        Else
            ' Array("text", x, y, s, size, rgb, just, bold)
            th = CDbl(pr(4)) * hh * mK
            Select Case CStr(pr(6))
                Case "L": just = msdTextJustificationLeftCenter
                Case "R": just = msdTextJustificationRightCenter
                Case Else: just = msdTextJustificationCenterCenter
            End Select
            tpt = wrTablePt(X0, Y0, Z0, hh, pr(1), pr(2), 2# * lift)
            Set t = wrMakeText(CStr(pr(3)), tpt, 0#, th, just, CBool(pr(7)))
            If Not t Is Nothing Then
                wrStyle t, lv, wrColor(pr(5)), 0, ggL
                wrAdd t, ids
            End If
        End If
    Next pr
    ActiveSettings.AnnotationScaleEnabled = wasOn
    Set W_WriteTable = ids
    Exit Function
Failed:
    errN = Err.Number
    errS = Err.Source
    errD = Err.Description
    ActiveSettings.AnnotationScaleEnabled = wasOn
    Err.Raise errN, errS, errD
End Function

' Python write_table P(u, v, dz): table layout units -> master units.
Private Function wrTablePt(X0, Y0, Z0, ByVal hh As Double, u As Variant, w As Variant, ByVal dz As Double) As Point3d
    wrTablePt = Point3dFromXYZ((CDbl(X0) + CDbl(u) * hh) * mK, (CDbl(Y0) - CDbl(w) * hh) * mK, _
                               (CDbl(Z0) + dz) * mK)
End Function

' ==========================================================================
'  Delete (Python delete)
' ==========================================================================
' Deletes from the named model the elements were placed in (default: the active model), whatever
' model is active - e.g. the basin can be removed while a 2D plan-sheet model is active.
Public Function W_Delete(ids As Collection, Optional ByVal modelName As String = "") As Long
    Dim v As Variant, e As Element, n As Long, m As ModelReference
    n = 0
    If ids Is Nothing Then
        W_Delete = 0
        Exit Function
    End If
    Set m = ActiveModelReference
    If Len(modelName) > 0 Then
        Set m = W_FindModel(modelName)
        If m Is Nothing Then
            W_Delete = 0
            Exit Function
        End If
    End If
    For Each v In ids
        Set e = Nothing
        On Error Resume Next
        Set e = m.GetElementByID(DLongFromString(CStr(v)))
        If Err.Number = 0 Then
            If Not e Is Nothing Then
                m.RemoveElement e
                If Err.Number = 0 Then n = n + 1
            End If
        End If
        Err.Clear
        On Error GoTo 0
    Next v
    W_Delete = n
End Function

' ==========================================================================
'  Plan sheet model (Python SheetDgnWriter / write_plan_sheet_dgn)
' ==========================================================================
' Creates a new sheet model, copies the VDOT border DGN into it (else writes the built-in border
' primitives), then writes the content primitives at plot scale S (1 sheet inch = S ft).
' Returns the number of content elements; the model name / border note come back ByRef.
Public Function W_WriteSheet(content As Collection, border As Collection, ByVal S As Double, _
                             ByVal borderPath As String, ByVal unitName As String, ByVal baseName As String, _
                             ByRef nameOut As String, ByRef noteOut As String) As Long
    Dim nm As String, k2 As Long, m As ModelReference, f As Double, wasOn As Boolean
    Dim errN As Long, errS As String, errD As String
    wrEnsureInit
    nm = baseName
    k2 = 2
    Do While wrModelExists(nm)
        nm = baseName & " (" & k2 & ")"
        k2 = k2 + 1
    Loop
    Set m = Nothing
    On Error Resume Next
    Set m = ActiveDesignFile.Models.Add(Nothing, nm, "", msdModelTypeSheet, False)
    If m Is Nothing Then
        Err.Clear
        Set m = ActiveDesignFile.Models.Add(ActiveModelReference, nm, "", msdModelTypeSheet, False)
    End If
    If m Is Nothing Then
        Err.Clear
        Set m = ActiveDesignFile.Models.Add(ActiveModelReference, nm, "", msdModelTypeNormal, False)
    End If
    Err.Clear
    On Error GoTo 0
    If m Is Nothing Then Err.Raise vbObjectError + 31, , "Could not create the sheet model '" & nm & "'."
    nameOut = nm
    ' elements built by the Create* functions take the active model's dimension (2D sheet)
    m.Activate
    f = S * wrModelFtK(m, unitName)
    wasOn = ActiveSettings.AnnotationScaleEnabled
    ActiveSettings.AnnotationScaleEnabled = False
    On Error GoTo Failed
    If Not wrCopyBorder(m, borderPath, S, unitName, noteOut) Then
        wrSheetPrims m, border, f
    End If
    W_WriteSheet = wrSheetPrims(m, content, f)
    ActiveSettings.AnnotationScaleEnabled = wasOn
    Exit Function
Failed:
    errN = Err.Number
    errS = Err.Source
    errD = Err.Description
    ActiveSettings.AnnotationScaleEnabled = wasOn
    Err.Raise errN, errS, errD
End Function

Public Function W_FindModel(ByVal nm As String) As ModelReference
    Dim mm As ModelReference
    For Each mm In ActiveDesignFile.Models
        If StrComp(mm.Name, nm, vbTextCompare) = 0 Then
            Set W_FindModel = mm
            Exit Function
        End If
    Next mm
End Function

' Python _delete_sheet_model: MicroStation cannot delete the active model, so switch back to the
' model that was active before the sheet was made first. Returns "" on success, else the reason.
Public Function W_DeleteSheetModel(ByVal nm As String, ByVal backName As String) As String
    Dim m As ModelReference, bk As ModelReference
    Set m = W_FindModel(nm)
    If m Is Nothing Then
        W_DeleteSheetModel = "Sheet model '" & nm & "' was already deleted or renamed."
        Exit Function
    End If
    On Error GoTo Failed
    If StrComp(ActiveModelReference.Name, m.Name, vbTextCompare) = 0 Then
        Set bk = W_FindModel(backName)
        If bk Is Nothing Then Set bk = ActiveDesignFile.Models(1)
        If StrComp(bk.Name, m.Name, vbTextCompare) = 0 Then
            W_DeleteSheetModel = "No other model to switch to."
            Exit Function
        End If
        bk.Activate
    End If
    ActiveDesignFile.Models.Delete m
    W_DeleteSheetModel = ""
    Exit Function
Failed:
    W_DeleteSheetModel = Err.Description
End Function

Private Function wrModelExists(ByVal nm As String) As Boolean
    Dim mm As ModelReference
    For Each mm In ActiveDesignFile.Models
        If StrComp(mm.Name, nm, vbTextCompare) = 0 Then
            wrModelExists = True
            Exit Function
        End If
    Next mm
End Function

' Master units per foot of a model (Python info.GetUorPerMeter() * ft_m, in master units).
Private Function wrModelFtK(m As ModelReference, ByVal unitName As String) As Double
    Dim mu As MeasurementUnit, ftM As Double, perM As Double
    If Left$(unitName, 2) = "US" Then ftM = 1200# / 3937# Else ftM = 0.3048
    perM = 0#
    On Error Resume Next
    mu = m.MasterUnit
    If mu.Base = msdMeasurementBaseMeter Then
        If mu.UnitsPerBaseDenominator <> 0 Then perM = mu.UnitsPerBaseNumerator / mu.UnitsPerBaseDenominator
    End If
    Err.Clear
    On Error GoTo 0
    If perM <= 0# Then perM = 1# / ftM
    wrModelFtK = ftM * perM
End Function

' Python copy_border: copy the border DGN's graphics, scaled to S, with the plot-shape lower-left at 0,0.
Private Function wrCopyBorder(m As ModelReference, ByVal path As String, ByVal S As Double, _
                              ByVal unitName As String, ByRef note As String) As Boolean
    Dim df As DesignFile, sm As ModelReference, ee As ElementEnumerator, el As Element, cp As Element
    Dim cc As CopyContext, copies As New Collection, n As Long, kb As Double, k As Double
    Dim sLo(1) As Double, sHi(1) As Double, cLo(1) As Double, cHi(1) As Double, rg As Range3d
    Dim a(1) As Double, b(1) As Double, sc(1) As Double, tr(1) As Double, s0 As Double, i As Long
    Dim t As Transform3d, first As Boolean, fn As String, msg As String
    If Len(path) = 0 Then
        note = "border DGN not found (" & path & ") - built-in border used"
        Exit Function
    End If
    If Len(Dir$(path)) = 0 Then
        note = "border DGN not found (" & path & ") - built-in border used"
        Exit Function
    End If
    fn = Mid$(path, InStrRev(path, "\") + 1)
    On Error GoTo Failed
    Set df = OpenDesignFileForProgram(path, True)
    Set sm = df.DefaultModelReference
    kb = wrModelFtK(sm, unitName)
    k = wrModelFtK(m, unitName)
    Set cc = New CopyContext
    first = True
    Set ee = sm.Scan()
    Do While ee.MoveNext
        Set el = ee.Current
        If el.IsGraphical Then
            Set cp = Nothing
            On Error Resume Next
            Set cp = m.CopyElement(el, cc)
            If Err.Number <> 0 Then Set cp = Nothing
            Err.Clear
            On Error GoTo Failed
            If Not cp Is Nothing Then
                n = n + 1
                copies.Add cp
                rg = el.Range
                wrGrow sLo, sHi, rg, first
                rg = cp.Range
                wrGrow cLo, cHi, rg, first
                first = False
            End If
        End If
    Loop
    df.Close
    Set df = Nothing
    If n = 0 Then Err.Raise vbObjectError + 32, , "no border elements copied"
    ' copy = a * source + b per axis (CopyElement may change units); then map source feet to sheet
    For i = 0 To 1
        If sHi(i) - sLo(i) > 0.000000001 And cHi(i) - cLo(i) > 0.000000001 Then
            a(i) = (cHi(i) - cLo(i)) / (sHi(i) - sLo(i))
        Else
            a(i) = 1#
        End If
        b(i) = cLo(i) - a(i) * sLo(i)
    Next i
    s0 = S / BORDER_FT_PER_IN * k / kb
    sc(0) = s0 / a(0)
    sc(1) = s0 / a(1)
    tr(0) = -s0 * b(0) / a(0) - s0 * BORDER_ORIGIN_X * kb
    tr(1) = -s0 * b(1) / a(1) - s0 * BORDER_ORIGIN_Y * kb
    t = Transform3dFromRowValues(sc(0), 0#, 0#, tr(0), 0#, sc(1), 0#, tr(1), 0#, 0#, 1#, 0#)
    For Each cp In copies
        cp.Transform t
        cp.Rewrite
    Next cp
    note = "border copied from " & fn
    wrCopyBorder = True
    Exit Function
Failed:
    msg = Err.Description
    On Error Resume Next
    If Not df Is Nothing Then df.Close
    For Each cp In copies
        m.RemoveElement cp
    Next cp
    Err.Clear
    note = "border copy failed (" & msg & ") - built-in border used"
    wrCopyBorder = False
End Function

Private Sub wrGrow(lo() As Double, hi() As Double, rg As Range3d, ByVal first As Boolean)
    If first Then
        lo(0) = rg.Low.X: lo(1) = rg.Low.Y: hi(0) = rg.High.X: hi(1) = rg.High.Y
    Else
        If rg.Low.X < lo(0) Then lo(0) = rg.Low.X
        If rg.Low.Y < lo(1) Then lo(1) = rg.Low.Y
        If rg.High.X > hi(0) Then hi(0) = rg.High.X
        If rg.High.Y > hi(1) Then hi(1) = rg.High.Y
    End If
End Sub

' Python write_prims (sheet inches -> master units with factor f = S * k).
Private Function wrSheetPrims(m As ModelReference, prims As Collection, ByVal f As Double) As Long
    Dim pr As Variant, pts As Variant, n As Long, np As Long, i As Long, i0 As Long, cnt As Long
    Dim v() As Point3d, sh As ShapeElement, e As Element, t As TextElement, lv As Level
    Dim fillK As Boolean, just As MsdTextJustification, th As Double, org As Point3d, ft As String
    For Each pr In prims
        Select Case CStr(pr(0))
        Case "pl"
            pts = pr(1)
            np = NPts(pts)
            Set lv = wrSheetLevel(CStr(pr(4)))
            fillK = (CStr(pr(6)) = "k")
            If CBool(pr(5)) Then
                If np >= 3 Then
                    ReDim v(0 To np)
                    For i = 0 To np - 1
                        v(i) = Point3dFromXYZ(pts(i)(0) * f, pts(i)(1) * f, 0#)
                    Next i
                    v(np) = v(0)
                    If fillK Then
                        Set sh = CreateShapeElement1(Nothing, v, msdFillModeFilled)
                    Else
                        Set sh = CreateShapeElement1(Nothing, v, msdFillModeNotFilled)
                    End If
                    wrSheetFinish sh, lv, CLng(pr(2)), CLng(pr(3)), fillK
                    m.AddElement sh
                    n = n + 1
                End If
            Else
                For i0 = 0 To np - 2 Step CHAIN_VERTS
                    cnt = np - i0
                    If cnt > CHAIN_VERTS + 1 Then cnt = CHAIN_VERTS + 1
                    If cnt >= 2 Then
                        ReDim v(0 To cnt - 1)
                        For i = 0 To cnt - 1
                            v(i) = Point3dFromXYZ(pts(i0 + i)(0) * f, pts(i0 + i)(1) * f, 0#)
                        Next i
                        Set e = CreateLineElement1(Nothing, v)
                        wrSheetFinish e, lv, CLng(pr(2)), CLng(pr(3)), False
                        m.AddElement e
                        n = n + 1
                    End If
                Next i0
            End If
        Case "el"
            ' Array("el", cx, cy, rx, ry, w, layer, fill)
            Set lv = wrSheetLevel(CStr(pr(6)))
            fillK = (CStr(pr(7)) = "k")
            org = Point3dFromXYZ(pr(1) * f, pr(2) * f, 0#)
            If fillK Then
                Set e = CreateEllipseElement2(Nothing, org, pr(3) * f, pr(4) * f, Matrix3dIdentity, msdFillModeFilled)
            Else
                Set e = CreateEllipseElement2(Nothing, org, pr(3) * f, pr(4) * f, Matrix3dIdentity, msdFillModeNotFilled)
            End If
            wrSheetFinish e, lv, CLng(pr(5)), 0, fillK
            m.AddElement e
            n = n + 1
        Case Else
            ' Array("tx", x, y, s, h, rot, just, layer, font)
            Set lv = wrSheetLevel(CStr(pr(7)))
            ft = CStr(pr(8))
            th = pr(4) * f
            Select Case UCase$(CStr(pr(6)))
                Case "LT": just = msdTextJustificationLeftTop
                Case "LM": just = msdTextJustificationLeftCenter
                Case "CT": just = msdTextJustificationCenterTop
                Case "CM": just = msdTextJustificationCenterCenter
                Case "CB": just = msdTextJustificationCenterBottom
                Case "RT": just = msdTextJustificationRightTop
                Case "RM": just = msdTextJustificationRightCenter
                Case "RB": just = msdTextJustificationRightBottom
                Case Else: just = msdTextJustificationLeftBottom
            End Select
            org = Point3dFromXYZ(pr(1) * f, pr(2) * f, 0#)
            Set t = wrMakeText(CStr(pr(3)), org, Rad(CDbl(pr(5))), th, just, (ft = "b"))
            If Not t Is Nothing Then
                If ft = "i" Then
                    On Error Resume Next
                    t.TextStyle.IsItalic = True
                    t.Origin = org
                    Err.Clear
                    On Error GoTo 0
                End If
                If ft = "b" Then wrSheetFinish t, lv, 1, 0, False Else wrSheetFinish t, lv, 0, 0, False
                m.AddElement t
                n = n + 1
            End If
        End Select
    Next pr
    wrSheetPrims = n
End Function

Private Function wrSheetLevel(ByVal layer As String) As Level
    If layer = SHEET_WATER Or Len(layer) = 0 Then
        If Len(layer) = 0 Then layer = LV_SHEET Else layer = LV_TEXT
    End If
    Set wrSheetLevel = wrLevel(layer)
End Function

' Python _finish: level, colour ByLevel, explicit weight / line style; "k" fills take the level colour.
Private Sub wrSheetFinish(ByVal el As Element, lv As Level, ByVal wt As Long, ByVal style As Long, ByVal fillK As Boolean)
    Set el.Level = lv
    On Error Resume Next
    el.Color = -1
    el.LineWeight = wt
    Set el.LineStyle = ActiveDesignFile.LineStyles(CStr(style))
    If fillK Then
        Dim ce As ClosedElement
        Set ce = el
        ce.FillColor = lv.ElementColor
    End If
    Err.Clear
    On Error GoTo 0
End Sub


' ==========================================================================
'  Ground reader (Python MstnGround)
' ==========================================================================

' Transform from an element's model to the active (root) model; hasTf = False for the root.
Private Function wrElemTransform(ByVal el As Element, hasTf As Boolean) As Transform3d
    Dim att As Attachment
    hasTf = False
    wrElemTransform = Transform3dIdentity
    If Not el.IsFromAttachment Then Exit Function
    On Error Resume Next
    Set att = Nothing
    Set att = el.ModelReference.AsAttachment
    If att Is Nothing Then
        Err.Clear
        Set att = el.ModelReference
    End If
    If Not att Is Nothing Then
        wrElemTransform = att.GetReferenceToMasterTransform
        If Err.Number = 0 Then hasTf = True
    End If
    Err.Clear
    On Error GoTo 0
End Function

' Stroked vertex list of a linear element in design feet (P3 array), or Empty.
Private Function wrElemPtsFt(ByVal el As Element, tf As Transform3d, ByVal hasTf As Boolean, _
                             ByVal tolMU As Double) As Variant
    Dim v() As Point3d, n As Long, i As Long, q As Point3d, outA() As Variant, ok As Boolean
    wrElemPtsFt = Empty
    ok = False
    On Error Resume Next
    If el.IsVertexList Then
        v = el.AsVertexList.GetVertices
    Else
        v = el.ConstructVertexList(tolMU)
    End If
    If Err.Number = 0 Then ok = True
    Err.Clear
    n = -1
    n = UBound(v) - LBound(v) + 1
    If Err.Number <> 0 Then n = 0
    Err.Clear
    On Error GoTo 0
    If Not ok Then Exit Function
    If n < 2 Then Exit Function
    ReDim outA(0 To n - 1)
    For i = 0 To n - 1
        q = v(LBound(v) + i)
        If hasTf Then q = Point3dFromTransform3dTimesPoint3d(tf, q)
        outA(i) = P3(q.X / mK, q.Y / mK, q.Z / mK)
    Next i
    wrElemPtsFt = outA
End Function

Private Function wrIsClosed(ByVal el As Element) As Boolean
    Dim r As Boolean
    r = False
    On Error Resume Next
    If el.IsShapeElement Then r = True
    If el.IsComplexShapeElement Then r = True
    If el.IsEllipseElement Then r = True
    If Not r Then r = el.IsClosedElement
    Err.Clear
    On Error GoTo 0
    wrIsClosed = r
End Function

' AOI polygon (P2 array, feet) from a closed element, or Empty.
Public Function G_ShapeFromElement(el As Element) As Variant
    Dim tf As Transform3d, hasTf As Boolean, pts As Variant, n As Long, i As Long
    Dim poly() As Variant, ac As Variant
    wrEnsureInit
    G_ShapeFromElement = Empty
    If el Is Nothing Then Exit Function
    If Not wrIsClosed(el) Then Exit Function
    tf = wrElemTransform(el, hasTf)
    pts = wrElemPtsFt(el, tf, hasTf, 0.01 * mK)
    n = NPts(pts)
    If n < 3 Then Exit Function
    If Hypot(pts(0)(0) - pts(n - 1)(0), pts(0)(1) - pts(n - 1)(1)) < 0.000001 Then n = n - 1
    If n < 3 Then Exit Function
    ReDim poly(0 To n - 1)
    For i = 0 To n - 1
        poly(i) = P2(pts(i)(0), pts(i)(1))
    Next i
    ac = poly_area_centroid(poly)
    If Abs(CDbl(ac(0))) > 1# Then G_ShapeFromElement = poly
End Function

' First selected closed shape as the AOI (Python shape_from_selection), or Empty.
Public Function G_ShapeFromSelection() As Variant
    Dim en As ElementEnumerator, el As Element, poly As Variant
    wrEnsureInit
    G_ShapeFromSelection = Empty
    On Error GoTo Done
    Set en = ActiveModelReference.GetSelectedElements
    Do While en.MoveNext
        Set el = en.Current
        poly = G_ShapeFromElement(el)
        If NPts(poly) > 0 Then
            G_ShapeFromSelection = poly
            Exit Function
        End If
    Loop
Done:
End Function

Private Function wrKeep(ByVal x As Double, ByVal y As Double) As Boolean
    wrKeep = False
    If x < mBx0 Then Exit Function
    If x > mBx1 Then Exit Function
    If y < mBy0 Then Exit Function
    If y > mBy1 Then Exit Function
    If point_in_poly(x, y, mAoi) Then
        wrKeep = True
    ElseIf dist_to_poly_edges(x, y, mAoi) <= mBuf Then
        wrKeep = True
    End If
End Function

Private Function wrIsLinearType(ByVal tp As Long) As Boolean
    Select Case tp
        Case msdElementTypeLine, msdElementTypeLineString, msdElementTypeShape, msdElementTypeCurve, _
             msdElementTypeComplexString, msdElementTypeComplexShape, msdElementTypeEllipse, _
             msdElementTypeArc, msdElementTypeBsplineCurve
            wrIsLinearType = True
        Case Else
            wrIsLinearType = False
    End Select
End Function

' Range of the element in root feet: Array(xmin, ymin, xmax, ymax, zmin, zmax), or Empty.
Private Function wrRangeFt(ByVal el As Element, tf As Transform3d, ByVal hasTf As Boolean) As Variant
    Dim rg As Range3d, q As Point3d, i As Long, xs(0 To 1) As Double, ys(0 To 1) As Double, zs(0 To 1) As Double
    Dim mnx As Double, mny As Double, mnz As Double, mxx As Double, mxy As Double, mxz As Double
    wrRangeFt = Empty
    On Error GoTo Done
    rg = el.Range
    xs(0) = rg.Low.X: xs(1) = rg.High.X
    ys(0) = rg.Low.Y: ys(1) = rg.High.Y
    zs(0) = rg.Low.Z: zs(1) = rg.High.Z
    For i = 0 To 7
        q = Point3dFromXYZ(xs(i Mod 2), ys((i \ 2) Mod 2), zs(i \ 4))
        If hasTf Then q = Point3dFromTransform3dTimesPoint3d(tf, q)
        If i = 0 Then
            mnx = q.X: mxx = q.X: mny = q.Y: mxy = q.Y: mnz = q.Z: mxz = q.Z
        Else
            If q.X < mnx Then mnx = q.X
            If q.X > mxx Then mxx = q.X
            If q.Y < mny Then mny = q.Y
            If q.Y > mxy Then mxy = q.Y
            If q.Z < mnz Then mnz = q.Z
            If q.Z > mxz Then mxz = q.Z
        End If
    Next i
    wrRangeFt = Array(mnx / mK, mny / mK, mxx / mK, mxy / mK, mnz / mK, mxz / mK)
Done:
End Function

Private Sub wrCountElement(ByVal lname As String)
    G_Elements = G_Elements + 1
    If Not mLvSet.Exists(lname) Then mLvSet.Add lname, True
End Sub

Private Sub wrScanElement(ByVal el As Element, tf As Transform3d, ByVal hasTf As Boolean)
    Dim tp As Long, lname As String, rg As Variant, pts As Variant, n As Long, i As Long
    Dim zmn As Double, zmx As Double, rn As Collection, q As Variant
    On Error GoTo Skip
    tp = el.Type
    If tp = 106 Then                     ' terrain model: read its displayed contours
        wrScanTerrain el, tf, hasTf
        Exit Sub
    End If
    If Not wrIsLinearType(tp) Then Exit Sub
    lname = ""
    On Error Resume Next
    lname = el.Level.Name
    Err.Clear
    On Error GoTo Skip
    If UCase$(Left$(lname, 4)) = "SWM-" Or UCase$(Left$(lname, 8)) = "HYD_SWM_" Then Exit Sub
    If Len(mFilt) > 0 Then
        If InStr(1, UCase$(lname), mFilt, vbBinaryCompare) = 0 Then Exit Sub
    End If
    ' quick reject by range (same statistics as stroking the element)
    rg = wrRangeFt(el, tf, hasTf)
    If IsArray(rg) Then
        If rg(2) < mBx0 Or rg(0) > mBx1 Or rg(3) < mBy0 Or rg(1) > mBy1 Then
            If Len(mFilt) > 0 Then
                wrCountElement lname
            ElseIf rg(5) - rg(4) <= 0.01 Then
                wrCountElement lname
            End If
            Exit Sub
        End If
    End If
    pts = wrElemPtsFt(el, tf, hasTf, mTol)
    n = NPts(pts)
    If n < 2 Then Exit Sub
    If Len(mFilt) = 0 Then
        zmn = pts(0)(2)
        zmx = zmn
        For i = 1 To n - 1
            If pts(i)(2) < zmn Then zmn = pts(i)(2)
            If pts(i)(2) > zmx Then zmx = pts(i)(2)
        Next i
        If zmx - zmn > 0.01 Then Exit Sub          ' no filter: only constant-Z linework counts
    End If
    Set rn = New Collection
    For i = 0 To n - 1
        q = pts(i)
        If wrKeep(q(0), q(1)) Then
            rn.Add q
        ElseIf rn.Count > 0 Then
            mRaw.Add ColToArr(rn)
            Set rn = New Collection
        End If
    Next i
    If rn.Count > 0 Then mRaw.Add ColToArr(rn)
    wrCountElement lname
    Exit Sub
Skip:
End Sub

' Terrain model (type 106): its displayed contours come back from ConstructVertexList as
' polylines separated by disconnect points (Python _read_terrain / _TerrainGraphics).
Private Sub wrScanTerrain(ByVal el As Element, tf As Transform3d, ByVal hasTf As Boolean)
    Dim rg As Variant, v() As Point3d, i As Long, lo As Long, hi As Long, p As Point3d
    Dim x As Double, y As Double, z As Double, fz As Double, first As Boolean, brk As Boolean, rn As Collection
    rg = wrRangeFt(el, tf, hasTf)
    If Not IsArray(rg) Then Exit Sub
    If rg(0) > rg(2) Or rg(1) > rg(3) Then Exit Sub          ' empty terrain (null range)
    If rg(2) < mBx0 Or rg(0) > mBx1 Or rg(3) < mBy0 Or rg(1) > mBy1 Then Exit Sub
    On Error GoTo Fail
    v = el.ConstructVertexList(0#)
    lo = LBound(v)
    hi = UBound(v)
    On Error GoTo 0
    If rg(5) > rg(4) Then
        mTerrBoxZ.Add CDbl(rg(4))
        mTerrBoxZ.Add CDbl(rg(5))
    End If
    first = True
    Set rn = New Collection
    For i = lo To hi + 1
        If i > hi Then
            brk = True
        Else
            p = v(i)
            brk = (Abs(p.X) > 1E+300 Or Abs(p.Y) > 1E+300 Or Abs(p.Z) > 1E+300)
        End If
        If brk Then
            If rn.Count > 0 Then
                mTerrRuns.Add Array(fz, ColToArr(rn))
                Set rn = New Collection
            End If
            first = True
        Else
            If hasTf Then p = Point3dFromTransform3dTimesPoint3d(tf, p)
            x = p.X / mK
            y = p.Y / mK
            z = p.Z / mK
            If first Then
                fz = z
                mTerrFirstZ.Add z
                first = False
            End If
            If wrKeep(x, y) Then
                rn.Add P3(x, y, z)
            ElseIf rn.Count > 0 Then
                mTerrRuns.Add Array(fz, ColToArr(rn))
                Set rn = New Collection
            End If
        End If
    Next i
    Exit Sub
Fail:                                   ' empty / unreadable terrain: skipped silently, like Python
End Sub

' Drop range-box edges, apply the optional m/ft Z fix and add the runs to mRaw.
Private Sub wrFinishTerrain(ByVal unitFix As Boolean)
    Dim zs() As Double, n As Long, i As Long, zlo As Double, zhi As Double, zc As Double
    Dim ratio As Double, zsc As Double, f As Variant, r As Variant, bz As Variant, isBox As Boolean
    Dim pts As Variant, cnt As Long
    G_TerrainZScale = 1#
    G_TerrainZDetected = 1#
    If mTerrRuns.Count = 0 Then Exit Sub
    zsc = 1#
    n = mTerrFirstZ.Count
    If n > 0 And mTerrBoxZ.Count > 0 Then
        ReDim zs(0 To n - 1)
        For i = 1 To n
            zs(i - 1) = mTerrFirstZ.Item(i)
        Next i
        SortDoubles zs, n
        zc = zs(n \ 2)
        zlo = 1E+300
        zhi = -1E+300
        For Each bz In mTerrBoxZ
            If bz < zlo Then zlo = bz
            If bz > zhi Then zhi = bz
        Next bz
        If Not (zlo - 1# <= zc And zc <= zhi + 1#) And zc <> 0# And (zlo + zhi) <> 0# Then
            ratio = zc / (0.5 * (zlo + zhi))
            For Each f In Array(SURVEY_FT_PER_M, 1# / SURVEY_FT_PER_M)
                If Abs(ratio / f - 1#) < 0.02 Then
                    zsc = 1# / f
                    Exit For
                End If
            Next f
        End If
    End If
    G_TerrainZDetected = zsc
    If Not unitFix Then zsc = 1#
    G_TerrainZScale = zsc
    cnt = 0
    For Each r In mTerrRuns
        isBox = False
        For Each bz In mTerrBoxZ
            If Abs(r(0) - bz) < 0.001 Then
                isBox = True
                Exit For
            End If
        Next bz
        If Not isBox Then
            pts = r(1)
            If zsc <> 1# Then
                For i = LBound(pts) To UBound(pts)
                    pts(i) = P3(pts(i)(0), pts(i)(1), pts(i)(2) * zsc)
                Next i
            End If
            mRaw.Add pts
            cnt = cnt + 1
        End If
    Next r
    If cnt > 0 Then
        G_Elements = G_Elements + cnt
        If Not mLvSet.Exists("Terrain model") Then mLvSet.Add "Terrain model", True
    End If
End Sub

Private Sub wrScanElements(ByVal mr As Object, tf As Transform3d, ByVal hasTf As Boolean)
    Dim sc As ElementScanCriteria, en As ElementEnumerator, el As Element
    On Error GoTo Done
    Set sc = New ElementScanCriteria
    sc.ExcludeNonGraphical
    Set en = mr.Scan(sc)
    Do While en.MoveNext
        Set el = en.Current
        wrScanElement el, tf, hasTf
    Loop
Done:
End Sub

Private Sub wrScanModel(ByVal mr As Object, ByVal depth As Long, tf As Transform3d, ByVal hasTf As Boolean)
    Dim atts As Object, att As Attachment, i As Long, show As Boolean, ttf As Transform3d
    G_Models = G_Models + 1
    wrScanElements mr, tf, hasTf
    If depth >= 6 Then Exit Sub
    On Error Resume Next
    Set atts = Nothing
    Set atts = mr.Attachments
    Err.Clear
    On Error GoTo 0
    If atts Is Nothing Then Exit Sub
    For i = 1 To atts.Count
        Set att = Nothing
        show = False
        On Error Resume Next
        Set att = atts.Item(i)
        If Not att Is Nothing Then
            show = att.DisplayFlag
            If att.IsMissingFile Then show = False
            If att.IsMissingModel Then show = False
            ttf = att.GetReferenceToMasterTransform
            If Err.Number <> 0 Then show = False
        End If
        Err.Clear
        On Error GoTo 0
        If show Then wrScanModel att, depth + 1, ttf, True
    Next i
End Sub

' Python read_contours -> Array(contours As Collection, statusText As String).
' statusText is the Python level summary "lv" (first 4 levels, ", "-joined).
Public Function G_ReadContours(aoi, levelFilter As String, bufferFt As Double, spacingFt As Double, _
                               Optional maxPts As Long = 8000, Optional terrainUnitFix As Boolean = False) As Variant
    Dim i As Long, n As Long, sp As Double, cont As Collection, cc As Variant, npts0 As Long
    Dim ks As Variant, j As Long, tmp As Variant, lvTxt As String, idTf As Transform3d
    wrEnsureInit
    mFilt = UCase$(Trim$(levelFilter))
    mAoi = aoi
    mBuf = bufferFt
    n = NPts(aoi)
    If n < 3 Then
        Set G_Levels = New Collection
        G_Elements = 0
        G_Models = 0
        G_RawPts = 0
        G_Spacing = MaxD(spacingFt, 1#)
        G_ReadContours = Array(New Collection, "")
        Exit Function
    End If
    mBx0 = aoi(LBound(aoi))(0): mBx1 = mBx0
    mBy0 = aoi(LBound(aoi))(1): mBy1 = mBy0
    For i = LBound(aoi) To LBound(aoi) + n - 1
        If aoi(i)(0) < mBx0 Then mBx0 = aoi(i)(0)
        If aoi(i)(0) > mBx1 Then mBx1 = aoi(i)(0)
        If aoi(i)(1) < mBy0 Then mBy0 = aoi(i)(1)
        If aoi(i)(1) > mBy1 Then mBy1 = aoi(i)(1)
    Next i
    mBx0 = mBx0 - bufferFt: mBx1 = mBx1 + bufferFt
    mBy0 = mBy0 - bufferFt: mBy1 = mBy1 + bufferFt
    mTol = 0.02 * mK                       ' chord tolerance for arcs / curves (0.02 ft)
    G_Elements = 0
    G_Models = 0
    G_TerrainSkipped = 0
    Set mRaw = New Collection
    Set mLvSet = CreateObject("Scripting.Dictionary")
    Set mTerrRuns = New Collection
    Set mTerrFirstZ = New Collection
    Set mTerrBoxZ = New Collection
    idTf = Transform3dIdentity
    wrScanModel ActiveModelReference, 0, idTf, False
    wrFinishTerrain terrainUnitFix
    Set mTerrRuns = Nothing
    Set mTerrFirstZ = Nothing
    Set mTerrBoxZ = Nothing

    sp = MaxD(spacingFt, 1#)
    npts0 = 0
    For Each cc In mRaw
        npts0 = npts0 + NPts(cc)
    Next cc
    Do
        Set cont = New Collection
        n = 0
        For Each cc In mRaw
            If NPts(cc) > 1 Then
                tmp = resample_polyline(cc, sp)
            Else
                tmp = cc
            End If
            cont.Add tmp
            n = n + NPts(tmp)
        Next cc
        If n <= maxPts Or sp > 200# Then Exit Do
        sp = sp * 1.5
    Loop

    ' sorted level names (Python sorted(): ordinal)
    Set G_Levels = New Collection
    If mLvSet.Count > 0 Then
        ks = mLvSet.Keys
        For i = LBound(ks) + 1 To UBound(ks)
            tmp = ks(i)
            j = i - 1
            Do While j >= LBound(ks)
                If StrComp(CStr(ks(j)), CStr(tmp), vbBinaryCompare) <= 0 Then Exit Do
                ks(j + 1) = ks(j)
                j = j - 1
            Loop
            ks(j + 1) = tmp
        Next i
        For i = LBound(ks) To UBound(ks)
            G_Levels.Add CStr(ks(i))
        Next i
    End If
    G_Spacing = sp
    G_RawPts = npts0

    lvTxt = ""
    For i = 1 To G_Levels.Count
        If i > 4 Then Exit For
        If i > 1 Then lvTxt = lvTxt & ", "
        lvTxt = lvTxt & G_Levels.Item(i)
    Next i
    If G_Levels.Count > 4 Then lvTxt = lvTxt & " " & ChrW$(&H2026)
    If G_TerrainSkipped > 0 Then
        lvTxt = lvTxt & " (" & G_TerrainSkipped & " terrain model(s) could not be read)"
    End If
    Set mRaw = Nothing
    G_ReadContours = Array(cont, lvTxt)
End Function

' ==========================================================================
'  Pick tools (Python ShapePickTool / PointPickTool)
' ==========================================================================
Public Sub StartPickShape()
    W_LastPickKind = "shape"
    Set mPickShape = New clsPickShape
    CommandState.StartLocate mPickShape
    ShowPrompt "Identify closed AOI shape for SWM basin"
End Sub

Public Sub StartPickPoint(prompt, Optional cmdName As String = "SWM Basin: calculation table")
    W_LastPickKind = "point"
    Set mPickPoint = New clsPickPoint
    mPickPoint.PromptText = CStr(prompt)
    mPickPoint.CommandName = cmdName
    CommandState.StartPrimitive mPickPoint, False
End Sub
