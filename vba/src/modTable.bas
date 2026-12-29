Attribute VB_Name = "modTable"
' ==========================================================================
'  Calculation table (drawn as filled shapes + lines + text, not a native
'  TextTable - native TextTables have crashed MicroStation 2026 from Python)
'  Layout units are multiples of the table text height; x right, y DOWN.
'  (port of Python lines 2091-2301)
' ==========================================================================
Option Explicit

Private Const TB_M As Double = 1.5
Private Const TB_GAP As Double = 2#
Private Const TB_BODY As Double = 0.9

' Python str(txt).split(): whitespace-separated words
Private Function PySplitWords(ByVal txt As String) As Collection
    Dim outC As Collection, i As Long, ch As String, cur As String
    Set outC = New Collection
    For i = 1 To Len(txt)
        ch = Mid$(txt, i, 1)
        If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Or ch = vbVerticalTab Or ch = vbFormFeed Then
            If Len(cur) > 0 Then outC.Add cur
            cur = ""
        Else
            cur = cur & ch
        End If
    Next i
    If Len(cur) > 0 Then outC.Add cur
    Set PySplitWords = outC
End Function

' Returns Collection of String
Public Function tbl_wrap(ByVal txt As Variant, ByVal wdt As Double, ByVal size As Double) As Collection
    Dim maxch As Long, lines As Collection, cur As String, words As Collection, k As Long, wd As String
    maxch = Fix(wdt / (TBL_CW * size))
    If maxch < 4 Then maxch = 4
    Set lines = New Collection
    cur = ""
    Set words = PySplitWords(CStr(txt))
    For k = 1 To words.Count
        wd = words.Item(k)
        Do While Len(wd) > maxch
            If Len(cur) > 0 Then
                lines.Add cur
                cur = ""
            End If
            lines.Add Left$(wd, maxch)
            wd = Mid$(wd, maxch + 1)
        Loop
        If Len(cur) = 0 Then
            cur = wd
        ElseIf Len(cur) + 1 + Len(wd) <= maxch Then
            cur = cur & " " & wd
        Else
            lines.Add cur
            cur = wd
        End If
    Next k
    If Len(cur) > 0 Or lines.Count = 0 Then lines.Add cur
    Set tbl_wrap = lines
End Function

' Returns 0-based array of P2 (closed: last point = first point)
Public Function round_rect_pts(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double, _
                               ByVal rr As Double, Optional ByVal nseg As Long = 5) As Variant
    Dim pts() As Variant, k As Long, i As Long, cx As Double, cy As Double, a0 As Double, a As Double, n As Long
    rr = MaxD(0#, MinD(rr, MinD(0.5 * (x1 - x0), 0.5 * (y1 - y0))))
    If rr <= 0.000000001 Then
        round_rect_pts = Array(P2(x0, y0), P2(x1, y0), P2(x1, y1), P2(x0, y1), P2(x0, y0))
        Exit Function
    End If
    ReDim pts(0 To 4 * (nseg + 1))
    n = 0
    For k = 0 To 3
        Select Case k
            Case 0: cx = x1 - rr: cy = y0 + rr: a0 = -90#
            Case 1: cx = x1 - rr: cy = y1 - rr: a0 = 0#
            Case 2: cx = x0 + rr: cy = y1 - rr: a0 = 90#
            Case 3: cx = x0 + rr: cy = y0 + rr: a0 = 180#
        End Select
        For i = 0 To nseg
            a = Rad(a0 + 90# * i / nseg)
            pts(n) = P2(cx + rr * Cos(a), cy + rr * Sin(a))
            n = n + 1
        Next i
    Next k
    pts(n) = pts(0)
    round_rect_pts = pts
End Function

Public Function short_ref(ByVal ref As Variant) As String
    short_ref = Replace(Replace(CStr(ref), REF_MANUAL & " ", "DM "), REF_MANUAL, "DM")
End Function

Private Function TxtX(ByVal cx As Double, ByVal cw As Double, ByVal al As String) As Double
    If al = "L" Then
        TxtX = cx + 0.8
    ElseIf al = "R" Then
        TxtX = cx + cw - 0.8
    Else
        TxtX = cx + cw / 2#
    End If
End Function

' Python nested section(); cols = array of Array(hd, cw, al, st); rows = Collection of arrays.
Private Function TblSection(Lt As clsTableLayout, ByVal x As Double, ByVal y As Double, ByVal w As Double, _
                            ByVal title As String, cols As Variant, rows As Collection) As Double
    Dim cx As Double, ci As Long, nc As Long, ri As Long, row As Variant, cells() As Variant, sz As Double
    Dim n As Long, rh As Double, wc As Collection, s As String, colRgb As Variant, tx As Double, li As Long
    Dim st As String, cw As Double, al As String, one As Collection, nCell As Long
    nc = UBound(cols) - LBound(cols) + 1
    Lt.AddRect x, y, x + w, y + 2#, TBL_RGB("band"), Empty, 0#, 1
    Lt.AddRect x, y, x + 0.35, y + 2#, TBL_RGB("navy"), Empty, 0#, 2
    Lt.AddText x + 1.1, y + 1#, UCase$(title), 1#, TBL_RGB("text"), "L", True
    y = y + 2#
    Lt.AddRect x, y, x + w, y + 1.8, TBL_RGB("head"), Empty, 0#, 1
    cx = x
    For ci = 0 To nc - 1
        cw = cols(ci)(1): al = cols(ci)(2)
        Lt.AddText TxtX(cx, cw, al), y + 0.9, UCase$(cols(ci)(0)), 0.72, TBL_RGB("text"), al, True
        cx = cx + cw
    Next ci
    y = y + 1.8
    Lt.AddLine x, y, x + w, y, TBL_RGB("edge"), 1
    For ri = 0 To rows.Count - 1
        row = rows.Item(ri + 1)
        ' zip(row, cols)
        nCell = UBound(row) - LBound(row) + 1
        If nCell > nc Then nCell = nc
        ReDim cells(0 To nCell - 1)
        n = 0
        For ci = 0 To nCell - 1
            st = cols(ci)(3): cw = cols(ci)(1)
            If st = "ref" Then sz = 0.8 Else sz = TB_BODY
            If st = "pill" Then
                Set one = New Collection
                one.Add CStr(row(LBound(row) + ci))
                Set cells(ci) = one
            Else
                Set cells(ci) = tbl_wrap(row(LBound(row) + ci), cw - 1.6, sz)
            End If
            If cells(ci).Count > n Then n = cells(ci).Count
        Next ci
        rh = 1.8 + (n - 1) * 1.3
        If ri Mod 2 = 1 Then
            Lt.AddRect x, y, x + w, y + rh, TBL_RGB("zebra"), Empty, 0#, 1
        End If
        cx = x
        For ci = 0 To nCell - 1
            Set wc = cells(ci)
            cw = cols(ci)(1): al = cols(ci)(2): st = cols(ci)(3)
            If st = "pill" Then
                s = wc.Item(1)
                Lt.AddRect cx + 0.7, y + rh / 2# - 0.62, cx + cw - 0.7, y + rh / 2# + 0.62, TBL_STATUS_RGB(s), Empty, 0.62, 2
                Lt.AddText cx + cw / 2#, y + rh / 2#, s, 0.72, TBL_RGB("white"), "C", True
            Else
                If st = "label" Then
                    colRgb = TBL_RGB("text")
                ElseIf st = "ref" Then
                    colRgb = TBL_RGB("text")
                Else
                    colRgb = TBL_RGB("text")
                End If
                If st = "ref" Then sz = 0.8 Else sz = TB_BODY
                tx = TxtX(cx, cw, al)
                For li = 0 To wc.Count - 1
                    Lt.AddText tx, y + 0.9 + li * 1.3, CStr(wc.Item(li + 1)), sz, colRgb, al, (st = "bold" Or st = "key")
                Next li
            End If
            cx = cx + cw
        Next ci
        y = y + rh
        Lt.AddLine x, y, x + w, y, TBL_RGB("rule"), 0
    Next ri
    TblSection = y
End Function

Private Function ParamFlag(d As clsBasinDesign, ByVal key As String) As Boolean
    If d.P.Exists(key) Then ParamFlag = CBool(d.P.Item(key)) Else ParamFlag = True
End Function

' Modern calculation sheet for one basin. Returns Array(prims As Collection, W As Double, H As Double)
' in text-height units.
Public Function calc_table_layout(d As clsBasinDesign, Optional ByVal basinId As String = "", _
                                  Optional ByVal placed As Variant) As Variant
    Dim Lt As clsTableLayout, showChk As Boolean, showSs As Boolean, LW As Double, RW As Double
    Dim Wd As Double, Hd As Double, BH As Double, k As Long, sNm As String, lab As String, cw As Double, xr As Double
    Dim placedS As String, yl As Double, yr As Double, y As Double, ySec As Double
    Set Lt = New clsTableLayout
    showChk = ParamFlag(d, "tbl_checks")
    showSs = ParamFlag(d, "tbl_storage")
    LW = 46#: RW = 74#
    Wd = TB_M + LW + IIf(showChk, TB_GAP + RW, 0#) + TB_M
    If Len(basinId) = 0 Then basinId = "SWM basin"
    placedS = ""
    If Not IsMissing(placed) Then
        If Not IsEmpty(placed) And Not IsNull(placed) Then placedS = CStr(placed)
    End If
    If Len(placedS) = 0 Then placedS = Format$(Now, "yyyy-mm-dd hh:nn")

    ' ---- banner
    BH = 5.4
    Lt.AddRect 0, 0, Wd, BH, TBL_RGB("navy"), Empty, 1.2, 1
    Lt.AddRect 0, BH * 0.5, Wd, BH, TBL_RGB("navy"), Empty, 0#, 1
    Lt.AddRect 0, BH, Wd, BH + 0.35, TBL_RGB("accent"), Empty, 0#, 1
    Lt.AddText TB_M, 1.95, "VDOT PERMANENT SWM BASIN " & U_MDASH() & " DESIGN CALCULATIONS", 1.5, TBL_RGB("white"), "L", True
    Lt.AddText TB_M, 4#, basinId & "  " & U_MIDDOT() & "  " & CStr(d.P.Item("basin_type")) & "  " & U_MIDDOT() & "  " & REF_MANUAL, _
               0.85, TBL_RGB("sub")
    xr = Wd - TB_M
    For k = 3 To 0 Step -1      ' reversed((PASS, WARN, FAIL, INFO))
        Select Case k
            Case 0: sNm = ST_PASS
            Case 1: sNm = ST_WARN
            Case 2: sNm = ST_FAIL
            Case 3: sNm = ST_INFO
        End Select
        lab = CStr(d.CountStatus(sNm)) & " " & sNm
        cw = Len(lab) * TBL_CW * 0.85 + 1.8
        Lt.AddRect xr - cw, 1.85, xr, 3.55, TBL_STATUS_RGB(sNm), Empty, 0.85, 2
        Lt.AddText xr - cw / 2#, 2.7, lab, 0.85, TBL_RGB("white"), "C", True
        xr = xr - (cw + 0.6)
    Next k

    ySec = TblTiles(Lt, d, Wd, BH, showChk)

    ' ---- left column: summary + stage-storage
    yl = TblSection(Lt, TB_M, ySec, LW, "Design summary", _
                    Array(Array("Parameter", 16#, "L", "label"), Array("Value", 30#, "L", "key")), d.summary_rows())
    If showSs Then
        yl = TblSection(Lt, TB_M, yl + 1.6, LW, "Stage " & U_NDASH() & " storage", _
                        Array(Array("Elevation (ft)", 14.5, "L", "value"), Array("Area (sf)", 10#, "R", "value"), _
                              Array("Storage (cf)", 11#, "R", "value"), Array("Storage (ac-ft)", 10.5, "R", "value")), _
                        StageRows(d))
    End If
    yr = yl
    ' ---- right column: compliance checks
    If showChk Then
        yr = TblSection(Lt, TB_M + LW + TB_GAP, ySec, RW, "VDOT compliance checks", _
                        Array(Array("Status", 6.5, "C", "pill"), Array("Criterion", 17#, "L", "bold"), _
                              Array("Result", 36.5, "L", "value"), Array("Reference", 14#, "L", "ref")), _
                        CheckRows(d))
    End If
    ' ---- footer
    y = MaxD(yl, yr) + 1.4
    Lt.AddLine TB_M, y, Wd - TB_M, y, TBL_RGB("rule"), 0
    y = y + 1.3
    y = TblFooter(Lt, y, Wd, placedS)
    Hd = y + TB_M - 0.5
    Lt.AddRect 0, 0, Wd, Hd, TBL_RGB("white"), TBL_RGB("edge"), 1.2, 0
    calc_table_layout = Array(Lt.Prims(), Wd, Hd)
End Function

' ---- key-metric tiles; returns y_sec
Private Function TblTiles(Lt As clsTableLayout, d As clsBasinDesign, ByVal Wd As Double, ByVal BH As Double, _
                          ByVal showChk As Boolean) As Double
    Dim fb As Double, caps(0 To 5) As String, vals(0 To 5) As String, sel As Variant, nT As Long
    Dim TG As Double, TH As Double, ty As Double, tWid As Double, i As Long, x As Double, cap As String, j As Long
    fb = d.z_top - CDbl(d.P.Item("z_100"))
    caps(0) = "TOP OF EMBANKMENT": vals(0) = "El. " & F(d.z_top, 2)
    caps(1) = "100-YR WSEL": vals(1) = "El. " & F(CDbl(d.P.Item("z_100")), 2)
    caps(2) = "FREEBOARD": vals(2) = F(fb, 2) & " ft"
    caps(3) = "100-YR STORAGE": vals(3) = F(CDbl(d.R.Item("V_100")) / 43560#, 2) & " ac-ft"
    caps(4) = "WQ DRAWDOWN": vals(4) = F(CDbl(d.R.Item("drawdown_hr")), 1) & " hr"
    caps(5) = "CUT / FILL": vals(5) = F(CDbl(d.R.Item("cut_cy")), 0) & " / " & F(CDbl(d.R.Item("fill_cy")), 0) & " CY"
    If showChk Then
        sel = Array(0, 1, 2, 3, 4, 5)
    Else
        sel = Array(0, 2, 3)
    End If
    nT = UBound(sel) + 1
    TG = 1#: TH = 4.4
    ty = BH + 0.35 + 1.3
    tWid = (Wd - 2 * TB_M - TG * (nT - 1)) / nT
    For i = 0 To nT - 1
        j = sel(i)
        cap = caps(j)
        x = TB_M + i * (tWid + TG)
        Lt.AddRect x, ty, x + tWid, ty + TH, TBL_RGB("tile"), TBL_RGB("rule"), 0.7, 1
        Lt.AddRect x, ty + 0.9, x + 0.3, ty + TH - 0.9, IIf(cap = "FREEBOARD", TBL_RGB("accent"), TBL_RGB("navy")), Empty, 0#, 2
        Lt.AddText x + 1.1, ty + 1.3, cap, 0.72, TBL_RGB("text"), "L", True
        Lt.AddText x + 1.1, ty + 3.05, vals(j), 1.4, TBL_RGB("text"), "L", True
    Next i
    TblTiles = ty + TH + 1.6
End Function

' Stage-storage rows: Collection of Array(elev_text, area, storage_cf, storage_acft)
Private Function StageRows(d As clsBasinDesign) As Collection
    Dim ss As Collection, rows As Collection, ns As Long, marks() As String, k As Long, nm As String, zz As Double
    Dim i As Long, j As Long, best As Double, it As Variant, s As String
    Set rows = New Collection
    Set ss = d.R.Item("stage_storage")
    ns = ss.Count
    If ns > 0 Then
        ReDim marks(0 To ns - 1)
        For k = 0 To 3
            Select Case k
                Case 0: nm = "WQ": zz = CDbl(d.P.Item("z_wq"))
                Case 1: nm = "Design": zz = CDbl(d.P.Item("z_des"))
                Case 2: nm = "Q100": zz = CDbl(d.P.Item("z_100"))
                Case 3: nm = "Top": zz = d.z_top
            End Select
            j = 0
            it = ss.Item(1)
            best = Abs(it(0) - zz)
            For i = 1 To ns - 1
                it = ss.Item(i + 1)
                If Abs(it(0) - zz) < best Then
                    best = Abs(it(0) - zz)
                    j = i
                End If
            Next i
            If best < 0.26 Then
                If Len(marks(j)) > 0 Then marks(j) = marks(j) & "/" & nm Else marks(j) = nm
            End If
        Next k
        For i = 0 To ns - 1
            it = ss.Item(i + 1)
            s = F(it(0), 2)
            If Len(marks(i)) > 0 Then s = s & "  (" & marks(i) & ")"
            rows.Add Array(s, F(it(1), 0), F(it(2), 0), F(it(2) / 43560#, 3))
        Next i
    End If
    Set StageRows = rows
End Function

' Checks sorted FAIL, WARN, PASS, INFO (stable): Collection of Array(status, title, detail, short_ref)
Private Function CheckRows(d As clsBasinDesign) As Collection
    Dim rows As Collection, k As Long, sNm As String, i As Long, c As Variant
    Set rows = New Collection
    For k = 0 To 3
        Select Case k
            Case 0: sNm = ST_FAIL
            Case 1: sNm = ST_WARN
            Case 2: sNm = ST_PASS
            Case 3: sNm = ST_INFO
        End Select
        For i = 1 To d.Checks.Count
            c = d.Checks.Item(i)
            If c(0) = sNm Then rows.Add Array(c(0), c(1), c(2), short_ref(c(3)))
        Next i
    Next k
    Set CheckRows = rows
End Function

Private Function TblFooter(Lt As clsTableLayout, ByVal y As Double, ByVal Wd As Double, ByVal placedS As String) As Double
    Dim foot(0 To 2) As String, i As Long, wl As Collection, k As Long
    foot(0) = "Concept-level design aid. Final design requires reservoir routing, seepage / slope-stability analysis, " & _
              "structural design and approval by VDOT / DEQ."
    foot(1) = "DM = " & REF_MANUAL & ".  Elevations in ft; volumes in cf unless noted."
    foot(2) = "Prepared by " & CurrentLogin() & "  " & U_MIDDOT() & "  Placed " & placedS & "  " & U_MIDDOT() & "  Software created by " & APP_AUTHOR & "  " & U_MIDDOT() & "  Build " & BUILD_DATE
    For i = 0 To 2
        Set wl = tbl_wrap(foot(i), Wd - 2 * TB_M, 0.75)
        For k = 1 To wl.Count
            Lt.AddText TB_M, y, CStr(wl.Item(k)), 0.75, TBL_RGB("text"), "L", (i = 2)
            y = y + 1.15
        Next k
    Next i
    TblFooter = y
End Function

' Plan (XY-projected) area of a part in sq ft: a flat surface gives its own area; a closed
' solid gives its footprint (the larger of the up- and down-facing projected areas).
Public Function part_plan_area(part As clsMeshPart) As Double
    Dim up As Double, dn As Double, fi As Long, fc_ As Variant, s As Double, n As Long, i As Long, i2 As Long, fv As Variant
    For Each fv In part.Faces
        fc_ = fv
        s = 0#
        n = modGeom.NPts(fc_)
        For i = 0 To n - 1
            i2 = (i + 1) Mod n
            s = s + fc_(i)(0) * fc_(i2)(1) - fc_(i2)(0) * fc_(i)(1)
        Next i
        If s > 0 Then
            up = up + s / 2#
        Else
            dn = dn - s / 2#
        End If
    Next fv
    part_plan_area = MaxD(up, dn)
End Function
