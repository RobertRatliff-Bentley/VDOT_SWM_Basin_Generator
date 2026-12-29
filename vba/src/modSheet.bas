Attribute VB_Name = "modSheet"
Option Explicit

' ==========================================================================
'  Plan sheet - VDOT "SWM BASIN #n DETAIL SHEET": plan, sections A-A / B-B,
'  basin data table, notes and scale bars on the VDOT 35" x 23" border.
'  (port of Python build_plan_sheet and helpers, plan_sheet_svg, write_plan_sheet_pdf)
'  Everything is built once as primitives in full-size sheet inches (origin = lower-left
'  of the plot shape) by clsSheetBuilder, then written to SVG -> PDF (headless Edge, as
'  modReport) and / or to a DGN sheet model (modWriter.W_WriteSheet).
' ==========================================================================

Public Const SHEET_W As Double = 35#
Public Const SHEET_H As Double = 23#
Public Const SHEET_BORDER_FILE As String = "VDOT_Plan_Sheet_Border.dgn"
Public Const BORDER_ORIGIN_X As Double = 237732.0472     ' plot-shape lower-left in the border DGN (ft, drawn at 1" = 100')
Public Const BORDER_ORIGIN_Y As Double = 6070.195
Public Const BORDER_FT_PER_IN As Double = 100#
Public Const SHEET_WATER As String = "WATER"             ' pseudo layer: blue in the PDF, HYD_SWM_TEXT in the DGN
Private Const NONE_Z As Double = -1E+300                 ' Python None in sampled profiles

' ---- build state (one sheet at a time) ----
Private mD As clsBasinDesign
Private sb As clsSheetBuilder
Private mInfo As Object
Private mN As String
Private mS As Double, mH As Double, mV As Double
Private mLa As Double, mLo As Double, mWo As Double, mStd As String
Private mXB As Double, sx0 As Double, sx1 As Double, sy0 As Double, sy1 As Double
Private zlo As Double, zhi As Double, dsA As Double, dsB As Double
Private AX0 As Double, AY0 As Double, AW As Double, AH As Double, BX0 As Double, BW As Double
Private FX0 As Double, FY0 As Double, FX1 As Double, FY1 As Double
Private pcx As Double, pcy As Double, pcxW As Double, pcyW As Double
Private mXsMin As Double, mXsMax As Double, mBy0 As Double, mBy1 As Double   ' plan extents, local feet
Private mCa As Double, mSa As Double, mRotDeg As Double   ' plan is drawn north-up (local -> world orientation)
Private mXminT As Double, mXmaxT As Double, mYminT As Double, mYmaxT As Double
Private mApPts As Collection               ' sheet points inside the outlet apron (leader obstacles)
Private mSpPoly As Variant                 ' Empty or 4 P2 (local feet)
Private mFbOn As Boolean, mFbX As Double, mFbY As Double
Private nA As Long, uA() As Double, gAz() As Double, eAz() As Double
Private nB As Long, uB() As Double, gBz() As Double, eBz() As Double
' plan view cut lines / text-block box / north arrow
Private eaX As Double, eaY As Double, ebX As Double, ebY As Double
Private faX As Double, faY As Double, fbX_ As Double, fbY_ As Double
Private ncx As Double, ncy As Double, tbBox As Variant
' grade sampler
Private gsN As Long, gsAx() As Double, gsAy() As Double, gsAz() As Double, gsBx() As Double, gsBy() As Double
Private gsBz() As Double, gsCx() As Double, gsCy() As Double, gsCz() As Double, gsAr() As Double
Private gsI0 As Long, gsJ0 As Long, gsNi As Long, gsNj As Long, gsCells() As Collection
Private mPtsA As Collection, mPtsB As Collection
Private Const GS_CELL As Double = 10#

' ==========================================================================
'  Constants / formatting helpers
' ==========================================================================
Private Function PLAN_SCALES() As Variant
    PLAN_SCALES = Array(10, 20, 25, 30, 40, 50, 60, 100, 150, 200, 300, 400, 500)
End Function

Private Function SECT_SCALES() As Variant
    SECT_SCALES = Array(5, 10, 20, 25, 30, 40, 50, 60, 100, 150, 200, 300, 400, 500)
End Function

Private Function VERT_SCALES() As Variant
    VERT_SCALES = Array(1, 2, 5, 10, 20, 50)
End Function

Private Function SHEET_NOTES() As Variant
    SHEET_NOTES = Array( _
        "THE CONTRACTOR SHALL PROVIDE 'AS-BUILT' DRAWINGS OF ALL STORMWATER MANAGEMENT FACILITIES. THE 'AS-BUILT' DRAWINGS SHALL SHOW " & _
        "THE ACTUAL FINISHED GROUND CONTOURS, OUTLET STRUCTURE DIMENSIONS AND ELEVATIONS, ETC. AS THEY EXIST AT THE COMPLETION OF THE " & _
        "PROJECT. THESE DRAWINGS SHALL BE SIGNED AND SEALED BY THE LICENSED PROFESSIONAL ENGINEER OR LAND SURVEYOR REGISTERED IN THE " & _
        "STATE OF VIRGINIA. ALL COSTS SHALL BE INCLUDED UNDER CONSTRUCTION SURVEYING.", _
        "RISER, BARREL, ANTI-SEEP COLLARS / SEEPAGE CONTROL AND CONCRETE CRADLE PER VDOT ROAD AND BRIDGE STANDARDS SWM-1 / SWM-DR. " & _
        "BARREL SHALL BE REINFORCED CONCRETE PIPE WITH RUBBER GASKET JOINTS.", _
        "EMBANKMENT SIDE SLOPES 3:1 OR FLATTER UNLESS APPROVED BY THE GEOTECHNICAL ENGINEER. ELEVATIONS ARE FROM THE VDOT SWM BASIN " & _
        "GENERATOR (CONCEPT LEVEL); FINAL DESIGN REQUIRES ROUTING, SEEPAGE AND SLOPE STABILITY ANALYSES.")
End Function

' Python "%g" (6 significant digits, no exponent form for sheet values)
Public Function PyG(ByVal x As Double) As String
    Dim ex As Long, dec As Long, s As String
    If x = 0# Then
        PyG = "0"
        Exit Function
    End If
    ex = CLng(Int(Log(Abs(x)) / Log(10#) + 0.000000000001))
    dec = 5 - ex
    If dec < 0 Then dec = 0
    s = F(x, dec)
    If InStr(s, ".") > 0 Then
        Do While Right$(s, 1) = "0"
            s = Left$(s, Len(s) - 1)
        Loop
        If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    End If
    PyG = s
End Function

' Python "%d" of a float (truncates)
Private Function PyD(ByVal x As Double) As String
    PyD = CStr(Fix(x))
End Function

Private Function pD(ByVal k As String) As Double
    pD = CDbl(mD.P.Item(k))
End Function

Private Function pB(ByVal k As String) As Boolean
    pB = CBool(mD.P.Item(k))
End Function

Private Function pS(ByVal k As String) As String
    pS = CStr(mD.P.Item(k))
End Function

Private Function rD(ByVal k As String, Optional ByVal dflt As Double = 0#) As Double
    If mD.R.Exists(k) Then rD = CDbl(mD.R.Item(k)) Else rD = dflt
End Function

Private Function SW(ByVal s As String, ByVal pre As String) As Boolean
    SW = (Left$(s, Len(pre)) = pre)
End Function

Private Function NiceAtLeast(ByVal v As Double) As Double
    Dim sq As Variant, i As Long
    sq = Array(1, 2, 5, 10, 20, 25, 50, 100, 200, 250, 500, 1000)
    For i = 0 To UBound(sq)
        If sq(i) >= v - 0.000000001 Then
            NiceAtLeast = sq(i)
            Exit Function
        End If
    Next i
    NiceAtLeast = sq(UBound(sq))
End Function

' Python textwrap.wrap(text, width) for plain upper-case notes (greedy, whitespace breaks)
Private Function WrapText(ByVal txt As String, ByVal width As Long) As Collection
    Dim outC As New Collection, words As Variant, i As Long, cur As String
    words = Split(txt, " ")
    For i = 0 To UBound(words)
        If Len(words(i)) > 0 Then
            If Len(cur) = 0 Then
                cur = words(i)
            ElseIf Len(cur) + 1 + Len(words(i)) <= width Then
                cur = cur & " " & words(i)
            Else
                outC.Add cur
                cur = words(i)
            End If
        End If
    Next i
    If Len(cur) > 0 Then outC.Add cur
    Set WrapText = outC
End Function

' ==========================================================================
'  Geometry helpers
' ==========================================================================
' Python clip_polyline_rect: clip a 2D polyline to a rectangle; returns the visible pieces.
Public Function ClipPolylineRect(pts As Variant, ByVal x0 As Double, ByVal y0 As Double, _
                                 ByVal x1 As Double, ByVal y1 As Double) As Collection
    Dim outC As New Collection, cur As Collection, n As Long, i As Long, lb As Long
    Dim ax As Double, ay As Double, bx As Double, by As Double, dx As Double, dy As Double
    Dim t0 As Double, t1 As Double, ok As Boolean, k As Long, pp As Double, qq As Double, t As Double
    Dim pa As Variant, pb_ As Variant, last As Variant
    Set cur = New Collection
    n = modGeom.NPts(pts)
    lb = LBound(pts)
    For i = 1 To n - 1
        ax = pts(lb + i - 1)(0): ay = pts(lb + i - 1)(1)
        bx = pts(lb + i)(0): by = pts(lb + i)(1)
        dx = bx - ax: dy = by - ay
        t0 = 0#: t1 = 1#: ok = True
        For k = 0 To 3
            Select Case k
                Case 0: pp = -dx: qq = ax - x0
                Case 1: pp = dx: qq = x1 - ax
                Case 2: pp = -dy: qq = ay - y0
                Case Else: pp = dy: qq = y1 - ay
            End Select
            If Abs(pp) < 0.000000000001 Then
                If qq < 0# Then
                    ok = False
                    Exit For
                End If
            Else
                t = qq / pp
                If pp < 0# Then
                    If t > t0 Then t0 = t
                Else
                    If t < t1 Then t1 = t
                End If
            End If
        Next k
        If Not ok Or t0 > t1 Then
            If cur.Count >= 2 Then outC.Add ColToArr(cur)
            Set cur = New Collection
        Else
            pa = P2(ax + t0 * dx, ay + t0 * dy)
            pb_ = P2(ax + t1 * dx, ay + t1 * dy)
            If cur.Count > 0 Then last = cur.Item(cur.Count)
            If cur.Count > 0 Then
                If Hypot(last(0) - pa(0), last(1) - pa(1)) < 0.000000001 Then
                    cur.Add pb_
                Else
                    If cur.Count >= 2 Then outC.Add ColToArr(cur)
                    Set cur = New Collection
                    cur.Add pa: cur.Add pb_
                End If
            Else
                cur.Add pa: cur.Add pb_
            End If
            If t1 < 1# Then
                outC.Add ColToArr(cur)
                Set cur = New Collection
            End If
        End If
    Next i
    If cur.Count >= 2 Then outC.Add ColToArr(cur)
    Set ClipPolylineRect = outC
End Function

' ---- finished-grade sampler (Python _grade_sampler) ----
Private Sub GradeSamplerInit()
    Dim faces As Collection, fv As Variant, nf As Long, k As Long, nT As Long, t As Long
    Dim a As Variant, b As Variant, c As Variant, ar As Double, i As Long, j As Long
    Dim i0 As Long, i1 As Long, j0 As Long, j1 As Long, mnI As Long, mxI As Long, mnJ As Long, mxJ As Long, first As Boolean
    Set faces = mD.grade_faces()
    For Each fv In faces
        nf = modGeom.NPts(fv)
        If nf > 2 Then nT = nT + nf - 2
    Next fv
    gsN = 0
    If nT = 0 Then Exit Sub
    ReDim gsAx(0 To nT - 1): ReDim gsAy(0 To nT - 1): ReDim gsAz(0 To nT - 1)
    ReDim gsBx(0 To nT - 1): ReDim gsBy(0 To nT - 1): ReDim gsBz(0 To nT - 1)
    ReDim gsCx(0 To nT - 1): ReDim gsCy(0 To nT - 1): ReDim gsCz(0 To nT - 1): ReDim gsAr(0 To nT - 1)
    t = 0
    For Each fv In faces
        nf = modGeom.NPts(fv)
        For k = 1 To nf - 2
            a = fv(0): b = fv(k): c = fv(k + 1)
            ar = (b(0) - a(0)) * (c(1) - a(1)) - (c(0) - a(0)) * (b(1) - a(1))
            If Abs(ar) > 0.000000001 Then
                gsAx(t) = a(0): gsAy(t) = a(1): gsAz(t) = a(2)
                gsBx(t) = b(0): gsBy(t) = b(1): gsBz(t) = b(2)
                gsCx(t) = c(0): gsCy(t) = c(1): gsCz(t) = c(2)
                gsAr(t) = ar
                t = t + 1
            End If
        Next k
    Next fv
    gsN = t
    If gsN = 0 Then Exit Sub
    first = True
    For t = 0 To gsN - 1
        i0 = CLng(Floor(MinD(gsAx(t), MinD(gsBx(t), gsCx(t))) / GS_CELL))
        i1 = CLng(Floor(MaxD(gsAx(t), MaxD(gsBx(t), gsCx(t))) / GS_CELL))
        j0 = CLng(Floor(MinD(gsAy(t), MinD(gsBy(t), gsCy(t))) / GS_CELL))
        j1 = CLng(Floor(MaxD(gsAy(t), MaxD(gsBy(t), gsCy(t))) / GS_CELL))
        If first Then
            mnI = i0: mxI = i1: mnJ = j0: mxJ = j1: first = False
        Else
            If i0 < mnI Then mnI = i0
            If i1 > mxI Then mxI = i1
            If j0 < mnJ Then mnJ = j0
            If j1 > mxJ Then mxJ = j1
        End If
    Next t
    gsI0 = mnI: gsJ0 = mnJ: gsNi = mxI - mnI + 1: gsNj = mxJ - mnJ + 1
    ReDim gsCells(0 To gsNi * gsNj - 1)
    For t = 0 To gsN - 1
        i0 = CLng(Floor(MinD(gsAx(t), MinD(gsBx(t), gsCx(t))) / GS_CELL))
        i1 = CLng(Floor(MaxD(gsAx(t), MaxD(gsBx(t), gsCx(t))) / GS_CELL))
        j0 = CLng(Floor(MinD(gsAy(t), MinD(gsBy(t), gsCy(t))) / GS_CELL))
        j1 = CLng(Floor(MaxD(gsAy(t), MaxD(gsBy(t), gsCy(t))) / GS_CELL))
        For i = i0 To i1
            For j = j0 To j1
                k = (i - gsI0) * gsNj + (j - gsJ0)
                If gsCells(k) Is Nothing Then Set gsCells(k) = New Collection
                gsCells(k).Add t
            Next j
        Next i
    Next t
End Sub

' z of the finished-grade surface (max over overlapping faces) or NONE_Z outside it.
Private Function GZ(ByVal x As Double, ByVal y As Double) As Double
    Dim i As Long, j As Long, k As Long, tv As Variant, t As Long, w1 As Double, w2 As Double, w3 As Double
    Dim z As Double, best As Double
    best = NONE_Z
    GZ = NONE_Z
    If gsN = 0 Then Exit Function
    i = CLng(Floor(x / GS_CELL)) - gsI0
    j = CLng(Floor(y / GS_CELL)) - gsJ0
    If i < 0 Or j < 0 Or i >= gsNi Or j >= gsNj Then Exit Function
    k = i * gsNj + j
    If gsCells(k) Is Nothing Then Exit Function
    For Each tv In gsCells(k)
        t = tv
        w1 = ((gsBx(t) - x) * (gsCy(t) - y) - (gsCx(t) - x) * (gsBy(t) - y)) / gsAr(t)
        w2 = ((gsCx(t) - x) * (gsAy(t) - y) - (gsAx(t) - x) * (gsCy(t) - y)) / gsAr(t)
        w3 = 1# - w1 - w2
        If w1 >= -0.0000001 And w2 >= -0.0000001 And w3 >= -0.0000001 Then
            z = w1 * gsAz(t) + w2 * gsBz(t) + w3 * gsCz(t)
            If best = NONE_Z Then
                best = z
            ElseIf z > best Then
                best = z
            End If
        End If
    Next tv
    GZ = best
End Function

' Existing ground at local x, y; NONE_Z outside the contour TIN (Python _eg_z).
Private Function EgZ(ByVal x As Double, ByVal y As Double) As Double
    Dim w As Variant
    If Not mD.Tin Is Nothing Then
        w = mD.to_world(x, y)
        If mD.Tin.FindTri(w(0), w(1)) < 0 Then
            EgZ = NONE_Z
            Exit Function
        End If
    End If
    EgZ = mD.zg(x, y)
End Function

' Python _wet_span: walk outward from c0 along a sampled profile until it rises above z.
Private Function WetSpan(u() As Double, z() As Double, ByVal n As Long, ByVal zw As Double, ByVal c0 As Double, _
                         ByRef lo As Double, ByRef hi As Double) As Boolean
    Dim pu() As Double, pz() As Double, m As Long, i As Long, i0 As Long, bd_ As Double, loF As Boolean, hiF As Boolean
    Dim xa As Double, za As Double, xb As Double, zb As Double
    If n < 2 Then Exit Function
    ReDim pu(0 To n - 1): ReDim pz(0 To n - 1)
    For i = 0 To n - 1
        If z(i) <> NONE_Z Then
            pu(m) = u(i): pz(m) = z(i)
            m = m + 1
        End If
    Next i
    If m < 2 Then Exit Function
    i0 = 0: bd_ = Abs(pu(0) - c0)
    For i = 1 To m - 1
        If Abs(pu(i) - c0) < bd_ Then
            bd_ = Abs(pu(i) - c0)
            i0 = i
        End If
    Next i
    If pz(i0) >= zw Then Exit Function
    For i = i0 To 1 Step -1
        If pz(i - 1) >= zw Then
            xa = pu(i - 1): za = pz(i - 1): xb = pu(i): zb = pz(i)
            If za = zb Then lo = xb Else lo = xa + (zw - za) / (zb - za) * (xb - xa)
            loF = True
            Exit For
        End If
    Next i
    For i = i0 To m - 2
        If pz(i + 1) >= zw Then
            xa = pu(i): za = pz(i): xb = pu(i + 1): zb = pz(i + 1)
            If za = zb Then hi = xa Else hi = xa + (zw - za) / (zb - za) * (xb - xa)
            hiF = True
            Exit For
        End If
    Next i
    WetSpan = loF And hiF
End Function

' Python _runs: continuous runs of defined values -> Collection of arrays of P2(u, z).
Private Function RunsOf(u() As Double, z() As Double, ByVal n As Long) As Collection
    Dim outC As New Collection, cur As Collection, i As Long
    Set cur = New Collection
    For i = 0 To n - 1
        If z(i) = NONE_Z Then
            If cur.Count >= 2 Then outC.Add ColToArr(cur)
            Set cur = New Collection
        Else
            cur.Add P2(u(i), z(i))
        End If
    Next i
    If cur.Count >= 2 Then outC.Add ColToArr(cur)
    Set RunsOf = outC
End Function

' Python gz_at: linear interpolation in a sampled profile (NONE_Z = None).
Private Function GzAt(u() As Double, z() As Double, ByVal n As Long, ByVal x As Double) As Double
    Dim i As Long
    GzAt = NONE_Z
    For i = 1 To n - 1
        If u(i - 1) <= x And x <= u(i) Then
            If z(i - 1) = NONE_Z Or z(i) = NONE_Z Then
                If z(i) = NONE_Z Then GzAt = z(i - 1) Else GzAt = z(i)
            Else
                GzAt = z(i - 1) + (z(i) - z(i - 1)) * (x - u(i - 1)) / MaxD(u(i) - u(i - 1), 0.000000000001)
            End If
            Exit Function
        End If
    Next i
End Function

' Python _runs_contig on a Collection of P2(u, z)
Private Function RunsContig(samples As Collection, ByVal gap As Double) As Collection
    Dim outC As New Collection, cur As Collection, q As Variant, last As Variant
    Set cur = New Collection
    For Each q In samples
        If cur.Count > 0 Then
            last = cur.Item(cur.Count)
            If q(0) - last(0) > gap Then
                If cur.Count >= 2 Then outC.Add ColToArr(cur)
                Set cur = New Collection
            End If
        End If
        cur.Add q
    Next q
    If cur.Count >= 2 Then outC.Add ColToArr(cur)
    Set RunsContig = outC
End Function

' ---- coordinate maps ----
Private Function MP(ByVal x As Double, ByVal y As Double) As Variant
    Dim u As Double, v As Double
    u = x * mCa - y * mSa: v = x * mSa + y * mCa
    MP = P2(pcx + (u - pcxW) / mS, pcy + (v - pcyW) / mS)
End Function

' local direction -> sheet direction
Private Function DV(ByVal x As Double, ByVal y As Double) As Variant
    DV = P2(x * mCa - y * mSa, x * mSa + y * mCa)
End Function

' local text angle -> readable sheet angle
Private Function TA(ByVal ang As Double) As Double
    Dim a As Double
    a = ang + mRotDeg
    a = a - 360# * Int(a / 360#)
    If a > 180# Then a = a - 360#
    If a > 90# Then
        a = a - 180#
    ElseIf a <= -90# Then
        a = a + 180#
    End If
    TA = a
End Function

Private Function AP(ByVal x As Double, ByVal z As Double) As Variant
    AP = P2(AX0 + (x - sx0) / mH, AY0 + (z - zlo) / mV)
End Function

Private Function BP(ByVal u As Double, ByVal z As Double) As Variant
    BP = P2(BX0 + (u - sy0) / mH, AY0 + (z - zlo) / mV)
End Function

Private Function FmP(ByVal which As String, ByVal u As Double, ByVal z As Double) As Variant
    If which = "A" Then FmP = AP(u, z) Else FmP = BP(u, z)
End Function

Private Function Box4(a As Variant, b As Variant) As Variant
    Box4 = Array(a(0), a(1), b(0), b(1))
End Function

Private Function MapArr(pts As Variant) As Variant
    Dim n As Long, i As Long, lb As Long, o() As Variant
    n = modGeom.NPts(pts)
    lb = LBound(pts)
    ReDim o(0 To n - 1)
    For i = 0 To n - 1
        o(i) = MP(pts(lb + i)(0), pts(lb + i)(1))
    Next i
    MapArr = o
End Function

Private Sub PlanPl(pts As Variant, Optional ByVal w As Long = 1, Optional ByVal style As Long = 0, _
                   Optional ByVal layer As String = "", Optional ByVal closed As Boolean = False, _
                   Optional ByVal fill As String = "")
    Dim p2a As Variant, n As Long, pieces As Collection, pc As Variant, opn() As Variant, i As Long
    p2a = MapArr(pts)
    n = modGeom.NPts(p2a)
    If closed Then
        ReDim opn(0 To n)
        For i = 0 To n - 1
            opn(i) = p2a(i)
        Next i
        opn(n) = p2a(0)
        Set pieces = ClipPolylineRect(opn, FX0, FY0, FX1, FY1)
    Else
        Set pieces = ClipPolylineRect(p2a, FX0, FY0, FX1, FY1)
    End If
    For Each pc In pieces
        sb.pl pc, w, style, layer
    Next pc
    If Len(fill) > 0 And closed Then sb.pl p2a, 0, 0, layer, True, fill
End Sub

' ==========================================================================
'  Built-in border, scale bar, section grid, water-level symbol
' ==========================================================================
Public Sub SheetBorderBuiltin(b As clsSheetBuilder)
    Dim r As Variant, x As Variant, i As Long, xs As Variant
    b.rect 1.98, 1.08, 33.98, 21.93, 7
    For Each r In Array(Array(20.43, 28.08, 33.98), Array(21.53, 29.28, 33.98), Array(21.73, 28.08, 29.28), Array(21.73, 29.98, 33.28))
        b.Seg r(1), r(0), r(2), r(0), 3
    Next r
    For Each x In Array(28.08, 29.28, 29.98, 33.28)
        b.Seg x, 20.43, x, 21.93, 3
    Next x
    b.Seg 30.58, 20.43, 30.58, 21.73, 3
    For Each r In Array(Array("REVISED", 28.69, 21.83), Array("STATE", 29.64, 21.73), Array("STATE", 31.64, 21.83), _
                        Array("ROUTE", 30.28, 21.63), Array("PROJECT", 31.94, 21.63), Array("SHEET NO.", 33.67, 21.73))
        b.tx r(1), r(2), r(0), 0.085, 0, "CM", "", "n", False
    Next r
    b.tx 29.63, 20.98, "VA.", 0.16, 0, "CM", "", "n", False
    xs = Array("DESIGN FEATURES RELATING TO CONSTRUCTION", "OR TO REGULATION AND CONTROL OF TRAFFIC", _
               "MAY BE SUBJECT TO CHANGE AS DEEMED", "NECESSARY BY THE DEPARTMENT")
    For i = 0 To 3
        b.tx 28.19, Array(20.33, 20.15, 19.96, 19.77)(i), xs(i), 0.095, 0, "LT", "", "n", False
    Next i
    For Each r In Array(Array("PROJECT MANAGER", 21.79, 3.51, 21.73), Array("SURVEYED BY, DATE", 21.6, 3.64, 21.55), _
                        Array("DESIGN BY", 21.41, 2.92, 21.35), Array("SUBSURFACE UTILITY BY, DATE", 21.21, 4.46, 21.16))
        b.tx 2.08, r(1), r(0), 0.096, 0, "LM", "", "n", False
        b.Seg r(2), r(3), 7.34, r(3), 1, 2
    Next r
    b.Seg 28.48, 1.73, 33.98, 1.73, 1
    For Each x In Array(28.48, 30.97, 32.98)
        b.Seg x, 1.08, x, 1.73, 1
    Next x
    b.tx 31.96, 1.63, "PROJECT", 0.085, 0, "CM", "", "n", False
    b.tx 33.52, 1.63, "SHEET NO.", 0.085, 0, "CM", "", "n", False
    For Each r In Array(Array(23.83, 25.95), Array(25.95, 28.08))
        b.rect r(0), 18.81, r(1), 21.93, 2
        b.Seg r(0), 19.31, r(1), 19.31, 2
        b.Seg r(0), 19.81, r(1), 19.81, 2
        b.tx (r(0) + r(1)) / 2, 19.15, "VDOT (Division) or Co. Name", 0.08, 0, "CM", "", "n", False
        b.tx (r(0) + r(1)) / 2, 19#, "(Location), Virginia", 0.08, 0, "CM", "", "n", False
        b.tx (r(0) + r(1)) / 2, 18.85, "(TECHNICAL DISCIPLINE)", 0.08, 0, "CM", "", "n", False
    Next r
End Sub

' 2" graphic scale (two 1" halves, white / black) with 0, 1x, 2x labels.
Private Sub ScaleBar(ByVal x As Double, ByVal y As Double, ByVal ftPerIn As Double, ByVal title As String)
    Dim k As Long, labs As Variant
    If Len(title) > 0 Then sb.tx x + 1#, y + 0.16, title, 0.085, 0, "CB", "", "n"
    sb.rect x, y, x + 1#, y + 0.07, 1, 0, "", "w"
    sb.rect x + 1#, y, x + 2#, y + 0.07, 1, 0, "", "k"
    labs = Array("0", PyG(ftPerIn) & "'", PyG(2 * ftPerIn) & "'")
    For k = 0 To 2
        sb.tx x + k * 1#, y - 0.06, labs(k), 0.07, 0, "CT", "", "n"
    Next k
End Sub

Private Sub SectionGrid(ByVal X0 As Double, ByVal Y0 As Double, ByVal W As Double, ByVal Hh As Double, _
                        ByVal u0 As Double, ByVal u1 As Double)
    Dim miU As Double, maU As Double, miZ As Double, maZ As Double, k As Long, u As Double, X As Double
    Dim major As Boolean, z As Double, Y As Double
    miU = NiceAtLeast(0.2 * mH): maU = miU * 5
    miZ = NiceAtLeast(0.2 * mV): maZ = miZ * 5
    k = CLng(Ceil(u0 / miU))
    Do While k * miU <= u1 + 0.000000001
        u = k * miU
        X = X0 + (u - u0) / mH
        major = Abs(u / maU - RoundN(u / maU)) < 0.000000001
        sb.Seg X, Y0, X, Y0 + Hh, IIf(major, 1, 0), IIf(major, 0, 1), LV_SHEET_GRID
        If major Then sb.tx X, Y0 - 0.06, CStr(CLng(RoundN(u))) & "'", 0.07, 0, "CT", LV_SHEET_GRID, "i", False
        k = k + 1
    Loop
    k = CLng(Ceil(zlo / miZ))
    Do While k * miZ <= zhi + 0.000000001
        z = k * miZ
        Y = Y0 + (z - zlo) / mV
        major = Abs(z / maZ - RoundN(z / maZ)) < 0.000000001
        sb.Seg X0, Y, X0 + W, Y, IIf(major, 1, 0), IIf(major, 0, 1), LV_SHEET_GRID
        If major Then
            sb.tx X0 - 0.06, Y, CStr(CLng(RoundN(z))), 0.07, 0, "RM", LV_SHEET_GRID, "i", False
            sb.tx X0 + W + 0.06, Y, CStr(CLng(RoundN(z))), 0.07, 0, "LM", LV_SHEET_GRID, "i", False
        End If
        k = k + 1
    Loop
    sb.rect X0, Y0, X0 + W, Y0 + Hh, 1, 0, LV_SHEET_GRID
End Sub

Private Sub WlSymbol(ByVal X As Double, ByVal z As Double)
    Dim Y As Double, s As Double
    Y = AY0 + (z - zlo) / mV
    s = 0.06
    sb.pl Array(P2(X - s, Y + s * 1.6), P2(X + s, Y + s * 1.6), P2(X, Y)), 1, 0, SHEET_WATER, True
    sb.Seg X - s * 0.7, Y - 0.03, X + s * 0.7, Y - 0.03, 1, 0, SHEET_WATER
    sb.Seg X - s * 0.4, Y - 0.06, X + s * 0.4, Y - 0.06, 1, 0, SHEET_WATER
End Sub

' ==========================================================================
'  build_plan_sheet
' ==========================================================================
' Python sheet_info_defaults: the sh_* values (trimmed strings).
Public Function SheetInfo(p As Object) As Object
    Dim dft As Object, k As Variant, info As Object, v As String
    Set dft = DefaultParams()
    Set info = CreateObject("Scripting.Dictionary")
    For Each k In dft.Keys
        If Left$(CStr(k), 3) = "sh_" Then
            v = CStr(dft.Item(k))
            If Not p Is Nothing Then
                If p.Exists(k) Then v = CStr(p.Item(k))
            End If
            info.Item(CStr(k)) = Trim$(v)
        End If
    Next k
    Set SheetInfo = info
End Function

Private Function InfoS(ByVal k As String) As String
    If mInfo.Exists(k) Then InfoS = CStr(mInfo.Item(k))
End Function

' Build the detail sheet. contentOut / borderOut receive the content and built-in border builders.
' Returns the meta dictionary: S, H, V, n.
Public Function BuildPlanSheet(d As clsBasinDesign, info As Object, ByRef contentOut As clsSheetBuilder, _
                               ByRef borderOut As clsSheetBuilder) As Object
    Dim meta As Object, ro As Variant
    Set mD = d
    If info Is Nothing Then Set mInfo = SheetInfo(d.P) Else Set mInfo = info
    mN = InfoS("sh_basin_no")
    If Len(mN) = 0 Then mN = "1"
    Set sb = New clsSheetBuilder
    Set borderOut = New clsSheetBuilder
    SheetBorderBuiltin borderOut
    If pB("apron") And Not d.R.Exists("apron_L") Then d.build_parts
    If d.Circ Then mStd = "SWM-DR" Else mStd = "SWM-1"
    ro = d.R.Item("riser_outer")
    mLo = ro(0): mWo = ro(1)
    If pB("apron") Then mLa = rD("apron_L") Else mLa = 0#
    GradeSamplerInit
    ShHeader
    ShScales
    ShPlanFrame
    ShPlanContours
    ShPlanFeatures
    ShPlanLeaders
    ShSections
    ShSectionWater
    ShSectionStructures
    ShTable
    ShNotes
    Set meta = CreateObject("Scripting.Dictionary")
    meta.Item("S") = mS
    meta.Item("H") = mH
    meta.Item("V") = mV
    meta.Item("n") = mN
    Set contentOut = sb
    Set BuildPlanSheet = meta
    Set sb = Nothing
    Set mD = Nothing
    Erase gsCells
    gsN = 0
End Function

Private Sub ShHeader()
    Dim r As Variant, prj As String, prj2 As String, pos As Long
    sb.tx 15.6, 21.45, "SWM  BASIN  #" & mN & "  DETAIL  SHEET", 0.3, 0, "CM", "", "n"
    For Each r In Array(Array("sh_pm", 3.51, 21.73), Array("sh_survey", 3.64, 21.55), Array("sh_design", 2.92, 21.35), _
                        Array("sh_sue", 4.46, 21.16))
        If Len(InfoS(r(0))) > 0 Then sb.tx r(1) + 0.1, r(2) + 0.025, InfoS(r(0)), 0.09, 0, "LB", "", "n"
    Next r
    If Len(InfoS("sh_route")) > 0 Then sb.tx 30.28, 20.98, InfoS("sh_route"), 0.14, 0, "CM", "", "n"
    prj = InfoS("sh_project")
    If Len(prj) > 0 Then
        pos = InStr(prj, ", ")
        If Len(prj) > 16 And pos > 0 Then
            prj2 = Left$(prj, pos - 1) & "," & vbLf & Mid$(prj, pos + 2)
        Else
            prj2 = prj
        End If
        sb.tx 33.15, 20.98, prj2, 0.14, 0, "RM", "", "n"
        sb.tx 31.97, 1.38, Split(prj, ", ")(0), 0.14, 0, "CM", "", "n"
    End If
    If Len(InfoS("sh_sheet_no")) > 0 Then
        sb.tx 33.63, 20.98, InfoS("sh_sheet_no"), 0.14, 0, "CM", "", "n"
        sb.tx 33.48, 1.38, InfoS("sh_sheet_no"), 0.14, 0, "CM", "", "n"
    End If
End Sub

' Section scales first (the plan frame takes the space the sections leave).
Private Sub ShScales()
    Dim toe As Variant, n As Long, i As Long, es As Variant, c As Variant, de As Variant, ne As Variant, B As Double
    Dim xsE(0 To 3) As Double, loE As Double, hiE As Double, fv As Variant, xb_ As Double, k As Long, sl As Long, sn As Long
    Dim span As Double, sc As Variant, zLow As Double, zHigh As Double, u As Double, extra As Double
    toe = mD.toe
    n = modGeom.NPts(toe)
    mXB = -0.2 * pD("L")
    If IsArray(mD.es_geom) Then
        es = mD.es_geom
        c = es(0): de = es(1): ne = es(2): B = es(3)
        k = 0
        For sl = -1 To 1 Step 2
            For sn = -1 To 1 Step 2
                xsE(k) = c(0) + de(0) * sl * B / 2 + ne(0) * sn * 30#
                k = k + 1
            Next sn
        Next sl
        loE = xsE(0): hiE = xsE(0)
        For k = 1 To 3
            loE = MinD(loE, xsE(k)): hiE = MaxD(hiE, xsE(k))
        Next k
        loE = loE - 8#: hiE = hiE + 8#
        For Each fv In Array(-0.2, 0#, -0.35, 0.15, -0.1, 0.25, -0.3)
            xb_ = fv * pD("L")
            If Not (loE <= xb_ And xb_ <= hiE) And Abs(xb_ - mD.riser_x) > 15# Then
                mXB = xb_
                Exit For
            End If
        Next fv
    End If
    mXminT = toe(0)(0): mXmaxT = mXminT: mYminT = toe(0)(1): mYmaxT = mYminT
    For i = 1 To n - 1
        mXminT = MinD(mXminT, toe(i)(0)): mXmaxT = MaxD(mXmaxT, toe(i)(0))
        mYminT = MinD(mYminT, toe(i)(1)): mYmaxT = MaxD(mYmaxT, toe(i)(1))
    Next i
    sx0 = mXminT - 10#: sx1 = MaxD(mXmaxT, mD.x_end + mLa) + 10#
    sy0 = mYminT - 10#: sy1 = mYmaxT + 10#
    span = (sx1 - sx0) + (sy1 - sy0)
    sc = SECT_SCALES()
    mH = sc(UBound(sc))
    For i = 0 To UBound(sc)
        If span / sc(i) <= 26.4 Then
            mH = sc(i)
            Exit For
        End If
    Next i
    dsA = MaxD((sx1 - sx0) / 700#, 0.25)
    dsB = MaxD((sy1 - sy0) / 500#, 0.25)
    nA = CLng(Int((sx1 - sx0) / dsA)) + 1
    nB = CLng(Int((sy1 - sy0) / dsB)) + 1
    ReDim uA(0 To nA - 1): ReDim gAz(0 To nA - 1): ReDim eAz(0 To nA - 1)
    ReDim uB(0 To nB - 1): ReDim gBz(0 To nB - 1): ReDim eBz(0 To nB - 1)
    zLow = 1E+300: zHigh = -1E+300
    For i = 0 To nA - 1
        u = sx0 + i * dsA
        uA(i) = u: gAz(i) = GZ(u, 0#): eAz(i) = EgZ(u, 0#)
        If gAz(i) <> NONE_Z Then zLow = MinD(zLow, gAz(i)): zHigh = MaxD(zHigh, gAz(i))
        If eAz(i) <> NONE_Z Then zLow = MinD(zLow, eAz(i)): zHigh = MaxD(zHigh, eAz(i))
    Next i
    For i = 0 To nB - 1
        u = sy0 + i * dsB
        uB(i) = u: gBz(i) = GZ(mXB, u): eBz(i) = EgZ(mXB, u)
        If gBz(i) <> NONE_Z Then zLow = MinD(zLow, gBz(i)): zHigh = MaxD(zHigh, gBz(i))
        If eBz(i) <> NONE_Z Then zLow = MinD(zLow, eBz(i)): zHigh = MaxD(zHigh, eBz(i))
    Next i
    If mLa > 0 Then extra = pD("apron_t") Else extra = 0#
    zLow = MinD(zLow, mD.inv_out - extra - mD.tw - pD("cradle_base"))
    zLow = MinD(zLow, pD("inv_in") - pD("base_t"))
    zHigh = MaxD(zHigh, mD.z_top)
    If HasRack() Then extra = mD.RackSpec.Item("C") / 12# + 0.5 Else extra = 0.5
    zHigh = MaxD(zHigh, pD("z_riser") + extra)
    zlo = Floor((zLow - 2#) / 5#) * 5#
    zhi = Ceil((zHigh + 2#) / 5#) * 5#
    sc = VERT_SCALES()
    mV = sc(UBound(sc))
    For i = 0 To UBound(sc)
        If (zhi - zlo) / sc(i) <= 4.6 Then
            mV = sc(i)
            Exit For
        End If
    Next i
    If mV > mH Then mH = mV
    AX0 = 4.15
    AY0 = 3.1
    AW = (sx1 - sx0) / mH: AH = (zhi - zlo) / mV
    BX0 = AX0 + AW + 1.05
    BW = (sy1 - sy0) / mH
End Sub

Private Function HasRack() As Boolean
    If pB("trash_rack") Then HasRack = Not mD.RackSpec Is Nothing
End Function

' Plan view: scale and window.
Private Sub ShPlanFrame()
    Dim PW As Double, PH As Double, toe As Variant, n As Long, i As Long, es As Variant, c As Variant
    Dim de As Variant, ne As Variant, B As Double, ww As Double, sg As Variant, q(0 To 3) As Variant
    Dim bx0 As Double, bx1 As Double, sc As Variant, ext As Collection, pt As Variant, u As Double, v As Double
    Dim by0 As Double, by1 As Double, first As Boolean
    mRotDeg = pD("rotation")
    mCa = Cos(Rad(mRotDeg)): mSa = Sin(Rad(mRotDeg))
    Set ext = New Collection
    FX0 = 2.4: FY0 = MinD(9#, AY0 + AH + 1.55): FX1 = 20.9: FY1 = 20.8
    PW = FX1 - FX0: PH = FY1 - FY0
    toe = mD.toe
    n = modGeom.NPts(toe)
    ext.Add P2(mD.x_end + mLa, 0#)
    If mLa > 0 Then
        ext.Add P2(mD.x_end + mLa, -(3# * mD.Dia + mLa) / 2#)
        ext.Add P2(mD.x_end + mLa, (3# * mD.Dia + mLa) / 2#)
    End If
    For i = 0 To n - 1
        ext.Add P2(toe(i)(0), toe(i)(1))
    Next i
    mSpPoly = Empty
    If IsArray(mD.es_geom) Then
        es = mD.es_geom
        c = es(0): de = es(1): ne = es(2): B = es(3)
        ww = pD("top_w") / 2# + 12#
        sg = Array(Array(-1, -1), Array(1, -1), Array(1, 1), Array(-1, 1))
        For i = 0 To 3
            q(i) = P2(c(0) + de(0) * sg(i)(0) * B / 2 + ne(0) * sg(i)(1) * ww, c(1) + de(1) * sg(i)(0) * B / 2 + ne(1) * sg(i)(1) * ww)
            ext.Add q(i)
        Next i
        mSpPoly = Array(q(0), q(1), q(2), q(3))
    End If
    first = True
    For Each pt In ext
        u = pt(0) * mCa - pt(1) * mSa: v = pt(0) * mSa + pt(1) * mCa
        If first Then
            mXsMin = pt(0): mXsMax = pt(0): mBy0 = pt(1): mBy1 = pt(1)
            bx0 = u: bx1 = u: by0 = v: by1 = v
            first = False
        Else
            mXsMin = MinD(mXsMin, pt(0)): mXsMax = MaxD(mXsMax, pt(0))
            mBy0 = MinD(mBy0, pt(1)): mBy1 = MaxD(mBy1, pt(1))
            bx0 = MinD(bx0, u): bx1 = MaxD(bx1, u): by0 = MinD(by0, v): by1 = MaxD(by1, v)
        End If
    Next pt
    sc = PLAN_SCALES()
    mS = sc(UBound(sc))
    For i = 0 To UBound(sc)
        If (bx1 - bx0) / sc(i) <= PW - 3.6 And (by1 - by0) / sc(i) <= PH - 2.8 Then
            mS = sc(i)
            Exit For
        End If
    Next i
    pcxW = (bx0 + bx1) / 2#: pcyW = (by0 + by1) / 2#
    pcx = (FX0 + FX1) / 2#: pcy = (FY0 + FY1) / 2# + 0.1
    sb.rect FX0, FY0, FX1, FY1, 1
End Sub

' Existing contours over the plan window (masked inside the grading limits / outside the TIN) + proposed contours.
Private Sub ShPlanContours()
    Dim iv As Double, majN As Long, stp As Double, wx0 As Double, wx1 As Double, wy0 As Double, wy1 As Double
    Dim nx As Long, ny As Long, gxs() As Double, gys() As Double, zz() As Double, i As Long, j As Long
    Dim toe2 As Variant, mx As Double, my As Double, nT As Long, cap As Long
    Dim tx_() As Double, ty_() As Double, tz_() As Double, zmn As Double, zmx As Double, rng As Double
    Dim eiv As Double, cands As Variant, k As Long, ects As Collection, ann As Variant, it As Variant, pp As Variant
    Dim mode As String, X As Double, Y As Double, ii As Variant, jj As Variant
    iv = MaxD(pD("ct_int"), 0.01)
    majN = CLng(Fix(pD("ct_major")))
    If majN < 1 Then majN = 1
    stp = MaxD(1#, 0.12 * mS)
    ' plan window back in local coordinates (bounding box of its four corners)
    wx0 = 1E+30: wx1 = -1E+30: wy0 = 1E+30: wy1 = -1E+30
    For Each ii In Array(FX0, FX1)
        For Each jj In Array(FY0, FY1)
            X = pcxW + (ii - pcx) * mS: Y = pcyW + (jj - pcy) * mS
            mx = X * mCa + Y * mSa: my = -X * mSa + Y * mCa
            wx0 = MinD(wx0, mx): wx1 = MaxD(wx1, mx): wy0 = MinD(wy0, my): wy1 = MaxD(wy1, my)
        Next jj
    Next ii
    nx = CLng(Ceil((wx1 - wx0) / stp)) + 1
    ny = CLng(Ceil((wy1 - wy0) / stp)) + 1
    ReDim gxs(0 To nx): ReDim gys(0 To ny): ReDim zz(0 To nx, 0 To ny)
    For i = 0 To nx
        gxs(i) = wx0 + i * stp
    Next i
    For j = 0 To ny
        gys(j) = wy0 + j * stp
    Next j
    For i = 0 To nx
        For j = 0 To ny
            zz(i, j) = EgZ(gxs(i), gys(j))
        Next j
    Next i
    toe2 = mD.toe
    cap = 1024
    ReDim tx_(0 To 3 * cap - 1): ReDim ty_(0 To 3 * cap - 1): ReDim tz_(0 To 3 * cap - 1)
    For i = 0 To nx - 1
        For j = 0 To ny - 1
            mx = gxs(i) + stp / 2: my = gys(j) + stp / 2
            If mXminT <= mx And mx <= mXmaxT And mYminT <= my And my <= mYmaxT Then
                If point_in_poly(mx, my, toe2) Then GoTo NextCell
            End If
            If zz(i, j) = NONE_Z Or zz(i + 1, j) = NONE_Z Or zz(i + 1, j + 1) = NONE_Z Or zz(i, j + 1) = NONE_Z Then GoTo NextCell
            If nT + 2 > cap Then
                cap = cap * 2
                ReDim Preserve tx_(0 To 3 * cap - 1): ReDim Preserve ty_(0 To 3 * cap - 1): ReDim Preserve tz_(0 To 3 * cap - 1)
            End If
            ' (a, b, c) and (a, c, e) with a = (i, j), b = (i+1, j), c = (i+1, j+1), e = (i, j+1)
            For Each it In Array(Array(0, 0, 1, 0, 1, 1), Array(0, 0, 1, 1, 0, 1))
                For k = 0 To 2
                    ii = i + it(2 * k): jj = j + it(2 * k + 1)
                    tx_(3 * nT + k) = gxs(ii): ty_(3 * nT + k) = gys(jj): tz_(3 * nT + k) = zz(ii, jj)
                Next k
                nT = nT + 1
            Next it
NextCell:
        Next j
    Next i
    If nT > 0 Then
        zmn = tz_(0): zmx = tz_(0)
        For k = 1 To 3 * nT - 1
            zmn = MinD(zmn, tz_(k)): zmx = MaxD(zmx, tz_(k))
        Next k
        rng = zmx - zmn
        eiv = iv
        cands = SortedCands(iv)
        For k = 0 To UBound(cands)
            If rng / cands(k) <= 120 Then
                eiv = cands(k)
                Exit For
            End If
        Next k
        Set ects = mD.slice_tris(tx_, ty_, tz_, nT, eiv, eiv * majN)
        ann = mD.contour_annotation_ex(ects, "Major contours only", 0.07 * mS, 6# * mS)
        For Each it In ann(0)
            PlanPl it(2), IIf(it(1), 2, 1), 2, LV_EXIST
        Next it
        For Each it In ann(1)
            pp = MP(it(0), it(1))
            X = pp(0): Y = pp(1)
            If FX0 + 0.2 < X And X < FX1 - 0.2 And FY0 + 0.15 < Y And Y < FY1 - 0.15 Then
                sb.tx X, Y, it(4), 0.07, TA(it(3)), "CM", LV_EXIST, "i", False
            End If
        Next it
    End If
    mode = pS("ct_label")
    If SW(mode, "No") Then mode = "Major contours only"
    ann = mD.contour_annotation_ex(mD.proposed_contours(), mode, 0.075 * mS, 5# * mS)
    For Each it In ann(0)
        PlanPl it(2), IIf(it(1), 2, 1), 0, LV_PROP
    Next it
    For Each it In ann(1)
        pp = MP(it(0), it(1))
        sb.tx pp(0), pp(1), it(4), 0.075, TA(it(3)), "CM", LV_PROP, "i", False
    Next it
End Sub

' sorted(set([iv] + [v for v in (1, 2, 5, 10, 20, 50, 100) if v >= iv]))
Private Function SortedCands(ByVal iv As Double) As Variant
    Dim v() As Double, n As Long, c As Variant, dup As Boolean, i As Long
    ReDim v(0 To 7)
    v(0) = iv: n = 1
    For Each c In Array(1, 2, 5, 10, 20, 50, 100)
        If c >= iv Then
            dup = False
            For i = 0 To n - 1
                If v(i) = c Then dup = True
            Next i
            If Not dup Then
                v(n) = c
                n = n + 1
            End If
        End If
    Next c
    SortDoubles v, n
    ReDim Preserve v(0 To n - 1)
    SortedCands = v
End Function

' Section cut line between two local points, clipped to the plan frame (inset 0.35").
Private Function CutLine(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double) As Variant
    Dim a As Variant, b As Variant, pcs As Collection, pc As Variant
    a = MP(x0, y0): b = MP(x1, y1)
    Set pcs = ClipPolylineRect(Array(a, b), FX0 + 0.35, FY0 + 0.35, FX1 - 0.35, FY1 - 0.35)
    If pcs.Count > 0 Then
        pc = pcs(1)
        a = pc(LBound(pc)): b = pc(UBound(pc))
    End If
    CutLine = Array(a(0), a(1), b(0), b(1))
End Function

' Grading limits, embankment, forebay, spillway, riser, barrel, apron, north arrow, section cut lines.
Private Sub ShPlanFeatures()
    Dim xf As Double, R0 As Variant, n As Long, i As Long, i2 As Long, yy As Collection, ymn As Double, ymx As Double
    Dim axn As Double, axx As Double, ayn As Double, ayx As Double, ia As Long, ja As Long, qa As Variant
    Dim sp2 As Variant, pp As Variant, xr1 As Double, w1 As Double, w2 As Double, ap2 As Variant, rot As Double
    Dim nvx As Double, nvy As Double, pvx As Double, pvy As Double, tipX As Double, tipY As Double
    Dim baseX As Double, baseY As Double, notX As Double, notY As Double, toe As Variant, v As Variant
    Dim txa As Double, txb As Double, tya As Double, tyb As Double, cut As Variant, e As Variant, lab As String
    Dim dvx As Double, dvy As Double, tX_ As Double, tY_ As Double, dA As Variant, dB As Variant
    PlanPl mD.toe, 1, 3, LV_LIMIT, True
    PlanPl mD.crest_out, 3, 0, LV_EMB, True
    PlanPl mD.R_top_in, 3, 0, LV_EMB, True
    ' forebay berm
    mFbOn = False
    If pB("forebay") And mD.R.Exists("fb_x") Then
        xf = rD("fb_x")
        Set yy = New Collection
        R0 = mD.R0
        n = modGeom.NPts(R0)
        For i = 0 To n - 1
            i2 = (i + 1) Mod n
            If (R0(i)(0) > xf) <> (R0(i2)(0) > xf) Then
                yy.Add R0(i)(1) + (xf - R0(i)(0)) / (R0(i2)(0) - R0(i)(0)) * (R0(i2)(1) - R0(i)(1))
            End If
        Next i
        If yy.Count >= 2 Then
            ymn = yy(1): ymx = yy(1)
            For Each v In yy
                ymn = MinD(ymn, v): ymx = MaxD(ymx, v)
            Next v
            PlanPl Array(P2(xf, ymn), P2(xf, ymx)), 5, 0, LV_EMB
            mFbOn = True: mFbX = xf: mFbY = ymx * 0.5
        End If
    End If
    ' emergency spillway (hatched control section)
    If IsArray(mSpPoly) Then
        sp2 = MapArr(mSpPoly)
        sb.pl sp2, 2, 0, LV_SPILL, True
        sb.hatch sp2, 45#, 0.07, 0, LV_SPILL
    End If
    ' riser, barrel, outlet apron
    If mD.Circ Then
        pp = MP(mD.riser_x, 0#)
        sb.el pp(0), pp(1), mLo / 2 / mS, mLo / 2 / mS, 2, LV_RISER, "g"
    Else
        PlanPl Array(P2(mD.riser_x - mLo / 2, -mWo / 2), P2(mD.riser_x + mLo / 2, -mWo / 2), _
                     P2(mD.riser_x + mLo / 2, mWo / 2), P2(mD.riser_x - mLo / 2, mWo / 2)), 2, 0, LV_RISER, True, "g"
    End If
    xr1 = mD.riser_x + mLo / 2
    PlanPl Array(P2(xr1, -mD.OD / 2), P2(mD.x_end, -mD.OD / 2), P2(mD.x_end, mD.OD / 2), P2(xr1, mD.OD / 2)), 3, 0, LV_PIPE, True
    Set mApPts = New Collection
    If mLa > 0 Then
        w1 = 3# * mD.Dia: w2 = 3# * mD.Dia + mLa
        ap2 = MapArr(Array(P2(mD.x_end, -w1 / 2), P2(mD.x_end + mLa, -w2 / 2), P2(mD.x_end + mLa, w2 / 2), P2(mD.x_end, w1 / 2)))
        sb.pl ap2, 1, 0, LV_SPILL, True
        sb.dots ap2, 0.07, 0.016, LV_SPILL
        axn = 1E+30: axx = -1E+30: ayn = 1E+30: ayx = -1E+30
        For Each qa In ap2
            If qa(0) < axn Then axn = qa(0)
            If qa(0) > axx Then axx = qa(0)
            If qa(1) < ayn Then ayn = qa(1)
            If qa(1) > ayx Then ayx = qa(1)
        Next qa
        For ia = 0 To Int((axx - axn) / 0.08)
            For ja = 0 To Int((ayx - ayn) / 0.08)
                If modGeom.point_in_poly(axn + ia * 0.08, ayn + ja * 0.08, ap2) Then mApPts.Add P2(axn + ia * 0.08, ayn + ja * 0.08)
            Next ja
        Next ia
    End If
    pp = MP(0#, 0#)
    sb.tx pp(0), pp(1), "BTM ELEV." & vbLf & "=" & F(pD("z_bot"), 2), 0.1, 0, "CM", LV_TEXT
    ' north arrow (the plan is drawn north-up)
    nvx = 0#: nvy = 1#
    pvx = 1#: pvy = 0#
    ncx = 22.35: ncy = 19.55
    tipX = ncx + nvx * 0.75: tipY = ncy + nvy * 0.75
    baseX = ncx - nvx * 0.55: baseY = ncy - nvy * 0.55
    notX = ncx - nvx * 0.25: notY = ncy - nvy * 0.25
    sb.pl Array(P2(tipX, tipY), P2(baseX + pvx * 0.24, baseY + pvy * 0.24), P2(notX, notY)), 1, 0, LV_SHEET, True, "k"
    sb.pl Array(P2(tipX, tipY), P2(baseX - pvx * 0.24, baseY - pvy * 0.24), P2(notX, notY)), 1, 0, LV_SHEET, True
    sb.tx ncx + nvx * 1#, ncy + nvy * 1#, "N", 0.22, 0, "CM", "", "b"
    ' section cut lines
    toe = mD.toe
    n = modGeom.NPts(toe)
    For i = 0 To n - 1
        pp = MP(toe(i)(0), toe(i)(1))
        If i = 0 Then
            txa = pp(0): txb = pp(0): tya = pp(1): tyb = pp(1)
        Else
            txa = MinD(txa, pp(0)): txb = MaxD(txb, pp(0)): tya = MinD(tya, pp(1)): tyb = MaxD(tyb, pp(1))
        End If
    Next i
    tbBox = Array(txa, tya, txb, tyb)
    cut = CutLine(mXsMin - 15#, 0#, mXsMax + 15#, 0#): eaX = cut(0): eaY = cut(1): ebX = cut(2): ebY = cut(3)
    cut = CutLine(mXB, mBy0 - 15#, mXB, mBy1 + 15#): faX = cut(0): faY = cut(1): fbX_ = cut(2): fbY_ = cut(3)
    dA = DV(0#, 1#): dB = DV(-1#, 0#)
    For Each cut In Array(Array(eaX, eaY, ebX, ebY, "A", dA(0), dA(1)), Array(faX, faY, fbX_, fbY_, "B", dB(0), dB(1)))
        sb.pl Array(P2(cut(0), cut(1)), P2(cut(2), cut(3))), 2, 4, LV_SHEET
        lab = cut(4): dvx = cut(5): dvy = cut(6)
        For Each e In Array(P2(cut(0), cut(1)), P2(cut(2), cut(3)))
            tX_ = e(0) + dvx * 0.28: tY_ = e(1) + dvy * 0.28
            sb.Seg e(0), e(1), tX_, tY_, 2
            sb.arrow tX_, tY_, e(0), e(1), 0.1
            sb.tx e(0) + dvx * 0.43, e(1) + dvy * 0.43, lab, 0.16, 0, "CM", "", "b"
        Next e
    Next cut
    ' plan title + scale bar
    sb.tx pcx, FY0 - 0.28, "SWM BASIN #" & mN & " PLAN", 0.16, 0, "CM", "", "n"
    ScaleBar pcx - 1#, FY0 - 0.78, mS, "SCALE: 1"" = " & PyD(mS) & "'"
End Sub

' Plan leaders + structure callout ovals.
Private Sub ShPlanLeaders()
    Dim region As Variant, avoid As Collection, leads As Collection, xm As Double, cpt As Variant, es As Variant
    Dim qa As Variant
    Dim cutPts As Collection, t As Long, cut As Variant, it As Variant, tg As Variant, ovals As Collection
    Dim ox As Double, oy As Double, dvy As Double, pp As Variant, toeP As Variant, xr1 As Double
    region = Array(FX0 + 0.08, FY0 + 0.08, FX1 - 0.08, FY1 - 0.08)
    Set avoid = New Collection
    avoid.Add tbBox
    avoid.Add Array(ncx - 1.2, ncy - 1.2, ncx + 1.2, ncy + 1.2)
    Set leads = New Collection
    leads.Add Array(MP(mD.riser_x, mWo / 2), "ST'D " & mStd & " RISER" & vbLf & "TOP ELEV.=" & F(pD("z_riser"), 2))
    xr1 = mD.riser_x + mLo / 2
    xm = (xr1 + mD.x_end) / 2
    leads.Add Array(MP(xm, mD.OD / 2), F(rD("barrel_L"), 0) & " LF-" & PyD(pD("barrel_d_in")) & """ RCP W/ RUBBER GASKETS" & vbLf & _
                    "& CONCRETE CRADLE")
    cpt = mD.emid(mD.crest_cl, 1)
    leads.Add Array(MP(cpt(0), cpt(1) - 0.3 * pD("W")), "TOP OF DAM ELEV.=" & F(mD.z_top, 2) & vbLf & "(" & PyD(pD("top_w")) & "' WIDE)")
    If mLa > 0 Then
        leads.Add Array(MP(mD.x_end + mLa / 2, -1#), "OUTLET PROTECTION" & vbLf & "CLASS I RIPRAP, La=" & F(mLa, 0) & "'")
    End If
    If mFbOn Then leads.Add Array(MP(mFbX, mFbY), "SEDIMENT FOREBAY BERM" & vbLf & "VOL.=" & F(rD("fb_V"), 0) & " CF")
    If IsArray(mSpPoly) And IsArray(mD.es_geom) Then
        es = mD.es_geom
        leads.Add Array(MP(es(0)(0), es(0)(1)), "EMERGENCY SPILLWAY" & vbLf & "CREST ELEV.=" & F(CDbl(mD.z_sp), 2) & vbLf & _
                        "B=" & PyD(es(3)) & "' BOTTOM WIDTH, " & PyD(es(4)) & ":1 SIDES")
    End If
    toeP = mD.toe
    toeP = toeP(mD.ea(3))
    leads.Add Array(MP(toeP(0), toeP(1)), "GRADING LIMITS")
    Set cutPts = New Collection
    For Each cut In Array(Array(eaX, eaY, ebX, ebY), Array(faX, faY, fbX_, fbY_))
        For t = 0 To 60
            cutPts.Add P2(cut(0) + (cut(2) - cut(0)) * t / 60#, cut(1) + (cut(3) - cut(1)) * t / 60#)
        Next t
    Next cut
    For Each qa In mApPts: cutPts.Add qa: Next qa
    For Each it In leads
        tg = it(0)
        sb.PlaceLeader tg(0), tg(1), it(1), region, 0.085, LV_TEXT, avoid, cutPts
    Next it
    ' structure callout ovals
    Set ovals = New Collection
    pp = DV(0#, -1#)
    ovals.Add Array(MP(mD.riser_x, -mWo / 2), mStd, pp(0), pp(1))
    If IsArray(mD.es_geom) Then
        es = mD.es_geom
        pp = DV(es(2)(0), es(2)(1))
        ovals.Add Array(MP(es(0)(0), es(0)(1)), "ES-1", pp(0), pp(1))
    End If
    For Each it In ovals
        pp = it(0)
        dvy = it(3)
        ox = pp(0) + it(2) * 0.55: oy = pp(1) + dvy * 0.55
        If sb.AnyBoxOverlaps(ox - 0.4, oy - 0.15, ox + 0.4, oy + 0.15) Then
            If dvy <= 0 Then oy = oy - 0.4 Else oy = oy + 0.4
        End If
        sb.el ox, oy, 0.36, 0.13, 1, LV_TEXT
        sb.tx ox, oy, it(1), 0.09, 0, "CM", LV_TEXT, "n"
    Next it
End Sub

' Sections A-A (along the barrel) and B-B (across the basin at x = XB): grids, profiles, topsoil hatch.
Private Sub ShSections()
    Dim sec As Variant, run As Variant, pts() As Variant, i As Long, R0xy As Variant, n As Long
    Dim fl As Collection, which As String, k As Long, poly() As Variant, m As Long, ok As Boolean
    For Each sec In Array(Array(AX0, AW, sx0, sx1, "A-A", "A"), Array(BX0, BW, sy0, sy1, "B-B", "B"))
        SectionGrid sec(0), AY0, sec(1), AH, sec(2), sec(3)
        sb.tx sec(0) + sec(1) / 2, AY0 + AH + 0.34, "SWM BASIN #" & mN & " SECTION " & sec(4), 0.14, 0, "CB", "", "n"
        sb.tx sec(0) + sec(1) / 2, AY0 + AH + 0.12, "HORIZ. 1"" = " & PyD(mH) & "'   VERT. 1"" = " & PyD(mV) & "'", 0.08, 0, "CB", "", "n"
        which = sec(5)
        If which = "A" Then
            DrawRuns RunsOf(uA, eAz, nA), which, 1, 2, LV_EXIST
            DrawRuns RunsOf(uA, gAz, nA), which, 4, 0, LV_PROP
        Else
            DrawRuns RunsOf(uB, eBz, nB), which, 1, 2, LV_EXIST
            DrawRuns RunsOf(uB, gBz, nB), which, 4, 0, LV_PROP
        End If
    Next sec
    ' topsoil hatch on the basin floor (12")
    R0xy = mD.R0
    For Each sec In Array("A", "B")
        which = sec
        Set fl = New Collection
        If which = "A" Then
            For i = 0 To nA - 1
                If gAz(i) <> NONE_Z Then
                    If point_in_poly(uA(i), 0#, R0xy) Then fl.Add P2(uA(i), gAz(i))
                End If
            Next i
        Else
            For i = 0 To nB - 1
                If gBz(i) <> NONE_Z Then
                    If point_in_poly(mXB, uB(i), R0xy) Then fl.Add P2(uB(i), gBz(i))
                End If
            Next i
        End If
        For Each run In RunsContig(fl, MaxD(dsA, dsB) * 1.5)
            n = modGeom.NPts(run)
            ReDim poly(0 To 2 * n - 1)
            For k = 0 To n - 1
                poly(k) = FmP(which, run(k)(0), run(k)(1))
                poly(2 * n - 1 - k) = FmP(which, run(k)(0), run(k)(1) - 1#)
            Next k
            sb.hatch poly, 45#, 0.05, 0, LV_PROP
        Next run
    Next sec
End Sub

Private Sub DrawRuns(runs As Collection, ByVal which As String, ByVal w As Long, ByVal style As Long, ByVal layer As String)
    Dim run As Variant, n As Long, k As Long, pts() As Variant
    For Each run In runs
        n = modGeom.NPts(run)
        ReDim pts(0 To n - 1)
        For k = 0 To n - 1
            pts(k) = FmP(which, run(k)(0), run(k)(1))
        Next k
        sb.pl pts, w, style, layer
    Next run
End Sub

' Water surfaces in A-A and B-B (stages 100-YR, DESIGN, WQV) - fills the leader obstacle points.

Private Sub ShSectionWater()
    Dim stages As Variant, i As Long, t As Long, nm As String, z As Double, a As Double, b As Double
    Dim P0 As Variant, P1 As Variant
    Set mPtsA = New Collection
    Set mPtsB = New Collection
    For i = 0 To nA - 1
        If gAz(i) <> NONE_Z Then mPtsA.Add AP(uA(i), gAz(i))
    Next i
    For i = 0 To nA - 1
        If eAz(i) <> NONE_Z Then mPtsA.Add AP(uA(i), eAz(i))
    Next i
    For i = 0 To nB - 1
        If gBz(i) <> NONE_Z Then mPtsB.Add BP(uB(i), gBz(i))
    Next i
    For i = 0 To nB - 1
        If eBz(i) <> NONE_Z Then mPtsB.Add BP(uB(i), eBz(i))
    Next i
    stages = Array(Array("100-YR", pD("z_100")), Array("DESIGN (10-YR)", pD("z_des")), Array("WQV", pD("z_wq")))
    For i = 0 To 2
        nm = stages(i)(0): z = stages(i)(1)
        If WetSpan(uA, gAz, nA, z, 0#, a, b) Then
            b = MinD(b, mD.riser_x - mLo / 2)
            P0 = AP(a, z): P1 = AP(b, z)
            For t = 0 To 40
                mPtsA.Add P2(P0(0) + (P1(0) - P0(0)) * t / 40#, P0(1))
            Next t
            sb.pl Array(P0, P1), 1, 0, SHEET_WATER
            WlSymbol P0(0) + 0.25, z
            sb.leader P0(0) + 0.25, P0(1), AX0 - 0.55, AY0 + AH - 0.2 - i * 0.32, nm & "=" & F(z, 2), 0.075, "RM", SHEET_WATER
        End If
        If WetSpan(uB, gBz, nB, z, 0#, a, b) Then
            P0 = BP(a, z): P1 = BP(b, z)
            For t = 0 To 40
                mPtsB.Add P2(P0(0) + (P1(0) - P0(0)) * t / 40#, P0(1))
            Next t
            sb.pl Array(P0, P1), 1, 0, SHEET_WATER
            WlSymbol P1(0) - 0.25, z
            sb.leader P1(0) - 0.25, P1(1), BX0 + BW + 0.2, AY0 + AH - 0.2 - i * 0.32, nm & "=" & F(z, 2), 0.075, "LM", SHEET_WATER
        End If
    Next i
End Sub

Private Function Zi(ByVal x As Double) As Double
    Dim sl As Double
    sl = (pD("inv_in") - mD.inv_out) / MaxD(mD.x_end - mD.x_start, 0.000001)
    Zi = pD("inv_in") - (x - mD.x_start) * sl
End Function

' Riser, base, trash rack, orifice, barrel, cradle, seepage control, riprap, slope labels and leaders in A-A / B-B.
Private Sub ShSectionStructures()
    Dim zb As Double, xl As Double, xr As Double, rz1 As Double, t_ As Double, bpj As Double, base As Variant
    Dim rackLab As String, aFt As Double, cFt As Double, rx0 As Double, rx1 As Double, k As Long, xx As Double
    Dim dOd As Double, Po As Variant, ia As Double, ib As Double, pipe As Variant, off As Variant, cb As Double, cr As Variant
    Dim nC As Long, seepOn As Boolean, seepTg As Variant, seepTx As String, rkTop As Double, boxA As Collection, cbz As Double
    Dim xa As Double, xb As Double, Lp As Double, first As Double, spn As Double, sp As Double, xc0 As Double, dist As Double
    Dim xc As Double, zc As Double, hh As Double, zt As Double, fd As Variant, rp As Variant, matS As String
    zb = pD("inv_in")
    xl = mD.riser_x - mLo / 2: xr = mD.riser_x + mLo / 2
    rz1 = pD("z_riser")
    sb.pl Array(AP(xl, zb), AP(xr, zb), AP(xr, rz1), AP(xl, rz1)), 2, 0, LV_RISER, True, "w"
    t_ = mD.RiserT
    sb.pl Array(AP(xl + t_, zb), AP(xl + t_, rz1)), 1, 2, LV_RISER
    sb.pl Array(AP(xr - t_, zb), AP(xr - t_, rz1)), 1, 2, LV_RISER
    bpj = pD("base_proj")
    base = Array(AP(xl - bpj, zb - pD("base_t")), AP(xr + bpj, zb - pD("base_t")), AP(xr + bpj, zb), AP(xl - bpj, zb))
    sb.pl base, 2, 0, LV_RISER, True
    sb.hatch base, 45#, 0.04, 0, LV_RISER
    sb.hatch base, -45#, 0.04, 0, LV_RISER
    rackLab = ""
    If pB("trash_rack") Then
        If Not mD.RackSpec Is Nothing Then
            aFt = mD.RackSpec.Item("A") / 12#: cFt = mD.RackSpec.Item("C") / 12#
            rx0 = mD.riser_x - aFt / 2: rx1 = mD.riser_x + aFt / 2
            sb.pl Array(AP(rx0, rz1), AP(rx0, rz1 + cFt), AP(rx1, rz1 + cFt), AP(rx1, rz1)), 2, 0, LV_RISER
            For k = 1 To 5
                xx = rx0 + k * aFt / 6
                sb.pl Array(AP(xx, rz1), AP(xx, rz1 + cFt)), 1, 0, LV_RISER
            Next k
            If SW(CStr(mD.RackSpec.Item("mat")), "HDPE") Then matS = "HDPE" Else matS = "GALV. STEEL"
            rackLab = vbLf & "W/ " & PyD(mD.RackSpec.Item("id")) & """ " & matS & " TRASH RACK"
        Else
            sb.pl Array(AP(xl - 1#, rD("orifice_inv")), AP(xl - 1#, rz1), AP(xl, rz1)), 1, 0, LV_RISER
        End If
    End If
    dOd = pD("wq_orifice_in") / 12#
    Po = AP(xl, rD("orifice_inv") + dOd / 2)
    sb.el Po(0), Po(1), MaxD(dOd / 2 / mH, 0.02), MaxD(dOd / 2 / mV, 0.02), 1, LV_RISER, "k"
    ' barrel, cradle, seepage control, outlet riprap
    ia = pD("inv_in"): ib = mD.inv_out
    pipe = Array(AP(xr, Zi(xr) - mD.tw), AP(mD.x_end, ib - mD.tw), AP(mD.x_end, ib + mD.Dia + mD.tw), AP(xr, Zi(xr) + mD.Dia + mD.tw))
    sb.pl pipe, 2, 0, LV_PIPE, True, "w"
    For Each off In Array(0#, mD.Dia)
        sb.pl Array(AP(xr, Zi(xr) + off), AP(mD.x_end, ib + off)), 1, 2, LV_PIPE
    Next off
    If pB("cradle") Then
        cb = pD("cradle_base")
        cr = Array(AP(xr, Zi(xr) - mD.tw - cb), AP(mD.x_end, ib - mD.tw - cb), AP(mD.x_end, ib - mD.tw), AP(xr, Zi(xr) - mD.tw))
        sb.pl cr, 1, 0, LV_PIPE, True
        sb.hatch cr, 45#, 0.05, 0, LV_PIPE
    End If
    nC = CLng(rD("n_collars"))
    If HasRack() Then rkTop = rz1 + mD.RackSpec.Item("C") / 12# Else rkTop = rz1
    Set boxA = New Collection
    If pB("trash_rack") And mD.RackSpec Is Nothing Then
        boxA.Add Box4(AP(xl - bpj - 1#, zb - pD("base_t")), AP(xr + bpj, rkTop))
    Else
        boxA.Add Box4(AP(xl - bpj, zb - pD("base_t")), AP(xr + bpj, rkTop))
    End If
    cbz = mD.tw
    If pB("cradle") Then cbz = cbz + pD("cradle_base")
    For k = 0 To 7
        xa = xr + (mD.x_end - xr) * k / 8#
        xb = xr + (mD.x_end - xr) * (k + 1) / 8#
        boxA.Add Box4(AP(xa, Zi(xb) - cbz), AP(xb, Zi(xa) + mD.Dia + mD.tw))
    Next k
    If SW(pS("seepage"), "Anti") And nC > 0 Then
        Lp = Hypot(mD.x_end - mD.x_start, ia - ib)
        first = (xr - mD.x_start) + 2#
        spn = MaxD(MinD(rD("Ls", Lp * 0.6), Lp - 4#) - first, 0#)
        sp = spn / MaxD(nC - 1, 1)
        For k = 0 To nC - 1
            If nC > 1 Then dist = first + k * sp Else dist = first + spn / 2#
            dist = MinD(dist, Lp - pD("collar_t") - 1#)
            xc = mD.x_start + dist * (mD.x_end - mD.x_start) / Lp
            If k = 0 Then xc0 = xc
            zc = Zi(xc) + mD.Dia / 2
            hh = mD.OD / 2 + pD("collar_p")
            boxA.Add Box4(AP(xc, zc - hh), AP(xc + pD("collar_t"), zc + hh))
            sb.pl Array(AP(xc, zc - hh), AP(xc + pD("collar_t"), zc - hh), AP(xc + pD("collar_t"), zc + hh), AP(xc, zc + hh)), _
                  1, 0, LV_PIPE, True, "k"
        Next k
        seepOn = True
        seepTg = AP(xc0, Zi(xc0) + mD.Dia / 2 + mD.OD / 2 + pD("collar_p"))
        seepTx = "ANTI-SEEP COLLARS (" & CStr(nC) & "), " & F(pD("collar_p"), 1) & "' PROJ."
    ElseIf Not SW(pS("seepage"), "Anti") Then
        xc = mD.emid(mD.crest_cl, 1)(0) + pD("top_w") / 2#
        zc = Zi(xc) + mD.Dia / 2
        zt = MinD(zc + mD.OD / 2 + 3# * mD.OD, mD.z_top - 2#)
        fd = Array(AP(xc - 1.5, zc - mD.OD / 2 - 2#), AP(xc + 1.5, zc - mD.OD / 2 - 2#), AP(xc + 1.5, zt), AP(xc - 1.5, zt))
        sb.pl fd, 1, 0, LV_PIPE, True
        sb.dots fd, 0.05, 0.012, LV_PIPE
        seepOn = True
        seepTg = AP(xc, zt)
        seepTx = "FILTER DIAPHRAGM"
    End If
    If mLa > 0 Then
        rp = Array(AP(mD.x_end, ib - pD("apron_t")), AP(mD.x_end + mLa, ib - pD("apron_t")), AP(mD.x_end + mLa, ib), AP(mD.x_end, ib))
        sb.pl rp, 1, 0, LV_SPILL, True
        sb.dots rp, 0.05, 0.012, LV_SPILL
        boxA.Add Box4(AP(mD.x_end, ib - pD("apron_t")), AP(mD.x_end + mLa, ib))
    End If
    ShSlopeLabels
    ShSectionLeaders boxA, Po, rackLab, seepOn, seepTg, seepTx
End Sub

Private Sub SlopeLabel(ByVal which As String, ByVal u0 As Double, ByVal u1 As Double, ByVal m As Double)
    Dim za As Double, zb As Double, Pa As Variant, Pb As Variant, ang As Double, mx As Double, my As Double, a As Double
    If which = "A" Then
        za = GzAt(uA, gAz, nA, u0): zb = GzAt(uA, gAz, nA, u1)
    Else
        za = GzAt(uB, gBz, nB, u0): zb = GzAt(uB, gBz, nB, u1)
    End If
    If za = NONE_Z Or zb = NONE_Z Or Abs(u1 - u0) < 0.000001 Then Exit Sub
    Pa = FmP(which, u0, za): Pb = FmP(which, u1, zb)
    ang = Deg(Atan2(Pb(1) - Pa(1), Pb(0) - Pa(0)))
    If ang > 90 Then
        ang = ang - 180
    ElseIf ang < -90 Then
        ang = ang + 180
    End If
    mx = (Pa(0) + Pb(0)) / 2: my = (Pa(1) + Pb(1)) / 2
    a = Rad(ang)
    sb.tx mx - Sin(a) * 0.07, my + Cos(a) * 0.07, PyG(m) & ":1", 0.075, ang, "CB", LV_TEXT, "i", False
End Sub

Private Sub ShSlopeLabels()
    Dim i As Long, uIn As Double, haveIn As Boolean, flMin As Double, haveFl As Boolean, anyTop As Boolean
    SlopeLabel "A", mD.emid(mD.crest_out, 1)(0) + 1#, mD.emid(mD.toe, 1)(0) - 1#, pD("m_ex")
    SlopeLabel "A", mD.emid(mD.R_top_in, 3)(0) + 1#, mD.emid(mD.R0, 3)(0) - 1#, pD("m_in")
    For i = 0 To nB - 1
        If gBz(i) <> NONE_Z Then
            If Abs(gBz(i) - mD.z_top) < 0.05 Then
                anyTop = True
                If uB(i) < 0 Then
                    If Not haveIn Or uB(i) > uIn Then uIn = uB(i)
                    haveIn = True
                End If
            End If
            If point_in_poly(mXB, uB(i), mD.R0) Then
                If Not haveFl Or uB(i) < flMin Then flMin = uB(i)
                haveFl = True
            End If
        End If
    Next i
    If anyTop And haveIn And haveFl Then SlopeLabel "B", uIn + 1#, flMin - 1#, pD("m_in")
End Sub

Private Sub ShSectionLeaders(boxA As Collection, Po As Variant, ByVal rackLab As String, ByVal seepOn As Boolean, _
                             seepTg As Variant, ByVal seepTx As String)
    Dim regA As Variant, regB As Variant, obA As Collection, q As Variant, k As Long, xl As Double, xr As Double
    Dim zb As Double, rz1 As Double, bpj As Double, lA As Collection, xm As Double, it As Variant, tg As Variant
    Dim crestX As Double, zq As Double, eu As Collection, ez As Collection, i As Long, idx As Long, gx As Double, s As String
    regA = Array(AX0 + 0.05, AY0 + 0.05, AX0 + AW - 0.05, AY0 + AH - 0.05)
    regB = Array(BX0 + 0.05, AY0 + 0.05, BX0 + BW - 0.05, AY0 + AH - 0.05)
    xl = mD.riser_x - mLo / 2: xr = mD.riser_x + mLo / 2
    zb = pD("inv_in"): rz1 = pD("z_riser"): bpj = pD("base_proj")
    Set obA = New Collection
    For Each q In mPtsA
        obA.Add q
    Next q
    For k = 0 To CLng(Int((mLo + 2 * bpj) / 0.5))
        obA.Add AP(xl - bpj + k * 0.5, zb)
    Next k
    obA.Add AP(xl, rz1): obA.Add AP(xr, rz1): obA.Add AP(xl, (zb + rz1) / 2): obA.Add AP(xr, (zb + rz1) / 2)
    For k = 0 To CLng(Int((mD.x_end - mD.x_start) / 2#))
        obA.Add AP(mD.x_start + k * 2#, Zi(mD.x_start + k * 2#) + mD.Dia / 2)
    Next k
    Set lA = New Collection
    lA.Add Array(AP(mD.riser_x, rz1), "ST'D " & mStd & " RISER" & rackLab & vbLf & "TOP ELEV.=" & F(rz1, 2))
    lA.Add Array(Po, "WQ ORIFICE (" & F(pD("wq_orifice_in"), 2) & """ DIA.)" & vbLf & "INV.=" & F(rD("orifice_inv"), 2))
    xm = (xr + mD.x_end) / 2
    If pB("cradle") Then
        s = " AND CONCRETE CRADLE"
        zq = Zi(xm) - mD.tw - pD("cradle_base") / 2
    Else
        s = ""
        zq = Zi(xm) - mD.tw
    End If
    lA.Add Array(AP(xm, zq), F(rD("barrel_L"), 0) & " LF-" & PyD(pD("barrel_d_in")) & """ RCP WITH RUBBER GASKETS" & s & vbLf & _
                 "INV.(IN)=" & F(pD("inv_in"), 2) & "  INV.(OUT)=" & F(mD.inv_out, 2))
    If seepOn Then lA.Add Array(seepTg, seepTx)
    If mLa > 0 Then lA.Add Array(AP(mD.x_end + mLa / 2, mD.inv_out - pD("apron_t") / 2), "OUTLET PROTECTION" & vbLf & "CLASS I RIPRAP")
    crestX = mD.emid(mD.crest_cl, 1)(0)
    lA.Add Array(AP(crestX, mD.z_top), "TOP OF DAM" & vbLf & "ELEV.=" & F(mD.z_top, 2) & vbLf & "(" & PyD(pD("top_w")) & "' WIDE)")
    zq = GzAt(uA, gAz, nA, -pD("L") / 4)
    If zq = NONE_Z Or zq = 0# Then zq = pD("z_bot")
    lA.Add Array(AP(-pD("L") / 4, zq), "BOTTOM ELEV.=" & F(pD("z_bot"), 2) & vbLf & "12"" TOPSOIL")
    Set eu = New Collection: Set ez = New Collection
    For i = 0 To nA - 1
        If eAz(i) <> NONE_Z Then eu.Add uA(i): ez.Add eAz(i)
    Next i
    If eu.Count > 0 Then
        idx = eu.Count \ 12
        If idx > eu.Count - 1 Then idx = eu.Count - 1
        lA.Add Array(AP(eu(idx + 1), ez(idx + 1)), "EX. GROUND")
    End If
    gx = mXminT + 0.35 * (mD.emid(mD.crest_out, 3)(0) - mXminT)
    zq = GzAt(uA, gAz, nA, gx)
    If zq <> NONE_Z Then lA.Add Array(AP(gx, zq), "PROP. GRADE")
    For Each it In lA
        tg = it(0)
        sb.PlaceLeader tg(0), tg(1), it(1), regA, 0.075, LV_TEXT, boxA, obA, 0.08
    Next it
    ' B-B
    Set lA = New Collection
    zq = GzAt(uB, gBz, nB, 0#)
    If zq = NONE_Z Then zq = pD("z_bot")
    lA.Add Array(BP(0#, zq), "BOTTOM ELEV.=" & F(pD("z_bot"), 2))
    Set eu = New Collection: Set ez = New Collection
    For i = 0 To nB - 1
        If eBz(i) <> NONE_Z Then eu.Add uB(i): ez.Add eBz(i)
    Next i
    If eu.Count > 0 Then
        idx = eu.Count \ 12
        If idx > eu.Count - 1 Then idx = eu.Count - 1
        lA.Add Array(BP(eu(idx + 1), ez(idx + 1)), "EX. GROUND")
    End If
    For Each it In lA
        tg = it(0)
        sb.PlaceLeader tg(0), tg(1), it(1), regB, 0.075, LV_TEXT, Nothing, mPtsB, 0.08
    Next it
End Sub

' Basin data table, check summary and legend.
Private Sub ShTable()
    Dim TX0 As Double, TX1 As Double, TY As Double, rows As Collection, nC As Long, matS As String, s As String
    Dim rh As Double, splitX As Double, y As Double, rw As Variant, c As Variant, nW As Long, ly As Double
    Dim leg As Variant, i As Long, yy As Double, lb As Variant
    TX0 = 24.2: TX1 = 33.6: TY = 18.35
    nC = CLng(rD("n_collars"))
    Set rows = New Collection
    rows.Add Array("BASIN TYPE", UCase$(pS("basin_type")))
    rows.Add Array("100-YR INFLOW (Q100)", F(pD("q100"), 1) & " CFS")
    rows.Add Array("BOTTOM ELEV.", F(pD("z_bot"), 2))
    rows.Add Array("WQV WSEL / STORAGE", F(pD("z_wq"), 2) & " / " & FC(rD("V_wq"), 0) & " CF")
    rows.Add Array("DESIGN (10-YR) WSEL / STORAGE", F(pD("z_des"), 2) & " / " & FC(rD("V_des"), 0) & " CF")
    rows.Add Array("100-YR WSEL / STORAGE", F(pD("z_100"), 2) & " / " & FC(rD("V_100"), 0) & " CF")
    If Not IsNull(mD.z_sp) Then
        rows.Add Array("EMERGENCY SPILLWAY CREST", F(CDbl(mD.z_sp), 2) & " (B=" & PyD(rD("es_B")) & "', " & PyD(pD("m_es")) & ":1 SIDES)")
    End If
    rows.Add Array("TOP OF DAM / FREEBOARD", F(mD.z_top, 2) & " / " & F(mD.z_top - pD("z_100"), 2) & "' (REQ. " & F(rD("fb_req"), 1) & "')")
    rows.Add Array("TOP WIDTH / SIDE SLOPES", PyD(pD("top_w")) & "' / " & PyG(pD("m_in")) & ":1 IN, " & PyG(pD("m_ex")) & ":1 OUT")
    If mD.Circ Then
        s = PyD(mD.RackSpec.Item("id")) & """ I.D. CIRCULAR, CREST " & F(pD("z_riser"), 2)
    Else
        s = F(mD.RiserLi, 1) & "' x " & F(mD.RiserWi, 1) & "', CREST " & F(pD("z_riser"), 2)
    End If
    rows.Add Array("RISER (ST'D " & mStd & ")", s)
    If mD.Circ And HasRack() Then
        If SW(CStr(mD.RackSpec.Item("mat")), "HDPE") Then matS = "HDPE" Else matS = "GALV. STEEL"
        s = matS & ", A=" & PyG(mD.RackSpec.Item("A")) & """ C=" & PyG(mD.RackSpec.Item("C")) & """"
        If CBool(mD.RackSpec.Item("door")) Then s = s & ", ACCESS DOOR"
        rows.Add Array("TRASH RACK (SWM-DR)", s)
    End If
    rows.Add Array("WQ ORIFICE", F(pD("wq_orifice_in"), 2) & """ DIA., INV. " & F(rD("orifice_inv"), 2))
    rows.Add Array("BARREL", F(rD("barrel_L"), 0) & " LF " & PyD(pD("barrel_d_in")) & """ RCP @ " & F(pD("barrel_s"), 2) & "%")
    If SW(pS("seepage"), "Anti") Then s = CStr(nC) & " ANTI-SEEP COLLARS" Else s = "FILTER DIAPHRAGM"
    rows.Add Array("SEEPAGE CONTROL", s)
    rows.Add Array("PRINCIPAL / AUX. CAPACITY", F(rD("Qp"), 1) & " / " & F(rD("Qes", 0#), 1) & " CFS")
    rows.Add Array("WQV DRAWDOWN", F(rD("drawdown_hr"), 1) & " HR")
    rows.Add Array("EARTHWORK CUT / FILL", FC(rD("cut_cy"), 0) & " / " & FC(rD("fill_cy"), 0) & " CY")
    rh = 0.3
    splitX = TX0 + 3.9
    sb.rect TX0, TY - rh, TX1, TY, 2
    sb.tx (TX0 + TX1) / 2, TY - rh / 2, "SWM BASIN #" & mN & " DATA", 0.13, 0, "CM", "", "b"
    y = TY - rh
    For Each rw In rows
        sb.rect TX0, y - rh, TX1, y, 1
        sb.Seg splitX, y - rh, splitX, y, 1
        sb.tx TX0 + 0.08, y - rh / 2, rw(0), 0.09, 0, "LM", "", "n"
        sb.tx splitX + 0.08, y - rh / 2, rw(1), 0.09, 0, "LM", "", "n"
        y = y - rh
    Next rw
    sb.rect TX0, y, TX1, TY, 3
    y = y - 0.25
    sb.tx TX0, y, "VDOT DRAINAGE MANUAL CH. 11 CHECKS: " & mD.CountStatus("PASS") & " PASS, " & mD.CountStatus("WARN") & " WARN, " & _
          mD.CountStatus("FAIL") & " FAIL", 0.09, 0, "LM", "", "b"
    For Each c In mD.Checks
        If c(0) = "FAIL" Or c(0) = "WARN" Then
            If nW < 5 Then
                y = y - 0.17
                sb.tx TX0 + 0.1, y, Left$(c(0) & " - " & UCase$(c(1)), 86), 0.075, 0, "LM", "", "n"
                nW = nW + 1
            End If
        End If
    Next c
    ' legend
    ly = MinD(y - 0.45, 12.4)
    sb.tx TX0, ly, "LEGEND", 0.11, 0, "LM", "", "b"
    leg = Array(Array(LV_EXIST, 1, 2, "EXISTING CONTOUR"), Array(LV_PROP, 1, 0, "PROPOSED CONTOUR"), _
                Array(LV_LIMIT, 1, 3, "GRADING LIMITS"), Array(LV_EMB, 3, 0, "TOP OF EMBANKMENT"), _
                Array(LV_SHEET, 2, 4, "SECTION CUT LINE"), Array(SHEET_WATER, 1, 0, "WATER SURFACE ELEV."))
    For i = 0 To UBound(leg)
        yy = ly - 0.3 - i * 0.26
        sb.Seg TX0 + 0.1, yy, TX0 + 1#, yy, leg(i)(1), leg(i)(2), leg(i)(0)
        sb.tx TX0 + 1.2, yy, leg(i)(3), 0.085, 0, "LM", "", "n"
    Next i
    If IsArray(mSpPoly) Then
        yy = ly - 0.3 - (UBound(leg) + 1) * 0.26
        lb = Array(P2(TX0 + 0.1, yy - 0.08), P2(TX0 + 1#, yy - 0.08), P2(TX0 + 1#, yy + 0.08), P2(TX0 + 0.1, yy + 0.08))
        sb.pl lb, 1, 0, LV_SPILL, True
        sb.hatch lb, 45#, 0.07, 0, LV_SPILL
        sb.tx TX0 + 1.2, yy, "EMERGENCY SPILLWAY", 0.085, 0, "LM", "", "n"
    End If
End Sub

' Notes and the vertical / horizontal scale bars.
Private Sub ShNotes()
    Dim notes As Variant, i As Long, j As Long, yy As Double, lines As Collection, ln As Variant, r As Variant
    sb.tx 2.2, 2.5, "NOTES:", 0.11, 0, "LB", "", "b"
    yy = 2.33
    notes = SHEET_NOTES()
    For i = 0 To UBound(notes)
        Set lines = WrapText(CStr(notes(i)), 165)
        j = 0
        For Each ln In lines
            If j = 0 Then
                sb.tx 2.2, yy, CStr(i + 1) & ". " & ln, 0.08, 0, "LT", "", "n"
            Else
                sb.tx 2.42, yy, ln, 0.08, 0, "LT", "", "n"
            End If
            yy = yy - 0.15
            j = j + 1
        Next ln
    Next i
    For Each r In Array(Array(23.6, "VERTICAL SCALE", mV), Array(26#, "HORIZONTAL SCALE", mH))
        sb.rect r(0), 1.2, r(0) + 2.3, 1.95, 1
        sb.tx r(0) + 1.15, 1.84, r(1), 0.08, 0, "CM", "", "n"
        ScaleBar r(0) + 0.15, 1.5, r(2), ""
    Next r
End Sub

' ==========================================================================
'  SVG / PDF (Python plan_sheet_svg, write_plan_sheet_pdf)
' ==========================================================================
Private Function SvgCol(ByVal layer As String) As String
    Select Case layer
        Case LV_EXIST: SvgCol = "#7a7a7a"
        Case LV_SHEET_GRID: SvgCol = "#c4c4c4"
        Case SHEET_WATER: SvgCol = "#0000ff"
        Case LV_LIMIT: SvgCol = "#ff0000"
        Case Else: SvgCol = "#000000"
    End Select
End Function

Private Function SvgFill(ByVal fill As String, ByVal col As String) As String
    Select Case fill
        Case "k": SvgFill = col
        Case "w": SvgFill = "#ffffff"
        Case "g": SvgFill = "#d0d0d0"
        Case Else: SvgFill = "none"
    End Select
End Function

Private Function SvgEsc(ByVal s As String) As String
    SvgEsc = Replace(Replace(Replace(Replace(s, "&", "&amp;"), "<", "&lt;"), ">", "&gt;"), """", "&quot;")
End Function

Public Function PlanSheetSvg(prims As Collection, ByVal pageW As Double, ByVal pageH As Double) As String
    Dim o() As String, no As Long, sc As Double, ox As Double, oy As Double, pr As Variant, kind As String
    Dim pts As Variant, i As Long, n As Long, ps() As String, col As String, dash As String, sw_ As Double
    Dim anc As String, Y As Double, fs As Double, dy As Double, tr As String, sty As String, h As Double, rot As Double
    ReDim o(0 To prims.Count + 4)
    sc = MinD(pageW / SHEET_W, pageH / SHEET_H)
    ox = (pageW - SHEET_W * sc) / 2#: oy = (pageH - SHEET_H * sc) / 2#
    o(0) = "<svg xmlns=""http://www.w3.org/2000/svg"" width=""" & PyG(pageW) & "in"" height=""" & PyG(pageH) & "in"" viewBox=""0 0 " & _
           PyG(pageW) & " " & PyG(pageH) & """>"
    o(1) = "<rect x=""0"" y=""0"" width=""" & PyG(pageW) & """ height=""" & PyG(pageH) & """ fill=""#ffffff""/>"
    o(2) = "<g transform=""translate(" & F(ox, 4) & "," & F(oy, 4) & ") scale(" & F(sc, 6) & ")"" stroke-linecap=""round"" " & _
           "stroke-linejoin=""round"" font-family=""Arial, Helvetica, sans-serif"">"
    no = 3
    For Each pr In prims
        kind = pr(0)
        If kind = "pl" Then
            pts = pr(1)
            n = modGeom.NPts(pts)
            ReDim ps(0 To n - 1)
            For i = 0 To n - 1
                ps(i) = F(pts(i)(0), 4) & "," & F(SHEET_H - pts(i)(1), 4)
            Next i
            col = SvgCol(pr(4))
            Select Case CLng(pr(3))
                Case 1: dash = " stroke-dasharray=""0.02 0.04"""
                Case 2: dash = " stroke-dasharray=""0.12 0.06"""
                Case 3: dash = " stroke-dasharray=""0.25 0.08"""
                Case 4: dash = " stroke-dasharray=""0.15 0.05 0.02 0.05"""
                Case Else: dash = ""
            End Select
            sw_ = 0.003 + 0.0035 * pr(2)
            o(no) = "<" & IIf(pr(5), "polygon", "polyline") & " points=""" & Join(ps, " ") & """ fill=""" & SvgFill(pr(6), col) & _
                    """ stroke=""" & col & """ stroke-width=""" & F(sw_, 4) & """" & dash & "/>"
        ElseIf kind = "el" Then
            col = SvgCol(pr(6))
            o(no) = "<ellipse cx=""" & F(pr(1), 4) & """ cy=""" & F(SHEET_H - pr(2), 4) & """ rx=""" & F(pr(3), 4) & """ ry=""" & _
                    F(pr(4), 4) & """ fill=""" & SvgFill(pr(7), col) & """ stroke=""" & col & """ stroke-width=""" & _
                    F(0.003 + 0.0035 * pr(5), 4) & """/>"
        Else
            col = SvgCol(pr(7))
            Select Case Left$(pr(6), 1)
                Case "L": anc = "start"
                Case "C": anc = "middle"
                Case Else: anc = "end"
            End Select
            h = pr(4): rot = pr(5)
            Y = SHEET_H - pr(2)
            fs = h / 0.716
            Select Case Mid$(pr(6), 2, 1)
                Case "T": dy = h
                Case "M": dy = h / 2#
                Case Else: dy = 0#
            End Select
            If Abs(rot) > 0.000001 Then
                tr = " transform=""rotate(" & F(-rot, 3) & " " & F(pr(1), 4) & " " & F(Y, 4) & ")"""
            Else
                tr = ""
            End If
            Select Case pr(8)
                Case "i": sty = " font-style=""italic"""
                Case "b": sty = " font-weight=""bold"""
                Case Else: sty = ""
            End Select
            o(no) = "<text x=""" & F(pr(1), 4) & """ y=""" & F(Y + dy, 4) & """ font-size=""" & F(fs, 4) & """ text-anchor=""" & anc & _
                    """ fill=""" & col & """ stroke=""none""" & sty & tr & ">" & SvgEsc(pr(3)) & "</text>"
        End If
        no = no + 1
    Next pr
    o(no) = "</g></svg>"
    ReDim Preserve o(0 To no)
    PlanSheetSvg = Join(o, vbLf)
End Function

' Returns the written file: the PDF, or (no Edge / Chrome) the HTML beside it. okPdf tells which.
Public Function WritePlanSheetPdf(prims As Collection, ByVal pdfPath As String, ByVal sizeName As String, _
                                  ByRef okPdf As Boolean) As String
    Dim pg As Variant, pw As Double, ph As Double, html As String, work As String, hp As String, alt As String
    okPdf = False
    pg = SHEET_PAGE(sizeName)
    pw = pg(0): ph = pg(1)
    html = "<!DOCTYPE html><html><head><meta charset='utf-8'><title>SWM Basin Plan Sheet</title><style>" & _
           "@page{size:" & PyG(pw) & "in " & PyG(ph) & "in;margin:0}html,body{margin:0;padding:0;background:#fff}svg{display:block}" & _
           "</style></head><body>" & PlanSheetSvg(prims, pw, ph) & "</body></html>"
    work = Environ$("TEMP")
    If Right$(work, 1) = "\" Then work = Left$(work, Len(work) - 1)
    Randomize
    work = work & "\swm_sheet_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Int(Rnd * 1000000))
    On Error Resume Next
    MkDir work
    Err.Clear
    On Error GoTo 0
    hp = work & "\SWM_Plan_Sheet.html"
    modReport.WriteUtf8File hp, html
    If modReport.HtmlToPdf(hp, pdfPath) Then
        okPdf = True
        WritePlanSheetPdf = pdfPath
        modReport.RemoveWork work
        Exit Function
    End If
    alt = pdfPath
    If LCase$(Right$(alt, 4)) = ".pdf" Then alt = Left$(alt, Len(alt) - 4)
    alt = alt & ".html"
    modReport.WriteUtf8File alt, html
    WritePlanSheetPdf = alt
    modReport.RemoveWork work
End Function

' All primitives for the PDF: the built-in border, then the content.
Public Function SheetAllPrims(content As clsSheetBuilder, border As clsSheetBuilder) As Collection
    Dim c As New Collection, pr As Variant
    For Each pr In border.Prims
        c.Add pr
    Next pr
    For Each pr In content.Prims
        c.Add pr
    Next pr
    Set SheetAllPrims = c
End Function

' Python sheet_border_path: sh_border, else VDOT_Plan_Sheet_Border.dgn beside the .mvba.
Public Function SheetBorderPath(p As Object) As String
    Dim fp As String
    If Not p Is Nothing Then
        If p.Exists("sh_border") Then fp = Trim$(CStr(p.Item("sh_border")))
    End If
    Do While Left$(fp, 1) = """"
        fp = Mid$(fp, 2)
    Loop
    Do While Right$(fp, 1) = """"
        fp = Left$(fp, Len(fp) - 1)
    Loop
    If Len(fp) > 0 Then
        SheetBorderPath = fp
    Else
        SheetBorderPath = modPreview.pvProjectDir() & "\" & SHEET_BORDER_FILE
    End If
End Function

' Python write_plan_sheet_dgn: create the sheet model. Returns the element count; name / note via ByRef.
Public Function WritePlanSheetDgn(content As clsSheetBuilder, border As clsSheetBuilder, meta As Object, p As Object, _
                                  ByVal unitName As String, ByRef modelName As String, ByRef borderNote As String) As Long
    WritePlanSheetDgn = modWriter.W_WriteSheet(content.Prims, border.Prims, CDbl(meta.Item("S")), SheetBorderPath(p), unitName, _
                                               "SWM Basin " & CStr(meta.Item("n")) & " Sheet", modelName, borderNote)
End Function
