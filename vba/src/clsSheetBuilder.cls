VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsSheetBuilder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==========================================================================
'  Plan-sheet primitives in full-size sheet inches (port of Python class SheetBuilder).
'  Prims items:
'    Array("pl", pts, weight, style, layer, closed, fill)   pts = 0-based array of P2;
'                                                           fill "" / "k" black / "w" white / "g" grey
'    Array("tx", x, y, text, h, rot_deg, just, layer, font)  just = LT..RB, font "i" / "n" / "b"
'    Array("el", cx, cy, rx, ry, weight, layer, fill)
'  Boxes = occupied text boxes (x0, y0, x1, y1) used by PlaceLeader.
' ==========================================================================
Option Explicit

Public Prims As Collection
Public NBox As Long
Private bX0() As Double, bY0() As Double, bX1() As Double, bY1() As Double

' obstacle-point grid used by PlaceLeader
Private gN As Long, gNi As Long, gNj As Long, gX0 As Double, gY0 As Double
Private gPx() As Double, gPy() As Double, gStart() As Long, gIdx() As Long
Private Const G_CELL As Double = 0.25

Private Sub Class_Initialize()
    Set Prims = New Collection
    NBox = 0
    ReDim bX0(0 To 63): ReDim bY0(0 To 63): ReDim bX1(0 To 63): ReDim bY1(0 To 63)
End Sub

Private Function Lyr(ByVal layer As String) As String
    If Len(layer) = 0 Then Lyr = LV_SHEET Else Lyr = layer
End Function

Public Sub AddBox(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double)
    If NBox > UBound(bX0) Then
        ReDim Preserve bX0(0 To 2 * NBox): ReDim Preserve bY0(0 To 2 * NBox)
        ReDim Preserve bX1(0 To 2 * NBox): ReDim Preserve bY1(0 To 2 * NBox)
    End If
    bX0(NBox) = x0: bY0(NBox) = y0: bX1(NBox) = x1: bY1(NBox) = y1
    NBox = NBox + 1
End Sub

' any(b overlaps (x0, y0, x1, y1)) - Python structure-callout test
Public Function AnyBoxOverlaps(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double) As Boolean
    Dim i As Long
    For i = 0 To NBox - 1
        If x0 < bX1(i) And x1 > bX0(i) And y0 < bY1(i) And y1 > bY0(i) Then
            AnyBoxOverlaps = True
            Exit Function
        End If
    Next i
End Function

' ---------------------------------------------------------------- primitives
Public Sub pl(pts As Variant, Optional ByVal w As Long = 1, Optional ByVal style As Long = 0, _
              Optional ByVal layer As String = "", Optional ByVal closed As Boolean = False, _
              Optional ByVal fill As String = "")
    Dim n As Long, i As Long, a() As Variant, lb As Long
    n = modGeom.NPts(pts)
    If n < 2 Then Exit Sub
    lb = LBound(pts)
    ReDim a(0 To n - 1)
    For i = 0 To n - 1
        a(i) = P2(CDbl(pts(lb + i)(0)), CDbl(pts(lb + i)(1)))
    Next i
    Prims.Add Array("pl", a, w, style, Lyr(layer), closed, fill)
End Sub

Public Sub Seg(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double, _
                Optional ByVal w As Long = 1, Optional ByVal style As Long = 0, Optional ByVal layer As String = "")
    pl Array(P2(x0, y0), P2(x1, y1)), w, style, layer
End Sub

Public Sub rect(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double, _
                Optional ByVal w As Long = 1, Optional ByVal style As Long = 0, Optional ByVal layer As String = "", _
                Optional ByVal fill As String = "")
    pl Array(P2(x0, y0), P2(x1, y0), P2(x1, y1), P2(x0, y1)), w, style, layer, True, fill
End Sub

Public Sub tx(ByVal x As Double, ByVal y As Double, ByVal s As String, ByVal h As Double, _
              Optional ByVal rot As Double = 0#, Optional ByVal just As String = "LB", Optional ByVal layer As String = "", _
              Optional ByVal font As String = "i", Optional ByVal occupy As Boolean = True)
    Dim lines As Variant, n As Long, dy As Double, v As String, i As Long, o As Double
    Dim a As Double, nx As Double, ny As Double, bx As Variant
    lines = Split(s, vbLf)
    n = UBound(lines) + 1
    dy = 1.55 * h
    v = Mid$(just, 2, 1)
    a = Rad(rot)
    nx = -Sin(a): ny = Cos(a)
    For i = 0 To n - 1
        If v = "T" Then
            o = -i * dy
        ElseIf v = "B" Then
            o = (n - 1 - i) * dy
        Else
            o = ((n - 1) / 2# - i) * dy
        End If
        If Len(Trim$(lines(i))) > 0 Then
            Prims.Add Array("tx", x + nx * o, y + ny * o, CStr(lines(i)), h, rot, just, Lyr(layer), font)
        End If
    Next i
    If occupy And Abs(rot) < 0.000001 Then
        bx = BoxOf(x, y, s, h, just)
        AddBox bx(0), bx(1), bx(2), bx(3)
    End If
End Sub

' Python text_box: approximate (width, height) in inches of (multi-line) sheet text.
Public Function TextBox(ByVal s As String, ByVal h As Double) As Variant
    Dim lines As Variant, i As Long, m As Long
    lines = Split(s, vbLf)
    For i = 0 To UBound(lines)
        If Len(lines(i)) > m Then m = Len(lines(i))
    Next i
    TextBox = Array(m * 0.9 * h, UBound(lines) * 1.55 * h + h)
End Function

Public Function BoxOf(ByVal x As Double, ByVal y As Double, ByVal s As String, ByVal h As Double, _
                      ByVal just As String) As Variant
    Dim wh As Variant, w As Double, hh As Double, x0 As Double, y0 As Double
    wh = TextBox(s, h)
    w = wh(0): hh = wh(1)
    Select Case Left$(just, 1)
        Case "L": x0 = x
        Case "R": x0 = x - w
        Case Else: x0 = x - w / 2#
    End Select
    Select Case Mid$(just, 2, 1)
        Case "T": y0 = y - hh
        Case "B": y0 = y
        Case Else: y0 = y - hh / 2#
    End Select
    BoxOf = Array(x0, y0, x0 + w, y0 + hh)
End Function

Public Sub el(ByVal cx As Double, ByVal cy As Double, ByVal rx As Double, ByVal ry As Double, _
              Optional ByVal w As Long = 1, Optional ByVal layer As String = "", Optional ByVal fill As String = "")
    Prims.Add Array("el", cx, cy, rx, ry, w, Lyr(layer), fill)
End Sub

Public Sub arrow(ByVal tipX As Double, ByVal tipY As Double, ByVal frmX As Double, ByVal frmY As Double, _
                 Optional ByVal size As Double = 0.09, Optional ByVal layer As String = "")
    Dim dx As Double, dy As Double, L As Double, ux As Double, uy As Double, bx As Double, by As Double, hw As Double
    dx = tipX - frmX: dy = tipY - frmY
    L = Hypot(dx, dy)
    If L < 0.000000001 Then Exit Sub
    ux = dx / L: uy = dy / L
    bx = tipX - ux * size: by = tipY - uy * size
    hw = size * 0.3
    pl Array(P2(tipX, tipY), P2(bx - uy * hw, by + ux * hw), P2(bx + uy * hw, by - ux * hw)), 0, 0, layer, True, "k"
End Sub

Public Sub leader(ByVal tgX As Double, ByVal tgY As Double, ByVal lx As Double, ByVal ly As Double, ByVal text As String, _
                  Optional ByVal h As Double = 0.08, Optional ByVal just As String = "LM", Optional ByVal layer As String = "")
    Dim wh As Variant, hh As Double, sX As Double, sY As Double
    tx lx, ly, text, h, 0#, just, layer
    wh = TextBox(text, h)
    hh = wh(1)
    Select Case Left$(just, 1)
        Case "L": sX = lx - 0.05: sY = ly
        Case "R": sX = lx + 0.05: sY = ly
        Case Else
            sX = lx
            If tgY < ly Then sY = ly - hh / 2# - 0.04 Else sY = ly + hh / 2# + 0.04
    End Select
    If Hypot(tgX - sX, tgY - sY) > 0.12 Then
        pl Array(P2(sX, sY), P2(tgX, tgY)), 1, 0, layer
        arrow tgX, tgY, sX, sY, 0.08, layer
    End If
End Sub

' Build the obstacle-point grid (pts = Collection or array of P2; Empty = none).
Private Sub BuildPtGrid(pts As Variant)
    Dim n As Long, i As Long, q As Variant, x1 As Double, y1 As Double, ci As Long, cj As Long, c As Long
    Dim cnt() As Long, pos() As Long
    gN = 0
    If IsObject(pts) Then
        n = pts.Count
    ElseIf IsArray(pts) Then
        n = modGeom.NPts(pts)
    End If
    If n = 0 Then Exit Sub
    ReDim gPx(0 To n - 1): ReDim gPy(0 To n - 1)
    i = 0
    For Each q In pts
        gPx(i) = q(0): gPy(i) = q(1)
        i = i + 1
    Next q
    gN = n
    gX0 = gPx(0): gY0 = gPy(0): x1 = gX0: y1 = gY0
    For i = 1 To n - 1
        If gPx(i) < gX0 Then gX0 = gPx(i)
        If gPx(i) > x1 Then x1 = gPx(i)
        If gPy(i) < gY0 Then gY0 = gPy(i)
        If gPy(i) > y1 Then y1 = gPy(i)
    Next i
    gNi = CLng(Int((x1 - gX0) / G_CELL)) + 1
    gNj = CLng(Int((y1 - gY0) / G_CELL)) + 1
    ReDim cnt(0 To gNi * gNj): ReDim gStart(0 To gNi * gNj): ReDim gIdx(0 To n - 1): ReDim pos(0 To n - 1)
    For i = 0 To n - 1
        ci = CLng(Int((gPx(i) - gX0) / G_CELL)): If ci >= gNi Then ci = gNi - 1
        cj = CLng(Int((gPy(i) - gY0) / G_CELL)): If cj >= gNj Then cj = gNj - 1
        pos(i) = ci * gNj + cj
        cnt(pos(i)) = cnt(pos(i)) + 1
    Next i
    c = 0
    For i = 0 To gNi * gNj - 1
        gStart(i) = c
        c = c + cnt(i)
        cnt(i) = gStart(i)
    Next i
    gStart(gNi * gNj) = c
    For i = 0 To n - 1
        gIdx(cnt(pos(i))) = i
        cnt(pos(i)) = cnt(pos(i)) + 1
    Next i
End Sub

' any obstacle point strictly inside (x0, x1) x (y0, y1)
Private Function PtHit(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double) As Boolean
    Dim i0 As Long, i1 As Long, j0 As Long, j1 As Long, i As Long, j As Long, k As Long, c As Long, q As Long
    If gN = 0 Then Exit Function
    i0 = CLng(Int((x0 - gX0) / G_CELL)): i1 = CLng(Int((x1 - gX0) / G_CELL))
    j0 = CLng(Int((y0 - gY0) / G_CELL)): j1 = CLng(Int((y1 - gY0) / G_CELL))
    If i1 < 0 Or j1 < 0 Or i0 >= gNi Or j0 >= gNj Then Exit Function
    If i0 < 0 Then i0 = 0
    If j0 < 0 Then j0 = 0
    If i1 >= gNi Then i1 = gNi - 1
    If j1 >= gNj Then j1 = gNj - 1
    For i = i0 To i1
        For j = j0 To j1
            c = i * gNj + j
            For k = gStart(c) To gStart(c + 1) - 1
                q = gIdx(k)
                If x0 < gPx(q) And gPx(q) < x1 Then
                    If y0 < gPy(q) And gPy(q) < y1 Then
                        PtHit = True
                        Exit Function
                    End If
                End If
            Next k
        Next j
    Next i
End Function

' Python place_leader: leader label at the free spot nearest the target inside the region.
' avoid = Collection of Array(x0, y0, x1, y1) or Nothing; pts = Collection / array of P2 or Empty.
Public Sub PlaceLeader(ByVal tgX As Double, ByVal tgY As Double, ByVal text As String, region As Variant, _
                       Optional ByVal h As Double = 0.08, Optional ByVal layer As String = "", _
                       Optional avoid As Collection = Nothing, Optional pts As Variant, _
                       Optional ByVal stp As Double = 0.1, Optional ByVal maxDist As Double = 4#)
    BuildPtGrid pts
    PlaceLeaderGrid tgX, tgY, text, region, h, layer, avoid, stp, maxDist
End Sub

Private Sub PlaceLeaderGrid(ByVal tgX As Double, ByVal tgY As Double, ByVal text As String, region As Variant, _
                            ByVal h As Double, ByVal layer As String, avoid As Collection, _
                            ByVal stp As Double, ByVal maxDist As Double)
    Dim wh As Variant, w As Double, hh As Double, rx0 As Double, ry0 As Double, rx1 As Double, ry1 As Double
    Dim oX0() As Double, oY0() As Double, oX1() As Double, oY1() As Double, nO As Long, k As Long, b As Variant
    Dim nx As Long, ny As Long, i As Long, j As Long, jj As Long, ax As Double, ay As Double
    Dim qbx0 As Double, qbx1 As Double, qby0 As Double, qby1 As Double, dist As Double, hit As Boolean
    Dim found As Boolean, bestD As Double, bestX As Double, bestY As Double, bestJ As String, js As String
    Const pad As Double = 0.04
    wh = TextBox(text, h)
    w = wh(0): hh = wh(1)
    rx0 = region(0): ry0 = region(1): rx1 = region(2): ry1 = region(3)
    nO = NBox
    If Not avoid Is Nothing Then nO = nO + avoid.Count
    If nO > 0 Then
        ReDim oX0(0 To nO - 1): ReDim oY0(0 To nO - 1): ReDim oX1(0 To nO - 1): ReDim oY1(0 To nO - 1)
    End If
    For k = 0 To NBox - 1
        oX0(k) = bX0(k): oY0(k) = bY0(k): oX1(k) = bX1(k): oY1(k) = bY1(k)
    Next k
    k = NBox
    If Not avoid Is Nothing Then
        For Each b In avoid
            oX0(k) = b(0): oY0(k) = b(1): oX1(k) = b(2): oY1(k) = b(3)
            k = k + 1
        Next b
    End If
    ny = CLng(Int((ry1 - ry0) / stp)) + 1
    nx = CLng(Int((rx1 - rx0) / stp)) + 1
    For j = 0 To ny - 1
        ay = ry0 + j * stp
        If Not (ay - hh / 2# < ry0 Or ay + hh / 2# > ry1) Then
            For i = 0 To nx - 1
                ax = rx0 + i * stp
                For jj = 0 To 1
                    If jj = 0 Then
                        js = "LM": qbx0 = ax: qbx1 = ax + w
                        If tgX > ax + 0.1 Then GoTo NextJust
                    Else
                        js = "RM": qbx0 = ax - w: qbx1 = ax
                        If tgX < ax - 0.1 Then GoTo NextJust
                    End If
                    If qbx0 < rx0 Or qbx1 > rx1 Then GoTo NextJust
                    dist = Hypot(tgX - ax, tgY - ay)
                    If dist < 0.25 Or dist > maxDist Then GoTo NextJust
                    If found Then
                        If dist >= bestD Then GoTo NextJust
                    End If
                    qby0 = ay - hh / 2#: qby1 = ay + hh / 2#
                    hit = False
                    For k = 0 To nO - 1
                        If qbx0 - pad < oX1(k) Then
                            If qbx1 + pad > oX0(k) Then
                                If qby0 - pad < oY1(k) Then
                                    If qby1 + pad > oY0(k) Then
                                        hit = True
                                        Exit For
                                    End If
                                End If
                            End If
                        End If
                    Next k
                    If Not hit Then hit = PtHit(qbx0 - pad, qby0 - pad, qbx1 + pad, qby1 + pad)
                    If Not hit Then
                        found = True
                        bestD = dist: bestX = ax: bestY = ay: bestJ = js
                    End If
NextJust:
                Next jj
            Next i
        End If
    Next j
    If Not found Then
        If maxDist < 40# Then
            PlaceLeaderGrid tgX, tgY, text, region, h, layer, avoid, stp, 40#
            Exit Sub
        End If
        bestX = MinD(rx1 - w, MaxD(rx0, tgX + 0.3))
        bestY = MinD(ry1 - hh / 2#, tgY + 0.4)
        bestJ = "LM"
    End If
    leader tgX, tgY, bestX, bestY, text, h, bestJ, layer
End Sub

' Parallel hatch lines clipped to a polygon (sheet inches).
Public Sub hatch(poly As Variant, Optional ByVal angle As Double = 45#, Optional ByVal spacing As Double = 0.07, _
                 Optional ByVal w As Long = 0, Optional ByVal layer As String = "")
    Dim n As Long, i As Long, a As Double, c As Double, s As Double, lb As Long
    Dim rx() As Double, ry() As Double, vmin As Double, vmax As Double, v As Double
    Dim xs() As Double, nxs As Long, x1 As Double, y1 As Double, x2 As Double, y2 As Double, k As Long, i2 As Long
    Dim u0 As Double, u1 As Double
    n = modGeom.NPts(poly)
    If n < 3 Then Exit Sub
    lb = LBound(poly)
    a = Rad(angle)
    c = Cos(a): s = Sin(a)
    ReDim rx(0 To n - 1): ReDim ry(0 To n - 1): ReDim xs(0 To n)
    For i = 0 To n - 1
        rx(i) = poly(lb + i)(0) * c + poly(lb + i)(1) * s
        ry(i) = -poly(lb + i)(0) * s + poly(lb + i)(1) * c
        If i = 0 Then
            vmin = ry(0): vmax = ry(0)
        Else
            If ry(i) < vmin Then vmin = ry(i)
            If ry(i) > vmax Then vmax = ry(i)
        End If
    Next i
    v = Floor(vmin / spacing) * spacing + spacing / 2#
    Do While v < vmax
        nxs = 0
        For i = 0 To n - 1
            i2 = (i + 1) Mod n
            x1 = rx(i): y1 = ry(i): x2 = rx(i2): y2 = ry(i2)
            If (y1 > v) <> (y2 > v) Then
                xs(nxs) = x1 + (v - y1) / (y2 - y1) * (x2 - x1)
                nxs = nxs + 1
            End If
        Next i
        If nxs > 1 Then SortDoubles xs, nxs
        For k = 0 To nxs - 2 Step 2
            u0 = xs(k): u1 = xs(k + 1)
            If u1 - u0 > 0.0001 Then
                Seg u0 * c - v * s, u0 * s + v * c, u1 * c - v * s, u1 * s + v * c, w, 0, layer
            End If
        Next k
        v = v + spacing
    Loop
End Sub

' Riprap symbol: staggered small circles inside a polygon.
Public Sub dots(poly As Variant, Optional ByVal spacing As Double = 0.08, Optional ByVal r As Double = 0.018, _
                Optional ByVal layer As String = "", Optional ByVal limit As Long = 500)
    Dim n As Long, i As Long, lb As Long, mnx As Double, mxx As Double, mny As Double, mxy As Double
    Dim cnt As Long, j As Long, x As Double, y As Double, pp As Variant
    n = modGeom.NPts(poly)
    If n < 3 Then Exit Sub
    lb = LBound(poly)
    ReDim pp(0 To n - 1)
    For i = 0 To n - 1
        pp(i) = poly(lb + i)
        If i = 0 Then
            mnx = pp(0)(0): mxx = mnx: mny = pp(0)(1): mxy = mny
        Else
            If pp(i)(0) < mnx Then mnx = pp(i)(0)
            If pp(i)(0) > mxx Then mxx = pp(i)(0)
            If pp(i)(1) < mny Then mny = pp(i)(1)
            If pp(i)(1) > mxy Then mxy = pp(i)(1)
        End If
    Next i
    y = mny + spacing / 2#
    Do While y < mxy And cnt < limit
        x = mnx + spacing / 2#
        If j Mod 2 = 1 Then x = x + spacing / 2#
        Do While x < mxx And cnt < limit
            If point_in_poly(x, y, pp) Then
                el x, y, r, r, 0, layer
                cnt = cnt + 1
            End If
            x = x + spacing
        Loop
        y = y + spacing * 0.87
        j = j + 1
    Loop
End Sub
