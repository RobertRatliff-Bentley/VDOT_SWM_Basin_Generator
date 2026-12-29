Attribute VB_Name = "modGeom"
' ==========================================================================
'  2D / 3D geometry helpers (port of VDOT_SWM_Basin_Generator.py 313-455, 499-647)
'  Units = feet, local basin frame: +X = basin long axis toward the outlet / dam,
'  +Y = left of flow, Z = absolute elevation. Origin = centre of the basin floor.
'
'  Data: a point is a Variant holding Double(0 To 2) (P3 / P2, 2-D points use z = 0).
'  A polyline / ring is a 0-based Variant array of points; an empty list is Empty.
'
'  VBA-specific signatures for the Python functions that take callbacks:
'    offset_ring(poly, dist, zNew, [slopeMode], [mSlope])
'        Python dist_fn(i) -> (d_start, d_end):
'          slopeMode = False : both = dist (constant offset)
'          slopeMode = True  : (mSlope * (zNew - poly(i)(2)), mSlope * (zNew - poly(i+1)(2)))
'        Python z_fn(x, y, i) -> every new vertex gets z = zNew (callers that need a
'        position-dependent z post-process the returned ring; XY are unaffected by z_fn).
'    offset_ring_vertex(poly, i, ...)  = offset_ring(poly, ...)(i), same arithmetic.
'    fillet_poly(poly, r, nseg, zOut, sSlope, Lhalf)
'        Python z_fn(x, y) = zOut + sSlope * (Lhalf - x)   (the only use in the tool).
'        Returns Array(points, edge_start (0-based Variant array of Long), r_used).
'    bisect(f, lo, hi, it) is implemented inside clsBasinDesign (private bisectF with a
'        mode code), because all of its callbacks are BasinDesign closures.
'    add_annular_tube(part, origin, u, v, w, length, r_in, outerMode, outerVal, [nseg])
'        outerMode 0: outer_fn(th) = outerVal (circle)
'        outerMode 1: outer_fn(th) = outerVal / max(|cos th|, |sin th|) (square, half size)
'    add_extruded_profile(part, loopPts, capQuads As Collection, origin, u, v, w, length)
'    poly_area_centroid(poly) -> Array(area, cx, cy)
'    min_area_rect_axis(poly) -> Array(angleDeg, du, dv)
'  ArrSlice(a, i0, i1) uses Python slice semantics a[i0:i1] (i1 exclusive).
' ==========================================================================
Option Explicit

Private mDecSep As String
Private mGrpSep As String

' --------------------------------------------------------------------------
'  Point / array helpers
' --------------------------------------------------------------------------
Public Function P3(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim a(0 To 2) As Double
    a(0) = x: a(1) = y: a(2) = z
    P3 = a
End Function

Public Function P2(ByVal x As Double, ByVal y As Double) As Variant
    Dim a(0 To 2) As Double
    a(0) = x: a(1) = y: a(2) = 0#
    P2 = a
End Function

Public Function NPts(a As Variant) As Long
    If IsArray(a) Then
        On Error GoTo NoDims
        NPts = UBound(a) - LBound(a) + 1
        Exit Function
    End If
    NPts = 0
    Exit Function
NoDims:
    NPts = 0
End Function

Public Function ColToArr(col As Collection) As Variant
    Dim outA() As Variant, i As Long
    If col Is Nothing Then
        ColToArr = Empty
        Exit Function
    End If
    If col.Count = 0 Then
        ColToArr = Empty
        Exit Function
    End If
    ReDim outA(0 To col.Count - 1)
    For i = 1 To col.Count
        If IsObject(col.Item(i)) Then
            Set outA(i - 1) = col.Item(i)
        Else
            outA(i - 1) = col.Item(i)
        End If
    Next i
    ColToArr = outA
End Function

Public Function ArrRev(a As Variant) As Variant
    Dim n As Long, i As Long, outA() As Variant, lb As Long
    n = NPts(a)
    If n = 0 Then
        ArrRev = Empty
        Exit Function
    End If
    lb = LBound(a)
    ReDim outA(0 To n - 1)
    For i = 0 To n - 1
        outA(i) = a(lb + n - 1 - i)
    Next i
    ArrRev = outA
End Function

' Python a[i0:i1] (negative indices count from the end, i1 exclusive)
Public Function ArrSlice(a As Variant, ByVal i0 As Long, ByVal i1 As Long) As Variant
    Dim n As Long, i As Long, outA() As Variant, lb As Long
    n = NPts(a)
    If i0 < 0 Then i0 = i0 + n
    If i1 < 0 Then i1 = i1 + n
    If i0 < 0 Then i0 = 0
    If i1 > n Then i1 = n
    If n = 0 Or i1 <= i0 Then
        ArrSlice = Empty
        Exit Function
    End If
    lb = LBound(a)
    ReDim outA(0 To i1 - i0 - 1)
    For i = i0 To i1 - 1
        outA(i - i0) = a(lb + i)
    Next i
    ArrSlice = outA
End Function

Public Function ArrConcat(a As Variant, b As Variant) As Variant
    Dim na As Long, nb As Long, i As Long, outA() As Variant
    na = NPts(a): nb = NPts(b)
    If na + nb = 0 Then
        ArrConcat = Empty
        Exit Function
    End If
    ReDim outA(0 To na + nb - 1)
    For i = 0 To na - 1
        outA(i) = a(LBound(a) + i)
    Next i
    For i = 0 To nb - 1
        outA(na + i) = b(LBound(b) + i)
    Next i
    ArrConcat = outA
End Function

Public Function ArrAppend(a As Variant, pt As Variant) As Variant
    Dim na As Long, i As Long, outA() As Variant
    na = NPts(a)
    ReDim outA(0 To na)
    For i = 0 To na - 1
        outA(i) = a(LBound(a) + i)
    Next i
    outA(na) = pt
    ArrAppend = outA
End Function

' In-place ascending sort of v(0 .. n-1) (Double array)
Public Sub SortDoubles(v() As Double, ByVal n As Long)
    If n > 1 Then QSortD v, 0, n - 1
End Sub

Private Sub QSortD(v() As Double, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, pv As Double, tmp As Double
    Do While lo < hi
        If hi - lo < 12 Then
            For i = lo + 1 To hi
                tmp = v(i)
                j = i - 1
                Do While j >= lo
                    If v(j) <= tmp Then Exit Do
                    v(j + 1) = v(j)
                    j = j - 1
                Loop
                v(j + 1) = tmp
            Next i
            Exit Sub
        End If
        pv = v((lo + hi) \ 2)
        i = lo: j = hi
        Do While i <= j
            Do While v(i) < pv
                i = i + 1
            Loop
            Do While v(j) > pv
                j = j - 1
            Loop
            If i <= j Then
                tmp = v(i): v(i) = v(j): v(j) = tmp
                i = i + 1: j = j - 1
            End If
        Loop
        If j - lo < hi - i Then
            QSortD v, lo, j
            lo = i
        Else
            QSortD v, i, hi
            hi = j
        End If
    Loop
End Sub

' --------------------------------------------------------------------------
'  Math helpers
' --------------------------------------------------------------------------
Public Function Atan2(ByVal y As Double, ByVal x As Double) As Double
    If x > 0# Then
        Atan2 = Atn(y / x)
    ElseIf x < 0# Then
        If y >= 0# Then
            Atan2 = Atn(y / x) + PI_D
        Else
            Atan2 = Atn(y / x) - PI_D
        End If
    Else
        If y > 0# Then
            Atan2 = PI_D / 2#
        ElseIf y < 0# Then
            Atan2 = -PI_D / 2#
        Else
            Atan2 = 0#
        End If
    End If
End Function

' Python round(x, n) (half away from zero)
Public Function RoundN(ByVal x As Double, Optional ByVal n As Long = 0) As Double
    Dim m As Double
    m = 10# ^ n
    If x >= 0# Then
        RoundN = Int(x * m + 0.5) / m
    Else
        RoundN = -Int(-x * m + 0.5) / m
    End If
End Function

Public Function Ceil(ByVal x As Double) As Double
    Ceil = -Int(-x)
End Function

Public Function Floor(ByVal x As Double) As Double
    Floor = Int(x)
End Function

Public Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a >= b Then MaxD = a Else MaxD = b
End Function

Public Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a <= b Then MinD = a Else MinD = b
End Function

Public Function Rad(ByVal dg As Double) As Double
    Rad = dg * PI_D / 180#
End Function

Public Function Deg(ByVal rd As Double) As Double
    Deg = rd * 180# / PI_D
End Function

Public Function Hypot(ByVal a As Double, ByVal b As Double) As Double
    Hypot = Sqr(a * a + b * b)
End Function

Public Function ACos(ByVal x As Double) As Double
    If x >= 1# Then
        ACos = 0#
    ElseIf x <= -1# Then
        ACos = PI_D
    Else
        ACos = Atn(-x / Sqr(1# - x * x)) + PI_D / 2#
    End If
End Function

Public Function ASin(ByVal x As Double) As Double
    If x >= 1# Then
        ASin = PI_D / 2#
    ElseIf x <= -1# Then
        ASin = -PI_D / 2#
    Else
        ASin = Atn(x / Sqr(1# - x * x))
    End If
End Function

' Python a % n for integers (result has the sign of n)
Public Function PyMod(ByVal a As Long, ByVal n As Long) As Long
    PyMod = ((a Mod n) + n) Mod n
End Function

' Python x // y for floats
Public Function PyFloorDiv(ByVal x As Double, ByVal y As Double) As Double
    PyFloorDiv = Int(x / y)
End Function

Private Sub InitSeps()
    If Len(mDecSep) = 0 Then
        mDecSep = Mid$(Format$(1.5, "0.0"), 2, 1)
        mGrpSep = Mid$(Format$(1000, "#,##0"), 2, 1)
        If mGrpSep = "0" Then mGrpSep = ""
    End If
End Sub

' Python "%.<dec>f" % x  (locale independent, "-" sign, "inf" for INF_D)
Public Function F(ByVal x As Double, Optional ByVal dec As Long = 2) As String
    Dim s As String
    If x >= 1E+300 Then
        F = "inf"
        Exit Function
    ElseIf x <= -1E+300 Then
        F = "-inf"
        Exit Function
    End If
    InitSeps
    If dec <= 0 Then
        s = Format$(Abs(x), "0")
    Else
        s = Format$(Abs(x), "0." & String$(dec, "0"))
        If mDecSep <> "." Then s = Replace(s, mDecSep, ".")
    End If
    If x < 0# Then s = "-" & s
    F = s
End Function

' Python "{:,.<dec>f}".format(x)  (thousands separators)
Public Function FC(ByVal x As Double, Optional ByVal dec As Long = 0) As String
    Dim s As String
    If x >= 1E+300 Then
        FC = "inf"
        Exit Function
    ElseIf x <= -1E+300 Then
        FC = "-inf"
        Exit Function
    End If
    InitSeps
    If dec <= 0 Then
        s = Format$(Abs(x), "#,##0")
    Else
        s = Format$(Abs(x), "#,##0." & String$(dec, "0"))
    End If
    If mGrpSep <> "" And mGrpSep <> "," Then s = Replace(s, mGrpSep, Chr$(1))
    If mDecSep <> "." Then s = Replace(s, mDecSep, ".")
    s = Replace(s, Chr$(1), ",")
    If x < 0# Then s = "-" & s
    FC = s
End Function

' --------------------------------------------------------------------------
'  Vectors
' --------------------------------------------------------------------------
Public Function v_add(a As Variant, b As Variant) As Variant
    v_add = P3(a(0) + b(0), a(1) + b(1), a(2) + b(2))
End Function

Public Function v_sub(a As Variant, b As Variant) As Variant
    v_sub = P3(a(0) - b(0), a(1) - b(1), a(2) - b(2))
End Function

Public Function v_mul(a As Variant, ByVal s As Double) As Variant
    v_mul = P3(a(0) * s, a(1) * s, a(2) * s)
End Function

Public Function v_dot(a As Variant, b As Variant) As Double
    v_dot = a(0) * b(0) + a(1) * b(1) + a(2) * b(2)
End Function

Public Function v_cross(a As Variant, b As Variant) As Variant
    v_cross = P3(a(1) * b(2) - a(2) * b(1), a(2) * b(0) - a(0) * b(2), a(0) * b(1) - a(1) * b(0))
End Function

Public Function v_len(a As Variant) As Double
    v_len = Sqr(v_dot(a, a))
End Function

Public Function v_unit(a As Variant) As Variant
    Dim n As Double
    n = v_len(a)
    If n > EPS Then
        v_unit = P3(a(0) / n, a(1) / n, a(2) / n)
    Else
        v_unit = P3(0#, 0#, 0#)
    End If
End Function

Public Function lerp3(a As Variant, b As Variant, ByVal t As Double) As Variant
    lerp3 = P3(a(0) + (b(0) - a(0)) * t, a(1) + (b(1) - a(1)) * t, a(2) + (b(2) - a(2)) * t)
End Function

Public Function poly_area_xy(poly As Variant) As Double
    Dim a As Double, n As Long, i As Long, i2 As Long
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double
    a = 0#
    n = NPts(poly)
    For i = 0 To n - 1
        i2 = (i + 1) Mod n
        x1 = poly(i)(0): y1 = poly(i)(1)
        x2 = poly(i2)(0): y2 = poly(i2)(1)
        a = a + (x1 * y2 - x2 * y1)
    Next i
    poly_area_xy = Abs(a) * 0.5
End Function

' Intersect lines p1 + t d1 and p2 + s d2 (2D). Returns P2(x, y) or Empty.
Public Function line_intersect_2d(p1 As Variant, d1 As Variant, p2_ As Variant, d2 As Variant) As Variant
    Dim den As Double, t As Double
    den = d1(0) * d2(1) - d1(1) * d2(0)
    If Abs(den) < 0.000000000001 Then
        line_intersect_2d = Empty
        Exit Function
    End If
    t = ((p2_(0) - p1(0)) * d2(1) - (p2_(1) - p1(1)) * d2(0)) / den
    line_intersect_2d = P2(p1(0) + t * d1(0), p1(1) + t * d1(1))
End Function

' Offset line of edge i (p_i -> p_i+1): returns start point (px, py) and direction (ddx, ddy)
Private Sub OffLine(poly As Variant, ByVal i As Long, ByVal n As Long, ByVal dist As Double, _
                    ByVal zNew As Double, ByVal slopeMode As Boolean, ByVal mSlope As Double, _
                    ByRef px As Double, ByRef py As Double, ByRef ddx As Double, ByRef ddy As Double)
    Dim ax As Double, ay As Double, bx As Double, by_ As Double, i2 As Long
    Dim dx As Double, dy As Double, ln As Double, ux As Double, uy As Double
    Dim nx As Double, ny As Double, da As Double, db As Double, qx As Double, qy As Double
    i2 = (i + 1) Mod n
    ax = poly(i)(0): ay = poly(i)(1)
    bx = poly(i2)(0): by_ = poly(i2)(1)
    dx = bx - ax: dy = by_ - ay
    ln = Hypot(dx, dy)
    If ln < 0.000000001 Then
        ' duplicate vertex: borrow the direction of the next non-degenerate edge
        Dim j As Long, k As Long
        For j = 1 To n - 1
            k = (i2 + j) Mod n
            dx = poly(k)(0) - bx: dy = poly(k)(1) - by_
            ln = Hypot(dx, dy)
            If ln >= 0.000000001 Then Exit For
        Next j
        If ln < 0.000000001 Then dx = 1#: dy = 0#: ln = 1#
    End If
    ux = dx / ln: uy = dy / ln
    nx = uy: ny = -ux
    If slopeMode Then
        da = mSlope * (zNew - poly(i)(2))
        db = mSlope * (zNew - poly(i2)(2))
    Else
        da = dist: db = dist
    End If
    px = ax + nx * da: py = ay + ny * da
    qx = bx + nx * db: qy = by_ + ny * db
    ddx = qx - px: ddy = qy - py
    If Hypot(ddx, ddy) < 0.000000001 Then ddx = ux: ddy = uy
End Sub

Private Function OffVertex(ByVal lpx As Double, ByVal lpy As Double, ByVal ldx As Double, ByVal ldy As Double, _
                           ByVal cpx As Double, ByVal cpy As Double, ByVal cdx As Double, ByVal cdy As Double, _
                           ByVal zNew As Double) As Variant
    ' line_intersect_2d(lp, lc); None -> lc start point
    Dim den As Double, t As Double
    den = ldx * cdy - ldy * cdx
    If Abs(den) < 0.000000000001 Then
        OffVertex = P3(cpx, cpy, zNew)
    Else
        t = ((cpx - lpx) * cdy - (cpy - lpy) * cdx) / den
        OffVertex = P3(lpx + t * ldx, lpy + t * ldy, zNew)
    End If
End Function

' Offset a convex CCW polygon outward (see module header for the dist / z conventions).
Public Function offset_ring(poly As Variant, ByVal dist As Double, ByVal zNew As Double, _
                            Optional ByVal slopeMode As Boolean = False, _
                            Optional ByVal mSlope As Double = 0#) As Variant
    Dim n As Long, i As Long, ip As Long
    Dim lpx() As Double, lpy() As Double, ldx() As Double, ldy() As Double
    Dim outA() As Variant
    n = NPts(poly)
    If n = 0 Then
        offset_ring = Empty
        Exit Function
    End If
    ReDim lpx(0 To n - 1): ReDim lpy(0 To n - 1): ReDim ldx(0 To n - 1): ReDim ldy(0 To n - 1)
    For i = 0 To n - 1
        OffLine poly, i, n, dist, zNew, slopeMode, mSlope, lpx(i), lpy(i), ldx(i), ldy(i)
    Next i
    ReDim outA(0 To n - 1)
    For i = 0 To n - 1
        ip = (i - 1 + n) Mod n
        outA(i) = OffVertex(lpx(ip), lpy(ip), ldx(ip), ldy(ip), lpx(i), lpy(i), ldx(i), ldy(i), zNew)
    Next i
    offset_ring = outA
End Function

' = offset_ring(poly, ...)(i) computed from the two adjacent offset lines only
Public Function offset_ring_vertex(poly As Variant, ByVal i As Long, ByVal dist As Double, ByVal zNew As Double, _
                                   Optional ByVal slopeMode As Boolean = False, _
                                   Optional ByVal mSlope As Double = 0#) As Variant
    Dim n As Long, ip As Long
    Dim apx As Double, apy As Double, adx As Double, ady As Double
    Dim cpx As Double, cpy As Double, cdx As Double, cdy As Double
    n = NPts(poly)
    ip = (i - 1 + n) Mod n
    OffLine poly, ip, n, dist, zNew, slopeMode, mSlope, apx, apy, adx, ady
    OffLine poly, i, n, dist, zNew, slopeMode, mSlope, cpx, cpy, cdx, cdy
    offset_ring_vertex = OffVertex(apx, apy, adx, ady, cpx, cpy, cdx, cdy, zNew)
End Function

' Round every corner of a convex CCW polygon with a tangent arc of radius r
' (clamped so the straight edges keep >= 2% of their length).
' Returns Array(points, edge_start, r_used). edge_start(e) is the index of the vertex
' that starts the straight part of original edge e (p_e -> p_e+1).
Public Function fillet_poly(poly As Variant, ByVal r As Double, ByVal nseg As Long, _
                            ByVal zOut As Double, ByVal sSlope As Double, ByVal Lhalf As Double) As Variant
    Dim n As Long, i As Long, s As Long, cnt As Long
    Dim es() As Variant, outA() As Variant
    Dim gu1x() As Double, gu1y() As Double, gturn() As Double, gk() As Double
    Dim u1 As Variant, u2 As Variant, pp As Variant, pa As Variant, pb As Variant
    Dim r_max As Double, ln As Double, t As Double, i2 As Long
    Dim T1x As Double, T1y As Double, Cx As Double, Cy As Double, a0 As Double, a As Double
    Dim x As Double, y As Double
    n = NPts(poly)
    If r <= 0.000001 Or nseg < 1 Then
        ReDim outA(0 To n - 1)
        ReDim es(0 To n - 1)
        For i = 0 To n - 1
            outA(i) = P3(poly(i)(0), poly(i)(1), poly(i)(2))
            es(i) = i
        Next i
        fillet_poly = Array(outA, es, 0#)
        Exit Function
    End If
    ReDim gu1x(0 To n - 1): ReDim gu1y(0 To n - 1): ReDim gturn(0 To n - 1): ReDim gk(0 To n - 1)
    r_max = INF_D
    For i = 0 To n - 1
        pp = poly(i): pa = poly((i - 1 + n) Mod n): pb = poly((i + 1) Mod n)
        u1 = v_unit(P3(pp(0) - pa(0), pp(1) - pa(1), 0#))
        u2 = v_unit(P3(pb(0) - pp(0), pb(1) - pp(1), 0#))
        gu1x(i) = u1(0): gu1y(i) = u1(1)
        gturn(i) = Atan2(u1(0) * u2(1) - u1(1) * u2(0), u1(0) * u2(0) + u1(1) * u2(1))
        gk(i) = Tan(MaxD(gturn(i), 0.000001) / 2#)       ' tangent length = r * k
    Next i
    For i = 0 To n - 1
        i2 = (i + 1) Mod n
        ln = Hypot(poly(i2)(0) - poly(i)(0), poly(i2)(1) - poly(i)(1))
        r_max = MinD(r_max, 0.98 * ln / (gk(i) + gk(i2)))
    Next i
    r = MinD(r, r_max)
    ReDim outA(0 To n * (nseg + 1) - 1)
    ReDim es(0 To n - 1)
    cnt = 0
    For i = 0 To n - 1
        pp = poly(i)
        t = r * gk(i)
        T1x = pp(0) - gu1x(i) * t: T1y = pp(1) - gu1y(i) * t
        Cx = T1x - gu1y(i) * r: Cy = T1y + gu1x(i) * r      ' inward (left) normal of incoming edge
        a0 = Atan2(T1y - Cy, T1x - Cx)
        For s = 0 To nseg
            a = a0 + gturn(i) * s / CDbl(nseg)
            x = Cx + r * Cos(a): y = Cy + r * Sin(a)
            outA(cnt) = P3(x, y, zOut + sSlope * (Lhalf - x))
            cnt = cnt + 1
        Next s
        es(i) = cnt - 1
    Next i
    fillet_poly = Array(outA, es, r)
End Function

' Sutherland-Hodgman clip of a polygon to x >= xmin.
Public Function clip_halfplane_x(poly As Variant, ByVal xmin As Double) As Variant
    Dim n As Long, i As Long, cnt As Long, outA() As Variant
    Dim cur As Variant, nxt As Variant, cin As Boolean, nin As Boolean, t As Double
    n = NPts(poly)
    If n = 0 Then
        clip_halfplane_x = Empty
        Exit Function
    End If
    ReDim outA(0 To 2 * n)
    cnt = 0
    For i = 0 To n - 1
        cur = poly(i): nxt = poly((i + 1) Mod n)
        cin = (cur(0) >= xmin): nin = (nxt(0) >= xmin)
        If cin Then
            outA(cnt) = cur: cnt = cnt + 1
        End If
        If cin <> nin Then
            t = (xmin - cur(0)) / (nxt(0) - cur(0))
            outA(cnt) = lerp3(cur, nxt, t): cnt = cnt + 1
        End If
    Next i
    If cnt = 0 Then
        clip_halfplane_x = Empty
    Else
        ReDim Preserve outA(0 To cnt - 1)
        clip_halfplane_x = outA
    End If
End Function

' --------------------------------------------------------------------------
'  Frame / pipe helpers
' --------------------------------------------------------------------------
' origin + a*u + b*v + c*w
Public Function frame_point(origin As Variant, u As Variant, v As Variant, w As Variant, _
                            ByVal a As Double, ByVal b As Double, ByVal c As Double) As Variant
    frame_point = P3(origin(0) + a * u(0) + b * v(0) + c * w(0), _
                     origin(1) + a * u(1) + b * v(1) + c * w(1), _
                     origin(2) + a * u(2) + b * v(2) + c * w(2))
End Function

' Orthonormal frame for a pipe axis: w = axis, u = horizontal lateral, v = 'up'. -> Array(u, v, w)
Public Function pipe_frame(p0 As Variant, p1 As Variant) As Variant
    Dim u As Variant, v As Variant, w As Variant
    w = v_unit(v_sub(p1, p0))
    u = v_unit(v_cross(P3(0#, 0#, 1#), w))
    If v_len(u) < 0.5 Then u = P3(0#, 1#, 0#)
    v = v_unit(v_cross(w, u))
    pipe_frame = Array(u, v, w)
End Function

' Extrude a closed 2D profile loop [(a,b),...] along w by 'length'. capQuads is a Collection
' of convex 2D polygons tiling the (possibly concave) profile for the end caps.
Public Sub add_extruded_profile(part As clsMeshPart, loopPts As Variant, capQuads As Collection, _
                                origin As Variant, u As Variant, v As Variant, w As Variant, _
                                ByVal length As Double)
    Dim n As Long, i As Long, a As Variant, b As Variant, q As Variant, m As Long, k As Long
    Dim f1() As Variant, f2() As Variant, ci As Long
    n = NPts(loopPts)
    For i = 0 To n - 1
        a = loopPts(i): b = loopPts((i + 1) Mod n)
        part.AddFace Array(frame_point(origin, u, v, w, a(0), a(1), 0#), _
                           frame_point(origin, u, v, w, b(0), b(1), 0#), _
                           frame_point(origin, u, v, w, b(0), b(1), length), _
                           frame_point(origin, u, v, w, a(0), a(1), length))
    Next i
    For ci = 1 To capQuads.Count
        q = capQuads.Item(ci)
        m = NPts(q)
        ReDim f1(0 To m - 1)
        ReDim f2(0 To m - 1)
        For k = 0 To m - 1
            f1(k) = frame_point(origin, u, v, w, q(m - 1 - k)(0), q(m - 1 - k)(1), 0#)
            f2(k) = frame_point(origin, u, v, w, q(k)(0), q(k)(1), length)
        Next k
        part.AddFace f1
        part.AddFace f2
    Next ci
End Sub

' Hollow prism: circular hole r_in, outer boundary outer_fn(theta) -> radius (see header).
Public Sub add_annular_tube(part As clsMeshPart, origin As Variant, u As Variant, v As Variant, w As Variant, _
                            ByVal length As Double, ByVal r_in As Double, ByVal outerMode As Long, _
                            ByVal outerVal As Double, Optional ByVal nseg As Long = 24)
    Dim k As Long, k2 As Long, t As Double, ro As Double, pass As Long
    Dim inX() As Double, inY() As Double, ouX() As Double, ouY() As Double
    Dim ax As Double, ay As Double, bx As Double, by_ As Double, q As Variant, c As Double
    ReDim inX(0 To nseg - 1): ReDim inY(0 To nseg - 1): ReDim ouX(0 To nseg - 1): ReDim ouY(0 To nseg - 1)
    For k = 0 To nseg - 1
        t = 2# * PI_D * k / nseg
        inX(k) = r_in * Cos(t): inY(k) = r_in * Sin(t)
        If outerMode = 1 Then
            ro = outerVal / MaxD(Abs(Cos(t)), Abs(Sin(t)))
        Else
            ro = outerVal
        End If
        ouX(k) = ro * Cos(t): ouY(k) = ro * Sin(t)
    Next k
    For k = 0 To nseg - 1
        k2 = (k + 1) Mod nseg
        For pass = 0 To 1
            If pass = 0 Then
                ax = ouX(k): ay = ouY(k): bx = ouX(k2): by_ = ouY(k2)
            Else
                ax = inX(k): ay = inY(k): bx = inX(k2): by_ = inY(k2)
            End If
            q = Array(frame_point(origin, u, v, w, ax, ay, 0#), frame_point(origin, u, v, w, bx, by_, 0#), _
                      frame_point(origin, u, v, w, bx, by_, length), frame_point(origin, u, v, w, ax, ay, length))
            If pass = 1 Then part.AddFace ArrRev(q) Else part.AddFace q
        Next pass
        For pass = 0 To 1
            If pass = 0 Then c = 0# Else c = length
            q = Array(frame_point(origin, u, v, w, ouX(k), ouY(k), c), _
                      frame_point(origin, u, v, w, ouX(k2), ouY(k2), c), _
                      frame_point(origin, u, v, w, inX(k2), inY(k2), c), _
                      frame_point(origin, u, v, w, inX(k), inY(k), c))
            If pass = 0 Then part.AddFace ArrRev(q) Else part.AddFace q
        Next pass
    Next k
End Sub

Public Sub add_cylinder(part As clsMeshPart, p0 As Variant, p1 As Variant, ByVal r As Double, _
                        Optional ByVal nseg As Long = 12)
    Dim fr As Variant, length As Double, ring() As Variant, k As Long, caps As Collection
    fr = pipe_frame(p0, p1)
    length = v_len(v_sub(p1, p0))
    ReDim ring(0 To nseg - 1)
    For k = 0 To nseg - 1
        ring(k) = P2(r * Cos(2# * PI_D * k / nseg), r * Sin(2# * PI_D * k / nseg))
    Next k
    Set caps = New Collection
    caps.Add ring
    add_extruded_profile part, ring, caps, p0, fr(0), fr(1), fr(2), length
End Sub

' Solid cone: base radius r at p0, apex at p1.
Public Sub add_cone(part As clsMeshPart, p0 As Variant, p1 As Variant, ByVal r As Double, _
                    Optional ByVal nseg As Long = 16)
    Dim fr As Variant, ring() As Variant, k As Long
    fr = pipe_frame(p0, p1)
    ReDim ring(0 To nseg - 1)
    For k = 0 To nseg - 1
        ring(k) = frame_point(p0, fr(0), fr(1), fr(2), r * Cos(2# * PI_D * k / nseg), r * Sin(2# * PI_D * k / nseg), 0#)
    Next k
    part.AddFace ArrRev(ring)
    For k = 0 To nseg - 1
        part.AddFace Array(ring(k), ring((k + 1) Mod nseg), p1)
    Next k
End Sub

' Origin marker at local (0, 0, z0), arm length a: X / Y / Z axis arrows, an octahedral
' node and a flat ring. Local axes, so it turns with the basin (+X toward the outlet).
Public Sub add_origin_symbol(part As clsMeshPart, ByVal z0 As Double, ByVal a As Double)
    Dim c As Variant, ax As Variant, e As Variant, tp As Variant, i As Long, k As Long, k2 As Long
    Dim rn As Double, v6(0 To 5) As Variant
    c = P3(0#, 0#, z0)
    For i = 0 To 2
        Select Case i
            Case 0: ax = P3(1#, 0#, 0#)
            Case 1: ax = P3(0#, 1#, 0#)
            Case 2: ax = P3(0#, 0#, 1#)
        End Select
        e = P3(ax(0) * 0.75 * a, ax(1) * 0.75 * a, z0 + ax(2) * 0.75 * a)
        tp = P3(ax(0) * a, ax(1) * a, z0 + ax(2) * a)
        add_cylinder part, c, e, 0.035 * a, 12
        add_cone part, e, tp, 0.09 * a, 16
    Next i
    rn = 0.12 * a
    v6(0) = P3(rn, 0#, z0): v6(1) = P3(0#, rn, z0): v6(2) = P3(-rn, 0#, z0): v6(3) = P3(0#, -rn, z0)
    v6(4) = P3(0#, 0#, z0 + rn): v6(5) = P3(0#, 0#, z0 - rn)
    For k = 0 To 3
        k2 = (k + 1) Mod 4
        part.AddFace Array(v6(k), v6(k2), v6(4))
        part.AddFace Array(v6(k2), v6(k), v6(5))
    Next k
    add_annular_tube part, P3(0#, 0#, z0 - 0.01 * a), P3(1#, 0#, 0#), P3(0#, 1#, 0#), P3(0#, 0#, 1#), _
                     0.02 * a, 0.5 * a, 0, 0.56 * a, 32
End Sub

' --------------------------------------------------------------------------
'  Poly utilities
' --------------------------------------------------------------------------
' -> Array(area, cx, cy)
Public Function poly_area_centroid(poly As Variant) As Variant
    Dim a As Double, cx As Double, cy As Double, n As Long, i As Long, i2 As Long, c As Double
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double, sx As Double, sy As Double
    n = NPts(poly)
    For i = 0 To n - 1
        i2 = (i + 1) Mod n
        x1 = poly(i)(0): y1 = poly(i)(1)
        x2 = poly(i2)(0): y2 = poly(i2)(1)
        c = x1 * y2 - x2 * y1
        a = a + c
        cx = cx + (x1 + x2) * c
        cy = cy + (y1 + y2) * c
    Next i
    If Abs(a) < EPS Then
        For i = 0 To n - 1
            sx = sx + poly(i)(0): sy = sy + poly(i)(1)
        Next i
        poly_area_centroid = Array(0#, sx / n, sy / n)
        Exit Function
    End If
    poly_area_centroid = Array(a / 2#, cx / (3# * a), cy / (3# * a))
End Function

Public Function point_in_poly(ByVal x As Double, ByVal y As Double, poly As Variant) As Boolean
    Dim inside As Boolean, n As Long, i As Long, j As Long
    Dim xi As Double, yi As Double, xj As Double, yj As Double
    inside = False
    n = NPts(poly)
    j = n - 1
    For i = 0 To n - 1
        xi = poly(i)(0): yi = poly(i)(1)
        xj = poly(j)(0): yj = poly(j)(1)
        If (yi > y) <> (yj > y) Then
            If x < (xj - xi) * (y - yi) / (yj - yi + 1E-300) + xi Then inside = Not inside
        End If
        j = i
    Next i
    point_in_poly = inside
End Function

Public Function dist_to_poly_edges(ByVal x As Double, ByVal y As Double, poly As Variant) As Double
    Dim best As Double, n As Long, i As Long, i2 As Long
    Dim ax As Double, ay As Double, bx As Double, by_ As Double, dx As Double, dy As Double
    Dim L2 As Double, t As Double, ex As Double, ey As Double
    best = 1E+300
    n = NPts(poly)
    For i = 0 To n - 1
        i2 = (i + 1) Mod n
        ax = poly(i)(0): ay = poly(i)(1)
        bx = poly(i2)(0): by_ = poly(i2)(1)
        dx = bx - ax: dy = by_ - ay
        L2 = dx * dx + dy * dy
        If L2 < EPS Then
            t = 0#
        Else
            t = MaxD(0#, MinD(1#, ((x - ax) * dx + (y - ay) * dy) / L2))
        End If
        ex = ax + t * dx - x: ey = ay + t * dy - y
        best = MinD(best, ex * ex + ey * ey)
    Next i
    dist_to_poly_edges = Sqr(best)
End Function

' Densify / thin a 3D polyline to roughly `spacing` ft between vertices.
Public Function resample_polyline(pts As Variant, ByVal spacing As Double) As Variant
    Dim n As Long, i As Long, cnt As Long, outA() As Variant
    Dim a As Variant, b As Variant, seg As Double, carry As Double, dd As Double, t As Double
    Dim lastP As Variant, endP As Variant
    n = NPts(pts)
    If n < 2 Then
        If n = 0 Then
            resample_polyline = Empty
        Else
            resample_polyline = Array(pts(LBound(pts)))
        End If
        Exit Function
    End If
    ReDim outA(0 To 63)
    outA(0) = pts(0): cnt = 1
    carry = 0#
    For i = 0 To n - 2
        a = pts(i): b = pts(i + 1)
        seg = Hypot(b(0) - a(0), b(1) - a(1))
        If seg >= EPS Then
            dd = spacing - carry
            Do While dd < seg
                t = dd / seg
                If cnt > UBound(outA) Then ReDim Preserve outA(0 To 2 * cnt)
                outA(cnt) = P3(a(0) + t * (b(0) - a(0)), a(1) + t * (b(1) - a(1)), a(2) + t * (b(2) - a(2)))
                cnt = cnt + 1
                dd = dd + spacing
            Loop
            carry = seg - (dd - spacing)
        End If
    Next i
    lastP = outA(cnt - 1): endP = pts(n - 1)
    If lastP(0) <> endP(0) Or lastP(1) <> endP(1) Or lastP(2) <> endP(2) Then
        If cnt > UBound(outA) Then ReDim Preserve outA(0 To cnt)
        outA(cnt) = endP: cnt = cnt + 1
    End If
    ReDim Preserve outA(0 To cnt - 1)
    resample_polyline = outA
End Function

' Direction (deg CCW from +X) and length/width of the minimum-area bounding rectangle.
' -> Array(angleDeg, du, dv)
Public Function min_area_rect_axis(poly As Variant) As Variant
    Dim n As Long, i As Long, j As Long, i2 As Long, have As Boolean
    Dim dx As Double, dy As Double, a As Double, c As Double, s As Double
    Dim us As Double, vs As Double, umin As Double, umax As Double, vmin As Double, vmax As Double
    Dim du As Double, dv As Double, bArea As Double, bA As Double, bDu As Double, bDv As Double
    n = NPts(poly)
    have = False
    For i = 0 To n - 1
        i2 = (i + 1) Mod n
        dx = poly(i2)(0) - poly(i)(0)
        dy = poly(i2)(1) - poly(i)(1)
        If Hypot(dx, dy) >= EPS Then
            a = Atan2(dy, dx)
            c = Cos(a): s = Sin(a)
            For j = 0 To n - 1
                us = poly(j)(0) * c + poly(j)(1) * s
                vs = -poly(j)(0) * s + poly(j)(1) * c
                If j = 0 Then
                    umin = us: umax = us: vmin = vs: vmax = vs
                Else
                    If us < umin Then umin = us
                    If us > umax Then umax = us
                    If vs < vmin Then vmin = vs
                    If vs > vmax Then vmax = vs
                End If
            Next j
            du = umax - umin: dv = vmax - vmin
            If Not have Then
                have = True
                bArea = du * dv: bA = a: bDu = du: bDv = dv
            ElseIf du * dv < bArea Then
                bArea = du * dv: bA = a: bDu = du: bDv = dv
            End If
        End If
    Next i
    If Not have Then
        min_area_rect_axis = Array(0#, 0#, 0#)
        Exit Function
    End If
    If bDv > bDu Then
        bA = bA + PI_D / 2#
        du = bDv: bDv = bDu: bDu = du
    End If
    min_area_rect_axis = Array(Deg(bA), bDu, bDv)
End Function
