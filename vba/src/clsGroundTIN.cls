VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsGroundTIN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==========================================================================
'  Existing-ground TIN built from contours (design-file feet, world XY)
'  Port of Python class GroundTIN (lines 648-756).
'
'  Python triangulates with matplotlib (qhull). This class uses its own incremental
'  Delaunay triangulation (Bowyer-Watson cavity re-triangulation with a "ghost" vertex
'  for the outside of the convex hull, so the result covers the full convex hull like
'  qhull), spatially ordered insertion + visibility walk for point location.
'  Elevations outside the TIN hull fall back to a least-squares plane through all points.
' ==========================================================================
Option Explicit

Public Contours As Collection
Public Aoi As Variant
Public Source As String
Public NPts As Long
Public ZMin As Double
Public ZMax As Double
Public NTris As Long                 ' Python len(self.tris)

' Plane z = mPa * x + mPb * y + mPc
Private mPa As Double, mPb As Double, mPc As Double

Private xs() As Double, ys() As Double, zs() As Double

' Final triangle table (Python self.tris)
Private tXa() As Double, tYa() As Double, tXb() As Double, tYb() As Double
Private tXc() As Double, tYc() As Double, tDet() As Double
Private tA() As Double, tB() As Double, tC() As Double

' Grid (CSR form of Python self.grid)
Private gx0 As Double, gy0 As Double, mCell As Double
Private gNi As Long, gNj As Long
Private gStart() As Long, gList() As Long

' Delaunay work arrays (flattened: TV(3*t + k), TN(3*t + k) = neighbour opposite vertex k)
Private TV() As Long, TN() As Long, TAlive() As Boolean
Private nT As Long, capT As Long
Private freeT() As Long, nFree As Long
Private nxp() As Double, nyp() As Double
Private ghostV As Long
Private badStamp() As Long, goodStamp() As Long
Private startOf() As Long, endOf() As Long
Private lastTri As Long

Private Sub Class_Initialize()
    Set Contours = New Collection
    Aoi = Empty
End Sub

Public Sub Init(contoursIn As Collection, aoiIn As Variant, ByVal srcIn As String)
    Dim c As Variant, i As Long, k As Long, lb As Long, n As Long
    Dim dct As Object, key As String, idx As Long, q As Variant
    Dim rx As Double, ry As Double
    Set Contours = New Collection
    If Not contoursIn Is Nothing Then
        For i = 1 To contoursIn.Count
            c = contoursIn.Item(i)
            If modGeom.NPts(c) >= 2 Then Contours.Add c
        Next i
    End If
    Aoi = aoiIn
    Source = srcIn
    Set dct = CreateObject("Scripting.Dictionary")
    n = 0
    ReDim xs(0 To 1023): ReDim ys(0 To 1023): ReDim zs(0 To 1023)
    For i = 1 To Contours.Count
        c = Contours.Item(i)
        lb = LBound(c)
        For k = 0 To modGeom.NPts(c) - 1
            q = c(lb + k)
            rx = RoundN(q(0), 2): ry = RoundN(q(1), 2)
            key = CStr(rx) & "|" & CStr(ry)
            If dct.Exists(key) Then
                idx = dct.Item(key)
                zs(idx) = q(2)
            Else
                If n > UBound(xs) Then
                    ReDim Preserve xs(0 To 2 * n): ReDim Preserve ys(0 To 2 * n): ReDim Preserve zs(0 To 2 * n)
                End If
                dct.Add key, n
                xs(n) = rx: ys(n) = ry: zs(n) = q(2)
                n = n + 1
            End If
        Next k
    Next i
    If n < 3 Then
        Err.Raise vbObjectError + 1, "clsGroundTIN", "Need at least 3 distinct contour points to build a ground TIN."
    End If
    ReDim Preserve xs(0 To n - 1): ReDim Preserve ys(0 To n - 1): ReDim Preserve zs(0 To n - 1)
    NPts = n
    ZMin = zs(0): ZMax = zs(0)
    For i = 1 To n - 1
        If zs(i) < ZMin Then ZMin = zs(i)
        If zs(i) > ZMax Then ZMax = zs(i)
    Next i
    FitPlane
    Triangulate
    BuildGrid
End Sub

Private Sub FitPlane()
    Dim n As Double, mx As Double, my As Double, mz As Double, i As Long
    Dim sxx As Double, sxy As Double, syy As Double, sxz As Double, syz As Double
    Dim dx As Double, dy As Double, dz As Double, det As Double, a As Double, b As Double
    n = CDbl(NPts)
    For i = 0 To NPts - 1
        mx = mx + xs(i): my = my + ys(i): mz = mz + zs(i)
    Next i
    mx = mx / n: my = my / n: mz = mz / n
    For i = 0 To NPts - 1
        dx = xs(i) - mx: dy = ys(i) - my: dz = zs(i) - mz
        sxx = sxx + dx * dx
        sxy = sxy + dx * dy
        syy = syy + dy * dy
        sxz = sxz + dx * dz
        syz = syz + dy * dz
    Next i
    det = sxx * syy - sxy * sxy
    If Abs(det) < EPS Then
        a = 0#: b = 0#
    Else
        a = (sxz * syy - syz * sxy) / det
        b = (syz * sxx - sxz * sxy) / det
    End If
    mPa = a: mPb = b: mPc = mz - a * mx - b * my
End Sub

Public Function PlaneZ(ByVal x As Double, ByVal y As Double) As Double
    PlaneZ = mPa * x + mPb * y + mPc
End Function

' --------------------------------------------------------------------------
'  Delaunay triangulation
' --------------------------------------------------------------------------
Private Function Orient(ByVal a As Long, ByVal b As Long, ByVal c As Long) As Double
    ' > 0 when a, b, c are counter-clockwise (normalised coordinates)
    Orient = (nxp(b) - nxp(a)) * (nyp(c) - nyp(a)) - (nyp(b) - nyp(a)) * (nxp(c) - nxp(a))
End Function

Private Function InCircle(ByVal a As Long, ByVal b As Long, ByVal c As Long, ByVal pIdx As Long) As Double
    Dim adx As Double, ady As Double, bdx As Double, bdy As Double, cdx As Double, cdy As Double
    adx = nxp(a) - nxp(pIdx): ady = nyp(a) - nyp(pIdx)
    bdx = nxp(b) - nxp(pIdx): bdy = nyp(b) - nyp(pIdx)
    cdx = nxp(c) - nxp(pIdx): cdy = nyp(c) - nyp(pIdx)
    InCircle = (adx * adx + ady * ady) * (bdx * cdy - cdx * bdy) _
             - (bdx * bdx + bdy * bdy) * (adx * cdy - cdx * ady) _
             + (cdx * cdx + cdy * cdy) * (adx * bdy - bdx * ady)
End Function

' True when point pIdx conflicts with triangle t (inside its circumcircle; ghost rule outside the hull)
Private Function IsBad(ByVal t As Long, ByVal pIdx As Long) As Boolean
    Dim k As Long, a As Long, b As Long, o As Double
    Dim v0 As Long, v1 As Long, v2 As Long
    v0 = TV(3 * t): v1 = TV(3 * t + 1): v2 = TV(3 * t + 2)
    k = -1
    If v0 = ghostV Then
        k = 0
    ElseIf v1 = ghostV Then
        k = 1
    ElseIf v2 = ghostV Then
        k = 2
    End If
    If k < 0 Then
        IsBad = (InCircle(v0, v1, v2, pIdx) > 0#)
        Exit Function
    End If
    a = TV(3 * t + (k + 1) Mod 3)
    b = TV(3 * t + (k + 2) Mod 3)
    ' hull edge a -> b: interior on the right, outside on the left
    o = Orient(a, b, pIdx)
    If o > 1E-15 Then
        IsBad = True
    ElseIf o >= -1E-15 Then
        ' collinear with the hull edge: conflicts only when strictly between a and b
        IsBad = ((nxp(pIdx) - nxp(a)) * (nxp(b) - nxp(a)) + (nyp(pIdx) - nyp(a)) * (nyp(b) - nyp(a)) > 0#)
        If IsBad Then
            IsBad = ((nxp(pIdx) - nxp(b)) * (nxp(a) - nxp(b)) + (nyp(pIdx) - nyp(b)) * (nyp(a) - nyp(b)) > 0#)
        End If
    Else
        IsBad = False
    End If
End Function

Private Function IsGhostTri(ByVal t As Long) As Boolean
    IsGhostTri = (TV(3 * t) = ghostV Or TV(3 * t + 1) = ghostV Or TV(3 * t + 2) = ghostV)
End Function

Private Function NewTri() As Long
    Dim t As Long
    If nFree > 0 Then
        nFree = nFree - 1
        t = freeT(nFree)
    Else
        If nT >= capT Then
            capT = capT * 2
            ReDim Preserve TV(0 To 3 * capT - 1)
            ReDim Preserve TN(0 To 3 * capT - 1)
            ReDim Preserve TAlive(0 To capT - 1)
            ReDim Preserve badStamp(0 To capT - 1)
            ReDim Preserve goodStamp(0 To capT - 1)
        End If
        t = nT
        nT = nT + 1
    End If
    TAlive(t) = True
    badStamp(t) = -1
    goodStamp(t) = -1
    NewTri = t
End Function

Private Sub FreeTri(ByVal t As Long)
    TAlive(t) = False
    If nFree > UBound(freeT) Then ReDim Preserve freeT(0 To 2 * nFree + 16)
    freeT(nFree) = t
    nFree = nFree + 1
End Sub

Private Sub SetTri(ByVal t As Long, ByVal a As Long, ByVal b As Long, ByVal c As Long, _
                   ByVal na As Long, ByVal nb As Long, ByVal nc As Long)
    TV(3 * t) = a: TV(3 * t + 1) = b: TV(3 * t + 2) = c
    TN(3 * t) = na: TN(3 * t + 1) = nb: TN(3 * t + 2) = nc
End Sub

' Locate a triangle that conflicts with point pIdx (visibility walk, brute force fallback)
Private Function Locate(ByVal pIdx As Long) As Long
    Dim t As Long, k As Long, steps As Long, moved As Boolean, kk As Long, j As Long
    t = lastTri
    If t < 0 Then t = 0
    If Not TAlive(t) Then
        For j = 0 To nT - 1
            If TAlive(j) Then
                t = j
                Exit For
            End If
        Next j
    End If
    If IsGhostTri(t) Then
        For k = 0 To 2
            If TV(3 * t + k) = ghostV Then
                t = TN(3 * t + k)
                Exit For
            End If
        Next k
    End If
    steps = 0
    Do
        If IsGhostTri(t) Then
            If IsBad(t, pIdx) Then
                Locate = t
                Exit Function
            End If
            Exit Do
        End If
        moved = False
        For kk = 0 To 2
            k = (kk + steps) Mod 3
            If Orient(TV(3 * t + (k + 1) Mod 3), TV(3 * t + (k + 2) Mod 3), pIdx) < 0# Then
                t = TN(3 * t + k)
                moved = True
                Exit For
            End If
        Next kk
        If Not moved Then
            ' inside (or on the boundary of) a real triangle
            If IsBad(t, pIdx) Then
                Locate = t
                Exit Function
            End If
            Exit Do
        End If
        steps = steps + 1
        If steps > 4 * nT + 100 Then Exit Do
    Loop
    ' fallback: any conflicting triangle
    For j = 0 To nT - 1
        If TAlive(j) Then
            If IsBad(j, pIdx) Then
                Locate = j
                Exit Function
            End If
        End If
    Next j
    Locate = -1
End Function

Private Sub InsertPoint(ByVal pIdx As Long, ByVal stamp As Long)
    Dim t0 As Long, stk() As Long, nStk As Long, t As Long, k As Long, nb As Long, kk As Long
    Dim bu() As Long, bv() As Long, bo() As Long, bok() As Long, nBnd As Long
    Dim badL() As Long, nBad As Long, i As Long, nt_ As Long, newIds() As Long
    t0 = Locate(pIdx)
    If t0 < 0 Then Exit Sub
    ReDim stk(0 To 63): ReDim badL(0 To 63)
    ReDim bu(0 To 63): ReDim bv(0 To 63): ReDim bo(0 To 63): ReDim bok(0 To 63)
    badStamp(t0) = stamp
    stk(0) = t0: nStk = 1
    nBad = 0: nBnd = 0
    Do While nStk > 0
        nStk = nStk - 1
        t = stk(nStk)
        If nBad > UBound(badL) Then ReDim Preserve badL(0 To 2 * nBad)
        badL(nBad) = t: nBad = nBad + 1
        For k = 0 To 2
            nb = TN(3 * t + k)
            If badStamp(nb) <> stamp Then
                If goodStamp(nb) <> stamp Then
                    If IsBad(nb, pIdx) Then
                        badStamp(nb) = stamp
                        If nStk > UBound(stk) Then ReDim Preserve stk(0 To 2 * nStk)
                        stk(nStk) = nb: nStk = nStk + 1
                    Else
                        goodStamp(nb) = stamp
                    End If
                End If
                If badStamp(nb) <> stamp Then
                    ' cavity boundary edge (u, v) of t with outside neighbour nb
                    If nBnd > UBound(bu) Then
                        ReDim Preserve bu(0 To 2 * nBnd): ReDim Preserve bv(0 To 2 * nBnd)
                        ReDim Preserve bo(0 To 2 * nBnd): ReDim Preserve bok(0 To 2 * nBnd)
                    End If
                    bu(nBnd) = TV(3 * t + (k + 1) Mod 3)
                    bv(nBnd) = TV(3 * t + (k + 2) Mod 3)
                    bo(nBnd) = nb
                    bok(nBnd) = -1
                    For kk = 0 To 2
                        If TN(3 * nb + kk) = t Then
                            bok(nBnd) = kk
                            Exit For
                        End If
                    Next kk
                    nBnd = nBnd + 1
                End If
            End If
        Next k
    Loop
    For i = 0 To nBad - 1
        FreeTri badL(i)
    Next i
    ReDim newIds(0 To nBnd - 1)
    For i = 0 To nBnd - 1
        nt_ = NewTri()
        newIds(i) = nt_
        badStamp(nt_) = stamp      ' never re-tested for this point
        SetTri nt_, bu(i), bv(i), pIdx, -1, -1, bo(i)
        If bok(i) >= 0 Then TN(3 * bo(i) + bok(i)) = nt_
        startOf(bu(i)) = nt_
        endOf(bv(i)) = nt_
    Next i
    For i = 0 To nBnd - 1
        nt_ = newIds(i)
        TN(3 * nt_) = startOf(bv(i))      ' edge v -> p
        TN(3 * nt_ + 1) = endOf(bu(i))    ' edge p -> u
    Next i
    lastTri = newIds(0)
End Sub

Private Sub Triangulate()
    Dim n As Long, i As Long, j As Long, minX As Double, maxX As Double, minY As Double, maxY As Double
    Dim cx As Double, cy As Double, sc As Double, order() As Long, nOrd As Long
    Dim ia As Long, ib As Long, ic As Long, o As Double, tmp As Long
    Dim t0 As Long, t1 As Long, t2 As Long, t3 As Long, stamp As Long
    Dim nTr As Long, xa As Double, ya As Double, xb As Double, yb As Double, xc As Double, yc As Double
    Dim za As Double, zb As Double, zc As Double, det As Double, v0 As Long, v1 As Long, v2 As Long
    n = NPts
    NTris = 0
    minX = xs(0): maxX = xs(0): minY = ys(0): maxY = ys(0)
    For i = 1 To n - 1
        If xs(i) < minX Then minX = xs(i)
        If xs(i) > maxX Then maxX = xs(i)
        If ys(i) < minY Then minY = ys(i)
        If ys(i) > maxY Then maxY = ys(i)
    Next i
    cx = 0.5 * (minX + maxX): cy = 0.5 * (minY + maxY)
    sc = MaxD(maxX - minX, maxY - minY) * 0.5
    If sc < 0.000001 Then sc = 1#
    ReDim nxp(0 To n): ReDim nyp(0 To n)
    For i = 0 To n - 1
        nxp(i) = (xs(i) - cx) / sc
        nyp(i) = (ys(i) - cy) / sc
    Next i
    ghostV = n
    order = SpatialOrder(n)
    ' first two points + first point not collinear with them
    ia = order(0): ib = order(1): ic = -1
    For i = 2 To n - 1
        o = Orient(ia, ib, order(i))
        If Abs(o) > 0.000000000001 Then
            ic = i
            Exit For
        End If
    Next i
    If ic < 0 Then
        ReDim tXa(0 To 0)
        GoTo Done                      ' all points collinear: no triangles (plane fallback)
    End If
    tmp = order(ic)
    For j = ic To 3 Step -1
        order(j) = order(j - 1)
    Next j
    order(2) = tmp
    ic = order(2)
    If Orient(ia, ib, ic) < 0# Then
        tmp = ib: ib = ic: ic = tmp
    End If
    capT = 2 * n + 16
    ReDim TV(0 To 3 * capT - 1): ReDim TN(0 To 3 * capT - 1): ReDim TAlive(0 To capT - 1)
    ReDim badStamp(0 To capT - 1): ReDim goodStamp(0 To capT - 1)
    ReDim freeT(0 To 63): nFree = 0: nT = 0
    ReDim startOf(0 To n): ReDim endOf(0 To n)
    t0 = NewTri(): t1 = NewTri(): t2 = NewTri(): t3 = NewTri()
    SetTri t0, ia, ib, ic, t1, t2, t3
    SetTri t1, ic, ib, ghostV, t3, t2, t0
    SetTri t2, ia, ic, ghostV, t1, t3, t0
    SetTri t3, ib, ia, ghostV, t2, t1, t0
    lastTri = t0
    For i = 3 To n - 1
        stamp = i
        InsertPoint order(i), stamp
    Next i
    ' collect real triangles -> Python self.tris (skip |det| < 1e-8)
    ReDim tXa(0 To nT): ReDim tYa(0 To nT): ReDim tXb(0 To nT): ReDim tYb(0 To nT)
    ReDim tXc(0 To nT): ReDim tYc(0 To nT): ReDim tDet(0 To nT)
    ReDim tA(0 To nT): ReDim tB(0 To nT): ReDim tC(0 To nT)
    nTr = 0
    For i = 0 To nT - 1
        If TAlive(i) Then
            If Not IsGhostTri(i) Then
                v0 = TV(3 * i): v1 = TV(3 * i + 1): v2 = TV(3 * i + 2)
                xa = xs(v0): ya = ys(v0): za = zs(v0)
                xb = xs(v1): yb = ys(v1): zb = zs(v1)
                xc = xs(v2): yc = ys(v2): zc = zs(v2)
                det = (xb - xa) * (yc - ya) - (xc - xa) * (yb - ya)
                If Abs(det) >= 0.00000001 Then
                    tXa(nTr) = xa: tYa(nTr) = ya: tXb(nTr) = xb: tYb(nTr) = yb
                    tXc(nTr) = xc: tYc(nTr) = yc: tDet(nTr) = det
                    ' z = A x + B y + C over the triangle
                    tA(nTr) = ((zb - za) * (yc - ya) - (zc - za) * (yb - ya)) / det
                    tB(nTr) = ((xb - xa) * (zc - za) - (xc - xa) * (zb - za)) / det
                    tC(nTr) = za - tA(nTr) * xa - tB(nTr) * ya
                    nTr = nTr + 1
                End If
            End If
        End If
    Next i
    NTris = nTr
Done:
    Erase TV: Erase TN: Erase TAlive: Erase badStamp: Erase goodStamp
    Erase freeT: Erase startOf: Erase endOf: Erase nxp: Erase nyp
End Sub

' Snake-ordered grid cells (counting sort) -> insertion order with short walks
Private Function SpatialOrder(ByVal n As Long) As Long()
    Dim nc As Long, i As Long, ci As Long, cj As Long, cellId() As Long, cnt() As Long
    Dim outA() As Long, pos() As Long, nCells As Long, gx As Double, gy As Double
    nc = Fix(Sqr(n / 4#)) + 1
    nCells = nc * nc
    ReDim cellId(0 To n - 1): ReDim cnt(0 To nCells): ReDim pos(0 To nCells)
    For i = 0 To n - 1
        gx = (nxp(i) + 1#) * 0.5 * nc
        gy = (nyp(i) + 1#) * 0.5 * nc
        ci = Fix(gx): cj = Fix(gy)
        If ci < 0 Then ci = 0
        If ci > nc - 1 Then ci = nc - 1
        If cj < 0 Then cj = 0
        If cj > nc - 1 Then cj = nc - 1
        If (cj Mod 2) = 1 Then ci = nc - 1 - ci
        cellId(i) = cj * nc + ci
        cnt(cellId(i) + 1) = cnt(cellId(i) + 1) + 1
    Next i
    For i = 1 To nCells
        cnt(i) = cnt(i) + cnt(i - 1)
    Next i
    For i = 0 To nCells
        pos(i) = cnt(i)
    Next i
    ReDim outA(0 To n - 1)
    For i = 0 To n - 1
        outA(pos(cellId(i))) = i
        pos(cellId(i)) = pos(cellId(i)) + 1
    Next i
    SpatialOrder = outA
End Function

' --------------------------------------------------------------------------
'  Grid lookup (Python _build_grid / find)
' --------------------------------------------------------------------------
Private Function FloorIdx(ByVal v As Double) As Long
    FloorIdx = CLng(Int(v))
End Function

Private Sub BuildGrid()
    Dim i As Long, maxX As Double, maxY As Double, w_ As Double, h_ As Double
    Dim ti As Long, i0 As Long, i1 As Long, j0 As Long, j1 As Long, ii As Long, jj As Long
    Dim cnt() As Long, pos() As Long, nCells As Long, cid As Long, total As Long
    gx0 = xs(0): gy0 = ys(0): maxX = xs(0): maxY = ys(0)
    For i = 1 To NPts - 1
        If xs(i) < gx0 Then gx0 = xs(i)
        If ys(i) < gy0 Then gy0 = ys(i)
        If xs(i) > maxX Then maxX = xs(i)
        If ys(i) > maxY Then maxY = ys(i)
    Next i
    w_ = MaxD(maxX - gx0, 1#)
    h_ = MaxD(maxY - gy0, 1#)
    mCell = MaxD(Sqr(w_ * h_ / MaxD(CDbl(NTris), 1#)) * 2#, 1#)
    gNi = FloorIdx((maxX - gx0) / mCell) + 1
    gNj = FloorIdx((maxY - gy0) / mCell) + 1
    nCells = gNi * gNj
    ReDim cnt(0 To nCells): ReDim gStart(0 To nCells)
    For ti = 0 To NTris - 1
        TriCells ti, i0, i1, j0, j1
        For ii = i0 To i1
            For jj = j0 To j1
                cid = ii * gNj + jj
                cnt(cid + 1) = cnt(cid + 1) + 1
            Next jj
        Next ii
    Next ti
    For i = 1 To nCells
        cnt(i) = cnt(i) + cnt(i - 1)
    Next i
    total = cnt(nCells)
    ReDim pos(0 To nCells)
    For i = 0 To nCells
        gStart(i) = cnt(i)
        pos(i) = cnt(i)
    Next i
    If total > 0 Then ReDim gList(0 To total - 1) Else ReDim gList(0 To 0)
    For ti = 0 To NTris - 1
        TriCells ti, i0, i1, j0, j1
        For ii = i0 To i1
            For jj = j0 To j1
                cid = ii * gNj + jj
                gList(pos(cid)) = ti
                pos(cid) = pos(cid) + 1
            Next jj
        Next ii
    Next ti
End Sub

Private Sub TriCells(ByVal ti As Long, ByRef i0 As Long, ByRef i1 As Long, ByRef j0 As Long, ByRef j1 As Long)
    Dim mnx As Double, mxx As Double, mny As Double, mxy As Double
    mnx = MinD(MinD(tXa(ti), tXb(ti)), tXc(ti)): mxx = MaxD(MaxD(tXa(ti), tXb(ti)), tXc(ti))
    mny = MinD(MinD(tYa(ti), tYb(ti)), tYc(ti)): mxy = MaxD(MaxD(tYa(ti), tYb(ti)), tYc(ti))
    i0 = FloorIdx((mnx - gx0) / mCell): i1 = FloorIdx((mxx - gx0) / mCell)
    j0 = FloorIdx((mny - gy0) / mCell): j1 = FloorIdx((mxy - gy0) / mCell)
    If i0 < 0 Then i0 = 0
    If j0 < 0 Then j0 = 0
    If i1 > gNi - 1 Then i1 = gNi - 1
    If j1 > gNj - 1 Then j1 = gNj - 1
End Sub

' Python find(x, y): index of the containing triangle (0-based) or -1
Public Function FindTri(ByVal x As Double, ByVal y As Double) As Long
    Dim i As Long, j As Long, cid As Long, kk As Long, ti As Long
    Dim l1 As Double, l2 As Double, det As Double
    FindTri = -1
    If NTris = 0 Then Exit Function
    i = FloorIdx((x - gx0) / mCell)
    j = FloorIdx((y - gy0) / mCell)
    If i < 0 Or j < 0 Or i >= gNi Or j >= gNj Then Exit Function
    cid = i * gNj + j
    For kk = gStart(cid) To gStart(cid + 1) - 1
        ti = gList(kk)
        det = tDet(ti)
        l1 = ((tXb(ti) - x) * (tYc(ti) - y) - (tXc(ti) - x) * (tYb(ti) - y)) / det
        l2 = ((tXc(ti) - x) * (tYa(ti) - y) - (tXa(ti) - x) * (tYc(ti) - y)) / det
        If l1 >= -0.000000001 Then
            If l2 >= -0.000000001 Then
                If 1# - l1 - l2 >= -0.000000001 Then
                    FindTri = ti
                    Exit Function
                End If
            End If
        End If
    Next kk
End Function

Public Function Inside(ByVal x As Double, ByVal y As Double) As Boolean
    Inside = (FindTri(x, y) >= 0)
End Function

Public Function Z(ByVal x As Double, ByVal y As Double) As Double
    Dim ti As Long
    ti = FindTri(x, y)
    If ti >= 0 Then
        Z = tA(ti) * x + tB(ti) * y + tC(ti)
    Else
        Z = PlaneZ(x, y)
    End If
End Function
