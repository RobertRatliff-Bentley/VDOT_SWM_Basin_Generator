VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsBasinDesign"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==========================================================================
'  Basin design engine - port of Python class BasinDesign (lines 865-2075)
'
'  Local frame: +X = basin long axis toward the outlet / dam, +Y = left of flow,
'  Z = absolute elevation. Origin = centre of the basin floor footprint.
'  Python closures (offset_ring dist_fn / z_fn, bisect callbacks, sweep zfun) are replaced by
'  mode codes and private state (see bisectF / BisF and ZFun).
' ==========================================================================
Option Explicit

' ---- public attributes (Python names; Python D -> Dia)
Public P As Object                 ' Scripting.Dictionary of inputs (DEFAULTS overlaid with params)
Public R As Object                 ' Scripting.Dictionary of results
Public Checks As Collection        ' items Array(status, title, detail, ref)
Public Notes As Collection         ' strings
Public Tin As clsGroundTIN         ' Nothing = planar ground
Public R0 As Variant               ' filleted floor ring (0-based point array)
Public E As Variant                ' 0-based array of Long (edge_start of fillet_poly)
Public NV As Long
Public z_out As Double
Public z_top As Double
Public has_bench As Boolean
Public z_bench As Double
Public bench_in As Variant         ' Empty when no bench
Public bench_out As Variant        ' Empty when no bench
Public z_sp As Variant             ' Double, or Null (Python None) when no auxiliary spillway
Public es_geom As Variant          ' Empty or Array(c, d_e, n_e, B, m_es)
Public edge_es As Long             ' 2 = +Y side, 0 = -Y side (valid when es_geom is set)
Public wet As Boolean
Public R_top_in As Variant
Public crest_out As Variant
Public crest_cl As Variant
Public toe As Variant
Public fill_v As Variant           ' 0-based array of Boolean
Public has_berm As Boolean
Public ext_sp As Variant           ' point array, or Empty (Python None)
Public rin_g As Variant
Public grade_rings As Variant      ' 0-based array of rings
Public n_interior As Long
Public riser_x As Double
Public Circ As Boolean             ' Python self.circ (Std. SWM-DR circular riser)
Public RackSpec As Object          ' Python self.rack (TrashRackSpec dictionary) or Nothing
Public RiserLi As Double, RiserWi As Double, RiserT As Double
Public Dia As Double               ' Python self.D (barrel inside diameter, ft)
Public tw As Double
Public OD As Double
Public x_start As Double
Public x_end As Double
Public inv_out As Double
' Set before Init: plan rings only (R0, R_top_in, crest_out, toe); skips hydraulics/storage/checks.
' Used by the Dimensions-tab solver, which only measures ring bounding boxes.
Public GeomOnly As Boolean
' Set before Init: skip cut/fill volumes (trial designs for compliance fix suggestions).
Public Light As Boolean
' ---- private state
Private mC As Double, mS As Double
Private mX0 As Double, mY0 As Double, mZeg As Double, mGx As Double, mGy As Double, mTinOn As Boolean  ' zg() caches
Private mInvOutSet As Boolean
' bisect callback state
Private bsI As Long, bsSign As Double, bsMe As Double
Private dlP0 As Double, dlP1 As Double, dlP2 As Double, dlDx As Double, dlDy As Double, dlDz As Double
' build_parts shared state
Private mParts As Collection
Private mCtAnn As Variant, mCtAnnOk As Boolean   ' contour_annotation cache (reset by Init)
Private mGrade As clsMeshPart                     ' finished-grade mesh cache (reset by Init)
Private mCkM As Long, mCkNK As Long, mCkBucket() As Long, mCkX() As Double, mCkY() As Double, mCkNextK() As Long
Private mCkHead() As Long, mCkTail() As Long, mCeSeg() As Long, mCeEnd() As Long, mCeNext() As Long
Private mArN As Long, mArBN As Long                ' area() scalar caches of R0 / bench_out (reset by Init)
Private mArX() As Double, mArY() As Double, mArZ() As Double, mArBX() As Double, mArBY() As Double
Private bpX0 As Double, bpX1 As Double, bpY0 As Double, bpY1 As Double, bpZ0 As Double, bpZ1 As Double
Private bpT As Double, bpLo As Double, bpLi As Double, bpZc As Double, bpDo As Double
Private bpPa As Variant, bpU As Variant, bpV As Variant, bpW As Variant, bpLp As Double, bpRo As Double

Private Sub Class_Initialize()
    Set Checks = New Collection
    Set Notes = New Collection
    Set R = CreateObject("Scripting.Dictionary")
    z_sp = Null
    es_geom = Empty
    ext_sp = Empty
    bench_in = Empty
    bench_out = Empty
End Sub

' Python __init__(p, ground=None)
Public Sub Init(params As Object, ground As clsGroundTIN)
    mCtAnnOk = False
    Set mGrade = Nothing
    mArN = 0: mArBN = 0
    Dim k As Variant, a As Double
    Set P = DefaultParams()
    If Not params Is Nothing Then
        For Each k In params.Keys
            P.Item(k) = params.Item(k)
        Next k
    End If
    Set Checks = New Collection
    Set Notes = New Collection
    Set R = CreateObject("Scripting.Dictionary")
    Set Tin = Nothing
    If Not ground Is Nothing Then
        If StartsWith(PS("ground_src"), "Contours") Then Set Tin = ground
    End If
    a = Rad(PD("rotation"))
    mC = Cos(a): mS = Sin(a)
    mX0 = PD("x0"): mY0 = PD("y0")
    mZeg = PD("z_eg"): mGx = PD("gx"): mGy = PD("gy")
    mTinOn = Not (Tin Is Nothing)
    Compute
End Sub

' ---------------------------------------------------------------- small helpers
Private Function PD(ByVal key As String) As Double
    PD = CDbl(P.Item(key))
End Function

Private Function PB(ByVal key As String) As Boolean
    PB = CBool(P.Item(key))
End Function

Private Function PS(ByVal key As String) As String
    PS = CStr(P.Item(key))
End Function

Private Function RD(ByVal key As String) As Double
    RD = CDbl(R.Item(key))
End Function

Private Sub RPut(ByVal key As String, ByVal vv As Variant)
    R.Item(key) = vv
End Sub

Private Sub RPutObj(ByVal key As String, obj As Object)
    If R.Exists(key) Then R.Remove key
    R.Add key, obj
End Sub

Private Function StartsWith(ByVal s As String, ByVal pre As String) As Boolean
    StartsWith = (Left$(s, Len(pre)) = pre)
End Function

Private Function IntS(ByVal x As Double) As String
    ' Python "%d" % x
    IntS = CStr(Fix(x))
End Function

Private Function ZSp() As Double
    ZSp = CDbl(z_sp)
End Function

' ---------------------------------------------------------------- utils
Public Sub chk(ByVal status As String, ByVal title As String, ByVal detail As String, ByVal ref As String)
    Checks.Add Array(status, title, detail, ref)
End Sub

Public Function CountStatus(ByVal st As String) As Long
    Dim i As Long, cnt As Long, c As Variant
    For i = 1 To Checks.Count
        c = Checks.Item(i)
        If c(0) = st Then cnt = cnt + 1
    Next i
    CountStatus = cnt
End Function

Public Function to_world(ByVal x As Double, ByVal y As Double) As Variant
    to_world = Array(PD("x0") + x * mC - y * mS, PD("y0") + x * mS + y * mC)
End Function

Public Function to_local(ByVal wx As Double, ByVal wy As Double) As Variant
    Dim dx As Double, dy As Double
    dx = wx - PD("x0"): dy = wy - PD("y0")
    to_local = Array(dx * mC + dy * mS, -dx * mS + dy * mC)
End Function

' Index of the start vertex of the straight part of original edge e
' (0 = -Y side, 1 = outlet end, 2 = +Y side, 3 = inlet end).
Public Function ea(ByVal eIdx As Long) As Long
    ea = E(eIdx)
End Function

Public Function eb(ByVal eIdx As Long) As Long
    eb = (E(eIdx) + 1) Mod NV
End Function

Public Function emid(ring As Variant, ByVal eIdx As Long) As Variant
    emid = lerp3(ring(ea(eIdx)), ring(eb(eIdx)), 0.5)
End Function

Public Function zg(ByVal x As Double, ByVal y As Double) As Double
    ' = Tin.Z(to_world(x, y)) or the planar ground, using values cached by Init
    If mTinOn Then
        zg = Tin.Z(mX0 + x * mC - y * mS, mY0 + x * mS + y * mC)
        Exit Function
    End If
    zg = mZeg - mGx / 100# * x - mGy / 100# * y
End Function

' Horizontal interior ring (finished grade) at elevation z.
Public Function ring_in(ByVal zz As Double) As Variant
    Dim dd As Double
    If has_bench And zz > z_bench + 0.000001 Then
        dd = PD("m_in") * (zz - z_bench)
        ring_in = offset_ring(bench_out, dd, zz)
        Exit Function
    End If
    ring_in = offset_ring(R0, 0#, zz, True, PD("m_in"))
End Function

' = ring_in(z)(i)
Private Function RingInVertex(ByVal zz As Double, ByVal i As Long) As Variant
    Dim dd As Double
    If has_bench And zz > z_bench + 0.000001 Then
        dd = PD("m_in") * (zz - z_bench)
        RingInVertex = offset_ring_vertex(bench_out, i, dd, zz)
        Exit Function
    End If
    RingInVertex = offset_ring_vertex(R0, i, 0#, zz, True, PD("m_in"))
End Function

Public Function x_wet(ByVal zz As Double) As Double
    Dim s As Double
    s = PD("s_bot") / 100#
    If s < 0.000000001 Then
        If zz >= z_out Then x_wet = -1000000000# Else x_wet = 1000000000#
        Exit Function
    End If
    x_wet = PD("L") / 2# - (zz - z_out) / s
End Function

Public Function water_poly(ByVal zz As Double) As Variant
    If zz <= z_out + 0.000001 Then
        water_poly = Empty
        Exit Function
    End If
    water_poly = clip_halfplane_x(ring_in(MinD(zz, z_top)), x_wet(zz))
End Function

Public Function area(ByVal zz As Double) As Double
    ' = poly_area_xy(water_poly(zz)), evaluated on cached Double arrays with the exact same
    ' arithmetic as offset_ring / clip_halfplane_x (called hundreds of times per design).
    Dim zc As Double, slopeMode As Boolean, dist As Double, mSl As Double, n As Long, i As Long, i2 As Long
    Dim lpx() As Double, lpy() As Double, ldx() As Double, ldy() As Double, vx() As Double, vy() As Double
    Dim ax As Double, ay As Double, bx As Double, by_ As Double, dx As Double, dy As Double, ln As Double
    Dim ux As Double, uy As Double, nx As Double, ny As Double, da As Double, db As Double
    Dim qx As Double, qy As Double, ip As Long, den As Double, t As Double, xw As Double
    Dim cx() As Double, cy() As Double, cnt As Long, cin As Boolean, nin As Boolean, a As Double
    area = 0#
    If zz <= z_out + 0.000001 Then Exit Function
    zc = MinD(zz, z_top)
    If mArN = 0 Then AreaCache
    mSl = PD("m_in")
    If has_bench And zc > z_bench + 0.000001 Then
        slopeMode = False
        dist = mSl * (zc - z_bench)
        n = mArBN
    Else
        slopeMode = True
        n = mArN
    End If
    If n = 0 Then Exit Function
    ReDim lpx(0 To n - 1): ReDim lpy(0 To n - 1): ReDim ldx(0 To n - 1): ReDim ldy(0 To n - 1)
    For i = 0 To n - 1
        i2 = (i + 1) Mod n
        If slopeMode Then
            ax = mArX(i): ay = mArY(i): bx = mArX(i2): by_ = mArY(i2)
        Else
            ax = mArBX(i): ay = mArBY(i): bx = mArBX(i2): by_ = mArBY(i2)
        End If
        dx = bx - ax: dy = by_ - ay
        ln = Hypot(dx, dy)
        ux = dx / ln: uy = dy / ln
        nx = uy: ny = -ux
        If slopeMode Then
            da = mSl * (zc - mArZ(i))
            db = mSl * (zc - mArZ(i2))
        Else
            da = dist: db = dist
        End If
        lpx(i) = ax + nx * da: lpy(i) = ay + ny * da
        qx = bx + nx * db: qy = by_ + ny * db
        ldx(i) = qx - lpx(i): ldy(i) = qy - lpy(i)
    Next i
    ReDim vx(0 To n - 1): ReDim vy(0 To n - 1)
    For i = 0 To n - 1
        ip = (i - 1 + n) Mod n
        den = ldx(ip) * ldy(i) - ldy(ip) * ldx(i)
        If Abs(den) < 0.000000000001 Then
            vx(i) = lpx(i): vy(i) = lpy(i)
        Else
            t = ((lpx(i) - lpx(ip)) * ldy(i) - (lpy(i) - lpy(ip)) * ldx(i)) / den
            vx(i) = lpx(ip) + t * ldx(ip): vy(i) = lpy(ip) + t * ldy(ip)
        End If
    Next i
    ' clip to x >= x_wet(zz)
    xw = x_wet(zz)
    ReDim cx(0 To 2 * n): ReDim cy(0 To 2 * n)
    cnt = 0
    For i = 0 To n - 1
        i2 = (i + 1) Mod n
        cin = (vx(i) >= xw): nin = (vx(i2) >= xw)
        If cin Then
            cx(cnt) = vx(i): cy(cnt) = vy(i): cnt = cnt + 1
        End If
        If cin <> nin Then
            ' every intermediate stored to a Double, matching the Variant math of clip_halfplane_x / lerp3
            qx = xw - vx(i): qy = vx(i2) - vx(i): t = qx / qy
            qx = qy * t: cx(cnt) = vx(i) + qx
            qy = vy(i2) - vy(i): qy = qy * t: cy(cnt) = vy(i) + qy
            cnt = cnt + 1
        End If
    Next i
    If cnt < 3 Then Exit Function
    a = 0#
    For i = 0 To cnt - 1
        i2 = (i + 1) Mod cnt
        a = a + (cx(i) * cy(i2) - cx(i2) * cy(i))
    Next i
    area = Abs(a) * 0.5
End Function

Private Sub AreaCache()
    Dim i As Long
    mArN = modGeom.NPts(R0)
    If mArN > 0 Then
        ReDim mArX(0 To mArN - 1): ReDim mArY(0 To mArN - 1): ReDim mArZ(0 To mArN - 1)
        For i = 0 To mArN - 1
            mArX(i) = R0(i)(0): mArY(i) = R0(i)(1): mArZ(i) = R0(i)(2)
        Next i
    End If
    mArBN = 0
    If has_bench Then mArBN = modGeom.NPts(bench_out)
    If mArBN > 0 Then
        ReDim mArBX(0 To mArBN - 1): ReDim mArBY(0 To mArBN - 1)
        For i = 0 To mArBN - 1
            mArBX(i) = bench_out(i)(0): mArBY(i) = bench_out(i)(1)
        Next i
    End If
End Sub

Public Function volume_between(ByVal z1 As Double, ByVal z2 As Double, Optional ByVal dz As Double = 0.05) As Double
    Dim n As Long, hh As Double, v As Double, a_prev As Double, a_cur As Double, k As Long
    If z2 <= z1 Then
        volume_between = 0#
        Exit Function
    End If
    n = CLng(MaxD(2#, Fix(Ceil((z2 - z1) / dz))))
    hh = (z2 - z1) / n
    v = 0#
    a_prev = area(z1)
    For k = 1 To n
        a_cur = area(z1 + k * hh)
        v = v + 0.5 * (a_prev + a_cur) * hh
        a_prev = a_cur
    Next k
    volume_between = v
End Function

' Elevation of the emergency spillway channel surface (1e9 where no notch).
Public Function z_ch(ByVal x As Double, ByVal y As Double) As Double
    Dim c As Variant, d_e As Variant, n_e As Variant, bB As Double, m As Double, lat As Double
    If IsEmpty(es_geom) Then
        z_ch = 1000000000#
        Exit Function
    End If
    c = es_geom(0): d_e = es_geom(1): n_e = es_geom(2): bB = es_geom(3): m = es_geom(4)
    If x * n_e(0) + y * n_e(1) <= 0# Then
        z_ch = 1000000000#
        Exit Function
    End If
    lat = Abs((x - c(0)) * d_e(0) + (y - c(1)) * d_e(1))
    z_ch = ZSp() + MaxD(0#, lat - bB / 2#) / m
End Function

' ---------------------------------------------------------------- bisect (Python module function)
Private Function BisF(ByVal mode As Long, ByVal xv As Double) As Double
    Dim q As Variant
    Select Case mode
        Case 1      ' toe: f(delta)
            q = offset_ring_vertex(crest_out, bsI, xv, 0#)
            BisF = (z_top + bsSign * xv / bsMe) - zg(q(0), q(1))
        Case 2      ' interior ring at existing ground: fi(z)
            q = RingInVertex(xv, bsI)
            BisF = xv - zg(q(0), q(1))
        Case 3      ' daylight: f(t)
            BisF = dlP2 + xv * dlDz - zg(dlP0 + xv * dlDx, dlP1 + xv * dlDy)
    End Select
End Function

Private Function bisectF(ByVal mode As Long, ByVal lo As Double, ByVal hi As Double, Optional ByVal it As Long = 60) As Double
    Dim flo As Double, md As Double, fm As Double, k As Long
    flo = BisF(mode, lo)
    For k = 1 To it
        md = 0.5 * (lo + hi)
        fm = BisF(mode, md)
        If (fm > 0#) = (flo > 0#) Then
            lo = md: flo = fm
        Else
            hi = md
        End If
    Next k
    bisectF = 0.5 * (lo + hi)
End Function

' -------------------------------------------------------------- compute
Private Sub Compute()
    Dim bL As Double, bW As Double, w_in As Double, s As Double, z_inl As Double
    Dim fr As Variant, fb_req As Double, z_top_auto As Double, zb As Double
    Dim i As Long, m_e As Double, z0 As Double, isFill As Boolean, sgnV As Double
    Dim hi As Double, f0pos As Boolean, dlt As Double, q As Variant
    Dim toeA() As Variant, fv() As Variant, extA() As Variant, rinA() As Variant
    Dim dd As Double, zlo As Double, zz As Double, prof As Collection
    Dim t As Double, lo As Double, wo As Double, x_toe As Double, Lh As Double
    Dim eSide As Long, aPt As Variant, bPt2 As Variant, d_e As Variant, n_e As Variant, mp As Variant
    Dim off As Double, c As Variant, hh As Double, q_req_full As Double, q_req As Double
    Dim L_req As Double, bB As Double

    bL = PD("L"): bW = PD("W")
    w_in = bW * PD("inlet_ratio")
    s = PD("s_bot") / 100#
    z_out = PD("z_bot")
    z_inl = z_out + s * bL
    fr = fillet_poly(Array(P3(-bL / 2, -w_in / 2, z_inl), P3(bL / 2, -bW / 2, z_out), _
                           P3(bL / 2, bW / 2, z_out), P3(-bL / 2, w_in / 2, z_inl)), _
                     MaxD(0#, PD("corner_r")), CLng(Fix(PD("corner_seg"))), z_out, s, bL / 2#)
    R0 = fr(0)
    E = fr(1)
    RPut "corner_r", fr(2)
    NV = modGeom.NPts(R0)
    RPut "z_inlet_floor", z_inl
    wet = StartsWith(PS("basin_type"), "Wet")

    ' ---- top of embankment (freeboard)
    If PB("es") Then fb_req = PD("fb_es") Else fb_req = PD("fb_noes")
    z_top_auto = Ceil((PD("z_100") + fb_req) * 10# - 0.000001) / 10#
    If PD("z_top_override") > 0 Then z_top = PD("z_top_override") Else z_top = z_top_auto
    RPut "fb_req", fb_req
    RPut "z_top", z_top

    ' ---- safety bench
    has_bench = False
    If PB("bench") Then
        If z_inl < PD("z_bench") Then
            If PD("z_bench") < z_top Then has_bench = True
        End If
    End If
    z_bench = PD("z_bench")
    If has_bench Then
        zb = z_bench
        bench_in = offset_ring(R0, 0#, zb, True, PD("m_in"))
        bench_out = offset_ring(bench_in, PD("bench_w"), zb)
    End If
    mArN = 0: mArBN = 0

    ' ---- emergency spillway crest
    If PB("es") Then
        If PD("z_es_override") > 0 Then z_sp = PD("z_es_override") Else z_sp = RoundN(PD("z_des") + 1#, 2)
    Else
        z_sp = Null
    End If
    RPut "z_sp", z_sp

    ' ---- interior rings
    R_top_in = ring_in(z_top)
    crest_out = offset_ring(R_top_in, PD("top_w"), z_top)
    crest_cl = offset_ring(R_top_in, PD("top_w") / 2, z_top)

    ' ---- catch (toe / daylight) ring, per vertex
    m_e = PD("m_ex")
    ReDim toeA(0 To NV - 1)
    ReDim fv(0 To NV - 1)
    For i = 0 To NV - 1
        z0 = zg(crest_out(i)(0), crest_out(i)(1))
        isFill = (z0 < z_top)
        fv(i) = isFill
        If isFill Then sgnV = -1# Else sgnV = 1#
        bsI = i: bsSign = sgnV: bsMe = m_e
        hi = 5#
        Do While hi < 5000
            f0pos = (BisF(1, 0#) > 0#)
            If (BisF(1, hi) > 0#) <> f0pos Then Exit Do
            hi = hi * 2#
        Loop
        If hi < 5000 Then dlt = bisectF(1, 0#, hi) Else dlt = 0#
        q = offset_ring_vertex(crest_out, i, dlt, 0#)
        toeA(i) = P3(q(0), q(1), z_top + sgnV * dlt / m_e)
    Next i
    toe = toeA
    If GeomOnly Then Exit Sub
    fill_v = fv
    has_berm = False
    For i = 0 To NV - 1
        If fv(i) Then has_berm = True
    Next i

    ' spillway exterior ring (fill vertices only)
    If Not IsNull(z_sp) Then
        ReDim extA(0 To NV - 1)
        For i = 0 To NV - 1
            If fv(i) And toeA(i)(2) < ZSp() And ZSp() < z_top Then
                dd = m_e * (z_top - ZSp())
                extA(i) = offset_ring_vertex(crest_out, i, dd, ZSp())
            Else
                extA(i) = crest_out(i)
            End If
        Next i
        ext_sp = extA
    Else
        ext_sp = Empty
    End If

    ' ---- interior ring at existing ground (per vertex)
    ReDim rinA(0 To NV - 1)
    For i = 0 To NV - 1
        zlo = R0(i)(2)
        bsI = i
        If BisF(2, z_top) <= 0 Then
            rinA(i) = R_top_in(i)
        ElseIf BisF(2, zlo) >= 0 Then
            rinA(i) = R0(i)
        Else
            zz = bisectF(2, zlo, z_top)
            q = RingInVertex(zz, i)
            rinA(i) = P3(q(0), q(1), zz)
        End If
    Next i
    rin_g = rinA

    ' ---- interior profile (finished grade)
    Set prof = New Collection
    prof.Add R0
    If has_bench Then
        prof.Add bench_in
        prof.Add bench_out
    End If
    If Not IsNull(z_sp) Then
        If has_bench Then
            zlo = z_bench
        Else
            zlo = R0(0)(2)
            For i = 1 To NV - 1
                If R0(i)(2) > zlo Then zlo = R0(i)(2)
            Next i
        End If
        If zlo < ZSp() And ZSp() < z_top Then prof.Add ring_in(ZSp())
    End If
    prof.Add R_top_in
    n_interior = prof.Count
    prof.Add crest_out
    If Not IsEmpty(ext_sp) Then prof.Add ext_sp
    prof.Add toe
    grade_rings = ColToArr(prof)

    ' ---- riser & barrel
    Circ = StartsWith(PS("riser_shape"), "Circ")
    If Circ Then
        Set RackSpec = TrashRackSpec(PS("riser_id"), PS("rack_mat"))
        RiserLi = RackSpec.Item("id") / 12#: RiserWi = RiserLi
        RiserT = (RackSpec.Item("od") - RackSpec.Item("id")) / 24#
    Else
        Set RackSpec = Nothing
        RiserLi = PD("riser_li"): RiserWi = PD("riser_wi"): RiserT = PD("riser_t")
    End If
    t = RiserT
    lo = RiserLi + 2 * t: wo = RiserWi + 2 * t
    riser_x = bL / 2# - lo / 2# - 2#
    RPut "riser_outer", Array(lo, wo)
    Dia = PD("barrel_d_in") / 12#
    tw = (PD("barrel_d_in") / 12# + 1#) / 12#          ' ASTM C76 Wall B: t(in) = D(ft) + 1
    OD = Dia + 2 * tw
    x_start = riser_x + RiserLi / 2#
    x_toe = emid(toe, 1)(0)
    x_end = MaxD(x_toe + 3#, emid(crest_out, 1)(0) + 3#)
    Lh = x_end - x_start
    inv_out = PD("inv_in") - PD("barrel_s") / 100# * Lh
    mInvOutSet = True
    RPut "barrel_L", Hypot(Lh, PD("inv_in") - inv_out)
    RPut "inv_out", inv_out
    RPut "zg_outlet", zg(x_end, 0#)

    ' ---- emergency spillway geometry
    es_geom = Empty
    If PB("es") Then
        If StartsWith(PS("es_side"), "+") Then eSide = 2 Else eSide = 0
        aPt = crest_cl(ea(eSide)): bPt2 = crest_cl(eb(eSide))
        d_e = v_unit(P3(bPt2(0) - aPt(0), bPt2(1) - aPt(1), 0#))
        n_e = P3(d_e(1), -d_e(0), 0#)
        mp = lerp3(aPt, bPt2, 0.5)
        If eSide = 2 Then off = PD("es_offset") * (-1#) Else off = PD("es_offset") * 1#   ' +offset = toward outlet (+X)
        c = P3(mp(0) + d_e(0) * off, mp(1) + d_e(1) * off, ZSp())
        hh = PD("z_100") - ZSp()
        q_req_full = PD("q100")
        edge_es = eSide
        RPut "es_h", hh
        RPut "es_edge_len", v_len(v_sub(bPt2, aPt))
        RPut "es_c", c
        PrincipalCapacity
        If PB("es_full_q100") Then q_req = q_req_full Else q_req = MaxD(0#, q_req_full - RD("Qp"))
        If hh > 0.05 Then
            L_req = q_req / (2.6 * hh ^ 1.5)
        Else
            L_req = INF_D
        End If
        RPut "es_L_req", L_req
        If PD("es_w_override") > 0 Then
            bB = PD("es_w_override")
        ElseIf L_req < INF_D Then
            bB = MaxD(PD("es_min_w"), Ceil(L_req))
        Else
            bB = PD("es_min_w")
        End If
        RPut "es_B", bB
        RPut "Qes", 2.6 * bB * MaxD(hh, 0#) ^ 1.5
        es_geom = Array(c, d_e, n_e, bB, PD("m_es"))
    Else
        PrincipalCapacity
    End If

    ' ---- hydraulics / storage
    StageStorage
    Drawdown
    Seepage
    Forebay
    If Not Light Then Volumes
    Buoyancy
    DoChecks
End Sub

' ------------------------------------------------------- hydraulics
Private Sub PrincipalCapacity()
    Dim h_w As Double, Pw As Double, Qw As Double, A_top As Double, Qo As Double
    Dim Db As Double, Ab As Double, L_b As Double, n As Double, Kp As Double, inv_o As Double
    Dim Hb As Double, Qb As Double
    h_w = MaxD(0#, PD("z_100") - PD("z_riser"))
    If Circ Then
        Pw = PI_D * RiserLi
        A_top = PI_D * RiserLi * RiserLi / 4#
    Else
        Pw = 2# * (RiserLi + RiserWi)
        A_top = RiserLi * RiserWi
    End If
    Qw = 3# * Pw * h_w ^ 1.5                                    ' sharp-crested weir, C = 3.0
    If h_w > 0 Then Qo = 0.6 * A_top * Sqr(2 * G_ACC * h_w) Else Qo = 0#   ' riser top as orifice
    Db = PD("barrel_d_in") / 12#
    Ab = PI_D * Db * Db / 4#
    If R.Exists("barrel_L") Then L_b = RD("barrel_L") Else L_b = 60#
    n = 0.013
    Kp = 5087# * n * n / (PD("barrel_d_in") ^ (4# / 3#))
    If mInvOutSet Then inv_o = inv_out Else inv_o = PD("inv_in") - PD("barrel_s") / 100# * 50#
    Hb = MaxD(0#, PD("z_100") - (inv_o + Db / 2#))
    If Hb > 0 Then Qb = Ab * Sqr(2 * G_ACC * Hb / (1# + 0.5 + 1# + Kp * L_b)) Else Qb = 0#   ' Ke=0.5, Kb=1.0
    RPut "Qp_weir", Qw
    RPut "Qp_orif", Qo
    RPut "Qp_barrel", Qb
    RPut "Qp", MinD(MinD(Qw, Qo), Qb)
End Sub

Private Function VFrom0(ByVal zz As Double) As Double
    VFrom0 = volume_between(z_out, zz)
End Function

Private Sub StageStorage()
    Dim z0 As Double, zz As Double, k As Long, vals() As Double, n As Long, i As Long
    Dim uniq() As Double, nu As Long, vol As Double, prevZ As Double, rows As Collection
    Dim vPool As Double
    z0 = z_out
    zz = Floor(z0 * 2) / 2#
    If zz < z0 Then zz = zz + 0.5
    ReDim vals(0 To 205)
    n = 0
    vals(n) = RoundN(z0, 3): n = n + 1
    For k = 0 To 199
        If zz + 0.5 * k <= z_top + 0.000001 Then
            vals(n) = RoundN(zz + 0.5 * k, 3): n = n + 1
        End If
    Next k
    vals(n) = PD("z_wq"): n = n + 1
    vals(n) = PD("z_des"): n = n + 1
    vals(n) = PD("z_100"): n = n + 1
    vals(n) = z_top: n = n + 1
    SortDoubles vals, n
    ReDim uniq(0 To n - 1)
    nu = 0
    For i = 0 To n - 1
        If nu = 0 Then
            uniq(nu) = vals(i): nu = nu + 1
        ElseIf vals(i) <> uniq(nu - 1) Then
            uniq(nu) = vals(i): nu = nu + 1
        End If
    Next i
    Set rows = New Collection
    vol = 0#: prevZ = z0
    For i = 0 To nu - 1
        If uniq(i) >= z0 Then
            vol = vol + volume_between(prevZ, uniq(i))
            prevZ = uniq(i)
            rows.Add Array(uniq(i), area(uniq(i)), vol)
        End If
    Next i
    RPutObj "stage_storage", rows
    If wet Then vPool = VFrom0(PD("z_pool")) Else vPool = 0#
    RPut "V_wq", VFrom0(PD("z_wq")) - vPool
    RPut "V_des", VFrom0(PD("z_des")) - vPool
    RPut "V_100", VFrom0(PD("z_100")) - vPool
    RPut "V_pool", vPool
End Sub

Private Sub Drawdown()
    Dim dOr As Double, Ao As Double, z_inv As Double, zc As Double, zz As Double, t As Double
    Dim dz As Double, zm As Double, Q As Double
    dOr = PD("wq_orifice_in") / 12#
    Ao = PI_D * dOr * dOr / 4#
    If wet Then z_inv = PD("z_pool") Else z_inv = z_out
    zc = z_inv + dOr / 2#
    zz = PD("z_wq"): t = 0#
    dz = 0.02
    Do While zz > zc + dz And Ao > 0
        zm = zz - dz / 2
        Q = 0.6 * Ao * Sqr(2 * G_ACC * (zm - zc))
        t = t + area(zm) * dz / Q
        zz = zz - dz
    Loop
    RPut "drawdown_hr", t / 3600#
    RPut "orifice_inv", z_inv
End Sub

Private Sub Seepage()
    Dim y As Double, s As Double, Ls As Double, n_req As Long
    y = MaxD(0#, PD("z_100") - PD("inv_in"))
    s = PD("barrel_s") / 100#
    If s < 0.25 Then Ls = y * (PD("m_in") + 4#) * (1# + s / (0.25 - s)) Else Ls = 0#
    RPut "Ls", Ls
    If PD("collar_p") > 0 Then n_req = CLng(Fix(Ceil(0.15 * Ls / (2# * PD("collar_p"))))) Else n_req = 99
    If n_req < 1 Then n_req = 1
    RPut "n_collars_req", n_req
    If PD("n_collars") > 0 Then RPut "n_collars", P.Item("n_collars") Else RPut "n_collars", n_req
End Sub

Private Sub Forebay()
    Dim target As Double, w_in As Double, hh As Double, Lf As Double, x_f As Double, w_f As Double
    RPut "fb_on", PB("forebay")
    If Not PB("forebay") Then Exit Sub
    target = 0.1 * MaxD(RD("V_des"), 0#)
    w_in = PD("W") * PD("inlet_ratio")
    hh = PD("fb_berm_h")
    Lf = target / MaxD(w_in * hh, 1#)
    Lf = MinD(MaxD(Lf, 10#), PD("L") / 3#)
    x_f = -PD("L") / 2# + Lf
    w_f = w_in + (PD("W") - w_in) * (Lf / PD("L"))
    RPut "fb_L", Lf
    RPut "fb_x", x_f
    RPut "fb_V", Lf * 0.5 * (w_in + w_f) * hh
    RPut "fb_target", target
End Sub

' Cut / fill by integrating the finished grade surface against existing ground.
Private Sub Volumes()
    Dim cut As Double, fil As Double, part As clsMeshPart, fi As Long, fc_ As Variant, fv As Variant
    Dim k As Long, nf As Long, h0 As Double, h1 As Double, h2 As Double, ar As Double
    Dim q0 As Variant, q1 As Variant, q2 As Variant, pos As Double, neg As Double
    Set part = GradeMesh()
    For Each fv In part.Faces
        fc_ = fv
        nf = modGeom.NPts(fc_)
        For k = 1 To nf - 2
            q0 = fc_(0): q1 = fc_(k): q2 = fc_(k + 1)
            h0 = q0(2) - zg(q0(0), q0(1))
            h1 = q1(2) - zg(q1(0), q1(1))
            h2 = q2(2) - zg(q2(0), q2(1))
            ar = 0.5 * Abs((q1(0) - q0(0)) * (q2(1) - q0(1)) - _
                           (q2(0) - q0(0)) * (q1(1) - q0(1)))
            If ar >= 0.000000001 Then
                pos = TriPosIntegral(h0, h1, h2)
                neg = TriPosIntegral(-h0, -h1, -h2)
                fil = fil + ar * pos
                cut = cut + ar * neg
            End If
        Next k
    Next fv
    RPut "fill_cy", fil / 27#
    RPut "cut_cy", cut / 27#
End Sub

' Mean of max(h,0) over a triangle with linear h at vertices.
Private Function TriPosIntegral(ByVal ha As Double, ByVal hb As Double, ByVal hc As Double) As Double
    Dim s0 As Double, s1 As Double, s2 As Double, tmp As Double, hp As Double, hn As Double, neg As Double
    s0 = ha: s1 = hb: s2 = hc
    If s1 < s0 Then tmp = s0: s0 = s1: s1 = tmp
    If s2 < s1 Then tmp = s1: s1 = s2: s2 = tmp
    If s1 < s0 Then tmp = s0: s0 = s1: s1 = tmp
    If s0 >= 0 Then
        TriPosIntegral = (s0 + s1 + s2) / 3#
        Exit Function
    End If
    If s2 <= 0 Then
        TriPosIntegral = 0#
        Exit Function
    End If
    If s1 <= 0 Then       ' one positive vertex
        hp = s2
        TriPosIntegral = hp ^ 3 / (3# * (hp - s0) * (hp - s1))
        Exit Function
    End If
    hn = s0               ' one negative vertex -> total minus negative piece
    neg = (-hn) ^ 3 / (3# * (s1 - hn) * (s2 - hn))
    TriPosIntegral = (s0 + s1 + s2) / 3# + neg
End Function

Private Sub Buoyancy()
    Dim t As Double, ro_ As Variant, lo As Double, wo As Double, bl_ As Double, bw_ As Double
    Dim h_wall As Double, v_walls As Double, v_base As Double, wgt As Double, h_sub As Double, uplift As Double
    Dim fA As Double
    t = RiserT
    ro_ = R.Item("riser_outer")
    lo = ro_(0): wo = ro_(1)
    bl_ = lo + 2 * PD("base_proj"): bw_ = wo + 2 * PD("base_proj")
    h_wall = PD("z_riser") - PD("inv_in")
    If Circ Then fA = PI_D / 4# Else fA = 1#
    v_walls = fA * (lo * wo - RiserLi * RiserWi) * h_wall
    v_base = bl_ * bw_ * PD("base_t")
    wgt = 150# * (v_walls + v_base)
    h_sub = MaxD(0#, MinD(PD("z_100"), PD("z_riser")) - PD("inv_in"))
    uplift = 62.4 * (fA * lo * wo * h_sub + v_base)
    If uplift > 0 Then RPut "buoy_fs", wgt / uplift Else RPut "buoy_fs", 99#
End Sub

' ------------------------------------------------------- compliance
Private Sub DoChecks()
    ChecksGround
    ChecksGeometry
    ChecksEmbankment
    ChecksSpillway
    ChecksOutlet
End Sub

Private Function IIfS(ByVal cond As Boolean, ByVal a As String, ByVal b As String) As String
    If cond Then IIfS = a Else IIfS = b
End Function

' Python %g for the trash-rack inch dimensions
Private Function GN(ByVal x As Double) As String
    GN = Replace(CStr(x), ",", ".")
End Function

' Trash-rack description: long = check detail, short = summary row
Private Function RackDesc(ByVal longForm As Boolean) As String
    Dim s As String, rk As Object
    Set rk = RackSpec
    s = "A " & GN(rk.Item("A")) & """, B " & GN(rk.Item("B")) & """, C " & GN(rk.Item("C")) & _
        """, D " & GN(rk.Item("D")) & """, E " & GN(rk.Item("E")) & """"
    If longForm Then
        s = rk.Item("mat") & " rack on " & GN(rk.Item("id")) & """ I.D. / " & GN(rk.Item("od")) & """ O.D. riser: " & s
        If rk.Item("wt") > 0 Then s = s & ", approx. " & GN(rk.Item("wt")) & " lb"
    Else
        s = rk.Item("mat") & ": " & s
        If rk.Item("wt") > 0 Then s = s & ", " & GN(rk.Item("wt")) & " lb"
    End If
    RackDesc = s
End Function

Private Sub ChecksGround()
    Dim tinSrc As String, fp() As Variant, i As Long, nFp As Long, outTin As Long, outAoi As Long
    Dim hasAoi As Boolean, wp As Variant
    If Not Tin Is Nothing Then
        If Len(Tin.Source) > 0 Then tinSrc = " (" & Tin.Source & ")" Else tinSrc = ""
        chk ST_INFO, "Existing ground source", _
            "TIN from " & IntS(Tin.Contours.Count) & " contour(s), " & IntS(Tin.NPts) & " points, El. " & _
            F(Tin.ZMin, 2) & " - " & F(Tin.ZMax, 2) & tinSrc, "Contours read from design file"
        nFp = NV + 1
        ReDim fp(0 To nFp - 1)
        For i = 0 To NV - 1
            fp(i) = to_world(toe(i)(0), toe(i)(1))
        Next i
        fp(NV) = to_world(x_end, 0#)
        outTin = 0
        For i = 0 To nFp - 1
            wp = fp(i)
            If Not Tin.Inside(wp(0), wp(1)) Then outTin = outTin + 1
        Next i
        outAoi = 0
        hasAoi = (modGeom.NPts(Tin.Aoi) > 0)
        If hasAoi Then
            For i = 0 To nFp - 1
                wp = fp(i)
                If Not point_in_poly(wp(0), wp(1), Tin.Aoi) Then outAoi = outAoi + 1
            Next i
        End If
        If outTin > 0 Then
            chk ST_WARN, "Ground coverage", _
                IntS(outTin) & " of " & IntS(nFp) & " catch/outlet points fall outside the contour TIN; ground there is " & _
                "extrapolated from a best-fit plane. Enlarge the AOI buffer or move the basin.", "Survey coverage"
        ElseIf outAoi > 0 Then
            chk ST_WARN, "Area of interest", _
                IntS(outAoi) & " of " & IntS(nFp) & " catch/outlet points lie outside the picked AOI shape.", "Site layout"
        Else
            chk ST_PASS, "Ground coverage", "Full grading footprint lies inside the contour TIN" & _
                IIfS(hasAoi, " and AOI shape", "") & ".", "Survey coverage"
        End If
    ElseIf StartsWith(PS("ground_src"), "Contours") Then
        chk ST_WARN, "Existing ground source", _
            "Contours selected but none loaded - using the planar ground values.", "Pick an AOI shape"
    End If
End Sub

Private Sub ChecksGeometry()
    Dim ref As String, fb As Double, z_low As Double, orderOk As Boolean, need As Double, sref As String
    Dim k As Long, key As String, lbl As String, m As Double, st As String, dtl As String
    Dim depth100 As Double, w_avg As Double, lw As Double, sb As Double, zBase As Double
    Dim d_primary As Double, d_wq As Double, d_des As Double, ok As Boolean
    ref = REF_MANUAL
    fb = z_top - PD("z_100")
    ' elevation order
    If wet Then z_low = PD("z_pool") Else z_low = z_out
    orderOk = False
    If z_out <= z_low Then
        If z_low < PD("z_wq") Then
            If PD("z_wq") <= PD("z_des") Then
                If PD("z_des") < PD("z_100") Then
                    If PD("z_100") < z_top Then orderOk = True
                End If
            End If
        End If
    End If
    chk IIfS(orderOk, ST_PASS, ST_FAIL), "Stage order", _
        "Floor " & F(z_out, 2) & IIfS(wet, " / Pool " & F(PD("z_pool"), 2), "") & " < WQ " & F(PD("z_wq"), 2) & _
        " <= Design " & F(PD("z_des"), 2) & " < Q100 " & F(PD("z_100"), 2) & " < Top " & F(z_top, 2), "Input consistency"
    ' freeboard
    If PB("es") Then need = PD("fb_es") Else need = PD("fb_noes")
    If Not PB("es") Then sref = ref & " Sec. 11.6 Step 8; VA SWM Handbook" Else sref = ref & " Sec. 11.6 Step 8"
    chk IIfS(fb >= need - 0.000001, ST_PASS, ST_FAIL), "Embankment freeboard", _
        "Top " & F(z_top, 2) & " - Q100 WSEL " & F(PD("z_100"), 2) & " = " & F(fb, 2) & " ft (req. " & F(need, 1) & _
        " ft " & IIfS(PB("es"), "with", "without") & " emergency spillway)", sref
    ' slopes
    For k = 0 To 1
        If k = 0 Then key = "m_in": lbl = "Interior side slope" Else key = "m_ex": lbl = "Exterior side slope"
        m = PD(key)
        If m >= 3# - 0.000001 Then
            st = ST_PASS: dtl = F(m, 1) & "H:1V (3H:1V or flatter)"
        ElseIf m >= 2# - 0.000001 And PB("geotech_ok") Then
            st = ST_WARN: dtl = F(m, 1) & "H:1V accepted ONLY with documented geotechnical / structural approval"
        Else
            st = ST_FAIL: dtl = F(m, 1) & "H:1V is steeper than 3H:1V" & IIfS(m >= 2#, "", " and the 2H:1V absolute limit")
        End If
        chk st, lbl, dtl, ref & " Sec. 11.6.4 / 11.6.5"
    Next k
    depth100 = PD("z_100") - z_out
    If PD("m_in") < 4# And depth100 > 3# Then
        chk ST_INFO, "Safety slope", "Ponded depth " & F(depth100, 1) & _
            " ft: use 4H:1V interior slopes or show safety fencing on the plans", ref & " Sec. 11.6.5"
    End If
    ' top width
    If PD("corner_r") > RD("corner_r") + 0.05 Then
        chk ST_WARN, "Corner radius", "Requested " & F(PD("corner_r"), 1) & " ft reduced to " & F(RD("corner_r"), 1) & _
            " ft to fit the floor edges", ref & " Sec. 11.6.5"
    End If
    chk IIfS(PD("top_w") >= 10# - 0.000001, ST_PASS, ST_FAIL), "Embankment top width", _
        F(PD("top_w"), 1) & " ft (min. 10 ft)", ref & " Sec. 11.6.4"
    ' length-to-width
    w_avg = 0.5 * (PD("W") + PD("W") * PD("inlet_ratio"))
    lw = PD("L") / w_avg
    If lw >= 3# - 0.000001 Then
        st = ST_PASS
    ElseIf lw >= 2# - 0.000001 Then
        st = ST_WARN
    Else
        st = ST_FAIL
    End If
    chk st, "Length : width ratio", F(lw, 2) & " : 1 (min. 2:1, desirable 3:1); wedge shape, wider at outlet: " & _
        IIfS(PD("inlet_ratio") < 1#, "yes", "no"), ref & " Sec. 11.6.5"
    ' bottom slope
    sb = PD("s_bot")
    If wet Then
        chk ST_INFO, "Bottom slope", F(sb, 2) & "% (wet pond floor below permanent pool)", ref & " Sec. 11.6.5"
    Else
        ok = (0.5 - 0.000001 <= sb And sb <= 2# + 0.000001)
        chk IIfS(ok, ST_PASS, ST_FAIL), "Dry basin bottom slope", F(sb, 2) & "% (0.5% - 2%)", ref & " Sec. 11.6.5"
    End If
    ' depths
    If wet Then zBase = PD("z_pool") Else zBase = z_out
    d_primary = PD("z_riser") - zBase
    chk IIfS(d_primary <= 3# + 0.000001, ST_PASS, ST_WARN), "Depth to primary outflow", _
        F(d_primary, 2) & " ft from " & IIfS(wet, "permanent pool", "basin bottom") & _
        " to riser crest (<= 3 ft if possible; otherwise fence + safety bench)", ref & " Sec. 11.6.5"
    d_wq = PD("z_wq") - zBase
    d_des = PD("z_des") - zBase
    ok = (d_wq <= 2# + 0.000001 And d_des <= 4# + 0.000001)
    chk IIfS(ok, ST_PASS, ST_WARN), "Ponded depths", _
        "WQ " & F(d_wq, 2) & " ft (desirable ~2 ft); design storm " & F(d_des, 2) & " ft (desirable ~4 ft)", _
        ref & " Sec. 11.6.4"
    If depth100 > 3# Then
        chk ST_INFO, "Safety fencing", _
            "100-yr ponded depth " & F(depth100, 1) & " ft > 3 ft: fencing may be required (not modeled; show on plans)", _
            ref & " Sec. 11.3.8"
        chk IIfS(has_bench, ST_PASS, ST_WARN), "Safety bench", _
            "Safety bench " & IIfS(has_bench, "provided at El. " & F(z_bench, 2) & ", " & F(PD("bench_w"), 0) & " ft wide", _
            "recommended (depth > 3 ft)"), ref & " Sec. 11.6.5"
    End If
    chk ST_INFO, "Maintenance access", "Provide 10-ft wide maintenance access with gate sized for equipment (Std. PE-1)", _
        ref & " Sec. 11.3.8"
End Sub

Private Sub ChecksEmbankment()
    Dim ref As String, Hd As Double, i As Long, zmn As Double, ok As Boolean
    ref = REF_MANUAL
    ' dam height
    If has_berm Then
        zmn = zg(x_end, 0#)
        For i = 0 To NV - 1
            If fill_v(i) Then
                If toe(i)(2) < zmn Then zmn = toe(i)(2)
            End If
        Next i
        Hd = z_top - zmn
    Else
        Hd = 0#
    End If
    RPut "dam_H", Hd
    If Hd > 15# Or wet Then
        chk ST_WARN, "Embankment seepage design", _
            "Dam height " & F(Hd, 1) & " ft" & IIfS(wet, " / permanent pool", "") & _
            ": homogeneous embankment with seepage controls or zoned embankment per DEQ", ref & " Sec. 11.6.4"
    Else
        chk ST_PASS, "Embankment height", F(Hd, 1) & " ft above downstream toe (<= 15 ft)", ref & " Sec. 11.6.4"
    End If
    chk IIfS(PB("soils_ok"), ST_PASS, ST_WARN), "Embankment / foundation soils", _
        "ML or CL (AASHTO A-4 or finer) " & IIfS(PB("soils_ok"), "confirmed", "NOT confirmed") & _
        "; otherwise undercut >= 4 ft or use liner/membrane trench", ref & " Sec. 11.6.4"
    If has_berm Then
        ok = False
        If PB("trench") Then
            If PD("trench_d") >= 4# - 0.000001 Then ok = True
        End If
        chk IIfS(ok, ST_PASS, ST_WARN), "Cutoff / core trench", _
            IIfS(PB("trench"), F(PD("trench_d"), 1) & " ft deep x " & F(PD("trench_bw"), 1) & " ft bottom width", "not provided"), _
            ref & " Sec. 11.6.4"
    End If
    chk IIfS(PB("stability_ok"), ST_PASS, ST_WARN), "Seepage & slope stability analysis", _
        "FS >= 1.5 for normal pool and rapid drawdown: " & IIfS(PB("stability_ok"), "documented", "required - not yet documented"), _
        ref & " Sec. 11.6.4"
End Sub

Private Sub ChecksSpillway()
    Dim ref As String, q100 As Double, hh As Double, tot As Double, c As Variant, zg_c As Double
    Dim natural As Boolean, lining As String, st As String, dtl As String, need_len As Double, cap As Double
    ref = REF_MANUAL
    q100 = PD("q100")
    If PB("es") Then
        chk IIfS(ZSp() >= PD("z_des") + 1# - 0.000001, ST_PASS, ST_FAIL), "Auxiliary spillway crest", _
            "Crest " & F(ZSp(), 2) & " >= design-storm WSEL " & F(PD("z_des"), 2) & " + 1.0 ft", ref & " Sec. 11.6 Step 7"
        hh = RD("es_h")
        If hh <= 0.05 Then
            chk ST_FAIL, "Auxiliary spillway head", "100-yr WSEL is not above the spillway crest", ref & " Sec. 11.6 Step 7"
        Else
            chk IIfS(RD("es_B") >= RD("es_L_req") - 0.000001, ST_PASS, ST_FAIL), "Auxiliary spillway width", _
                "Q = 2.6 L h^1.5, h = " & F(hh, 2) & " ft -> L req. " & F(RD("es_L_req"), 1) & " ft; provided " & _
                F(RD("es_B"), 1) & " ft (" & IIfS(PB("es_full_q100"), "principal assumed blocked", "Q100 - principal") & ")", _
                ref & " Sec. 11.6 Step 7"
        End If
        tot = RD("Qes") + RD("Qp")
        chk IIfS(tot >= q100 - 0.000001, ST_PASS, ST_FAIL), "100-yr conveyance (no overtopping)", _
            "Principal " & F(RD("Qp"), 1) & " + auxiliary " & F(RD("Qes"), 1) & " = " & F(tot, 1) & " cfs vs Q100 " & _
            F(q100, 1) & " cfs", ref & " Sec. 11.6 / 11.7.6.3"
        c = R.Item("es_c")
        zg_c = zg(c(0), c(1))
        natural = (ZSp() <= zg_c + 0.000001)
        lining = PS("es_lining")
        If natural Then
            st = ST_PASS: dtl = "Control section El. " & F(ZSp(), 2) & " is in cut (existing ground " & F(zg_c, 2) & ")"
        ElseIf Not StartsWith(lining, "Vegetated") Then
            st = ST_WARN: dtl = "Control section is " & F(ZSp() - zg_c, 2) & _
                " ft above existing ground (on fill) - non-erodible lining: " & lining
        Else
            st = ST_FAIL: dtl = "Control section is " & F(ZSp() - zg_c, 2) & _
                " ft above existing ground (on fill) with vegetated lining - relocate to natural ground or armour"
        End If
        chk st, "Spillway in natural ground", dtl, ref & " Sec. 11.6.6 / DEQ"
        need_len = RD("es_B") + 2 * PD("m_es") * (z_top - ZSp()) + 10#
        chk IIfS(need_len <= RD("es_edge_len") - 2 * Abs(PD("es_offset")), ST_PASS, ST_WARN), "Spillway fits embankment side", _
            "Notch top width " & F(need_len - 10#, 0) & " ft on " & F(RD("es_edge_len"), 0) & " ft straight crest side (offset " & _
            F(PD("es_offset"), 0) & " ft); keep the notch off the rounded corners", "Geometry"
    Else
        cap = 0.5 * RD("Qp")
        chk IIfS(cap >= q100 - 0.000001, ST_PASS, ST_FAIL), "Principal spillway (no auxiliary)", _
            "50% clogged capacity " & F(cap, 1) & " cfs vs Q100 " & F(q100, 1) & " cfs (weir " & F(RD("Qp_weir"), 0) & _
            " / orifice " & F(RD("Qp_orif"), 0) & " / barrel " & F(RD("Qp_barrel"), 0) & ")", ref & " Sec. 11.7.6.3"
    End If
End Sub

Private Sub ChecksOutlet()
    Dim ref As String, ok As Boolean, n As Double, zgo As Double, dd As Double, pdp As Double
    ref = REF_MANUAL
    ' outlet works
    chk ST_INFO, "Principal spillway capacity at Q100", _
        F(RD("Qp"), 1) & " cfs (riser weir " & F(RD("Qp_weir"), 0) & ", riser orifice " & F(RD("Qp_orif"), 0) & _
        ", barrel pipe-flow " & F(RD("Qp_barrel"), 0) & " cfs)", "VESCH Std. 3.14 method"
    ok = (PD("z_wq") <= PD("z_riser") And PD("z_riser") <= PD("z_des"))
    chk IIfS(ok, ST_PASS, ST_WARN), "Riser crest", IIfS(Circ, "Std. SWM-DR circular", "Std. SWM-1") & " riser crest El. " & F(PD("z_riser"), 2) & _
        " (between WQ and design WSEL)", ref & " Sec. 11.7.6.3"
    If Circ Then
        If PB("trash_rack") Then
            chk ST_PASS, "Trash rack (Std. SWM-DR)", RackDesc(True), "VDOT Std. SWM-DR"
            chk ST_INFO, "Trash rack mounting", RACK_HARDWARE(), "VDOT Std. SWM-DR"
            If RackSpec.Item("door") Then
                chk ST_INFO, "Trash rack access door", "Required (" & IIfS(StartsWith(RackSpec.Item("mat"), "Galv"), _
                    "metal rack 36 in. dia. and larger or 75 lb and heavier", "HDPE rack 48 in. dia. and larger") & _
                    "): hinged, lockable, min. 2' x 2' clear opening", "VDOT Std. SWM-DR"
            Else
                chk ST_PASS, "Trash rack access door", "Not required (" & IIfS(StartsWith(RackSpec.Item("mat"), "Galv"), _
                    "metal rack under 36 in. and under 75 lb", "HDPE rack under 48 in.") & ")", "VDOT Std. SWM-DR"
            End If
        Else
            chk ST_WARN, "Trash rack (Std. SWM-DR)", "No trash rack on the circular riser", "VDOT Std. SWM-DR"
        End If
    End If
    If PB("anti_vortex") Then
        chk ST_INFO, "Anti-vortex plate assembly", _
            "Mounted on top of the riser as specified on plans; cost incl. in SWM structure bid price", "VDOT Std. SWM-DR"
    End If
    ok = StartsWith(PS("pipe_mat"), "RCP - rubber")
    chk IIfS(ok, ST_PASS, ST_FAIL), "Barrel pipe material", PS("pipe_mat"), ref & " Sec. 11.6.4"
    chk IIfS(PB("cradle"), ST_PASS, ST_FAIL), "Concrete cradle", _
        "Full length riser to outlet per Std. SWM-DR: " & IIfS(PB("cradle"), "provided", "MISSING"), ref & " Sec. 11.6.4 / 11.7.6.3"
    If StartsWith(PS("seepage"), "Anti") Then
        n = RD("n_collars")
        chk IIfS(n >= RD("n_collars_req"), ST_PASS, ST_FAIL), "Anti-seep collars", _
            IntS(n) & " collar(s), " & F(PD("collar_p"), 1) & " ft projection; req. " & IntS(RD("n_collars_req")) & _
            " (Ls = " & F(RD("Ls"), 1) & " ft, +15% seepage length)", "VESCH Std. 3.14; " & ref & " Sec. 11.6.4"
    Else
        chk ST_PASS, "Seepage control", "Filter diaphragm around barrel (design per DEQ / NRCS)", ref & " Sec. 11.6.4"
    End If
    chk IIfS(PD("inv_in") <= z_out + 0.000001, ST_PASS, ST_WARN), "Barrel invert at riser", _
        F(PD("inv_in"), 2) & " (basin outlet floor " & F(z_out, 2) & ")", "Geometry"
    zgo = RD("zg_outlet")
    If inv_out > zgo + 0.1 Then
        chk ST_FAIL, "Barrel outlet", "Outlet invert " & F(inv_out, 2) & " is above existing ground " & F(zgo, 2), "Geometry"
    Else
        chk IIfS(zgo - inv_out <= 3#, ST_PASS, ST_INFO), "Barrel outlet", _
            "Outlet invert " & F(inv_out, 2) & ", ground " & F(zgo, 2) & IIfS(zgo - inv_out <= 3#, "", " - outfall channel required"), _
            "Geometry"
    End If
    chk IIfS(RD("buoy_fs") >= 1.25, ST_PASS, ST_WARN), "Riser flotation", _
        "FS = " & F(RD("buoy_fs"), 2) & " (empty riser); base loaded with Class I stone per manual", ref & " Sec. 11.7.6.3"
    ' water quality
    dd = RD("drawdown_hr")
    chk IIfS(dd >= 30#, ST_PASS, ST_FAIL), "WQV drawdown time", _
        F(dd, 1) & " hr through " & F(PD("wq_orifice_in"), 2) & " in. orifice (>= 30 hr)", ref & " Table 11-7"
    If wet Then
        pdp = PD("z_pool") - z_out
        chk IIfS(pdp <= 3# + 0.000001, ST_PASS, ST_WARN), "Permanent pool depth", _
            F(pdp, 1) & " ft (3 ft max if possible); drain valve required", ref & " Table 11-7"
    End If
    If PB("forebay") Then
        chk IIfS(RD("fb_V") >= RD("fb_target") - 0.000001, ST_PASS, ST_WARN), "Sediment forebay", _
            F(RD("fb_V"), 0) & " cf vs 10% of detention volume " & F(RD("fb_target"), 0) & " cf (length " & _
            F(RD("fb_L"), 0) & " ft)", ref & " Sec. 11.6.6"
    Else
        chk IIfS(Not wet, ST_FAIL, ST_WARN), "Sediment forebay", "Required for ED / enhanced ED basins", _
            ref & " Sec. 11.6.6 / Table 11-7"
    End If
End Sub

' ================================================================ geometry
' Python _stations(rings, dense_edge) -> list of (i, t); returned as parallel arrays.
Private Sub Stations(rings As Variant, ByVal dense_edge As Long, ByRef stI() As Long, ByRef stT() As Double, ByRef nS As Long)
    Dim base As Variant, n_v As Long, i As Long, a As Variant, b As Variant, ln As Double
    Dim n As Long, k As Long, ts() As Double, nt As Long, cap As Long
    base = rings(UBound(rings))
    n_v = modGeom.NPts(base)
    cap = 64
    ReDim stI(0 To cap - 1)
    ReDim stT(0 To cap - 1)
    nS = 0
    For i = 0 To n_v - 1
        a = base(i): b = base((i + 1) Mod n_v)
        ln = Hypot(b(0) - a(0), b(1) - a(1))
        If i = dense_edge And Not IsEmpty(es_geom) And ln > 0.000001 Then
            NotchTs rings, i, a, b, ln, ts, nt
            For k = 0 To nt - 1
                AddStation stI, stT, nS, i, ts(k)
            Next k
        Else
            n = CLng(MaxD(1#, Fix(Ceil(ln / 10#))))
            For k = 0 To n - 1
                AddStation stI, stT, nS, i, k / CDbl(n)
            Next k
        End If
    Next i
End Sub

Private Sub AddStation(ByRef stI() As Long, ByRef stT() As Double, ByRef nS As Long, ByVal i As Long, ByVal t As Double)
    If nS > UBound(stI) Then
        ReDim Preserve stI(0 To 2 * (UBound(stI) + 1) - 1)
        ReDim Preserve stT(0 To 2 * (UBound(stT) + 1) - 1)
    End If
    stI(nS) = i: stT(nS) = t
    nS = nS + 1
End Sub

' Edge parameters for the spillway side: fine (~1 ft) only across the notch and its side
' slopes, exact breaks at the notch bottom / top corners, and 10 ft spacing elsewhere.
Private Sub NotchTs(rings As Variant, ByVal i As Long, a As Variant, b As Variant, ByVal ln As Double, _
                    ByRef outT() As Double, ByRef nOut As Long)
    Dim c As Variant, d_e As Variant, bB As Double, m As Double, la As Double, lb As Double
    Dim zmax As Double, j As Long, k As Long, rg As Variant, half_top As Double, zone As Double
    Dim ts() As Double, nt As Long, n As Long, t0 As Double, t1 As Double, tmp As Double, nz As Long
    Dim tt As Double
    c = es_geom(0): d_e = es_geom(1): bB = es_geom(3): m = es_geom(4)
    la = (a(0) - c(0)) * d_e(0) + (a(1) - c(1)) * d_e(1)
    lb = (b(0) - c(0)) * d_e(0) + (b(1) - c(1)) * d_e(1)
    If Abs(lb - la) < 0.000000001 Then
        ReDim outT(0 To 0)
        outT(0) = 0#: nOut = 1
        Exit Sub
    End If
    zmax = -1E+308
    For j = LBound(rings) To UBound(rings)
        rg = rings(j)
        For k = 0 To modGeom.NPts(rg) - 1
            If rg(k)(2) > zmax Then zmax = rg(k)(2)
        Next k
    Next j
    If Not Tin Is Nothing Then zmax = zmax + 10#
    half_top = bB / 2# + m * MaxD(0#, zmax - ZSp())
    zone = half_top + 3#
    n = CLng(MaxD(1#, Fix(Ceil(ln / 10#))))
    t0 = (-zone - la) / (lb - la)
    t1 = (zone - la) / (lb - la)
    If t1 < t0 Then tmp = t0: t0 = t1: t1 = tmp
    t0 = MaxD(0#, t0): t1 = MinD(1#, t1)
    nz = 0
    If t1 > t0 Then nz = CLng(MaxD(1#, Fix(Ceil((t1 - t0) * ln / 1#))))
    ReDim ts(0 To n + nz + 3)
    nt = 0
    For k = 0 To n - 1
        ts(nt) = k / CDbl(n): nt = nt + 1
    Next k
    If t1 > t0 Then
        For k = 0 To nz
            ts(nt) = t0 + (t1 - t0) * k / CDbl(nz): nt = nt + 1
        Next k
    End If
    ts(nt) = (-bB / 2# - la) / (lb - la): nt = nt + 1
    ts(nt) = (bB / 2# - la) / (lb - la): nt = nt + 1
    SortDoubles ts, nt
    ReDim outT(0 To nt - 1)
    nOut = 0
    For k = 0 To nt - 1
        tt = ts(k)
        If 0# <= tt And tt < 1# Then
            If nOut = 0 Then
                outT(nOut) = tt: nOut = nOut + 1
            ElseIf (tt - outT(nOut - 1)) * ln > 0.05 Then
                outT(nOut) = tt: nOut = nOut + 1
            End If
        End If
    Next k
End Sub

' Re-intersect the outer slope segment prev->q with the TIN (exact catch line between corners).
Private Function Daylight(prev As Variant, q As Variant) As Variant
    Dim dx As Double, dy As Double, dz As Double, f0 As Double, hi As Double, t As Double
    dx = q(0) - prev(0): dy = q(1) - prev(1): dz = q(2) - prev(2)
    If Hypot(dx, dy) < 0.000001 Or Abs(dz) < 0.0001 Then
        Daylight = q
        Exit Function
    End If
    dlP0 = prev(0): dlP1 = prev(1): dlP2 = prev(2)
    dlDx = dx: dlDy = dy: dlDz = dz
    f0 = BisF(3, 0#)
    If ((f0 > 0) <> (dz < 0)) Or Abs(f0) < 0.000000001 Then
        If Abs(f0) < 0.000000001 Then Daylight = P3(prev(0), prev(1), prev(2)) Else Daylight = q
        Exit Function
    End If
    hi = 1#
    Do While hi < 64#
        If (BisF(3, hi) > 0) <> (f0 > 0) Then Exit Do
        hi = hi * 2#
    Loop
    If (BisF(3, hi) > 0) = (f0 > 0) Then
        Daylight = q
        Exit Function
    End If
    t = bisectF(3, 0#, hi)
    Daylight = P3(prev(0) + t * dx, prev(1) + t * dy, prev(2) + t * dz)
End Function

' zfun of the sweeps: 1 = finished grade, 2 = embankment fill top
Private Function ZFun(ByVal mode As Long, q As Variant) As Double
    Dim zc As Double
    zc = MinD(q(2), z_ch(q(0), q(1)))
    If mode = 1 Then
        ZFun = zc
    Else
        ZFun = MaxD(zc, MinD(q(2), zg(q(0), q(1))))
    End If
End Function

Private Sub Sweep(part As clsMeshPart, rings As Variant, ByVal closedProfile As Boolean, ByVal zMode As Long, _
                  Optional ByVal useDaylight As Boolean = False)
    Dim stI() As Long, stT() As Double, nS As Long, dense As Long
    Dim J0 As Long, jb As Long, s_ As Long, jj As Long, i As Long, t As Double, nr As Long
    Dim grid() As Variant, q As Variant, pv As Variant, ring As Variant, prv As Variant
    Dim s2 As Long, jmax As Long, j As Long, j2 As Long
    If Not IsEmpty(es_geom) Then dense = ea(edge_es) Else dense = -1
    Stations rings, dense, stI, stT, nS
    jb = LBound(rings)
    J0 = UBound(rings) - jb + 1
    ReDim grid(0 To nS - 1, 0 To J0 - 1)
    For s_ = 0 To nS - 1
        i = stI(s_): t = stT(s_)
        For jj = 0 To J0 - 1
            ring = rings(jb + jj)
            nr = modGeom.NPts(ring)
            q = lerp3(ring(i), ring((i + 1) Mod nr), t)
            If useDaylight And Not Tin Is Nothing And jj = J0 - 1 And t > 0# Then
                prv = rings(jb + jj - 1)
                pv = lerp3(prv(i), prv((i + 1) Mod nr), t)
                q = Daylight(pv, q)
            End If
            grid(s_, jj) = P3(q(0), q(1), ZFun(zMode, q))
        Next jj
    Next s_
    If closedProfile Then jmax = J0 Else jmax = J0 - 1
    For s_ = 0 To nS - 1
        s2 = (s_ + 1) Mod nS
        For j = 0 To jmax - 1
            j2 = (j + 1) Mod J0
            part.AddFace Array(grid(s_, j), grid(s2, j), grid(s2, j2), grid(s_, j2))
        Next j
    Next s_
End Sub

' Finished-grade mesh shared by Volumes and proposed_contours (built once per design).
Private Function GradeMesh() As clsMeshPart
    If mGrade Is Nothing Then
        Set mGrade = New clsMeshPart
        mGrade.Init "tmp", "", Array(0&, 0&, 0&)
        BuildGrade mGrade
    End If
    Set GradeMesh = mGrade
End Function

Private Sub BuildGrade(part As clsMeshPart)
    Sweep part, grade_rings, False, 1, True
    part.AddFace ArrRev(R0)
End Sub

Private Sub SweepPlain(part As clsMeshPart, rings As Variant, ByVal closedProfile As Boolean)
    Dim stI() As Long, stT() As Double, nS As Long, r0_ As Variant, n_v As Long, i As Long
    Dim a As Variant, b As Variant, n As Long, k As Long, jb As Long, nJ As Long, s_ As Long, jj As Long
    Dim grid() As Variant, rr As Variant, s2 As Long, jmax As Long, j As Long, j2 As Long
    jb = LBound(rings)
    nJ = UBound(rings) - jb + 1
    r0_ = rings(jb)
    n_v = modGeom.NPts(r0_)
    ReDim stI(0 To 63)
    ReDim stT(0 To 63)
    nS = 0
    For i = 0 To n_v - 1
        a = r0_(i): b = r0_((i + 1) Mod n_v)
        n = CLng(MaxD(1#, Fix(Ceil(Hypot(b(0) - a(0), b(1) - a(1)) / 10#))))
        For k = 0 To n - 1
            AddStation stI, stT, nS, i, k / CDbl(n)
        Next k
    Next i
    ReDim grid(0 To nS - 1, 0 To nJ - 1)
    For s_ = 0 To nS - 1
        For jj = 0 To nJ - 1
            rr = rings(jb + jj)
            grid(s_, jj) = lerp3(rr(stI(s_)), rr((stI(s_) + 1) Mod n_v), stT(s_))
        Next jj
    Next s_
    If closedProfile Then jmax = nJ Else jmax = nJ - 1
    For s_ = 0 To nS - 1
        s2 = (s_ + 1) Mod nS
        For j = 0 To jmax - 1
            j2 = (j + 1) Mod nJ
            part.AddFace Array(grid(s_, j), grid(s2, j), grid(s2, j2), grid(s_, j2))
        Next j
    Next s_
End Sub

' ================================================================ build_parts
Private Function RGB3(ByVal rr As Long, ByVal gg As Long, ByVal bb As Long) As Variant
    RGB3 = Array(rr, gg, bb)
End Function

Private Function NewPart(ByVal nm As String, ByVal lvl As String, rgbV As Variant, Optional ByVal tr As Double = 0#) As clsMeshPart
    Dim m As clsMeshPart
    Set m = New clsMeshPart
    m.Init nm, lvl, rgbV, tr
    mParts.Add m
    Set NewPart = m
End Function

' Returns a Collection of clsMeshPart (only parts that received faces).
Public Function build_parts() As Collection
    Dim grade As clsMeshPart, outC As Collection, i As Long
    Set mParts = New Collection
    Set grade = NewPart("Proposed grade", "SWM-Proposed-Grade", RGB3(176, 150, 104), 0#)
    BuildGrade grade
    If has_berm Then BuildEmbankment
    BuildRiser
    BuildBarrel
    BuildSeepage
    If PB("apron") Then BuildRiprap
    If Not IsEmpty(es_geom) Then BuildSpillway
    If PB("forebay") Then BuildForebay
    If PB("water") Then BuildWater
    add_origin_symbol NewPart("Origin", "SWM-Origin", RGB3(230, 0, 230), 0#), origin_z(), origin_size()
    Set outC = New Collection
    For i = 1 To mParts.Count
        If mParts.Item(i).Faces.Count > 0 Then outC.Add mParts.Item(i)
    Next i
    Set mParts = Nothing
    Set build_parts = outC
End Function

' Origin symbol arm length: 8% of the larger basin dimension, 5 to 30 ft.
Public Function origin_size() As Double
    origin_size = MinD(30#, MaxD(5#, 0.08 * MaxD(PD("L"), PD("W"))))
End Function

' Symbol elevation: existing ground at the origin, or the basin floor if higher.
Public Function origin_z() As Double
    origin_z = MaxD(zg(0#, 0#), z_out + PD("s_bot") / 100# * PD("L") / 2#)
End Function

Private Sub BuildEmbankment()
    Dim emb As clsMeshPart, prof As Collection, j As Long, i As Long, ring As Variant, rr() As Variant
    Dim q As Variant, tf() As Variant, tr As clsMeshPart, cl As Variant, dT As Double, bw As Double
    Dim rings(0 To 3) As Variant
    Set emb = NewPart("Embankment", "SWM-Embankment", RGB3(104, 150, 72), 0#)
    Set prof = New Collection
    prof.Add rin_g
    For j = 0 To n_interior - 1
        ring = grade_rings(j)
        ReDim rr(0 To NV - 1)
        For i = 0 To NV - 1
            q = ring(i)
            If q(2) < zg(q(0), q(1)) - 0.000001 Then rr(i) = rin_g(i) Else rr(i) = q
        Next i
        prof.Add rr
    Next j
    ReDim tf(0 To NV - 1)
    For i = 0 To NV - 1
        If fill_v(i) Then tf(i) = toe(i) Else tf(i) = crest_out(i)
    Next i
    prof.Add crest_out
    If Not IsEmpty(ext_sp) Then prof.Add ext_sp
    prof.Add tf
    Sweep emb, ColToArr(prof), True, 2, True

    ' ---------------- cutoff trench
    If PB("trench") Then
        Set tr = NewPart("Cutoff trench", "SWM-Cutoff-Trench", RGB3(140, 100, 60), 0.35)
        cl = crest_cl
        dT = PD("trench_d"): bw = PD("trench_bw")
        rings(0) = TrenchRing(cl, -(bw / 2 + dT), 0#)
        rings(1) = TrenchRing(cl, -bw / 2, dT)
        rings(2) = TrenchRing(cl, bw / 2, dT)
        rings(3) = TrenchRing(cl, bw / 2 + dT, 0#)
        SweepPlain tr, rings, True
    End If
End Sub

' offset_ring(cl, off, z = min(zg(x, y), z_top) - dz)
Private Function TrenchRing(cl As Variant, ByVal off As Double, ByVal dz As Double) As Variant
    Dim rg As Variant, i As Long, outA() As Variant, n As Long
    rg = offset_ring(cl, off, 0#)
    n = modGeom.NPts(rg)
    ReDim outA(0 To n - 1)
    For i = 0 To n - 1
        outA(i) = P3(rg(i)(0), rg(i)(1), MinD(zg(rg(i)(0), rg(i)(1)), z_top) - dz)
    Next i
    TrenchRing = outA
End Function

Private Sub BuildRiser()
    Dim riser As clsMeshPart, orf As clsMeshPart, rack As clsMeshPart, av As clsMeshPart
    Dim li As Double, wi As Double, xr As Double, wo As Double, bp As Double
    Dim bar As Double, k As Long, yy As Double, hw As Double, zt As Double, zb As Double, ys As Double, kk As Long
    Dim UX As Variant, UY As Variant, UZ As Variant, rack_top As Double
    Dim rkA As Double, rkB As Double, rkC As Double, rkD As Double, rkE As Double, Rr As Double
    Dim nb As Long, th As Double, bx As Double, by_ As Double, hx As Double, hy As Double, hd As Double
    Dim zp As Double, pt As Double, Rp As Double, dd As Variant
    Set riser = NewPart(IIfS(Circ, "Riser SWM-DR", "Riser SWM-1"), "SWM-Riser-SWM1", RGB3(190, 190, 186), 0#)
    bpT = RiserT
    li = RiserLi: wi = RiserWi
    xr = riser_x
    bpLi = li
    bpLo = li + 2 * bpT: wo = wi + 2 * bpT
    bpZ0 = PD("inv_in"): bpZ1 = PD("z_riser")
    bpX0 = xr - bpLo / 2: bpX1 = xr + bpLo / 2
    bpY0 = -wo / 2: bpY1 = wo / 2
    UX = P3(1#, 0#, 0#): UY = P3(0#, 1#, 0#): UZ = P3(0#, 0#, 1#)
    If Circ Then
        add_annular_tube riser, P3(xr, 0#, bpZ0), UX, UY, UZ, bpZ1 - bpZ0, li / 2#, 0, bpLo / 2#, 32
    Else
        riser.AddBox bpX0, bpX1, bpY0, bpY0 + bpT, bpZ0, bpZ1
        riser.AddBox bpX0, bpX1, bpY1 - bpT, bpY1, bpZ0, bpZ1
        riser.AddBox bpX0, bpX0 + bpT, bpY0 + bpT, bpY1 - bpT, bpZ0, bpZ1
        riser.AddBox bpX1 - bpT, bpX1, bpY0 + bpT, bpY1 - bpT, bpZ0, bpZ1
    End If
    bp = PD("base_proj")
    riser.AddBox bpX0 - bp, bpX1 + bp, bpY0 - bp, bpY1 + bp, bpZ0 - PD("base_t"), bpZ0

    ' orifice marker on upstream face
    Set orf = NewPart("Orifices", "SWM-Orifice", RGB3(30, 30, 30), 0#)
    bpDo = PD("wq_orifice_in") / 12#
    bpZc = RD("orifice_inv") + bpDo / 2#
    add_cylinder orf, P3(bpX0 - 0.05, 0#, bpZc), P3(bpX0 + bpT + 0.05, 0#, bpZc), bpDo / 2#, 16

    rack_top = bpZ1
    If PB("trash_rack") Then
        Set rack = NewPart("Trash rack", "SWM-Trash-Rack", RGB3(70, 70, 74), 0#)
        bar = 0.08
        If Circ Then
            ' Std. SWM-DR rack (schematic): skirt C over the riser top, frame ring B on the crest,
            ' bars of opening depth D at top dia. A, top grate, 8 adhesive bolts on bolt circle E
            rkA = RackSpec.Item("A") / 12#: rkB = RackSpec.Item("B") / 12#: rkC = RackSpec.Item("C") / 12#
            rkD = RackSpec.Item("D") / 12#: rkE = RackSpec.Item("E") / 12#
            Rr = MaxD(rkA / 2#, bpLo / 2# + 0.06)
            add_annular_tube rack, P3(xr, 0#, bpZ1 - rkC), UX, UY, UZ, rkC, bpLo / 2# + 0.01, 0, Rr, 32
            add_annular_tube rack, P3(xr, 0#, bpZ1), UX, UY, UZ, 0.17, MaxD(rkB / 2# - 0.17, 0.1), 0, rkB / 2#, 32
            nb = Int(2# * PI_D * Rr / 0.5)
            If nb < 12 Then nb = 12
            For k = 0 To nb - 1
                th = 2# * PI_D * k / nb
                bx = xr + (Rr - 0.04) * Cos(th): by_ = (Rr - 0.04) * Sin(th)
                add_cylinder rack, P3(bx, by_, bpZ1), P3(bx, by_, bpZ1 + rkD), 0.04, 6
            Next k
            zt = bpZ1 + rkD
            add_annular_tube rack, P3(xr, 0#, zt), UX, UY, UZ, bar, Rr - 0.12, 0, Rr, 32
            yy = -Rr + 0.25
            Do While yy < Rr - 0.1
                hx = Sqr(MaxD(Rr * Rr - yy * yy, 0#)) - 0.06
                rack.AddBox xr - hx, xr + hx, yy - bar / 2, yy + bar / 2, zt, zt + bar
                yy = yy + 0.5
            Loop
            For k = 0 To 7
                th = 2# * PI_D * k / 8# + PI_D / 8#
                bx = xr + rkE / 2# * Cos(th): by_ = rkE / 2# * Sin(th)
                add_cylinder rack, P3(bx, by_, bpZ1 + 0.25 - 0.5), P3(bx, by_, bpZ1 + 0.25), 0.25 / 12#, 8
            Next k
            rack_top = zt + bar
            If RackSpec.Item("door") Then             ' hinged lockable access door, 2' x 2' clear opening
                hd = 1# + bar
                For Each dd In Array(Array(-hd, hd, -hd, -1#), Array(-hd, hd, 1#, hd), Array(-hd, -1#, -1#, 1#), Array(1#, hd, -1#, 1#))
                    rack.AddBox xr + dd(0), xr + dd(1), dd(2), dd(3), rack_top, rack_top + bar
                Next dd
                add_cylinder rack, P3(xr - hd, -1#, rack_top + bar * 1.5), P3(xr - hd, 1#, rack_top + bar * 1.5), 0.05, 8
                rack_top = rack_top + bar
            End If
        Else
            yy = bpY0
            Do While yy <= bpY1 + 0.000001                   ' top grate bars
                rack.AddBox bpX0, bpX1, yy - bar / 2, yy + bar / 2, bpZ1, bpZ1 + 0.25
                yy = yy + 0.5
            Loop
            rack.AddBox bpX0, bpX0 + bar, bpY0, bpY1, bpZ1, bpZ1 + 0.25
            rack.AddBox bpX1 - bar, bpX1, bpY0, bpY1, bpZ1, bpZ1 + 0.25
            rack_top = bpZ1 + 0.25
        End If
        hw = MaxD(1#, bpDo + 1#)                         ' WQ orifice cage
        zt = bpZc + hw
        zb = MaxD(RD("orifice_inv") - 0.25, bpZ0)
        yy = -hw
        Do While yy <= hw + 0.000001
            rack.AddBox bpX0 - 1#, bpX0 - 1# + bar, yy - bar / 2, yy + bar / 2, zb, zt
            yy = yy + 0.25
        Loop
        rack.AddBox bpX0 - 1#, bpX0, -hw, hw, zt, zt + bar
        For kk = 0 To 1
            If kk = 0 Then ys = -hw Else ys = hw
            rack.AddBox bpX0 - 1#, bpX0, ys - bar / 2, ys + bar / 2, zb, zt
        Next kk
    End If

    If PB("anti_vortex") Then
        ' anti-vortex plate assembly on top of the riser: horizontal plate on crossed splitter plates
        Set av = NewPart("Anti-vortex plate", "SWM-Anti-Vortex", RGB3(110, 110, 116), 0#)
        zp = MaxD(bpZ1 + 1#, rack_top + 0.25)
        pt = 0.04
        If Circ Then
            Rp = MaxD(RackSpec.Item("A") / 24#, bpLo / 2#) + 0.5
            add_cylinder av, P3(xr, 0#, zp), P3(xr, 0#, zp + pt), Rp, 32
            hx = Rp * 0.7: hy = hx
        Else
            av.AddBox bpX0 - 0.5, bpX1 + 0.5, bpY0 - 0.5, bpY1 + 0.5, zp, zp + pt
            hx = bpLo / 2#: hy = wo / 2#
        End If
        av.AddBox xr - hx, xr + hx, -pt / 2, pt / 2, bpZ1, zp
        av.AddBox xr - pt / 2, xr + pt / 2, -hy, hy, bpZ1, zp
    End If
End Sub

Private Sub BuildBarrel()
    Dim pbEnd As Variant, fr As Variant, rcp As clsMeshPart, cr As clsMeshPart
    Dim wc As Double, vb As Double, nseg As Long, k As Long, arc() As Variant, lp As Collection
    Dim caps As Collection, a As Variant, b As Variant, cstart As Variant, ang As Double
    bpPa = P3(x_start, 0#, PD("inv_in") + Dia / 2#)
    pbEnd = P3(x_end, 0#, inv_out + Dia / 2#)
    fr = pipe_frame(bpPa, pbEnd)
    bpU = fr(0): bpV = fr(1): bpW = fr(2)
    bpLp = v_len(v_sub(pbEnd, bpPa))
    Set rcp = NewPart("RCP barrel", "SWM-Barrel-RCP", RGB3(214, 212, 204), 0#)
    bpRo = OD / 2#
    add_annular_tube rcp, bpPa, bpU, bpV, bpW, bpLp, Dia / 2#, 0, bpRo, 24

    If PB("cradle") Then
        Set cr = NewPart("Concrete cradle", "SWM-Cradle-SWMDR", RGB3(150, 150, 146), 0#)
        wc = bpRo + PD("cradle_side")
        vb = -bpRo - PD("cradle_base")
        nseg = 12
        ReDim arc(0 To nseg)
        For k = 0 To nseg
            ang = PI_D + PI_D * k / nseg
            arc(k) = P2(bpRo * Cos(ang), bpRo * Sin(ang))
        Next k
        ' loop order: right-top, right-bottom, left-bottom, left-top, arc from left (-ro,0) through bottom to right
        Set lp = New Collection
        lp.Add P2(wc, 0#): lp.Add P2(wc, vb): lp.Add P2(-wc, vb): lp.Add P2(-wc, 0#)
        For k = 0 To nseg - 1
            lp.Add arc(k)
        Next k
        lp.Add P2(bpRo, 0#)
        Set caps = New Collection
        caps.Add Array(P2(wc, 0#), P2(bpRo, 0#), P2(bpRo, vb), P2(wc, vb))
        caps.Add Array(P2(-bpRo, 0#), P2(-wc, 0#), P2(-wc, vb), P2(-bpRo, vb))
        For k = 0 To nseg - 1
            a = arc(k): b = arc(k + 1)
            caps.Add Array(a, P2(a(0), vb), P2(b(0), vb), b)
        Next k
        cstart = v_add(bpPa, v_mul(bpW, (bpLo / 2 - bpLi / 2)))          ' from riser outer face
        add_extruded_profile cr, ColToArr(lp), caps, cstart, bpU, bpV, bpW, bpLp - (bpLo / 2 - bpLi / 2)
    End If
End Sub

Private Sub BuildSeepage()
    Dim sc As clsMeshPart, n As Long, a_half As Double, first As Double, span As Double, sp As Double
    Dim k As Long, dist As Double, o As Variant, xc As Double, half As Double, zb As Double, zt As Double
    If StartsWith(PS("seepage"), "Anti") Then
        Set sc = NewPart("Anti-seep collars", "SWM-Seepage-Control", RGB3(205, 168, 92), 0#)
        n = CLng(RD("n_collars"))
        a_half = bpRo + PD("collar_p")
        first = (bpX1 - x_start) + 2#
        span = MaxD(MinD(RD("Ls"), bpLp - 4#) - first, 0#)
        sp = span / MaxD(n - 1, 1)
        For k = 0 To n - 1
            If n > 1 Then dist = first + k * sp Else dist = first + span / 2#
            dist = MinD(dist, bpLp - PD("collar_t") - 1#)
            o = v_add(bpPa, v_mul(bpW, dist))
            add_annular_tube sc, o, bpU, bpV, bpW, PD("collar_t"), bpRo, 1, a_half, 24
        Next k
    Else
        Set sc = NewPart("Filter diaphragm", "SWM-Seepage-Control", RGB3(226, 205, 150), 0.4)
        xc = emid(crest_cl, 1)(0) + PD("top_w") / 2#
        dist = xc - x_start
        o = v_add(bpPa, v_mul(bpW, dist))
        half = 3# * OD
        zb = o(2) - bpRo - 2#
        zt = MinD(o(2) + bpRo + 3# * OD, z_top - 2#)
        sc.AddBox o(0) - 1.5, o(0) + 1.5, -half, half, zb, zt
    End If
End Sub

' riprap outlet protection (VESCH 3.18 min. tailwater)
Private Sub BuildRiprap()
    Dim rp As clsMeshPart, Dob As Double, Q As Double, La As Double, w1 As Double, w2 As Double
    Dim xe As Double, plan As Variant, zt As Double
    Set rp = NewPart("Riprap", "SWM-Riprap", RGB3(120, 120, 118), 0#)
    Dob = Dia
    Q = MaxD(RD("Qp"), 1#)
    La = MaxD(1.8 * Q / Dob ^ 1.5 + 7# * Dob, 10#)
    RPut "apron_L", La
    w1 = 3# * Dob: w2 = 3# * Dob + La
    xe = x_end
    plan = Array(P2(xe, -w1 / 2), P2(xe + La, -w2 / 2), P2(xe + La, w2 / 2), P2(xe, w1 / 2))
    zt = inv_out
    rp.AddPlanPrism plan, zt - PD("apron_t"), zt
End Sub

' project ring edge (ea(e)..eb(e)) onto the channel line through c + d_e*lat along n_e
Private Function RingPt(ring As Variant, ByVal lat As Double) As Variant
    Dim c As Variant, d_e As Variant, n_e As Variant, a As Variant, b As Variant
    Dim base As Variant, dirn As Variant, pnt As Variant, ln As Double, t As Double, zz As Double
    c = es_geom(0): d_e = es_geom(1): n_e = es_geom(2)
    a = ring(ea(edge_es)): b = ring(eb(edge_es))
    base = P2(c(0) + d_e(0) * lat, c(1) + d_e(1) * lat)
    dirn = P2(b(0) - a(0), b(1) - a(1))
    pnt = line_intersect_2d(base, P2(n_e(0), n_e(1)), P2(a(0), a(1)), dirn)
    If IsEmpty(pnt) Then
        RingPt = Empty
        Exit Function
    End If
    ln = Hypot(dirn(0), dirn(1))
    t = ((pnt(0) - a(0)) * dirn(0) + (pnt(1) - a(1)) * dirn(1)) / (ln * ln)
    zz = a(2) + (b(2) - a(2)) * t
    RingPt = P3(pnt(0), pnt(1), MinD(zz, z_ch(pnt(0), pnt(1))) + 0.05)
End Function

Private Sub BuildSpillway()
    Dim d_e As Variant, n_e As Variant, bB As Double, linRgb As Variant, es As clsMeshPart
    Dim nR As Long, j As Long, j0 As Long, ring As Variant, j_start As Long, lats(0 To 6) As Double
    Dim k As Long, cols() As Variant, nc As Long, a_ As Long, q0 As Variant, q1 As Variant, q2 As Variant, q3 As Variant
    Dim lastC As Collection, rp2 As clsMeshPart, i As Long, cen As Variant, Lx As Double, pl(0 To 3) As Variant
    Dim sl As Double, sn As Double, ztop As Double
    d_e = es_geom(1): n_e = es_geom(2): bB = es_geom(3)
    If StartsWith(PS("es_lining"), "Veg") Then
        linRgb = RGB3(108, 160, 80)
    ElseIf StartsWith(PS("es_lining"), "Rip") Then
        linRgb = RGB3(125, 125, 122)
    Else
        linRgb = RGB3(200, 200, 196)
    End If
    Set es = NewPart("Emergency spillway", "SWM-Emergency-Spillway", linRgb, 0#)
    ' profile points across the embankment on the spillway side at lateral offsets -B/2..B/2
    nR = UBound(grade_rings) + 1
    j0 = 0
    For j = 0 To nR - 1
        ring = grade_rings(j)
        If ring(ea(edge_es))(2) >= ZSp() - 0.000001 Or ring(eb(edge_es))(2) >= ZSp() - 0.000001 Then
            j0 = j
            Exit For
        End If
    Next j
    j_start = j0 - 1
    If j_start < 0 Then j_start = 0
    For k = 0 To 6
        lats(k) = -bB / 2 + bB * k / 6#
    Next k
    nc = nR - j_start
    ReDim cols(0 To nc - 1, 0 To 6)
    For j = j_start To nR - 1
        For k = 0 To 6
            cols(j - j_start, k) = RingPt(grade_rings(j), lats(k))
        Next k
    Next j
    For a_ = 0 To nc - 2
        For k = 0 To 5
            q0 = cols(a_, k): q1 = cols(a_, k + 1): q2 = cols(a_ + 1, k + 1): q3 = cols(a_ + 1, k)
            If Not IsEmpty(q0) Then
                If Not IsEmpty(q1) Then
                    If Not IsEmpty(q2) Then
                        If Not IsEmpty(q3) Then es.AddFace Array(q0, q1, q2, q3)
                    End If
                End If
            End If
        Next k
    Next a_
    ' exit apron beyond the toe
    Set lastC = New Collection
    For k = 0 To 6
        If Not IsEmpty(cols(nc - 1, k)) Then lastC.Add cols(nc - 1, k)
    Next k
    If lastC.Count > 0 And PB("apron") Then
        Set rp2 = Nothing
        For i = 1 To mParts.Count
            If mParts.Item(i).LevelName = "SWM-Riprap" Then
                Set rp2 = mParts.Item(i)
                Exit For
            End If
        Next i
        If rp2 Is Nothing Then Set rp2 = NewPart("Riprap", "SWM-Riprap", RGB3(120, 120, 118), 0#)
        cen = lastC.Item((lastC.Count \ 2) + 1)
        Lx = 10#
        For k = 0 To 3
            Select Case k
                Case 0: sl = -1: sn = 0
                Case 1: sl = 1: sn = 0
                Case 2: sl = 1: sn = 1
                Case 3: sl = -1: sn = 1
            End Select
            pl(k) = P2(cen(0) + d_e(0) * sl * bB / 2 + n_e(0) * sn * Lx, _
                       cen(1) + d_e(1) * sl * bB / 2 + n_e(1) * sn * Lx)
        Next k
        ztop = cen(2) - 0.05
        rp2.AddPlanPrism pl, ztop - PD("apron_t"), ztop
    End If
End Sub

Private Sub BuildForebay()
    Dim fbp As clsMeshPart, xf As Double, hh As Double, s As Double, zf As Double, w_in As Double, wf As Double
    Dim half As Double, cw As Double, m As Double, lp As Variant, caps As Collection
    Set fbp = NewPart("Forebay berm", "SWM-Forebay", RGB3(130, 128, 120), 0#)
    xf = RD("fb_x")
    hh = PD("fb_berm_h")
    s = PD("s_bot") / 100#
    zf = z_out + s * (PD("L") / 2# - xf)
    w_in = PD("W") * PD("inlet_ratio")
    wf = w_in + (PD("W") - w_in) * ((xf + PD("L") / 2#) / PD("L"))
    half = wf / 2# + PD("m_in") * hh
    cw = 2#: m = 2#
    lp = Array(P2(-cw / 2 - m * hh, 0#), P2(cw / 2 + m * hh, 0#), P2(cw / 2, hh), P2(-cw / 2, hh))
    Set caps = New Collection
    caps.Add lp
    add_extruded_profile fbp, lp, caps, P3(xf, -half, zf), P3(1#, 0#, 0#), P3(0#, 0#, 1#), P3(0#, 1#, 0#), 2 * half
End Sub

Private Sub BuildWater()
    Dim k As Long, nm As String, lv As String, rgbV As Variant, tr As Double, zz As Double
    Dim poly As Variant, wp As clsMeshPart
    For k = 0 To 3
        Select Case k
            Case 0: nm = "Permanent pool": lv = "SWM-Water-PermanentPool": rgbV = RGB3(38, 98, 160): tr = 0.35: zz = PD("z_pool")
            Case 1: nm = "WQ WSEL": lv = "SWM-Water-WQ": rgbV = RGB3(120, 200, 235): tr = 0.55: zz = PD("z_wq")
            Case 2: nm = "Design storm WSEL": lv = "SWM-Water-Design": rgbV = RGB3(70, 150, 220): tr = 0.6: zz = PD("z_des")
            Case 3: nm = "100-yr WSEL": lv = "SWM-Water-Q100": rgbV = RGB3(35, 95, 200): tr = 0.65: zz = PD("z_100")
        End Select
        If k > 0 Or wet Then
            poly = water_poly(zz)
            If modGeom.NPts(poly) >= 3 Then
                Set wp = NewPart(nm, lv, rgbV, tr)
                wp.Elev = zz
                wp.AddFace poly
            End If
        End If
    Next k
End Sub

' ================================================================ item data
' Per-level item values for the WQ / design / 100-yr water surfaces: each surface carries
' only its own elevation and the calculations for that water surface.
Public Function water_items() As Object
    Dim outD As Object, vals As Object, pool As Double, k As Long, lv As String, zz As Double, vol As Double
    Dim a As Double, dT As Double, bw As Double, cl As Variant, n As Long, i As Long, length As Double
    Dim zb As Double, zbMin As Double, zbMax As Double, q As Variant, q1 As Variant
    Set outD = CreateObject("Scripting.Dictionary")
    If wet Then pool = PD("z_pool") Else pool = z_out
    For k = 0 To 2
        Select Case k
            Case 0: lv = "SWM-Water-WQ": zz = PD("z_wq"): vol = RD("V_wq")
            Case 1: lv = "SWM-Water-Design": zz = PD("z_des"): vol = RD("V_des")
            Case 2: lv = "SWM-Water-Q100": zz = PD("z_100"): vol = RD("V_100")
        End Select
        a = area(zz)
        Set vals = CreateObject("Scripting.Dictionary")
        vals.Item("Elevation") = RoundN(zz, 2)
        vals.Item("Depth_ft") = RoundN(zz - pool, 2)
        vals.Item("SurfaceArea_sf") = RoundN(a, 0)
        vals.Item("SurfaceArea_ac") = RoundN(a / 43560#, 3)
        vals.Item("Volume_cf") = RoundN(vol, 0)
        vals.Item("Volume_acft") = RoundN(vol / 43560#, 3)
        If k = 0 Then
            vals.Item("Drawdown_hr") = RoundN(RD("drawdown_hr"), 1)
            vals.Item("WQOrifice_in") = RoundN(PD("wq_orifice_in"), 2)
        ElseIf k = 2 Then
            vals.Item("Freeboard_ft") = RoundN(z_top - PD("z_100"), 2)
            vals.Item("TopOfEmbankment") = RoundN(z_top, 2)
        End If
        outD.Add lv, vals
    Next k
    If PB("trench") Then
        dT = PD("trench_d"): bw = PD("trench_bw")
        cl = crest_cl
        n = modGeom.NPts(cl)
        length = 0#
        For i = 0 To n - 1
            q = cl(i): q1 = cl((i + 1) Mod n)
            length = length + Hypot(q1(0) - q(0), q1(1) - q(1))
        Next i
        For i = 0 To n - 1
            q = cl(i)
            zb = MinD(zg(q(0), q(1)), z_top) - dT
            If i = 0 Then
                zbMin = zb: zbMax = zb
            Else
                If zb < zbMin Then zbMin = zb
                If zb > zbMax Then zbMax = zb
            End If
        Next i
        Set vals = CreateObject("Scripting.Dictionary")
        vals.Item("Depth_ft") = RoundN(dT, 2)
        vals.Item("BottomWidth_ft") = RoundN(bw, 2)
        vals.Item("TopWidth_ft") = RoundN(bw + 2 * dT, 2)
        vals.Item("SideSlope") = "1H:1V"
        vals.Item("Length_ft") = RoundN(length, 1)
        vals.Item("BottomElev_min") = RoundN(zbMin, 2)
        vals.Item("BottomElev_max") = RoundN(zbMax, 2)
        vals.Item("Excavation_cy") = RoundN((bw + dT) * dT * length / 27#, 0)
        vals.Item("MinDepthReq_ft") = 4#
        vals.Item("DepthCheck") = IIfS(dT >= 4# - 0.000001, "PASS", "WARN - less than 4 ft")
        vals.Item("VDOTReference") = "VDOT Drainage Manual Ch. 11, Sec. 11.6.4"
        outD.Add "SWM-Cutoff-Trench", vals
    End If
    If PB("trash_rack") Then
        Set vals = CreateObject("Scripting.Dictionary")
        If Circ Then
            vals.Item("Standard") = "VDOT Std. SWM-DR (circular riser)"
            vals.Item("Material") = RackSpec.Item("mat")
            vals.Item("RiserID_in") = RackSpec.Item("id")
            vals.Item("RiserOD_in") = RackSpec.Item("od")
            vals.Item("TopDia_A_in") = RackSpec.Item("A")
            vals.Item("FrameDia_B_in") = RackSpec.Item("B")
            vals.Item("SkirtHeight_C_in") = RackSpec.Item("C")
            vals.Item("OpeningDepth_D_in") = RackSpec.Item("D")
            vals.Item("BoltCircle_E_in") = RackSpec.Item("E")
            vals.Item("MountingHardware") = RACK_HARDWARE()
            vals.Item("AccessDoor") = IIfS(RackSpec.Item("door"), "Required - hinged, lockable, min. 2' x 2' clear opening", "Not required")
            vals.Item("AntiVortexPlate") = IIfS(PB("anti_vortex"), "Yes", "No")
            vals.Item("VDOTReference") = "VDOT Std. SWM-DR"
            If RackSpec.Item("wt") > 0 Then vals.Item("Weight_lb") = RackSpec.Item("wt")
        Else
            vals.Item("Standard") = "VDOT Std. SWM-1 (rectangular riser) top grate + WQ orifice cage"
            vals.Item("AntiVortexPlate") = IIfS(PB("anti_vortex"), "Yes", "No")
            vals.Item("VDOTReference") = "VDOT Std. SWM-1"
        End If
        outD.Add "SWM-Trash-Rack", vals
    End If
    Set water_items = outD
End Function

' Basin-wide values written to the 'SWM Basin Element' item type.
Public Function item_data(ByVal basinId As String) As Object
    Dim dd As Object
    Set dd = CreateObject("Scripting.Dictionary")
    dd.Item("BasinID") = basinId
    dd.Item("BasinType") = PS("basin_type")
    dd.Item("BasinFloor") = z_out
    dd.Item("RiserCrest") = PD("z_riser")
    dd.Item("WQ_WSEL") = PD("z_wq")
    dd.Item("Design_WSEL") = PD("z_des")
    dd.Item("Q100_WSEL") = PD("z_100")
    dd.Item("TopOfEmbankment") = z_top
    dd.Item("Storage100_cf") = RoundN(RD("V_100"), 0)
    dd.Item("Barrel") = CStr(Fix(PyRound0(PD("barrel_d_in")))) & " in. " & Split(PS("pipe_mat"), " (")(0)
    Set item_data = dd
End Function

' Python round(x) (half to even)
Private Function PyRound0(ByVal x As Double) As Double
    PyRound0 = Round(x, 0)
End Function

' ------------------------------------------------------------ plan helpers
' Centre-line section along local X (through riser and barrel). Returns array of P2(x, z).
Public Function section_profile() As Variant
    Dim nR As Long, j As Long, ring As Variant, rq As Variant, lq As Variant
    Dim ptsL() As Variant, ptsR() As Variant, outA() As Variant, k As Long
    nR = UBound(grade_rings) + 1
    ReDim ptsL(0 To nR - 1)
    ReDim ptsR(0 To nR - 1)
    For j = 0 To nR - 1
        ring = grade_rings(j)
        rq = emid(ring, 1)
        lq = emid(ring, 3)
        If Not Tin Is Nothing And j = nR - 1 Then
            rq = Daylight(emid(grade_rings(j - 1), 1), rq)
            lq = Daylight(emid(grade_rings(j - 1), 3), lq)
        End If
        ptsR(j) = P2(rq(0), rq(2))
        ptsL(j) = P2(lq(0), lq(2))
    Next j
    ReDim outA(0 To 2 * nR - 1)
    k = 0
    For j = nR - 1 To 0 Step -1
        outA(k) = ptsL(j): k = k + 1
    Next j
    For j = 0 To nR - 1
        outA(k) = ptsR(j): k = k + 1
    Next j
    section_profile = outA
End Function

' ------------------------------------------------------- proposed contours
' Slice the finished-grade surface at the contour interval.
' Returns Collection of Array(z, is_major, pts) in local basin coordinates.
Public Function proposed_contours() As Collection
    Dim outC As Collection, iv As Double, maj As Double, part As clsMeshPart, fi As Long, fc_ As Variant, fv As Variant
    Dim nf As Long, k As Long, nT As Long, tx() As Double, ty() As Double, tz() As Double
    Dim zmn As Double, zmx As Double, k0 As Long, k1 As Long, kk As Long, zz As Double, ze As Double
    Dim segs As Collection, t As Long, eI As Long, ia As Long, ib As Long, nh As Long, u As Double
    Dim hx(0 To 2) As Double, hy(0 To 2) As Double, isMajor As Boolean, lines As Collection, pl As Variant
    Dim li As Long, np As Long, sLen As Double, i As Long
    Set outC = New Collection
    iv = MaxD(CDbl(P.Item("ct_int")), 0.01)
    maj = iv * MaxD(CDbl(Fix(CDbl(P.Item("ct_major")))), 1#)
    Set part = GradeMesh()
    nT = 0
    For Each fv In part.Faces
        nf = modGeom.NPts(fv)
        If nf > 2 Then nT = nT + nf - 2
    Next fv
    If nT = 0 Then
        Set proposed_contours = outC
        Exit Function
    End If
    ReDim tx(0 To 3 * nT - 1): ReDim ty(0 To 3 * nT - 1): ReDim tz(0 To 3 * nT - 1)
    t = 0
    For Each fv In part.Faces
        fc_ = fv
        nf = modGeom.NPts(fc_)
        For k = 1 To nf - 2
            tx(3 * t) = fc_(0)(0): ty(3 * t) = fc_(0)(1): tz(3 * t) = fc_(0)(2)
            tx(3 * t + 1) = fc_(k)(0): ty(3 * t + 1) = fc_(k)(1): tz(3 * t + 1) = fc_(k)(2)
            tx(3 * t + 2) = fc_(k + 1)(0): ty(3 * t + 2) = fc_(k + 1)(1): tz(3 * t + 2) = fc_(k + 1)(2)
            t = t + 1
        Next k
    Next fv
    Set proposed_contours = SliceTris(tx, ty, tz, nT, iv, maj)
End Function

' Existing-ground contours inside the basin footprint (toe of the embankment / daylight line),
' sampled from the ground TIN. Returns Collection of Array(z, major, pts) in local coordinates.
Public Function existing_contours() As Collection
    Dim iv As Double, maj As Double, n As Long, i As Long, j As Long, nx As Long, ny As Long
    Dim x0 As Double, x1 As Double, y0 As Double, y1 As Double, stp As Double
    Dim gx() As Double, gy() As Double, gz() As Double, nT As Long, t As Long
    Dim tx() As Double, ty() As Double, tz() As Double, ii As Variant, jj As Variant, cI As Long
    iv = MaxD(CDbl(P.Item("ct_int")), 0.01)
    maj = iv * MaxD(CDbl(Fix(CDbl(P.Item("ct_major")))), 1#)
    n = 0
    If IsArray(toe) Then n = modGeom.NPts(toe)
    If n < 3 Then
        Set existing_contours = New Collection
        Exit Function
    End If
    x0 = toe(0)(0): x1 = x0: y0 = toe(0)(1): y1 = y0
    For i = 1 To n - 1
        If toe(i)(0) < x0 Then x0 = toe(i)(0)
        If toe(i)(0) > x1 Then x1 = toe(i)(0)
        If toe(i)(1) < y0 Then y0 = toe(i)(1)
        If toe(i)(1) > y1 Then y1 = toe(i)(1)
    Next i
    stp = MaxD(1#, MaxD(x1 - x0, y1 - y0) / 120#)
    nx = CLng(Ceil((x1 - x0) / stp)) + 1
    ny = CLng(Ceil((y1 - y0) / stp)) + 1
    ReDim gx(0 To nx): ReDim gy(0 To ny)
    For i = 0 To nx: gx(i) = x0 + i * stp: Next i
    For j = 0 To ny: gy(j) = y0 + j * stp: Next j
    ReDim gz(0 To nx, 0 To ny)
    For i = 0 To nx
        For j = 0 To ny
            gz(i, j) = -1E+300            ' sampled lazily
        Next j
    Next i
    ReDim tx(0 To 6 * nx * ny - 1): ReDim ty(0 To 6 * nx * ny - 1): ReDim tz(0 To 6 * nx * ny - 1)
    nT = 0
    For i = 0 To nx - 1
        For j = 0 To ny - 1
            If point_in_poly(gx(i) + stp / 2#, gy(j) + stp / 2#, toe) Then
                ii = Array(i, i + 1, i + 1, i, i + 1, i)
                jj = Array(j, j, j + 1, j, j + 1, j + 1)
                For cI = 0 To 5          ' triangles (a,b,c) and (a,c,d)
                    If gz(ii(cI), jj(cI)) = -1E+300 Then gz(ii(cI), jj(cI)) = zg(gx(ii(cI)), gy(jj(cI)))
                    t = 3 * nT + cI
                    tx(t) = gx(ii(cI)): ty(t) = gy(jj(cI)): tz(t) = gz(ii(cI), jj(cI))
                Next cI
                nT = nT + 2
            End If
        Next j
    Next i
    If nT = 0 Then
        Set existing_contours = New Collection
        Exit Function
    End If
    Set existing_contours = SliceTris(tx, ty, tz, nT, iv, maj)
End Function

' Slice triangles (flat x/y/z arrays, 3 per triangle) at every contour interval.
Private Function SliceTris(tx() As Double, ty() As Double, tz() As Double, ByVal nT As Long, _
                           ByVal iv As Double, ByVal maj As Double) As Collection
    Dim outC As Collection, k As Long, zmn As Double, zmx As Double, k0 As Long, k1 As Long, kk As Long
    Dim zz As Double, ze As Double, segs As Collection, t As Long, eI As Long, ia As Long, ib As Long
    Dim nh As Long, u As Double, hx(0 To 2) As Double, hy(0 To 2) As Double, isMajor As Boolean
    Dim lines As Collection, pl As Variant, li As Long, np As Long, sLen As Double, i As Long
    Set outC = New Collection
    Set SliceTris = outC
    zmn = tz(0): zmx = tz(0)
    For k = 1 To 3 * nT - 1
        If tz(k) < zmn Then zmn = tz(k)
        If tz(k) > zmx Then zmx = tz(k)
    Next k
    k0 = CLng(Fix(Ceil(zmn / iv - 0.000000001)))
    k1 = CLng(Fix(Floor(zmx / iv + 0.000000001)))
    If k1 - k0 > 1000 Then Exit Function
    If k1 < k0 Then Exit Function
    ' single pass over the triangles, bucketing segments by contour level (same order per level)
    Dim bk() As Collection, tmn As Double, tmx As Double, ka As Long, kb As Long
    ReDim bk(k0 To k1)
    For kk = k0 To k1
        Set bk(kk) = New Collection
    Next kk
    For t = 0 To nT - 1
        ia = 3 * t
        tmn = tz(ia): tmx = tmn
        If tz(ia + 1) < tmn Then tmn = tz(ia + 1)
        If tz(ia + 1) > tmx Then tmx = tz(ia + 1)
        If tz(ia + 2) < tmn Then tmn = tz(ia + 2)
        If tz(ia + 2) > tmx Then tmx = tz(ia + 2)
        If tmx > tmn Then
            ka = CLng(Fix(Floor((tmn - 0.00002) / iv))): If ka < k0 Then ka = k0
            kb = CLng(Fix(Ceil(tmx / iv))): If kb > k1 Then kb = k1
            For kk = ka To kb
                zz = RoundN(kk * iv, 6)
                ze = zz + 0.00001      ' avoid exact vertex hits (e.g. flat floors on a contour)
                If ze >= tmn And ze < tmx Then
                    nh = 0
                    For eI = 0 To 2
                        ia = 3 * t + eI
                        ib = 3 * t + ((eI + 1) Mod 3)
                        If (tz(ia) > ze) <> (tz(ib) > ze) Then
                            u = (ze - tz(ia)) / (tz(ib) - tz(ia))
                            hx(nh) = tx(ia) + u * (tx(ib) - tx(ia))
                            hy(nh) = ty(ia) + u * (ty(ib) - ty(ia))
                            nh = nh + 1
                        End If
                    Next eI
                    If nh = 2 Then
                        If Hypot(hx(1) - hx(0), hy(1) - hy(0)) > 0.01 Then
                            bk(kk).Add Array(P3(hx(0), hy(0), zz), P3(hx(1), hy(1), zz))
                        End If
                    End If
                End If
            Next kk
        End If
    Next t
    For kk = k0 To k1
        zz = RoundN(kk * iv, 6)
        Set segs = bk(kk)
        isMajor = (Abs(zz / maj - Round(zz / maj)) < 0.000001)
        Set lines = Chain(segs)
        For li = 1 To lines.Count
            pl = lines.Item(li)
            np = modGeom.NPts(pl)
            If np >= 2 Then
                sLen = 0#
                For i = 1 To np - 1
                    sLen = sLen + Hypot(pl(i)(0) - pl(i - 1)(0), pl(i)(1) - pl(i - 1)(1))
                Next i
                If sLen > 0.5 Then outC.Add Array(zz, isMajor, pl)
            End If
        Next li
    Next kk
End Function

' Endpoint hash for Chain: keys are (Round(x/tol), Round(y/tol)); entries keep insertion order.
Private Function CkFind(ByVal kx As Double, ByVal ky As Double, ByVal add As Boolean) As Long
    Dim h As Double, bI As Long, k As Long
    h = Abs(kx * 1000003# + ky)
    h = h - Int(h / mCkM) * mCkM
    bI = CLng(h): If bI < 0 Or bI >= mCkM Then bI = 0
    k = mCkBucket(bI)
    Do While k >= 0
        If mCkX(k) = kx And mCkY(k) = ky Then
            CkFind = k
            Exit Function
        End If
        k = mCkNextK(k)
    Loop
    If Not add Then
        CkFind = -1
        Exit Function
    End If
    k = mCkNK
    mCkX(k) = kx: mCkY(k) = ky: mCkHead(k) = -1: mCkTail(k) = -1
    mCkNextK(k) = mCkBucket(bI): mCkBucket(bI) = k
    mCkNK = k + 1
    CkFind = k
End Function

' Join 2-point segments into polylines by matching end points. Returns Collection of point arrays.
Private Function Chain(segs As Collection, Optional ByVal tol As Double = 0.005) As Collection
    Dim ns As Long, i As Long, eI As Long, used() As Boolean, it As Variant
    Dim sg() As Variant, lines() As Variant, nl As Long, ln() As Variant, nln As Long
    Dim merged As Boolean, ra As Long, rb As Long, la As Variant, lb As Variant
    Dim aa As Variant, bb As Variant, j As Long, outC As Collection, rv As Long
    Dim k As Long, ne As Long, q As Variant
    Set outC = New Collection
    ns = segs.Count
    If ns = 0 Then
        Set Chain = outC
        Exit Function
    End If
    ReDim sg(0 To ns - 1)
    ReDim used(0 To ns - 1)
    mCkM = 2 * ns + 1
    ReDim mCkBucket(0 To mCkM - 1)
    For i = 0 To mCkM - 1
        mCkBucket(i) = -1
    Next i
    ReDim mCkX(0 To 2 * ns - 1): ReDim mCkY(0 To 2 * ns - 1): ReDim mCkNextK(0 To 2 * ns - 1)
    ReDim mCkHead(0 To 2 * ns - 1): ReDim mCkTail(0 To 2 * ns - 1)
    ReDim mCeSeg(0 To 2 * ns - 1): ReDim mCeEnd(0 To 2 * ns - 1): ReDim mCeNext(0 To 2 * ns - 1)
    mCkNK = 0: ne = 0
    i = 0
    For Each it In segs
        sg(i) = it
        For eI = 0 To 1
            q = it(eI)
            k = CkFind(Round(q(0) / tol), Round(q(1) / tol), True)
            mCeSeg(ne) = i: mCeEnd(ne) = eI: mCeNext(ne) = -1
            If mCkTail(k) < 0 Then mCkHead(k) = ne Else mCeNext(mCkTail(k)) = ne
            mCkTail(k) = ne
            ne = ne + 1
        Next eI
        i = i + 1
    Next it
    ReDim lines(0 To ns - 1)
    nl = 0
    For i = 0 To ns - 1
        If Not used(i) Then
            used(i) = True
            ReDim ln(0 To 15)
            ln(0) = sg(i)(0): ln(1) = sg(i)(1): nln = 2
            ChainExtend ln, nln, used, sg, tol
            ' reverse
            For j = 0 To (nln \ 2) - 1
                aa = ln(j): ln(j) = ln(nln - 1 - j): ln(nln - 1 - j) = aa
            Next j
            ChainExtend ln, nln, used, sg, tol
            ReDim Preserve ln(0 To nln - 1)
            lines(nl) = ln
            nl = nl + 1
        End If
    Next i
    ' join pieces whose ends nearly touch (T-junctions between mesh patches).
    ' Same first-match order as an exhaustive restart scan: pairs (x,y) with x < hot
    ' already failed against every line except the one just merged (index hot).
    Dim sx() As Double, sy() As Double, ex() As Double, ey() As Double, hot As Long, x As Long, y As Long, ddx As Double, ddy As Double
    ReDim sx(0 To nl - 1): ReDim sy(0 To nl - 1): ReDim ex(0 To nl - 1): ReDim ey(0 To nl - 1)
    For i = 0 To nl - 1
        ChainEnds lines(i), sx(i), sy(i), ex(i), ey(i)
    Next i
    hot = 0
    merged = True
    Do While merged And nl > 1
        merged = False
        For x = 0 To nl - 1
            For y = x + 1 To nl - 1
                If x < hot And y <> hot Then GoTo NextY
                For rv = 0 To 3
                    Select Case rv
                        Case 0: ddx = ex(x) - sx(y): ddy = ey(x) - sy(y)
                        Case 1: ddx = ex(x) - ex(y): ddy = ey(x) - ey(y)
                        Case 2: ddx = sx(x) - sx(y): ddy = sy(x) - sy(y)
                        Case Else: ddx = sx(x) - ex(y): ddy = sy(x) - ey(y)
                    End Select
                    ' Hypot >= max(|dx|,|dy|), so this cheap reject never changes the result
                    If Abs(ddx) < 0.05 Then
                        If Abs(ddy) < 0.05 Then merged = (Hypot(ddx, ddy) < 0.05)
                    End If
                    If merged Then
                        ra = rv \ 2: rb = rv Mod 2
                        la = lines(x): lb = lines(y)
                        If ra = 1 Then aa = ArrRev(la) Else aa = la
                        If rb = 1 Then bb = ArrRev(lb) Else bb = lb
                        lines(x) = ArrConcat(aa, ArrSlice(bb, 1, modGeom.NPts(bb)))
                        ChainEnds lines(x), sx(x), sy(x), ex(x), ey(x)
                        For j = y To nl - 2
                            lines(j) = lines(j + 1)
                            sx(j) = sx(j + 1): sy(j) = sy(j + 1): ex(j) = ex(j + 1): ey(j) = ey(j + 1)
                        Next j
                        nl = nl - 1
                        hot = x
                        Exit For
                    End If
                Next rv
                If merged Then Exit For
NextY:
            Next y
            If merged Then Exit For
        Next x
    Loop
    For i = 0 To nl - 1
        outC.Add lines(i)
    Next i
    Set Chain = outC
End Function

Private Sub ChainEnds(ln As Variant, ByRef sx As Double, ByRef sy As Double, ByRef ex As Double, ByRef ey As Double)
    Dim n As Long
    n = modGeom.NPts(ln)
    sx = ln(0)(0): sy = ln(0)(1): ex = ln(n - 1)(0): ey = ln(n - 1)(1)
End Sub

Private Sub ChainExtend(ByRef ln() As Variant, ByRef nln As Long, ByRef used() As Boolean, _
                        sg() As Variant, ByVal tol As Double)
    Dim k As Long, e As Long, jj As Long, ee As Long, q As Variant
    Do
        q = ln(nln - 1)
        k = CkFind(Round(q(0) / tol), Round(q(1) / tol), False)
        jj = -1
        If k >= 0 Then
            e = mCkHead(k)
            Do While e >= 0
                If Not used(mCeSeg(e)) Then
                    jj = mCeSeg(e): ee = mCeEnd(e)
                    Exit Do
                End If
                e = mCeNext(e)
            Loop
        End If
        If jj < 0 Then Exit Sub
        used(jj) = True
        If nln > UBound(ln) Then ReDim Preserve ln(0 To 2 * (UBound(ln) + 1) - 1)
        ln(nln) = sg(jj)(1 - ee)
        nln = nln + 1
    Loop
End Sub

' Contour linework broken at label gaps, plus the labels.
' Returns Array(lines, labels): lines = Collection of Array(z, major, pts),
' labels = Collection of Array(x, y, z, angle_deg, text, major).
Public Function contour_annotation() As Variant
    If mCtAnnOk Then
        contour_annotation = mCtAnn
        Exit Function
    End If
    mCtAnn = contour_annotation_ex(proposed_contours(), PS("ct_label"), CDbl(P.Item("ct_text_h")), CDbl(P.Item("ct_label_sp")))
    mCtAnnOk = True
    contour_annotation = mCtAnn
End Function

' Python _contour_annotation(cts, mode, h, spacing): the plan sheet passes its own contours, height and spacing.
Public Function contour_annotation_ex(cts As Collection, ByVal mode As String, ByVal textH As Double, _
                                      ByVal labelSp As Double) As Variant
    Dim hT As Double, spacing As Double, iv As Double, dec As Long
    Dim lines As Collection, labels As Collection, itv As Variant, it As Variant, zz As Double, major As Boolean
    Dim pl As Variant, np As Long, want As Boolean, cum() As Double, i As Long, Ltot As Double, txt As String
    Dim gap As Double, st() As Double, nst As Long, n As Long, k As Long, cutA() As Double, cutB() As Double
    Dim s As Double, a As Double, b As Double, pa_ As Variant, pb_ As Variant, ang As Double, c As Variant
    Dim s0 As Double, piece As Variant
    hT = MaxD(textH, 0.01)
    spacing = MaxD(labelSp, 5#)
    iv = CDbl(P.Item("ct_int"))
    If Abs(iv - Round(iv)) < 0.000000001 Then
        dec = 0
    ElseIf Abs(iv * 10 - Round(iv * 10)) < 0.000000001 Then
        dec = 1
    Else
        dec = 2
    End If
    Set lines = New Collection
    Set labels = New Collection
    For Each itv In cts
        it = itv
        zz = it(0): major = it(1): pl = it(2)
        want = StartsWith(mode, "All")
        If Not want Then
            If StartsWith(mode, "Major") And major Then want = True
        End If
        np = modGeom.NPts(pl)
        ReDim cum(0 To np - 1)
        cum(0) = 0#
        For i = 1 To np - 1
            cum(i) = cum(i - 1) + Hypot(pl(i)(0) - pl(i - 1)(0), pl(i)(1) - pl(i - 1)(1))
        Next i
        Ltot = cum(np - 1)
        txt = F(zz, dec)
        gap = Len(txt) * 0.8 * hT + 1# * hT
        If (Not want) Or Ltot < 2.5 * gap Then
            lines.Add Array(zz, major, pl)
        Else
            If Ltot < spacing Then
                nst = 1
                ReDim st(0 To 0)
                st(0) = Ltot / 2#
            Else
                n = CLng(MaxD(1#, Floor(Ltot / spacing)))
                nst = n
                ReDim st(0 To n - 1)
                For k = 0 To n - 1
                    st(k) = (k + 0.5) * Ltot / n
                Next k
            End If
            ReDim cutA(0 To nst - 1)
            ReDim cutB(0 To nst - 1)
            For k = 0 To nst - 1
                s = st(k)
                a = s - gap / 2#: b = s + gap / 2#
                pa_ = AtS(pl, cum, a): pb_ = AtS(pl, cum, b)
                ang = Deg(Atan2(pb_(1) - pa_(1), pb_(0) - pa_(0)))
                If ang > 90# Then
                    ang = ang - 180#
                ElseIf ang <= -90# Then
                    ang = ang + 180#
                End If
                c = AtS(pl, cum, s)
                labels.Add Array(c(0), c(1), zz, ang, txt, major)
                cutA(k) = a: cutB(k) = b
            Next k
            s0 = 0#
            For k = 0 To nst - 1
                piece = SubS(pl, cum, s0, cutA(k))
                If modGeom.NPts(piece) >= 2 Then lines.Add Array(zz, major, piece)
                s0 = cutB(k)
            Next k
            piece = SubS(pl, cum, s0, Ltot)
            If modGeom.NPts(piece) >= 2 Then lines.Add Array(zz, major, piece)
        End If
    Next itv
    contour_annotation_ex = Array(lines, labels)
End Function

' Python grade_faces(): faces of the finished-grade surface (local feet).
Public Function grade_faces() As Collection
    Set grade_faces = GradeMesh().Faces
End Function

' Python _slice_tris: triangles as flat x/y/z arrays (3 entries per triangle).
Public Function slice_tris(tx() As Double, ty() As Double, tz() As Double, ByVal nT As Long, _
                           ByVal iv As Double, ByVal maj As Double) As Collection
    If nT <= 0 Then
        Set slice_tris = New Collection
        Exit Function
    End If
    Set slice_tris = SliceTris(tx, ty, tz, nT, iv, maj)
End Function

' Python _at
Private Function AtS(pl As Variant, cum() As Double, ByVal s As Double) As Variant
    Dim np As Long, i As Long, seg As Double, t As Double
    np = modGeom.NPts(pl)
    s = MinD(MaxD(s, 0#), cum(np - 1))
    For i = 1 To np - 1
        If cum(i) >= s - 0.000000000001 Then
            seg = cum(i) - cum(i - 1)
            If seg > 0.000000000001 Then t = (s - cum(i - 1)) / seg Else t = 0#
            AtS = lerp3(pl(i - 1), pl(i), t)
            Exit Function
        End If
    Next i
    AtS = pl(np - 1)
End Function

' Python _sub
Private Function SubS(pl As Variant, cum() As Double, ByVal a As Double, ByVal b As Double) As Variant
    Dim outC As Collection, np As Long, i As Long
    If b - a < 0.000001 Then
        SubS = Empty
        Exit Function
    End If
    Set outC = New Collection
    outC.Add AtS(pl, cum, a)
    np = modGeom.NPts(pl)
    For i = 0 To np - 1
        If a < cum(i) And cum(i) < b Then outC.Add pl(i)
    Next i
    outC.Add AtS(pl, cum, b)
    SubS = ColToArr(outC)
End Function

' Returns Collection of Array(label, value)
Public Function summary_rows() As Collection
    Dim rows As Collection, s As String, cr As Double, crTop As Double
    Set rows = New Collection
    If Not Tin Is Nothing Then
        s = "Contour TIN (" & IntS(Tin.NPts) & " pts)"
    Else
        s = "Planar El. " & F(PD("z_eg"), 2)
    End If
    rows.Add Array("Existing ground", s)
    rows.Add Array("Top of embankment", F(z_top, 2))
    rows.Add Array("Required freeboard", F(RD("fb_req"), 1) & " ft")
    rows.Add Array("100-yr WSEL", F(PD("z_100"), 2))
    rows.Add Array("Auxiliary spillway crest", IIfS(Not IsNull(z_sp), FSp(), "none"))
    If Not IsNull(z_sp) Then
        s = F(RD("es_B"), 1) & " ft (req. " & F(RD("es_L_req"), 1) & ")"
    Else
        s = "-"
    End If
    rows.Add Array("Auxiliary spillway width", s)
    rows.Add Array(IIfS(Circ, "Riser crest (SWM-DR)", "Riser crest (SWM-1)"), F(PD("z_riser"), 2))
    If Circ Then
        rows.Add Array("Riser inside", IntS(RackSpec.Item("id")) & " in. I.D. / " & IntS(RackSpec.Item("od")) & _
                       " in. O.D. circular, wall " & F(RiserT, 2) & " ft")
    Else
        rows.Add Array("Riser inside", F(RiserLi, 1) & " x " & F(RiserWi, 1) & " ft, wall " & F(RiserT, 2) & " ft")
    End If
    rows.Add Array("Barrel", IntS(PD("barrel_d_in")) & " in. RCP, wall " & F(tw * 12, 2) & " in., L = " & _
                   F(RD("barrel_L"), 1) & " ft @ " & F(PD("barrel_s"), 2) & "%")
    rows.Add Array("Barrel inverts", "in " & F(PD("inv_in"), 2) & " / out " & F(inv_out, 2))
    rows.Add Array("Principal capacity @Q100", F(RD("Qp"), 1) & " cfs")
    If R.Exists("dam_H") Then s = F(RD("dam_H"), 1) & " ft" Else s = F(0#, 1) & " ft"
    rows.Add Array("Embankment height", s)
    cr = RD("corner_r")
    If cr > 0 Then
        crTop = cr + PD("m_in") * (z_top - z_out)
        s = "floor " & F(cr, 1) & " ft / top inside " & F(crTop, 1) & " ft / crest outside " & _
            F(crTop + PD("top_w"), 1) & " ft"
    Else
        s = "sharp (0)"
    End If
    rows.Add Array("Corner radius", s)
    rows.Add Array("WQ volume", F(RD("V_wq"), 0) & " cf")
    rows.Add Array("Design-storm volume", F(RD("V_des"), 0) & " cf")
    rows.Add Array("100-yr volume", F(RD("V_100"), 0) & " cf (" & F(RD("V_100") / 43560#, 2) & " ac-ft)")
    rows.Add Array("WQ drawdown", F(RD("drawdown_hr"), 1) & " hr")
    rows.Add Array("Excavation (cut)", F(RD("cut_cy"), 0) & " CY")
    rows.Add Array("Embankment (fill)", F(RD("fill_cy"), 0) & " CY")
    If StartsWith(PS("seepage"), "Anti") Then
        rows.Add Array("Anti-seep collars", IntS(RD("n_collars")) & " @ " & F(PD("collar_p"), 1) & " ft projection")
    End If
    If PB("trash_rack") And Circ Then
        rows.Add Array("Trash rack (SWM-DR)", RackDesc(False))
        rows.Add Array("Rack mounting", "8 - 1/2"" x 6"" adhesive bolts on E")
        rows.Add Array("Rack access door", IIfS(RackSpec.Item("door"), "Req'd, lockable 2' x 2' min.", "Not required"))
    End If
    If PB("anti_vortex") Then
        rows.Add Array("Anti-vortex plate", "Provided (on top of riser)")
    End If
    If PB("forebay") Then
        rows.Add Array("Forebay", F(RD("fb_L"), 0) & " ft long, " & F(RD("fb_V"), 0) & " cf")
    End If
    If R.Exists("apron_L") Then
        rows.Add Array("Outlet riprap apron", "La = " & F(RD("apron_L"), 1) & " ft")
    End If
    Set summary_rows = rows
End Function

Private Function FSp() As String
    If IsNull(z_sp) Then FSp = "" Else FSp = F(ZSp(), 2)
End Function
