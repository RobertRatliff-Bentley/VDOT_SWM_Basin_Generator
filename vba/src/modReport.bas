Attribute VB_Name = "modReport"
'==========================================================================
'  PDF design report (port of calc_details / report_dim_rows / report_html /
'  html_to_pdf / write_pdf_report in VDOT_SWM_Basin_Generator.py).
'  Formulas use HTML entities only so the text matches the Python edition.
'==========================================================================
Option Explicit

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)

Private Const REPORT_SS As Double = 3#

Private mBuf() As String
Private mN As Long

' ---------------------------------------------------------------- helpers
Private Function pd(d As clsBasinDesign, ByVal k As String) As Double
    pd = CDbl(d.P.Item(k))
End Function

Private Function rd(d As clsBasinDesign, ByVal k As String) As Double
    rd = CDbl(d.R.Item(k))
End Function

Private Function pb(d As clsBasinDesign, ByVal k As String) As Boolean
    pb = CBool(d.P.Item(k))
End Function

Private Function Esc(ByVal s As String) As String
    Esc = Replace(Replace(Replace(s, "&", "&amp;"), "<", "&lt;"), ">", "&gt;")
End Function

Private Function SubT(ByVal a As String, ByVal b As String) As String
    SubT = a & "<sub>" & b & "</sub>"
End Function

Private Function RpPyStr(v As Variant) As String
    Dim s As String
    Select Case VarType(v)
        Case vbBoolean
            If v Then RpPyStr = "True" Else RpPyStr = "False"
        Case vbDouble, vbSingle, vbCurrency, vbDecimal
            If CDbl(v) = Int(CDbl(v)) And Abs(CDbl(v)) < 1E+15 Then
                RpPyStr = Format$(CDbl(v), "0") & ".0"
                If CDbl(v) = 0 Then RpPyStr = "0.0"
            Else
                s = Trim$(Str$(CDbl(v)))
                If Left$(s, 1) = "." Then s = "0" & s
                If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
                RpPyStr = s
            End If
        Case vbNull, vbEmpty
            RpPyStr = "None"
        Case Else
            RpPyStr = CStr(v)
    End Select
End Function

Private Sub Ap(ByVal s As String)
    If mN > UBound(mBuf) Then ReDim Preserve mBuf(0 To 2 * mN + 16)
    mBuf(mN) = s
    mN = mN + 1
End Sub

Private Sub Row3(rows As Collection, ByVal a As String, ByVal f As String, ByVal v As String)
    rows.Add Array(a, f, v)
End Sub

' ---------------------------------------------------------------- calc_details
Public Function CalcDetails(d As clsBasinDesign) As Collection
    Dim S As Collection, rows As Collection, z100 As Double, fb As Double, s1 As String
    Dim h_w As Double, li As Double, wi As Double, Pw As Double, A_top As Double, fP As String, fA As String
    Dim Dd As Double, Ab As Double, Kp As Double, Hb As Double, Lb As Double, ctl As String, qmin As Double
    Dim q100 As Double, h As Double, q_req As Double, Lreq As Double, less As String, i As Long
    Dim nms As Variant, ks As Variant, zks As Variant, dob As Double, Ao As Double, zc As Double
    Dim y As Double, sl As Double, ro As Variant, lo As Double, wo As Double, bl As Double, bw As Double
    Dim h_wall As Double, fShape As Double, v_walls As Double, v_base As Double, h_sub As Double
    Dim wgt As Double, upl As Double, Q As Double, La As Double, damH As Double
    Dim cands As Variant, cnm As Variant
    Set S = New Collection
    z100 = pd(d, "z_100")

    ' 1 -------- freeboard / top of embankment
    Set rows = New Collection
    fb = rd(d, "fb_req")
    Row3 rows, "100-yr WSEL", SubT("Z", "100") & " (routed, input)", F(z100, 2)
    If pb(d, "es") Then
        s1 = "FB = " & F(pd(d, "fb_es"), 1) & " ft min. (auxiliary spillway provided)"
    Else
        s1 = "FB = " & F(pd(d, "fb_noes"), 1) & " ft min. (no auxiliary spillway)"
    End If
    Row3 rows, "Required freeboard", s1, F(fb, 1) & " ft"
    If pd(d, "z_top_override") > 0 Then
        Row3 rows, "Top of embankment", SubT("Z", "top") & " = user override", F(d.z_top, 2)
    Else
        Row3 rows, "Top of embankment", SubT("Z", "top") & " = ceil[(" & SubT("Z", "100") & " + FB) &times; 10] / 10 = ceil[(" & _
             F(z100, 2) & " + " & F(fb, 1) & ") &times; 10] / 10", F(d.z_top, 2)
    End If
    Row3 rows, "Freeboard provided", SubT("Z", "top") & " &minus; " & SubT("Z", "100") & " = " & F(d.z_top, 2) & " &minus; " & F(z100, 2), _
         F(d.z_top - z100, 2) & " ft"
    Row3 rows, "Basin depth", SubT("Z", "top") & " &minus; " & SubT("Z", "floor") & " = " & F(d.z_top, 2) & " &minus; " & F(d.z_out, 2), _
         F(d.z_top - d.z_out, 2) & " ft"
    damH = 0#
    If d.R.Exists("dam_H") Then damH = rd(d, "dam_H")
    Row3 rows, "Embankment height", SubT("Z", "top") & " &minus; lowest fill toe / outlet ground", F(damH, 1) & " ft"
    S.Add Array("1. Freeboard and top of embankment", REF_MANUAL & " Sec. 11.6.6", rows)

    ' 2 -------- principal spillway capacity at Q100
    Set rows = New Collection
    h_w = z100 - pd(d, "z_riser")
    If h_w < 0# Then h_w = 0#
    li = d.RiserLi: wi = d.RiserWi
    If d.Circ Then
        Pw = PI_D * li: A_top = PI_D * li * li / 4#
        fP = "P = &pi; " & SubT("D", "r") & " = &pi; &times; " & F(li, 2)
        fA = "A = &pi; " & SubT("D", "r") & "<sup>2</sup> / 4 = &pi; &times; " & F(li, 2) & "<sup>2</sup> / 4"
    Else
        Pw = 2# * (li + wi): A_top = li * wi
        fP = "P = 2(L + W) = 2(" & F(li, 2) & " + " & F(wi, 2) & ")"
        fA = "A = L &times; W = " & F(li, 2) & " &times; " & F(wi, 2)
    End If
    Dd = pd(d, "barrel_d_in") / 12#
    Ab = PI_D * Dd * Dd / 4#
    Kp = 5087# * 0.013 * 0.013 / (pd(d, "barrel_d_in") ^ (4# / 3#))
    Hb = z100 - (d.inv_out + Dd / 2#)
    If Hb < 0# Then Hb = 0#
    Lb = rd(d, "barrel_L")
    ' Python: min((Qw, "riser weir"), (Qo, "riser orifice"), (Qb, "barrel (full flow)"))[1]
    cands = Array(Array(rd(d, "Qp_weir"), "riser weir"), Array(rd(d, "Qp_orif"), "riser orifice"), _
                  Array(rd(d, "Qp_barrel"), "barrel (full flow)"))
    qmin = CDbl(cands(0)(0)): ctl = CStr(cands(0)(1))
    For i = 1 To 2
        cnm = cands(i)
        If CDbl(cnm(0)) < qmin Or (CDbl(cnm(0)) = qmin And StrComp(CStr(cnm(1)), ctl, vbBinaryCompare) < 0) Then
            qmin = CDbl(cnm(0)): ctl = CStr(cnm(1))
        End If
    Next i
    Row3 rows, "Riser crest", SubT("Z", "riser") & " (input)", F(pd(d, "z_riser"), 2)
    Row3 rows, "Head on riser crest", "h = " & SubT("Z", "100") & " &minus; " & SubT("Z", "riser") & " = " & F(z100, 2) & " &minus; " & _
         F(pd(d, "z_riser"), 2), F(h_w, 2) & " ft"
    Row3 rows, "Riser weir length", fP, F(Pw, 2) & " ft"
    Row3 rows, "Riser top area", fA, F(A_top, 2) & " sf"
    Row3 rows, "Weir flow", SubT("Q", "w") & " = C P h<sup>1.5</sup> = 3.0 &times; " & F(Pw, 2) & " &times; " & F(h_w, 2) & "<sup>1.5</sup>", _
         F(rd(d, "Qp_weir"), 1) & " cfs"
    Row3 rows, "Orifice flow", SubT("Q", "o") & " = C A &radic;(2gh) = 0.6 &times; " & F(A_top, 2) & " &times; &radic;(2 &times; 32.2 &times; " & _
         F(h_w, 2) & ")", F(rd(d, "Qp_orif"), 1) & " cfs"
    Row3 rows, "Barrel area", SubT("A", "b") & " = &pi; D<sup>2</sup> / 4 = &pi; &times; " & F(Dd, 3) & "<sup>2</sup> / 4  (" & _
         CStr(Fix(pd(d, "barrel_d_in"))) & " in. RCP)", F(Ab, 2) & " sf"
    Row3 rows, "Barrel friction coefficient", SubT("K", "p") & " = 5087 n<sup>2</sup> / d<sup>4/3</sup> = 5087 &times; 0.013<sup>2</sup> / " & _
         CStr(Fix(pd(d, "barrel_d_in"))) & "<sup>4/3</sup>", F(Kp, 4)
    Row3 rows, "Barrel head", "H = " & SubT("Z", "100") & " &minus; (" & SubT("inv", "out") & " + D/2) = " & F(z100, 2) & " &minus; (" & _
         F(d.inv_out, 2) & " + " & F(Dd / 2#, 3) & ")", F(Hb, 2) & " ft"
    Row3 rows, "Barrel (pipe) flow", SubT("Q", "b") & " = " & SubT("A", "b") & " &radic;[2gH / (1 + " & SubT("K", "e") & " + " & SubT("K", "b") & _
         " + " & SubT("K", "p") & "L)], " & SubT("K", "e") & " = 0.5, " & SubT("K", "b") & " = 1.0, L = " & F(Lb, 1) & " ft", _
         F(rd(d, "Qp_barrel"), 1) & " cfs"
    Row3 rows, "Principal spillway capacity", SubT("Q", "p") & " = min(" & SubT("Q", "w") & ", " & SubT("Q", "o") & ", " & SubT("Q", "b") & _
         ") &rarr; " & ctl & " controls", F(rd(d, "Qp"), 1) & " cfs"
    S.Add Array("2. Principal spillway (riser and barrel) at the 100-yr WSEL", REF_MANUAL & " Sec. 11.6.7", rows)

    ' 3 -------- auxiliary (emergency) spillway
    Set rows = New Collection
    q100 = pd(d, "q100")
    If Not IsNull(d.z_sp) Then
        h = rd(d, "es_h")
        If pb(d, "es_full_q100") Then
            q_req = q100
        Else
            q_req = q100 - rd(d, "Qp")
            If q_req < 0# Then q_req = 0#
        End If
        If pd(d, "z_es_override") > 0 Then
            s1 = SubT("Z", "sp") & " = user override"
        Else
            s1 = SubT("Z", "sp") & " = " & SubT("Z", "design") & " + 1.0 = " & F(pd(d, "z_des"), 2) & " + 1.0"
        End If
        Row3 rows, "Crest elevation", s1, F(CDbl(d.z_sp), 2)
        Row3 rows, "Head at Q100", "h = " & SubT("Z", "100") & " &minus; " & SubT("Z", "sp") & " = " & F(z100, 2) & " &minus; " & _
             F(CDbl(d.z_sp), 2), F(h, 2) & " ft"
        If pb(d, "es_full_q100") Then
            s1 = "Q = " & SubT("Q", "100") & " (full 100-yr flow)"
        Else
            s1 = "Q = " & SubT("Q", "100") & " &minus; " & SubT("Q", "p") & " = " & F(q100, 1) & " &minus; " & F(rd(d, "Qp"), 1)
        End If
        Row3 rows, "Design flow", s1, F(q_req, 1) & " cfs"
        Lreq = rd(d, "es_L_req")
        If Lreq < INF_D Then
            Row3 rows, "Required crest length", "L = Q / (C h<sup>1.5</sup>) = " & F(q_req, 1) & " / (2.6 &times; " & F(h, 2) & "<sup>1.5</sup>)", _
                 F(Lreq, 1) & " ft"
        Else
            Row3 rows, "Required crest length", "h &le; 0.05 ft &rarr; spillway cannot pass flow", "n/a"
        End If
        If pd(d, "es_w_override") > 0 Then
            s1 = "B = user override"
        Else
            s1 = "B = max(" & F(pd(d, "es_min_w"), 1) & " ft min., ceil(L))"
        End If
        Row3 rows, "Bottom width provided", s1, F(rd(d, "es_B"), 1) & " ft"
        Row3 rows, "Auxiliary spillway capacity", SubT("Q", "es") & " = 2.6 B h<sup>1.5</sup> = 2.6 &times; " & F(rd(d, "es_B"), 1) & " &times; " & _
             F(h, 2) & "<sup>1.5</sup>", F(rd(d, "Qes"), 1) & " cfs"
        Row3 rows, "Combined capacity", SubT("Q", "p") & " + " & SubT("Q", "es") & " = " & F(rd(d, "Qp"), 1) & " + " & F(rd(d, "Qes"), 1) & _
             " vs " & SubT("Q", "100") & " = " & F(q100, 1), F(rd(d, "Qp") + rd(d, "Qes"), 1) & " cfs"
    Else
        Row3 rows, "Auxiliary spillway", "None provided &rarr; principal spillway must pass " & SubT("Q", "100"), "-"
        Row3 rows, "Principal vs Q100", SubT("Q", "p") & " = " & F(rd(d, "Qp"), 1) & " vs " & SubT("Q", "100") & " = " & F(q100, 1), _
             F(rd(d, "Qp"), 1) & " cfs"
    End If
    S.Add Array("3. Auxiliary spillway (broad-crested weir, C = 2.6)", REF_MANUAL & " Sec. 11.6.7", rows)

    ' 4 -------- storage
    Set rows = New Collection
    Row3 rows, "Method", "V(z) = &Sigma; &frac12;[A(" & SubT("z", "i") & ") + A(" & SubT("z", "i+1") & ")] &Delta;z, &Delta;z &le; 0.05 ft, from floor El. " & _
         F(d.z_out, 2), "-"
    less = ""
    If d.wet Then
        Row3 rows, "Permanent pool", "V(" & SubT("Z", "pool") & " = " & F(pd(d, "z_pool"), 2) & ")", F(rd(d, "V_pool"), 0) & " cf"
        less = " &minus; " & SubT("V", "pool")
    End If
    nms = Array("Water quality volume", "Design-storm volume", "100-yr volume")
    ks = Array("V_wq", "V_des", "V_100")
    zks = Array("z_wq", "z_des", "z_100")
    For i = 0 To 2
        Row3 rows, CStr(nms(i)), "V(" & F(pd(d, CStr(zks(i))), 2) & ")" & less, _
             F(rd(d, CStr(ks(i))), 0) & " cf (" & F(rd(d, CStr(ks(i))) / 43560#, 3) & " ac-ft)"
    Next i
    S.Add Array("4. Stage-storage volumes", REF_MANUAL & " Sec. 11.4", rows)

    ' 5 -------- WQ drawdown
    Set rows = New Collection
    dob = pd(d, "wq_orifice_in") / 12#
    Ao = PI_D * dob * dob / 4#
    zc = rd(d, "orifice_inv") + dob / 2#
    Row3 rows, "WQ orifice", "d = " & F(pd(d, "wq_orifice_in"), 1) & " in.; " & SubT("A", "o") & " = &pi; d<sup>2</sup> / 4", F(Ao, 4) & " sf"
    Row3 rows, "Orifice centroid", SubT("z", "c") & " = invert + d/2 = " & F(rd(d, "orifice_inv"), 2) & " + " & F(dob / 2#, 3), F(zc, 2)
    Row3 rows, "Orifice discharge", "Q(z) = 0.6 " & SubT("A", "o") & " &radic;[2g(z &minus; " & SubT("z", "c") & ")]", "-"
    Row3 rows, "WQ drawdown time", "t = &Sigma; A(z) &Delta;z / Q(z) from " & SubT("Z", "WQ") & " = " & F(pd(d, "z_wq"), 2) & " to " & _
         SubT("z", "c") & ", &Delta;z = 0.02 ft", F(rd(d, "drawdown_hr"), 1) & " hr"
    S.Add Array("5. Water quality drawdown", REF_MANUAL & " Sec. 11.6.8", rows)

    ' 6 -------- seepage control
    Set rows = New Collection
    y = z100 - pd(d, "inv_in")
    If y < 0# Then y = 0#
    sl = pd(d, "barrel_s") / 100#
    Row3 rows, "Depth of water at riser", "y = " & SubT("Z", "100") & " &minus; " & SubT("inv", "in") & " = " & F(z100, 2) & " &minus; " & _
         F(pd(d, "inv_in"), 2), F(y, 2) & " ft"
    Row3 rows, "Seepage length", SubT("L", "s") & " = y(z + 4)[1 + S / (0.25 &minus; S)] = " & F(y, 2) & "(" & F(pd(d, "m_in"), 1) & " + 4)[1 + " & _
         F(sl, 4) & " / (0.25 &minus; " & F(sl, 4) & ")]", F(rd(d, "Ls"), 1) & " ft"
    Row3 rows, "Collars required", "n = ceil[0.15 " & SubT("L", "s") & " / (2 p)], p = " & F(pd(d, "collar_p"), 1) & " ft projection", _
         CStr(Fix(rd(d, "n_collars_req")))
    If pd(d, "n_collars") > 0 Then s1 = "user count" Else s1 = "= required"
    Row3 rows, "Collars provided", s1, CStr(Fix(rd(d, "n_collars")))
    S.Add Array("6. Anti-seep collars (15% seepage-length increase)", "VESCH Std. 3.14 / " & REF_MANUAL, rows)

    ' 7 -------- forebay
    If d.R.Exists("fb_on") Then
        If CBool(d.R.Item("fb_on")) Then
            Set rows = New Collection
            Row3 rows, "Target volume", SubT("V", "fb") & " = 0.10 " & SubT("V", "design") & " = 0.10 &times; " & _
                 F(IIf(rd(d, "V_des") > 0#, rd(d, "V_des"), 0#), 0), F(rd(d, "fb_target"), 0) & " cf"
            Row3 rows, "Forebay length", SubT("L", "f") & " = V / (" & SubT("w", "in") & " h) limited to 10 ft &le; " & SubT("L", "f") & _
                 " &le; L/3, h = " & F(pd(d, "fb_berm_h"), 1) & " ft", F(rd(d, "fb_L"), 1) & " ft"
            Row3 rows, "Forebay volume", "V = " & SubT("L", "f") & " &times; avg. width &times; h", F(rd(d, "fb_V"), 0) & " cf"
            S.Add Array(CStr(S.Count + 1) & ". Sediment forebay", REF_MANUAL & " Sec. 11.6.5", rows)
        End If
    End If

    ' 8 -------- riser flotation
    Set rows = New Collection
    ro = d.R.Item("riser_outer")
    lo = CDbl(ro(0)): wo = CDbl(ro(1))
    bl = lo + 2# * pd(d, "base_proj"): bw = wo + 2# * pd(d, "base_proj")
    h_wall = pd(d, "z_riser") - pd(d, "inv_in")
    If d.Circ Then fShape = PI_D / 4# Else fShape = 1#
    v_walls = fShape * (lo * wo - li * wi) * h_wall
    v_base = bl * bw * pd(d, "base_t")
    h_sub = IIf(z100 < pd(d, "z_riser"), z100, pd(d, "z_riser")) - pd(d, "inv_in")
    If h_sub < 0# Then h_sub = 0#
    wgt = 150# * (v_walls + v_base)
    upl = 62.4 * (fShape * lo * wo * h_sub + v_base)
    Row3 rows, "Concrete volume", "walls " & F(v_walls, 1) & " cf (h = " & F(h_wall, 2) & " ft) + base " & F(bl, 2) & " &times; " & F(bw, 2) & _
         " &times; " & F(pd(d, "base_t"), 2) & " ft", F(v_walls + v_base, 1) & " cf"
    Row3 rows, "Riser weight", "W = 150 pcf &times; " & SubT("V", "conc"), F(wgt, 0) & " lb"
    Row3 rows, "Buoyant uplift", "U = 62.4 pcf &times; (" & SubT("A", "outer") & " " & SubT("h", "sub") & " + " & SubT("V", "base") & "), " & _
         SubT("h", "sub") & " = " & F(h_sub, 2) & " ft", F(upl, 0) & " lb"
    Row3 rows, "Factor of safety", "FS = W / U (1.25 min. recommended)", F(rd(d, "buoy_fs"), 2)
    S.Add Array(CStr(S.Count + 1) & ". Riser flotation", REF_MANUAL & " Sec. 11.6.7", rows)

    ' 9 -------- outlet protection / barrel
    Set rows = New Collection
    Row3 rows, "Barrel length", "L = &radic;[" & SubT("L", "h") & "<sup>2</sup> + (" & SubT("inv", "in") & " &minus; " & SubT("inv", "out") & _
         ")<sup>2</sup>]", F(Lb, 1) & " ft"
    Row3 rows, "Outlet invert", SubT("inv", "out") & " = " & SubT("inv", "in") & " &minus; S " & SubT("L", "h") & " = " & F(pd(d, "inv_in"), 2) & _
         " &minus; " & F(pd(d, "barrel_s"), 2) & "%", F(d.inv_out, 2)
    Row3 rows, "Pipe wall", "ASTM C76 Wall B: t = D(ft) + 1 in.", F(d.tw * 12#, 2) & " in."
    If pb(d, "apron") Then
        Q = rd(d, "Qp")
        If Q < 1# Then Q = 1#
        La = 1.8 * Q / Dd ^ 1.5 + 7# * Dd
        If La < 10# Then La = 10#
        Row3 rows, "Riprap apron length", SubT("L", "a") & " = max[1.8 Q / D<sup>1.5</sup> + 7 D, 10] = 1.8 &times; " & F(Q, 1) & " / " & F(Dd, 3) & _
             "<sup>1.5</sup> + 7 &times; " & F(Dd, 3), F(La, 1) & " ft"
        Row3 rows, "Apron width", SubT("W", "1") & " = 3D at pipe, " & SubT("W", "2") & " = 3D + " & SubT("L", "a") & " at end", _
             F(3# * Dd, 1) & " / " & F(3# * Dd + La, 1) & " ft"
    End If
    S.Add Array(CStr(S.Count + 1) & ". Barrel and outlet protection", "VESCH Std. 3.18 (min. tailwater)", rows)

    ' 10 ------- earthwork
    Set rows = New Collection
    Row3 rows, "Excavation (cut)", "&int; max(EG &minus; FG, 0) dA over the graded surface / 27", F(rd(d, "cut_cy"), 0) & " CY"
    Row3 rows, "Embankment (fill)", "&int; max(FG &minus; EG, 0) dA over the graded surface / 27", F(rd(d, "fill_cy"), 0) & " CY"
    Row3 rows, "Net", "cut &minus; fill", F(rd(d, "cut_cy") - rd(d, "fill_cy"), 0) & " CY"
    S.Add Array(CStr(S.Count + 1) & ". Earthwork", "Concept quantities", rows)
    Set CalcDetails = S
End Function

' ---------------------------------------------------------------- report_dim_rows
Private Function BBox(pts As Variant) As Variant
    Dim i As Long, x0 As Double, y0 As Double, x1 As Double, y1 As Double, q As Variant
    x0 = 1E+300: y0 = 1E+300: x1 = -1E+300: y1 = -1E+300
    If IsArray(pts) Then
        For i = LBound(pts) To UBound(pts)
            q = pts(i)
            If CDbl(q(0)) < x0 Then x0 = CDbl(q(0))
            If CDbl(q(0)) > x1 Then x1 = CDbl(q(0))
            If CDbl(q(1)) < y0 Then y0 = CDbl(q(1))
            If CDbl(q(1)) > y1 Then y1 = CDbl(q(1))
        Next i
    End If
    If x0 > x1 Then
        x0 = 0#: y0 = 0#: x1 = 0#: y1 = 0#
    End If
    BBox = Array(x0, y0, x1, y1)
End Function

Public Function ReportDimRows(d As clsBasinDesign) As Collection
    Dim rows As Collection, names As Variant, rings As Variant, i As Long, bb As Variant, rf As Double
    Set rows = New Collection
    names = Array("Bottom (floor)", "Top of emb. (inside)", "Crest (outside)", "Overall (outside toe)")
    rings = Array(d.R0, d.R_top_in, d.crest_out, d.toe)
    For i = 0 To 3
        bb = BBox(rings(i))
        rows.Add Array(CStr(names(i)), F(bb(2) - bb(0), 1), F(bb(3) - bb(1), 1))
    Next i
    rows.Add Array("Top width (crest berm)", "", F(pd(d, "top_w"), 1))
    If d.has_bench Then
        rows.Add Array("Bench width", "", F(pd(d, "bench_w"), 1))
        rows.Add Array("Bench elevation", "", F(d.z_bench, 2))
    End If
    rf = 0#
    If d.R.Exists("corner_r") Then
        If Not IsNull(d.R.Item("corner_r")) And Not IsEmpty(d.R.Item("corner_r")) Then rf = CDbl(d.R.Item("corner_r"))
    End If
    If rf > 0.05 Or pd(d, "corner_r") > 0 Then
        rows.Add Array("Corner R - floor", "R " & F(rf, 1), "")
        rows.Add Array("Corner R - top of emb.", "R " & F(rf + pd(d, "m_in") * (d.z_top - d.z_out), 1), "")
    End If
    rows.Add Array("Depth (floor to top)", "", F(d.z_top - d.z_out, 2))
    Set ReportDimRows = rows
End Function

' ---------------------------------------------------------------- report_html
Private Function ReportCss() As String
    Dim c As String
    c = "@page{size:letter landscape;margin:0.45in}"
    c = c & "*{box-sizing:border-box}body{font-family:'Segoe UI',Arial,sans-serif;font-size:9pt;color:#1F2328;margin:0}"
    c = c & ".hdr{display:flex;align-items:center;border-bottom:3px solid #E87722;padding-bottom:6px;margin-bottom:8px}"
    c = c & ".hdr img{height:44px;margin-right:14px}.hdr .t{flex:1}.hdr h1{margin:0;font-size:17pt;color:#003865}"
    c = c & ".hdr .s{color:#57606A;font-size:8.5pt}.hdr .r{text-align:right;color:#57606A;font-size:8pt}"
    c = c & "h2{font-size:11.5pt;color:#003865;border-bottom:1.5px solid #C9D4E0;padding-bottom:2px;margin:10px 0 6px}"
    c = c & "h3{font-size:9.5pt;color:#003865;margin:8px 0 3px}h3 span{color:#7D8792;font-weight:400;font-size:8pt;margin-left:8px}"
    c = c & ".tiles{display:flex;gap:6px;margin:4px 0 8px}.tile{flex:1;background:#F4F7FB;border:1px solid #C9D4E0;border-top:3px solid #003865;padding:4px 8px}"
    c = c & ".tile .k{font-size:7pt;color:#57606A;text-transform:uppercase;font-weight:600}.tile .v{font-size:13pt;font-weight:700;color:#003865}"
    c = c & ".cnt{display:inline-block;padding:1px 7px;border-radius:9px;font-weight:700;font-size:8pt;margin-left:4px;color:#fff}"
    c = c & "table{border-collapse:collapse;width:100%;margin-bottom:6px;page-break-inside:auto}tr{page-break-inside:avoid}"
    c = c & "th,td{border:1px solid #D0D7DE;padding:2px 6px;text-align:left;vertical-align:top}"
    c = c & "th{background:#003865;color:#fff;font-weight:600}tr:nth-child(even) td{background:#F8FAFC}"
    c = c & "td.n{text-align:right;white-space:nowrap}td.v{white-space:nowrap;font-weight:600;text-align:right}"
    c = c & ".PASS{color:#1A7F37;font-weight:700}.WARN{color:#B57600;font-weight:700}.FAIL{color:#CF222E;font-weight:700}.INFO{color:#0969DA;font-weight:700}.fix{margin-top:3px;color:#57606A;font-size:92%}"
    c = c & "tr.mk td{background:#FFF4E8!important;font-weight:600}"
    c = c & ".fig{text-align:center;page-break-inside:avoid}.fig img{max-width:100%;max-height:6.2in;border:1px solid #C9D4E0}"
    c = c & ".cap{font-size:8pt;color:#57606A;margin-top:2px}.pb{page-break-before:always}"
    c = c & ".cols{display:flex;gap:12px}.cols>div{flex:1;min-width:0}"
    c = c & ".foot{margin-top:10px;font-size:7.5pt;color:#7D8792;border-top:1px solid #C9D4E0;padding-top:4px}"
    c = c & ".pw{position:relative;display:inline-block;max-width:100%}.pw img{display:block}"
    c = c & ".na{position:absolute;top:6px;right:6px;width:0.62in;height:0.62in}"
    ReportCss = c
End Function

' Python _fmt_rot: rotation in degrees without trailing zeros.
Private Function FmtRot(ByVal rot As Double) As String
    Dim s As String
    s = F(rot, 2)
    If InStr(s, ".") > 0 Then
        Do While VBA.Right$(s, 1) = "0": s = VBA.Left$(s, Len(s) - 1): Loop
        If VBA.Right$(s, 1) = "." Then s = VBA.Left$(s, Len(s) - 1)
    End If
    If s = "-0" Or Len(s) = 0 Then s = "0"
    FmtRot = s
End Function

' Python report_north_svg: north arrow for the report plan figure. The plan is drawn in local basin axes
' (+X right, +Y up) with local +X turned rot degrees CCW from east, so true north is 'up' turned rot degrees clockwise.
Private Function NorthSvg(ByVal rot As Double) As String
    Dim a As Double, dx As Double, dy As Double, s As String
    a = rot * 3.14159265358979 / 180#
    dx = Sin(a): dy = -Cos(a)
    s = "<svg class='na' viewBox='-30 -30 60 60' xmlns='http://www.w3.org/2000/svg'>" & _
        "<circle r='29' fill='#FFFFFF' fill-opacity='0.85' stroke='#C9D4E0' stroke-width='1'/>" & _
        "<circle r='17' fill='none' stroke='#57606A' stroke-width='0.8'/>"
    s = s & "<polygon points='" & NaPt(dx, dy, 15, 0) & " " & NaPt(dx, dy, -11, 7) & " " & NaPt(dx, dy, -5, 0) & _
        "' fill='#1F2328' stroke='#1F2328' stroke-width='0.8' stroke-linejoin='round'/>"
    s = s & "<polygon points='" & NaPt(dx, dy, 15, 0) & " " & NaPt(dx, dy, -11, -7) & " " & NaPt(dx, dy, -5, 0) & _
        "' fill='#FFFFFF' stroke='#1F2328' stroke-width='0.8' stroke-linejoin='round'/>"
    s = s & "<text x='" & F(dx * 23.5, 2) & "' y='" & F(dy * 23.5, 2) & "' text-anchor='middle' dominant-baseline='central' " & _
        "font-family='Segoe UI,Arial,sans-serif' font-size='10' font-weight='700' fill='#1F2328'>N</text></svg>"
    NorthSvg = s
End Function

Private Function NaPt(ByVal dx As Double, ByVal dy As Double, ByVal t As Double, ByVal w As Double) As String
    NaPt = F(dx * t - dy * w, 2) & "," & F(dy * t + dx * w, 2)
End Function

Private Function MarkOf(marks As Object, ByVal z As Double) As String
    Dim k As String
    k = F(z, 3)
    If marks.Exists(k) Then MarkOf = CStr(marks.Item(k)) Else MarkOf = ""
End Function

Public Function ReportHtml(d As clsBasinDesign, ByVal imgPlan As String, ByVal imgSect As String, ByVal imgTbl As String, _
                           ByVal genTime As String) As String
    Dim sts As Variant, cols As Variant, i As Long, n As Long, c As Variant, s As String, rw As Variant, adv As String
    Dim tiles As Variant, sec As Variant, marks As Object, mk As String, ks() As String, k As Variant
    Dim j As Long, tmp As String, half As Long, a As String, b As String, ss As Object
    ReDim mBuf(0 To 255)
    mN = 0
    Ap "<!DOCTYPE html><html><head><meta charset='utf-8'><title>" & Esc(APP_TITLE) & "</title><style>" & ReportCss() & "</style></head><body>"
    Ap "<div class='hdr'><img src='data:image/png;base64," & modPreview.pvLogoB64() & "'><div class='t'><h1>VDOT Permanent SWM Basin &mdash; Design Report</h1>" & _
       "<div class='s'>" & Esc(CStr(d.P.Item("basin_type"))) & " &middot; " & Esc(REF_MANUAL) & "</div></div><div class='r'>Generated " & genTime & _
       "<br>Prepared by " & Esc(CurrentLogin()) & "<br>Software created by " & Esc(APP_AUTHOR) & " &middot; build " & BUILD_DATE & "</div></div>"
    tiles = Array(Array("Top of embankment", "El. " & F(d.z_top, 2)), Array("100-yr WSEL", "El. " & F(pd(d, "z_100"), 2)), _
                  Array("Freeboard", F(d.z_top - pd(d, "z_100"), 2) & " ft"), Array("100-yr storage", F(rd(d, "V_100") / 43560#, 2) & " ac-ft"), _
                  Array("WQ drawdown", F(rd(d, "drawdown_hr"), 1) & " hr"), Array("Cut / fill", F(rd(d, "cut_cy"), 0) & " / " & F(rd(d, "fill_cy"), 0) & " CY"))
    s = "<div class='tiles'>"
    For i = 0 To 5
        s = s & "<div class='tile'><div class='k'>" & tiles(i)(0) & "</div><div class='v'>" & tiles(i)(1) & "</div></div>"
    Next i
    Ap s & "</div>"
    sts = Array(ST_PASS, ST_WARN, ST_FAIL, ST_INFO)
    cols = Array("#1A7F37", "#B57600", "#CF222E", "#0969DA")
    s = "<h2>Compliance status "
    For i = 0 To 3
        n = 0
        For Each c In d.Checks
            If CStr(c(0)) = CStr(sts(i)) Then n = n + 1
        Next c
        s = s & "<span class='cnt' style='background:" & cols(i) & "'>" & CStr(n) & " " & sts(i) & "</span>"
    Next i
    Ap s & "</h2>"

    ' page 1: plan with dimensions + dimensions / summary
    Ap "<div class='fig'><div class='pw'><img src='" & imgPlan & "' style='max-height:5.2in'>" & NorthSvg(pd(d, "rotation")) & _
       "</div><div class='cap'>Figure 1 &ndash; Plan view with overall, top-of-embankment and bottom dimensions " & _
       "(local basin axes, flow left to right; north arrow points to true north, flow axis rotation " & FmtRot(pd(d, "rotation")) & "&deg;)</div></div>"
    Ap "<div class='pb'></div><div class='fig'><img src='" & imgSect & "'><div class='cap'>Figure 2 &ndash; Section along the basin axis through the " & _
       "riser and barrel (vertical exaggeration)</div></div>"
    Ap "<div class='cols'><div><h2>Dimensions</h2><table><tr><th>Dimension</th><th>Length (ft)</th><th>Width (ft)</th></tr>"
    For Each rw In ReportDimRows(d)
        Ap "<tr><td>" & Esc(CStr(rw(0))) & "</td><td class='n'>" & rw(1) & "</td><td class='n'>" & rw(2) & "</td></tr>"
    Next rw
    Ap "</table></div><div><h2>Design summary</h2><table><tr><th>Parameter</th><th>Value</th></tr>"
    For Each rw In d.summary_rows()
        Ap "<tr><td>" & Esc(CStr(rw(0))) & "</td><td>" & Esc(CStr(rw(1))) & "</td></tr>"
    Next rw
    Ap "</table></div></div>"

    ' detailed calculations
    Ap "<div class='pb'></div><h2>Detailed calculations</h2>"
    For Each sec In CalcDetails(d)
        Ap "<h3>" & sec(0) & "<span>" & Esc(CStr(sec(1))) & "</span></h3><table><tr><th style='width:22%'>Item</th><th>Calculation</th><th style='width:15%'>Result</th></tr>"
        For Each rw In sec(2)
            Ap "<tr><td>" & Esc(CStr(rw(0))) & "</td><td>" & rw(1) & "</td><td class='v'>" & rw(2) & "</td></tr>"
        Next rw
        Ap "</table>"
    Next sec

    ' compliance
    Ap "<div class='pb'></div><h2>VDOT compliance checks</h2><table><tr><th style='width:7%'>Status</th><th style='width:22%'>Criterion</th>" & _
       "<th>Result</th><th style='width:16%'>Reference</th></tr>"
    For Each c In d.Checks
        adv = modFix.CheckAdvice(CStr(c(1)), CStr(c(0)))
        If Len(adv) > 0 Then adv = "<div class='fix'><b>How to fix:</b> " & Esc(adv) & "</div>"
        Ap "<tr><td class='" & c(0) & "'>" & c(0) & "</td><td>" & Esc(CStr(c(1))) & "</td><td>" & Esc(CStr(c(2))) & adv & "</td><td>" & Esc(CStr(c(3))) & "</td></tr>"
    Next c
    Ap "</table>"

    ' stage-storage (Python dict: later keys overwrite, aux. spillway only if free)
    Set marks = CreateObject("Scripting.Dictionary")
    marks.Item(F(pd(d, "z_wq"), 3)) = "WQ"
    marks.Item(F(pd(d, "z_des"), 3)) = "Design"
    marks.Item(F(pd(d, "z_100"), 3)) = "Q100"
    marks.Item(F(d.z_top, 3)) = "Top"
    If Not IsNull(d.z_sp) Then
        If Not marks.Exists(F(CDbl(d.z_sp), 3)) Then marks.Item(F(CDbl(d.z_sp), 3)) = "Aux. spillway"
    End If
    Ap "<h2>Stage &ndash; storage</h2><table><tr><th>Elevation (ft)</th><th>Level</th><th>Area (sf)</th><th>Storage (cf)</th><th>Storage (ac-ft)</th></tr>"
    If d.R.Exists("stage_storage") Then
        Set ss = d.R.Item("stage_storage")
        For Each rw In ss
            mk = MarkOf(marks, CDbl(rw(0)))
            Ap "<tr" & IIf(Len(mk) > 0, " class='mk'", "") & "><td class='n'>" & F(CDbl(rw(0)), 2) & "</td><td>" & mk & "</td><td class='n'>" & _
               F(CDbl(rw(1)), 0) & "</td><td class='n'>" & F(CDbl(rw(2)), 0) & "</td><td class='n'>" & F(CDbl(rw(2)) / 43560#, 3) & "</td></tr>"
        Next rw
    End If
    Ap "</table>"

    ' calc table figure
    Ap "<div class='pb'></div><div class='fig'><img src='" & imgTbl & "' style='max-height:7.0in'><div class='cap'>Figure 3 &ndash; Calculation table " & _
       "as placed in the drawing</div></div>"

    ' inputs (sorted keys, two key/value column pairs)
    Ap "<div class='pb'></div><h2>Design inputs</h2><table><tr><th>Key</th><th>Value</th><th>Key</th><th>Value</th></tr>"
    n = d.P.Count
    If n > 0 Then
        ReDim ks(0 To n - 1)
        i = 0
        For Each k In d.P.Keys
            ks(i) = CStr(k)
            i = i + 1
        Next k
        For i = 1 To n - 1
            tmp = ks(i)
            j = i - 1
            Do While j >= 0
                If StrComp(ks(j), tmp, vbBinaryCompare) <= 0 Then Exit Do
                ks(j + 1) = ks(j)
                j = j - 1
            Loop
            ks(j + 1) = tmp
        Next i
        half = (n + 1) \ 2
        For i = 0 To half - 1
            a = ks(i)
            If i + half < n Then
                b = ks(i + half)
                Ap "<tr><td>" & Esc(a) & "</td><td>" & Esc(RpPyStr(d.P.Item(a))) & "</td><td>" & Esc(b) & "</td><td>" & Esc(RpPyStr(d.P.Item(b))) & "</td></tr>"
            Else
                Ap "<tr><td>" & Esc(a) & "</td><td>" & Esc(RpPyStr(d.P.Item(a))) & "</td><td></td><td></td></tr>"
            End If
        Next i
    End If
    Ap "</table><div class='foot'>Concept-level design aid. Final design requires reservoir routing, seepage / slope-stability analysis, " & _
       "structural design and approval by VDOT / DEQ. " & Esc(APP_TITLE) & " &middot; " & Esc(REF_MANUAL) & "</div></body></html>"
    If mN > 0 Then
        ReDim Preserve mBuf(0 To mN - 1)
        ReportHtml = Join(mBuf, "")
    End If
    Erase mBuf
    mN = 0
End Function

' ---------------------------------------------------------------- HTML -> PDF (headless Edge / Chrome)
Private Function FileLen0(ByVal fp As String) As Double
    On Error Resume Next
    FileLen0 = -1
    If Len(Dir$(fp)) > 0 Then FileLen0 = FileLen(fp)
    Err.Clear
End Function

Public Function FindPdfBrowser() As String
    Dim bases As Variant, rels As Variant, i As Long, j As Long, fp As String, b As String
    bases = Array(Environ$("ProgramFiles(x86)"), Environ$("ProgramFiles"), Environ$("LOCALAPPDATA"))
    rels = Array("Microsoft\Edge\Application\msedge.exe", "Google\Chrome\Application\chrome.exe")
    FindPdfBrowser = ""
    For i = 0 To 2
        b = CStr(bases(i))
        If i = 0 And Len(b) = 0 Then b = "C:\Program Files (x86)"
        If i = 1 And Len(b) = 0 Then b = "C:\Program Files"
        If Len(b) > 0 Then
            For j = 0 To 1
                fp = b & "\" & rels(j)
                If FileLen0(fp) > 0 Then
                    FindPdfBrowser = fp
                    Exit Function
                End If
            Next j
        End If
    Next i
End Function

Public Function HtmlToPdf(ByVal htmlPath As String, ByVal pdfPath As String) As Boolean
    Dim exe As String, prof As String, url As String, cmd As String, sh As Object, ex As Object
    Dim t0 As Single, el As Single, last As Double, sz As Double, stable As Long, pid As Long
    HtmlToPdf = False
    exe = FindPdfBrowser()
    If Len(exe) = 0 Then Exit Function
    On Error Resume Next
    If Len(Dir$(pdfPath)) > 0 Then Kill pdfPath
    Err.Clear
    On Error GoTo 0
    prof = Left$(htmlPath, InStrRev(htmlPath, "\")) & "edge_profile"
    url = "file:///" & Replace(htmlPath, "\", "/")
    cmd = """" & exe & """ --headless --disable-gpu --no-first-run --no-default-browser-check --disable-extensions --disable-sync " & _
          """--user-data-dir=" & prof & """ --no-pdf-header-footer --print-to-pdf-no-header ""--print-to-pdf=" & pdfPath & """ """ & url & """"
    Set sh = CreateObject("WScript.Shell")
    On Error Resume Next
    Set ex = sh.Exec(cmd)
    If Err.Number <> 0 Or ex Is Nothing Then
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    pid = ex.ProcessID
    ' Edge occasionally lingers after writing the PDF - finish as soon as the file is complete.
    t0 = Timer
    last = -1: stable = 0
    Do
        If ex.Status <> 0 Then Exit Do
        sz = FileLen0(pdfPath)
        If sz > 1000 And sz = last Then stable = stable + 1 Else stable = 0
        last = sz
        If stable >= 4 Then Exit Do
        DoEvents
        Sleep 250
        el = Timer - t0
        If el < 0 Then el = el + 86400
    Loop While el < 120
    If ex.Status = 0 Then
        On Error Resume Next
        sh.Run "taskkill /F /T /PID " & CStr(pid), 0, True
        Err.Clear
        On Error GoTo 0
    End If
    HtmlToPdf = (FileLen0(pdfPath) > 1000)
End Function

Public Sub WriteUtf8File(ByVal path As String, ByVal txt As String)
    Dim st As Object, bin As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText txt
    st.Position = 3                       ' skip the BOM
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = 1
    bin.Open
    st.CopyTo bin
    bin.SaveToFile path, 2
    bin.Close
    st.Close
End Sub

Private Function B64File(ByVal fp As String) As String
    Dim st As Object, xd As Object, el As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.LoadFromFile fp
    Set xd = CreateObject("MSXML2.DOMDocument")
    Set el = xd.createElement("b")
    el.DataType = "bin.base64"
    el.nodeTypedValue = st.Read
    st.Close
    B64File = Replace(Replace(el.Text, vbLf, ""), vbCr, "")
End Function

' Returns the written file: the PDF, or (no Edge / Chrome) a self-contained HTML beside it. okPdf tells which.
Public Function WritePdfReport(d As clsBasinDesign, ByVal pdfPath As String, ByRef okPdf As Boolean) As String
    Dim work As String, tl As Variant, tw As Double, th As Double, hT As Long, html As String, hp As String
    Dim imgs As Variant, i As Long, alt As String
    okPdf = False
    work = Environ$("TEMP")
    If Right$(work, 1) = "\" Then work = Left$(work, Len(work) - 1)
    Randomize
    work = work & "\swm_report_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Int(Rnd * 1000000))
    On Error Resume Next
    MkDir work
    Err.Clear
    On Error GoTo 0
    hT = 700
    On Error Resume Next
    tl = modTable.calc_table_layout(d)
    If Err.Number = 0 Then
        tw = CDbl(tl(1)): th = CDbl(tl(2))
        If Err.Number = 0 And tw > 0 Then hT = CLng(24# + (1000# - 24#) * th / tw + 0.5)
    End If
    Err.Clear
    On Error GoTo 0
    imgs = Array("swm_dims.png", "swm_section.png", "swm_table.png")
    modPreview.RenderReportImage "dims", d, 1000, 700, REPORT_SS, work & "\" & imgs(0)
    modPreview.RenderReportImage "section", d, 1000, 560, REPORT_SS, work & "\" & imgs(1)
    modPreview.RenderReportImage "table", d, 1000, hT, REPORT_SS, work & "\" & imgs(2)
    html = ReportHtml(d, CStr(imgs(0)), CStr(imgs(1)), CStr(imgs(2)), Format$(Now, "yyyy-mm-dd hh:nn"))
    hp = work & "\SWM_Basin_Report.html"
    WriteUtf8File hp, html
    If HtmlToPdf(hp, pdfPath) Then
        okPdf = True
        WritePdfReport = pdfPath
        RemoveWork work
        Exit Function
    End If
    For i = 0 To 2
        html = Replace(html, "src='" & imgs(i) & "'", "src='data:image/png;base64," & B64File(work & "\" & imgs(i)) & "'")
    Next i
    alt = pdfPath
    If LCase$(Right$(alt, 4)) = ".pdf" Then alt = Left$(alt, Len(alt) - 4)
    alt = alt & ".html"
    WriteUtf8File alt, html
    WritePdfReport = alt
    RemoveWork work
End Function

' Delete the per-export work folder (Edge profile included); files still locked are left behind.
Public Sub RemoveWork(ByVal work As String)
    Dim fso As Object
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(work) Then fso.DeleteFolder work, True
    Err.Clear
End Sub
