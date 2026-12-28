Attribute VB_Name = "modFix"
' ==========================================================================
'  Fix suggestions for FAIL / WARN compliance checks - port of Python fix_candidates /
'  suggest_fixes / auto_fix. Every candidate is verified with a trial (Light) design: it is
'  offered only if it clears the check (FAIL -> WARN/PASS, WARN -> PASS) without adding a FAIL.
'  A suggestion is Array(label, changes As Scripting.Dictionary, resulting status).
' ==========================================================================
Option Explicit

Private mGroups As Collection          ' candidate groups being built (Collection of Collection of Array(label, changes))

Private Function Rank(ByVal st As String) As Long
    If st = ST_FAIL Then
        Rank = 2
    ElseIf st = ST_WARN Then
        Rank = 1
    End If
End Function

Private Function StatusOf(d As clsBasinDesign, ByVal title As String) As String
    Dim c As Variant
    For Each c In d.Checks
        If CStr(c(1)) = title Then
            StatusOf = CStr(c(0))
            Exit Function
        End If
    Next c
End Function

Private Function Trial(vals As Object, ByVal ch As Object, ground As clsGroundTIN) As clsBasinDesign
    Dim v As Object, k As Variant, d As clsBasinDesign
    Set v = CreateObject("Scripting.Dictionary")
    For Each k In vals.Keys
        v.Item(k) = vals.Item(k)
    Next k
    If Not ch Is Nothing Then
        For Each k In ch.Keys
            v.Item(k) = ch.Item(k)
        Next k
    End If
    On Error GoTo Bad
    Set d = New clsBasinDesign
    d.Light = True
    d.Init v, ground
    Set Trial = d
    Exit Function
Bad:
    Set Trial = Nothing
End Function

' ---- candidate builders
Private Function Ch1(ByVal k1 As String, ByVal v1 As Variant, Optional ByVal k2 As String = "", Optional ByVal v2 As Variant) As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Item(k1) = v1
    If Len(k2) > 0 Then d.Item(k2) = v2
    Set Ch1 = d
End Function

Private Sub NewGroup()
    mGroups.Add New Collection
End Sub

Private Sub Cand(ByVal label As String, ch As Object)
    mGroups.Item(mGroups.Count).Add Array(label, ch)
End Sub

Private Sub One(ByVal label As String, ch As Object)
    NewGroup
    Cand label, ch
End Sub

Private Function Sgn0(ByVal x As Double) As String
    If x >= 0 Then Sgn0 = "+" & F(x, 0) Else Sgn0 = F(x, 0)
End Function

Private Sub BiggerBarrels(d As clsBasinDesign)
    Dim dia As Variant
    NewGroup
    For Each dia In Array(24, 30, 36, 42, 48, 54, 60, 66, 72)
        If dia > CDbl(d.P.Item("barrel_d_in")) + 0.1 Then Cand "Enlarge the barrel to " & dia & " in. RCP", Ch1("barrel_d_in", CDbl(dia))
    Next dia
End Sub

' Spillway offsets (5 ft grid, both embankment sides) whose control section is in cut, nearest first.
Private Sub SpillwaySites(d As clsBasinDesign)
    Dim need As Double, maxOff As Double, n As Long, sides As Variant, si As Long, side As String
    Dim e As Long, a As Variant, b As Variant, de As Variant, md As Variant, k As Long, off As Double, o As Double
    Dim cut As Double, cnt As Long, best As Long, i As Long, j As Long, cc As Variant
    Dim sOff() As Double, sCut() As Double, sSide() As String, sKey() As Double, used() As Boolean
    cc = d.crest_cl
    need = CDbl(d.R.Item("es_B")) + 2 * CDbl(d.P.Item("m_es")) * (d.z_top - CDbl(d.z_sp)) + 10#
    maxOff = MaxD(0#, (CDbl(d.R.Item("es_edge_len")) - need) / 2#)
    n = Int(maxOff / 5#)
    If VBA.Left$(CStr(d.P.Item("es_side")), 1) = "+" Then sides = Array("+Y side", "-Y side") Else sides = Array("-Y side", "+Y side")
    ReDim sOff(0 To 2 * (2 * n + 1)): ReDim sCut(0 To 2 * (2 * n + 1))
    ReDim sSide(0 To 2 * (2 * n + 1)): ReDim sKey(0 To 2 * (2 * n + 1))
    For si = 0 To 1
        side = CStr(sides(si))
        If VBA.Left$(side, 1) = "+" Then e = 2 Else e = 0
        a = cc(d.ea(e)): b = cc(d.eb(e))
        de = v_unit(P3(b(0) - a(0), b(1) - a(1), 0#))
        md = lerp3(a, b, 0.5)
        For k = -n To n
            off = 5# * k
            If e = 2 Then o = -off Else o = off
            cut = d.zg(md(0) + de(0) * o, md(1) + de(1) * o) - CDbl(d.z_sp)
            If cut >= 0.25 Then
                sOff(cnt) = off: sCut(cnt) = cut: sSide(cnt) = side
                sKey(cnt) = si * 100000# + Abs(off - CDbl(d.P.Item("es_offset")))
                cnt = cnt + 1
            End If
        Next k
    Next si
    NewGroup
    If cnt = 0 Then Exit Sub
    ReDim used(0 To cnt - 1)
    For i = 1 To IIf(cnt < 8, cnt, 8)
        best = -1
        For j = 0 To cnt - 1
            If Not used(j) Then
                If best < 0 Then
                    best = j
                ElseIf sKey(j) < sKey(best) Then
                    best = j
                End If
            End If
        Next j
        used(best) = True
        Cand "Move the spillway to the " & sSide(best) & ", offset " & Sgn0(sOff(best)) & " ft (control section " & _
             F(sCut(best), 1) & " ft in cut)", Ch1("es_side", sSide(best), "es_offset", sOff(best))
    Next i
End Sub

Private Function FixCandidates(d As clsBasinDesign, ByVal t As String) As Collection
    Dim P As Object, R As Object, low As Double, k As String, kk As Double, s As Double, z As Double, zb As Double
    Dim other As String, i As Long, o As Double, ch As Object
    Set P = d.P: Set R = d.R
    Set mGroups = New Collection
    If d.wet Then low = CDbl(P.Item("z_pool")) Else low = d.z_out
    Select Case t
        Case "Spillway in natural ground"
            SpillwaySites d
            One "Armour the spillway on fill: " & ES_LININGS()(1) & " lining", Ch1("es_lining", CStr(ES_LININGS()(1)))
        Case "Embankment freeboard"
            One "Use the automatic top of embankment (Q100 WSEL + " & F(CDbl(R.Item("fb_req")), 1) & " ft)", Ch1("z_top_override", 0#)
        Case "Interior side slope", "Exterior side slope"
            If VBA.Left$(t, 8) = "Interior" Then k = "m_in" Else k = "m_ex"
            One "Flatten the slope to 3H:1V", Ch1(k, 3#)
            If CDbl(P.Item(k)) >= 2# - 0.000001 And CDbl(P.Item(k)) < 3# And Not CBool(P.Item("geotech_ok")) Then
                One "Keep " & F(CDbl(P.Item(k)), 1) & "H:1V with documented geotechnical approval", Ch1("geotech_ok", True)
            End If
        Case "Embankment top width"
            One "Widen the embankment top to 10 ft", Ch1("top_w", 10#)
        Case "Length : width ratio"
            kk = 1.5 * (1# + CDbl(P.Item("inlet_ratio")))
            One "Lengthen the basin to " & F(Ceil(kk * CDbl(P.Item("W"))), 0) & " ft (3:1)", Ch1("L", Ceil(kk * CDbl(P.Item("W"))))
            One "Narrow the basin outlet end to " & F(Floor(CDbl(P.Item("L")) / kk), 0) & " ft (3:1)", Ch1("W", Floor(CDbl(P.Item("L")) / kk))
        Case "Dry basin bottom slope"
            If CDbl(P.Item("s_bot")) < 0.5 Then s = 0.5 Else s = 2#
            One "Set the bottom slope to " & F(s, 1) & "%", Ch1("s_bot", s)
        Case "Depth to primary outflow"
            z = Round(low + 3#, 2)
            If z >= CDbl(P.Item("z_wq")) Then
                One "Lower the riser crest to El. " & F(z, 2) & " (3 ft above the " & IIf(d.wet, "pool", "floor") & ")", Ch1("z_riser", z)
            End If
        Case "Safety bench"
            zb = Round((CDbl(R.Item("z_inlet_floor")) + d.z_top) / 2# * 2#) / 2#
            NewGroup
            Cand "Add a safety bench at El. " & F(CDbl(P.Item("z_bench")), 2), Ch1("bench", True)
            Cand "Add a safety bench at El. " & F(zb, 2), Ch1("bench", True, "z_bench", zb)
        Case "Embankment / foundation soils"
            One "Mark ML / CL embankment soils as confirmed (geotechnical report)", Ch1("soils_ok", True)
        Case "Cutoff / core trench"
            Set ch = Ch1("trench", True, "trench_d", MaxD(4#, CDbl(P.Item("trench_d"))))
            One "Provide a " & F(MaxD(4#, CDbl(P.Item("trench_d"))), 0) & " ft deep cutoff trench", ch
        Case "Seepage & slope stability analysis"
            One "Mark the seepage / slope-stability analysis (FS >= 1.5) as documented", Ch1("stability_ok", True)
        Case "Auxiliary spillway crest", "Auxiliary spillway head"
            One "Use the automatic crest El. " & F(Round(CDbl(P.Item("z_des")) + 1#, 2), 2) & " (design WSEL + 1 ft)", Ch1("z_es_override", 0#)
        Case "Auxiliary spillway width"
            If CDbl(R.Item("es_L_req")) < INF_D Then
                One "Use the required width (" & F(MaxD(CDbl(P.Item("es_min_w")), Ceil(CDbl(R.Item("es_L_req")))), 0) & " ft)", Ch1("es_w_override", 0#)
            End If
        Case "100-yr conveyance (no overtopping)"
            One "Use the required auxiliary spillway width", Ch1("es_w_override", 0#)
            If Not CBool(P.Item("es_full_q100")) Then One "Size the auxiliary spillway for the full Q100", Ch1("es_full_q100", True)
            BiggerBarrels d
        Case "Spillway fits embankment side"
            If VBA.Left$(CStr(P.Item("es_side")), 1) = "+" Then other = "-Y side" Else other = "+Y side"
            NewGroup
            Cand "Centre the spillway on the " & CStr(P.Item("es_side")) & " (offset 0)", Ch1("es_offset", 0#)
            Cand "Move the spillway to the centre of the " & other, Ch1("es_side", other, "es_offset", 0#)
        Case "Principal spillway (no auxiliary)"
            One "Provide an emergency (auxiliary) spillway", Ch1("es", True)
            BiggerBarrels d
        Case "Riser crest"
            z = Round((CDbl(P.Item("z_wq")) + CDbl(P.Item("z_des"))) / 2#, 2)
            One "Set the riser crest to El. " & F(z, 2) & " (between WQ and design WSEL)", Ch1("z_riser", z)
        Case "Trash rack (Std. SWM-DR)"
            One "Add the Std. SWM-DR trash rack", Ch1("trash_rack", True)
        Case "Barrel pipe material"
            One "Use RCP with rubber gasket joints", Ch1("pipe_mat", CStr(DefaultParams().Item("pipe_mat")))
        Case "Concrete cradle"
            One "Add the full-length concrete cradle", Ch1("cradle", True)
        Case "Anti-seep collars"
            One "Use the required number of collars (" & CStr(R.Item("n_collars_req")) & ")", Ch1("n_collars", CLng(0))
        Case "Barrel invert at riser"
            One "Set the barrel invert to the outlet floor El. " & F(d.z_out, 2), Ch1("inv_in", Round(d.z_out, 2))
        Case "Barrel outlet"
            NewGroup
            For i = 1 To 10
                s = 0.5 * i
                If s > CDbl(P.Item("barrel_s")) + 0.000001 Then Cand "Steepen the barrel to " & F(s, 1) & "%", Ch1("barrel_s", s)
            Next i
            NewGroup
            For i = 1 To 8
                z = Round(CDbl(P.Item("inv_in")) - 0.5 * i, 2)
                Cand "Lower the barrel invert to El. " & F(z, 2), Ch1("inv_in", z)
            Next i
        Case "Riser flotation"
            NewGroup
            For i = 1 To 8
                Cand "Widen the riser base projection to " & F(CDbl(P.Item("base_proj")) + 0.5 * i, 1) & " ft", Ch1("base_proj", CDbl(P.Item("base_proj")) + 0.5 * i)
            Next i
            NewGroup
            For i = 1 To 4
                Cand "Thicken the riser base to " & F(CDbl(P.Item("base_t")) + 0.5 * i, 1) & " ft", Ch1("base_t", CDbl(P.Item("base_t")) + 0.5 * i)
            Next i
        Case "WQV drawdown time"
            NewGroup
            For i = 1 To 19
                o = CDbl(P.Item("wq_orifice_in")) - 0.25 * i
                If o >= 0.5 - 0.000001 Then Cand "Reduce the WQ orifice to " & F(o, 2) & " in.", Ch1("wq_orifice_in", o)
            Next i
        Case "Permanent pool depth"
            One "Set the permanent pool to El. " & F(d.z_out + 3#, 2) & " (3 ft deep)", Ch1("z_pool", Round(d.z_out + 3#, 2))
        Case "Sediment forebay"
            If Not CBool(P.Item("forebay")) Then
                One "Add a sediment forebay", Ch1("forebay", True)
            Else
                NewGroup
                For i = 1 To 5
                    Cand "Raise the forebay berm to " & F(CDbl(P.Item("fb_berm_h")) + 0.5 * i, 1) & " ft", Ch1("fb_berm_h", CDbl(P.Item("fb_berm_h")) + 0.5 * i)
                Next i
            End If
        Case "Corner radius"
            z = Floor(CDbl(R.Item("corner_r")) * 10#) / 10#
            One "Use the largest radius that fits (" & F(z, 1) & " ft)", Ch1("corner_r", z)
        Case "Existing ground source"
            One "Use the planar (typed) ground values", Ch1("ground_src", CStr(GROUND_SOURCES()(0)))
    End Select
    Set FixCandidates = mGroups
End Function

' Verified fixes for one check (full fixes first). Collection of Array(label, changes, status).
Public Function SuggestFixes(vals As Object, ground As clsGroundTIN, ByVal title As String, Optional ByVal limit As Long = 4) As Collection
    Dim out As Collection, base As clsBasinDesign, d2 As clsBasinDesign, st0 As String, st As String, nf0 As Long, nf As Long
    Dim grp As Variant, cd As Variant, groups As Collection, sorted As Collection, it As Variant, pass As Long, need As Long
    Set out = New Collection
    Set SuggestFixes = out
    Set base = Trial(vals, Nothing, ground)
    If base Is Nothing Then Exit Function
    st0 = StatusOf(base, title)
    If Rank(st0) = 0 Then Exit Function
    nf0 = base.CountStatus(ST_FAIL)
    If st0 = ST_FAIL Then need = nf0 - 1 Else need = nf0
    Set groups = FixCandidates(base, title)
    For Each grp In groups
        For Each cd In grp
            Set d2 = Trial(vals, cd(1), ground)
            If Not d2 Is Nothing Then
                st = StatusOf(d2, title)
                nf = d2.CountStatus(ST_FAIL)
                If Rank(st) < Rank(st0) And nf <= need Then
                    If st <> ST_WARN Then st = ST_PASS
                    out.Add Array(cd(0), cd(1), st)
                    Exit For
                End If
            End If
        Next cd
        If out.Count >= limit Then Exit For
    Next grp
    Set sorted = New Collection
    For pass = 0 To 1
        For Each it In out
            If (pass = 0) = (CStr(it(2)) = ST_PASS) Then sorted.Add it
        Next it
    Next pass
    Set SuggestFixes = sorted
End Function

' Apply the best verified fix to each FAIL in turn. Returns the changes to apply (Dictionary);
' applied labels and FAIL titles still left are added to the two collections.
Public Function AutoFix(vals As Object, ground As clsGroundTIN, done As Collection, left_ As Collection) As Object
    Dim v As Object, k As Variant, tried As Object, d As clsBasinDesign, c As Variant, ttl As String, fx As Collection
    Dim step As Long, chg As Object
    Set v = CreateObject("Scripting.Dictionary")
    For Each k In vals.Keys
        v.Item(k) = vals.Item(k)
    Next k
    Set tried = CreateObject("Scripting.Dictionary")
    Set chg = CreateObject("Scripting.Dictionary")
    For step = 1 To 15
        Set d = Trial(v, Nothing, ground)
        If d Is Nothing Then Exit For
        ttl = ""
        For Each c In d.Checks
            If CStr(c(0)) = ST_FAIL And Not tried.Exists(CStr(c(1))) Then
                ttl = CStr(c(1))
                Exit For
            End If
        Next c
        If Len(ttl) = 0 Then Exit For
        tried.Item(ttl) = True
        Set fx = SuggestFixes(v, ground, ttl, 1)
        If fx.Count > 0 Then
            For Each k In fx(1)(1).Keys
                v.Item(k) = fx(1)(1).Item(k)
                chg.Item(k) = fx(1)(1).Item(k)
            Next k
            done.Add CStr(fx(1)(0))
        End If
    Next step
    Set d = Trial(v, Nothing, ground)
    If Not d Is Nothing Then
        For Each c In d.Checks
            If CStr(c(0)) = ST_FAIL Then left_.Add CStr(c(1))
        Next c
    End If
    Set AutoFix = chg
End Function
