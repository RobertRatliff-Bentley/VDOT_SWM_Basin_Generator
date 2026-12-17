VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsMeshPart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==========================================================================
'  Mesh part container (port of Python class MeshPart, lines 460-498)
' ==========================================================================
Option Explicit

Public Name As String
Public LevelName As String
Public Rgb As Variant
Public Transparency As Double
Public Weight As Long
Public Elev As Variant
Public Faces As Collection

Private Sub Class_Initialize()
    Set Faces = New Collection
    Elev = Empty
    Rgb = Array(0&, 0&, 0&)
End Sub

Public Sub Init(ByVal partName As String, ByVal lvl As String, rgbVal As Variant, _
                Optional ByVal transp As Double = 0#, Optional ByVal wt As Long = 0)
    Name = partName
    LevelName = lvl
    Rgb = rgbVal
    Transparency = transp
    Weight = wt
    Elev = Empty
    Set Faces = New Collection
End Sub

' Python add(pts)
Public Sub AddFace(ptsIn As Variant)
    Dim n As Long, i As Long, cnt As Long, lb As Long
    Dim q() As Variant, nrm As Variant
    n = modGeom.NPts(ptsIn)
    If n = 0 Then Exit Sub
    lb = LBound(ptsIn)
    ReDim q(0 To n - 1)
    cnt = 0
    For i = 0 To n - 1
        If i = 0 Then
            q(cnt) = ptsIn(lb): cnt = cnt + 1
        ElseIf v_len(v_sub(ptsIn(lb + i), ptsIn(lb + i - 1))) > 0.000001 Then
            q(cnt) = ptsIn(lb + i): cnt = cnt + 1
        End If
    Next i
    If cnt > 2 Then
        If v_len(v_sub(q(0), q(cnt - 1))) < 0.000001 Then cnt = cnt - 1
    End If
    If cnt < 3 Then Exit Sub
    ' Drop degenerate (zero-area) faces
    nrm = P3(0#, 0#, 0#)
    For i = 1 To cnt - 2
        nrm = v_add(nrm, v_cross(v_sub(q(i), q(0)), v_sub(q(i + 1), q(0))))
    Next i
    If v_len(nrm) < 0.000001 Then Exit Sub
    ReDim Preserve q(0 To cnt - 1)
    Faces.Add q
End Sub

Public Sub AddBox(ByVal xmin As Double, ByVal xmax As Double, ByVal ymin As Double, ByVal ymax As Double, _
                  ByVal zmin As Double, ByVal zmax As Double)
    Dim c(0 To 7) As Variant, fl As Variant, k As Long, fc_ As Variant
    c(0) = P3(xmin, ymin, zmin): c(1) = P3(xmax, ymin, zmin)
    c(2) = P3(xmax, ymax, zmin): c(3) = P3(xmin, ymax, zmin)
    c(4) = P3(xmin, ymin, zmax): c(5) = P3(xmax, ymin, zmax)
    c(6) = P3(xmax, ymax, zmax): c(7) = P3(xmin, ymax, zmax)
    fl = Array(Array(0, 3, 2, 1), Array(4, 5, 6, 7), Array(0, 1, 5, 4), _
               Array(1, 2, 6, 5), Array(2, 3, 7, 6), Array(3, 0, 4, 7))
    For k = 0 To 5
        fc_ = fl(k)
        AddFace Array(c(fc_(0)), c(fc_(1)), c(fc_(2)), c(fc_(3)))
    Next k
End Sub

Public Sub AddPlanPrism(plan As Variant, ByVal zbot As Double, ByVal ztop As Double)
    Dim n As Long, i As Long, lb As Long, topF() As Variant, botF() As Variant
    Dim a As Variant, b As Variant
    n = modGeom.NPts(plan)
    If n = 0 Then Exit Sub
    lb = LBound(plan)
    ReDim topF(0 To n - 1)
    ReDim botF(0 To n - 1)
    For i = 0 To n - 1
        topF(i) = P3(plan(lb + i)(0), plan(lb + i)(1), ztop)
        botF(i) = P3(plan(lb + n - 1 - i)(0), plan(lb + n - 1 - i)(1), zbot)
    Next i
    AddFace topF
    AddFace botF
    For i = 0 To n - 1
        a = plan(lb + i): b = plan(lb + (i + 1) Mod n)
        AddFace Array(P3(a(0), a(1), zbot), P3(b(0), b(1), zbot), P3(b(0), b(1), ztop), P3(a(0), a(1), ztop))
    Next i
End Sub
