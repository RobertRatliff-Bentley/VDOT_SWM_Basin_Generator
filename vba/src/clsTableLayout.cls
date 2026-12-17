VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTableLayout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==========================================================================
'  Collects table primitives: rect (filled/outlined, optional round corners), line, text.
'  (port of Python class TableLayout, lines 2113-2133)
' ==========================================================================
Option Explicit

Private mRects As Collection     ' items Array(layer, idx, x0, y0, x1, y1, fill, edge, r)
Private mLines As Collection     ' items Array(x0, y0, x1, y1, rgb, weight)
Private mTexts As Collection     ' items Array(x, y, s, size, rgb, just, bold)

Private Sub Class_Initialize()
    Set mRects = New Collection
    Set mLines = New Collection
    Set mTexts = New Collection
End Sub

Public Sub AddRect(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double, _
                   Optional ByVal fill As Variant, Optional ByVal edge As Variant, _
                   Optional ByVal rr As Double = 0#, Optional ByVal layer As Long = 0)
    If IsMissing(fill) Then fill = Empty
    If IsMissing(edge) Then edge = Empty
    mRects.Add Array(layer, mRects.Count, x0, y0, x1, y1, fill, edge, rr)
End Sub

Public Sub AddLine(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double, _
                   ByVal rgbVal As Variant, Optional ByVal wt As Long = 0)
    mLines.Add Array(x0, y0, x1, y1, rgbVal, wt)
End Sub

Public Sub AddText(ByVal x As Double, ByVal y As Double, ByVal s As String, ByVal size As Double, _
                   ByVal rgbVal As Variant, Optional ByVal just As String = "L", Optional ByVal bold As Boolean = False)
    If Len(Trim$(Replace(Replace(Replace(s, vbTab, " "), vbCr, " "), vbLf, " "))) > 0 Then
        mTexts.Add Array(x, y, s, size, rgbVal, just, bold)
    End If
End Sub

' Rects sorted (stable) by layer, then lines, then texts.
Public Function Prims() As Collection
    Dim outC As Collection, n As Long, i As Long, j As Long, idx() As Long, tmp As Long, it As Variant, itB As Variant
    Set outC = New Collection
    n = mRects.Count
    If n > 0 Then
        ReDim idx(1 To n)
        For i = 1 To n
            idx(i) = i
        Next i
        ' stable insertion sort on (layer, insertion index)
        For i = 2 To n
            tmp = idx(i)
            j = i - 1
            Do While j >= 1
                it = mRects.Item(idx(j)): itB = mRects.Item(tmp)
                If it(0) > itB(0) Then
                    idx(j + 1) = idx(j)
                    j = j - 1
                Else
                    Exit Do
                End If
            Loop
            idx(j + 1) = tmp
        Next i
        For i = 1 To n
            it = mRects.Item(idx(i))
            outC.Add Array("rect", it(2), it(3), it(4), it(5), it(6), it(7), it(8))
        Next i
    End If
    For i = 1 To mLines.Count
        it = mLines.Item(i)
        outC.Add Array("line", it(0), it(1), it(2), it(3), it(4), it(5))
    Next i
    For i = 1 To mTexts.Count
        it = mTexts.Item(i)
        outC.Add Array("text", it(0), it(1), it(2), it(3), it(4), it(5), it(6))
    Next i
    Set Prims = outC
End Function
