VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPickShape"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Single-click locate tool for a closed shape (Python ShapePickTool).  Only closed elements
' (shape, complex shape, ellipse, other closed elements) can be located; the accepted element
' is handed to the form, which turns it into the AOI polygon.

Implements ILocateCommandEvents

Private mDone As Boolean

Private Function IsClosedEl(ByVal el As Element) As Boolean
    Dim r As Boolean
    r = False
    On Error Resume Next
    If el.IsShapeElement Then r = True
    If el.IsComplexShapeElement Then r = True
    If el.IsEllipseElement Then r = True
    If Not r Then r = el.IsClosedElement
    Err.Clear
    On Error GoTo 0
    IsClosedEl = r
End Function

Private Sub ILocateCommandEvents_Start()
    Dim lc As LocateCriteria
    mDone = False
    On Error Resume Next
    Set lc = CommandState.CreateLocateCriteria(False)      ' read only: references can be located too
    If Not lc Is Nothing Then CommandState.SetLocateCriteria lc
    CommandState.EnableAccuSnap
    ShowCommand "SWM Basin: pick AOI shape"
    ShowPrompt "Identify closed AOI shape for SWM basin"
    Err.Clear
End Sub

Private Sub ILocateCommandEvents_LocateFilter(ByVal Element As Element, Point As Point3d, Accepted As Boolean)
    Accepted = IsClosedEl(Element)
End Sub

Private Sub ILocateCommandEvents_Accept(ByVal Element As Element, Point As Point3d, ByVal View As View)
    If mDone Then Exit Sub
    mDone = True
    If Not modMain.gForm Is Nothing Then modMain.gForm.OnShapePicked Element
    CommandState.StartDefaultCommand
End Sub

Private Sub ILocateCommandEvents_LocateFailed()
    ShowPrompt "No closed shape found - identify closed AOI shape for SWM basin (reset to cancel)"
End Sub

Private Sub ILocateCommandEvents_LocateReset()
    If mDone Then Exit Sub
    mDone = True
    If Not modMain.gForm Is Nothing Then modMain.gForm.OnPickFailed "Pick cancelled"
    CommandState.StartDefaultCommand
End Sub

Private Sub ILocateCommandEvents_Dynamics(Point As Point3d, ByVal View As View, ByVal DrawMode As MsdDrawingMode)
End Sub

Private Sub ILocateCommandEvents_Cleanup()
    ShowCommand ""
    ShowPrompt ""
End Sub
