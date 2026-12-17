VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPickPoint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Single data point with AccuSnap on (Python PointPickTool).  The point is handed to the form
' in design-file feet; reset cancels.

Implements IPrimitiveCommandEvents

Public PromptText As String
Private mDone As Boolean

Private Sub IPrimitiveCommandEvents_Start()
    mDone = False
    On Error Resume Next
    CommandState.EnableAccuSnap
    ShowCommand "SWM Basin: calculation table"
    ShowPrompt PromptText
    Err.Clear
End Sub

Private Sub IPrimitiveCommandEvents_DataPoint(Point As Point3d, ByVal View As View)
    Dim k As Double, px As Double, py As Double, pz As Double
    If mDone Then Exit Sub
    mDone = True
    k = modWriter.W_K()
    px = Point.X / k
    py = Point.Y / k
    pz = Point.Z / k
    CommandState.StartDefaultCommand
    If Not modMain.gForm Is Nothing Then modMain.gForm.OnPointPicked px, py, pz
End Sub

Private Sub IPrimitiveCommandEvents_Reset()
    If mDone Then Exit Sub
    mDone = True
    CommandState.StartDefaultCommand
    If Not modMain.gForm Is Nothing Then modMain.gForm.OnPickFailed "Calculation table placement cancelled."
End Sub

Private Sub IPrimitiveCommandEvents_Dynamics(Point As Point3d, ByVal View As View, ByVal DrawMode As MsdDrawingMode)
End Sub

Private Sub IPrimitiveCommandEvents_Keyin(ByVal Keyin As String)
End Sub

Private Sub IPrimitiveCommandEvents_Cleanup()
    ShowCommand ""
    ShowPrompt ""
End Sub
