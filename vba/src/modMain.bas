Attribute VB_Name = "modMain"
Option Explicit

' VDOT Permanent SWM Basin Generator - entry point (Python main()).
' Run with:  vba run [VDOT_SWM_Basin_Generator]modMain.Main

Public gForm As frmSWM
Public gFormClosed As Boolean

' One-shot Win32 timer used to coalesce bursts of edits (spin clicks, arrow keys, combo / check
' changes, resize steps) into a single recompute + preview render once input pauses.
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, _
    ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private mTimerId As LongPtr
Private mFirstReq As Double

' Run gForm.OnIdleTimer after ms of quiet; a burst longer than maxWaitMs still updates once in a while.
Public Sub SWM_Schedule(ByVal ms As Long, Optional ByVal maxWaitMs As Long = 450)
    Dim now_ As Double
    now_ = Timer
    If mTimerId <> 0 Then
        If (now_ - mFirstReq) * 1000# >= maxWaitMs Or now_ < mFirstReq Then Exit Sub
        KillTimer 0, mTimerId
        mTimerId = 0
    Else
        mFirstReq = now_
    End If
    mTimerId = SetTimer(0, 0, ms, AddressOf SWM_TimerProc)
End Sub

Public Sub SWM_CancelTimer()
    If mTimerId <> 0 Then KillTimer 0, mTimerId
    mTimerId = 0
End Sub

Public Sub SWM_TimerProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
    On Error Resume Next
    KillTimer 0, idEvent
    If idEvent = mTimerId Then mTimerId = 0
    If gForm Is Nothing Or gFormClosed Then Exit Sub
    gForm.OnIdleTimer
    Err.Clear
End Sub

Public Sub Main()
    If Not gForm Is Nothing Then
        If Not gFormClosed Then
            On Error Resume Next
            gForm.Show vbModeless
            If Err.Number = 0 Then Exit Sub
            Err.Clear
            On Error GoTo 0
        End If
        Set gForm = Nothing
    End If
    gFormClosed = False
    Set gForm = New frmSWM
    gForm.Show vbModeless
End Sub

Public Sub ShowSWM()
    Main
End Sub

' Close button: unload and release the single form instance.
Public Sub CloseSWM()
    SWM_CancelTimer
    If gForm Is Nothing Then Exit Sub
    gFormClosed = True
    On Error Resume Next
    Unload gForm
    Err.Clear
    On Error GoTo 0
    Set gForm = Nothing
End Sub

' ---------------------------------------------------------------- pick tool callbacks (safe wrappers)
Public Sub OnShapePicked(el As Element)
    If gForm Is Nothing Or gFormClosed Then Exit Sub
    gForm.OnShapePicked el
End Sub

Public Sub OnPointPicked(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    If gForm Is Nothing Or gFormClosed Then Exit Sub
    gForm.OnPointPicked x, y, z
End Sub

Public Sub OnPickFailed(ByVal msg As String)
    If gForm Is Nothing Or gFormClosed Then Exit Sub
    gForm.OnPickFailed msg
End Sub

' ---------------------------------------------------------------- clsCtl event forwarding
Public Sub SWM_CtlEvent(ByVal k As String, ByVal ev As String)
    If gForm Is Nothing Or gFormClosed Then Exit Sub
    gForm.CtlEvent k, ev
End Sub

Public Sub SWM_CtlMouse(ByVal k As String, ByVal ev As String, ByVal btn As Long, ByVal sh As Long, _
                        ByVal mx As Double, ByVal my As Double)
    If gForm Is Nothing Or gFormClosed Then Exit Sub
    gForm.CtlMouse k, ev, btn, sh, mx, my
End Sub

Public Sub SWM_CtlKey(ByVal k As String, ByVal keyCode As Long, ByVal sh As Long)
    If gForm Is Nothing Or gFormClosed Then Exit Sub
    gForm.CtlKey k, keyCode, sh
End Sub
