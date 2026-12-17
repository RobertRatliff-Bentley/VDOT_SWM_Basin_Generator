VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCtl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Event sink for one runtime-created MSForms control of frmSWM.  Events are forwarded by key
' through modMain (not through a stored form reference) so the form <-> sink graph has no cycle.

Public Key As String

Private WithEvents mTxt As MSForms.TextBox
Attribute mTxt.VB_VarHelpID = -1
Private WithEvents mCmb As MSForms.ComboBox
Attribute mCmb.VB_VarHelpID = -1
Private WithEvents mChk As MSForms.CheckBox
Attribute mChk.VB_VarHelpID = -1
Private WithEvents mSpn As MSForms.SpinButton
Attribute mSpn.VB_VarHelpID = -1
Private WithEvents mBtn As MSForms.CommandButton
Attribute mBtn.VB_VarHelpID = -1
Private WithEvents mImg As MSForms.Image
Attribute mImg.VB_VarHelpID = -1
Private WithEvents mLst As MSForms.ListBox
Attribute mLst.VB_VarHelpID = -1
Private WithEvents mMp As MSForms.MultiPage
Attribute mMp.VB_VarHelpID = -1
Private WithEvents mLbl As MSForms.Label
Attribute mLbl.VB_VarHelpID = -1

Public Sub Attach(ctl As Object, ByVal k As String)
    Key = k
    Select Case TypeName(ctl)
    Case "TextBox": Set mTxt = ctl
    Case "ComboBox": Set mCmb = ctl
    Case "CheckBox": Set mChk = ctl
    Case "SpinButton": Set mSpn = ctl
    Case "CommandButton": Set mBtn = ctl
    Case "Image": Set mImg = ctl
    Case "ListBox": Set mLst = ctl
    Case "MultiPage": Set mMp = ctl
    Case "Label": Set mLbl = ctl
    End Select
End Sub

Public Sub Detach()
    Set mTxt = Nothing
    Set mCmb = Nothing
    Set mChk = Nothing
    Set mSpn = Nothing
    Set mBtn = Nothing
    Set mImg = Nothing
    Set mLst = Nothing
    Set mMp = Nothing
    Set mLbl = Nothing
End Sub

' ---------------------------------------------------------------- TextBox
Private Sub mTxt_Change()
    modMain.SWM_CtlEvent Key, "Change"
End Sub

Private Sub mTxt_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    modMain.SWM_CtlKey Key, CLng(KeyCode.Value), CLng(Shift)
End Sub

Private Sub mTxt_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modMain.SWM_CtlMouse Key, "MouseDown", CLng(Button), CLng(Shift), CDbl(X), CDbl(Y)
End Sub

' ---------------------------------------------------------------- ComboBox
Private Sub mCmb_Change()
    modMain.SWM_CtlEvent Key, "Change"
End Sub

' ---------------------------------------------------------------- CheckBox
Private Sub mChk_Click()
    modMain.SWM_CtlEvent Key, "Click"
End Sub

' ---------------------------------------------------------------- SpinButton
Private Sub mSpn_SpinUp()
    modMain.SWM_CtlEvent Key, "SpinUp"
End Sub

Private Sub mSpn_SpinDown()
    modMain.SWM_CtlEvent Key, "SpinDown"
End Sub

' ---------------------------------------------------------------- CommandButton
Private Sub mBtn_Click()
    modMain.SWM_CtlEvent Key, "Click"
End Sub

' ---------------------------------------------------------------- Image
Private Sub mImg_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modMain.SWM_CtlMouse Key, "MouseDown", CLng(Button), CLng(Shift), CDbl(X), CDbl(Y)
End Sub

Private Sub mImg_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modMain.SWM_CtlMouse Key, "MouseUp", CLng(Button), CLng(Shift), CDbl(X), CDbl(Y)
End Sub

Private Sub mImg_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modMain.SWM_CtlMouse Key, "MouseMove", CLng(Button), CLng(Shift), CDbl(X), CDbl(Y)
End Sub

Private Sub mImg_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    modMain.SWM_CtlEvent Key, "DblClick"
End Sub

' ---------------------------------------------------------------- ListBox
Private Sub mLst_Click()
    modMain.SWM_CtlEvent Key, "Click"
End Sub

Private Sub mLst_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    modMain.SWM_CtlEvent Key, "DblClick"
End Sub

Private Sub mLst_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modMain.SWM_CtlMouse Key, "MouseDown", CLng(Button), CLng(Shift), CDbl(X), CDbl(Y)
End Sub

' ---------------------------------------------------------------- MultiPage
Private Sub mMp_Change()
    modMain.SWM_CtlEvent Key, "Change"
End Sub

' ---------------------------------------------------------------- Label (custom tab bar)
Private Sub mLbl_Click()
    modMain.SWM_CtlEvent Key, "Click"
End Sub
