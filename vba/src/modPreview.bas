Attribute VB_Name = "modPreview"
'==========================================================================
'  modPreview - preview rendering for the VDOT SWM Basin Generator
'  Port of Python lines 3022-3670 (STATUS_COLORS, logo_pixmap, LIGHT_MAP /
'  tc(), DIM_* constants, PreviewWidget, TablePreview) and LOGO_SVG.
'
'  Everything is drawn with GDI+ (gdiplus.dll flat API: anti-aliasing and
'  real alpha, like QPainter with Antialiasing) into a 24-bit bitmap that is
'  saved as a .bmp file under %TEMP%; the form shows it with LoadPicture.
'  Two file names are used alternately per mode (..._a.bmp / ..._b.bmp) so
'  LoadPicture never shows a stale image.
'
'  Zoom / pan (all modes): zoom = 1 and pan = 0 is exactly the Python "fit"
'  view.  Screen point = (fitPoint - centre) * zoom + centre + (panX, panY),
'  i.e. zoom > 1 enlarges around the centre of the image and panX / panY
'  shift the picture in pixels.  In plan / dims / section only coordinates
'  are zoomed (pens, arrows and text keep their pixel size, as in the Python
'  Dimensions tab); the calculation table is scaled as a whole.
'
'  Public API:
'    gDark                     theme flag (True = dark).  NOTE: the Python
'                              default theme is dark; the form must set this
'                              from the saved setting before rendering.
'    gDimsHint                 optional replacement for the 2nd header line
'                              of the "dims" view (default = Python text).
'    gLogoDir                  optional folder searched for VDOT_logo.png/.bmp
'    TC(hexDark) As Long       theme colour -> COLORREF (BGR, like RGB())
'    HexToRGB(hex) As Long     "#RRGGBB" -> COLORREF (BGR, like RGB())
'    StatusColors(status)      -> Array(fgColorref, bgColorref) (themed)
'    RenderPreview(...)        -> BMP path ("" on failure)
'    RenderLogo(wPx, hPx)      -> BMP path ("" on failure)
'==========================================================================
Option Explicit

Public gDark As Boolean
Public gDimsHint As String
Public gLogoDir As String

' ---- Python constants
Private Const PV_DIMCOL As String = "#58A6FF"     ' DIM_COLOR
Private Const PV_DIMTIER As Double = 26#          ' DIM_TIER
Private Const PV_DIMFONTPX As Double = 15#        ' DIM_FONT_PX
Private Const PV_PT8 As Double = 10.6666666666667 ' QFont("Segoe UI", 8) at 96 dpi
Private Const PV_PT10 As Double = 13.3333333333333 ' QSS default font 10pt
Private Const PV_PT16 As Double = 21.3333333333333 ' QLabel#title 16pt
Private Const PV_PI As Double = 3.14159265358979

' ---- GDI+ constants
Private Const PIXFMT_24RGB As Long = &H21808
Private Const UNIT_PIXEL As Long = 2
Private Const UNIT_WORLD As Long = 0
Private Const BMP_CLSID As String = "{557CF400-1A04-11D3-9A73-0000F81EF32E}"
Private Const PNG_CLSID As String = "{557CF406-1A04-11D3-9A73-0000F81EF32E}"

Private Type pvGUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type pvGdipIn
    GdiplusVersion As Long
    DebugEventCallback As LongPtr
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type

Private Type pvPF
    X As Single
    Y As Single
End Type

Private Type pvRF
    X As Single
    Y As Single
    W As Single
    H As Single
End Type

Private Declare PtrSafe Function GdiplusStartup Lib "gdiplus" (ByRef token As LongPtr, ByRef inputBuf As pvGdipIn, ByVal outputBuf As LongPtr) As Long
Private Declare PtrSafe Sub GdiplusShutdown Lib "gdiplus" (ByVal token As LongPtr)
Private Declare PtrSafe Function GdipCreateBitmapFromScan0 Lib "gdiplus" (ByVal bw As Long, ByVal bh As Long, ByVal stride As Long, ByVal pixFmt As Long, ByVal scan0 As LongPtr, ByRef bmp As LongPtr) As Long
Private Declare PtrSafe Function GdipGetImageGraphicsContext Lib "gdiplus" (ByVal img As LongPtr, ByRef gr As LongPtr) As Long
Private Declare PtrSafe Function GdipDeleteGraphics Lib "gdiplus" (ByVal gr As LongPtr) As Long
Private Declare PtrSafe Function GdipDisposeImage Lib "gdiplus" (ByVal img As LongPtr) As Long
Private Declare PtrSafe Function GdipSaveImageToFile Lib "gdiplus" (ByVal img As LongPtr, ByVal fileName As LongPtr, ByRef clsidEncoder As pvGUID, ByVal encParams As LongPtr) As Long
Private Declare PtrSafe Function GdipLoadImageFromFile Lib "gdiplus" (ByVal fileName As LongPtr, ByRef img As LongPtr) As Long
Private Declare PtrSafe Function GdipGetImageWidth Lib "gdiplus" (ByVal img As LongPtr, ByRef iw As Long) As Long
Private Declare PtrSafe Function GdipGetImageHeight Lib "gdiplus" (ByVal img As LongPtr, ByRef ih As Long) As Long
Private Declare PtrSafe Function GdipDrawImageRect Lib "gdiplus" (ByVal gr As LongPtr, ByVal img As LongPtr, ByVal x As Single, ByVal y As Single, ByVal rw As Single, ByVal rh As Single) As Long
Private Declare PtrSafe Function GdipSetInterpolationMode Lib "gdiplus" (ByVal gr As LongPtr, ByVal iMode As Long) As Long
Private Declare PtrSafe Function GdipSetSmoothingMode Lib "gdiplus" (ByVal gr As LongPtr, ByVal sMode As Long) As Long
Private Declare PtrSafe Function GdipSetTextRenderingHint Lib "gdiplus" (ByVal gr As LongPtr, ByVal tMode As Long) As Long
Private Declare PtrSafe Function GdipGraphicsClear Lib "gdiplus" (ByVal gr As LongPtr, ByVal argb As Long) As Long
Private Declare PtrSafe Function GdipCreatePen1 Lib "gdiplus" (ByVal argb As Long, ByVal pw As Single, ByVal unit As Long, ByRef pen As LongPtr) As Long
Private Declare PtrSafe Function GdipDeletePen Lib "gdiplus" (ByVal pen As LongPtr) As Long
Private Declare PtrSafe Function GdipSetPenDashArray Lib "gdiplus" (ByVal pen As LongPtr, ByRef dash As Single, ByVal cnt As Long) As Long
Private Declare PtrSafe Function GdipSetPenLineCap197819 Lib "gdiplus" (ByVal pen As LongPtr, ByVal startCap As Long, ByVal endCap As Long, ByVal dashCap As Long) As Long
Private Declare PtrSafe Function GdipSetPenLineJoin Lib "gdiplus" (ByVal pen As LongPtr, ByVal lineJoin As Long) As Long
Private Declare PtrSafe Function GdipCreateSolidFill Lib "gdiplus" (ByVal argb As Long, ByRef brush As LongPtr) As Long
Private Declare PtrSafe Function GdipDeleteBrush Lib "gdiplus" (ByVal brush As LongPtr) As Long
Private Declare PtrSafe Function GdipFillPolygon Lib "gdiplus" (ByVal gr As LongPtr, ByVal brush As LongPtr, ByRef pts As pvPF, ByVal cnt As Long, ByVal fillMode As Long) As Long
Private Declare PtrSafe Function GdipDrawPolygon Lib "gdiplus" (ByVal gr As LongPtr, ByVal pen As LongPtr, ByRef pts As pvPF, ByVal cnt As Long) As Long
Private Declare PtrSafe Function GdipDrawLines Lib "gdiplus" (ByVal gr As LongPtr, ByVal pen As LongPtr, ByRef pts As pvPF, ByVal cnt As Long) As Long
Private Declare PtrSafe Function GdipDrawLine Lib "gdiplus" (ByVal gr As LongPtr, ByVal pen As LongPtr, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single) As Long
Private Declare PtrSafe Function GdipFillRectangle Lib "gdiplus" (ByVal gr As LongPtr, ByVal brush As LongPtr, ByVal x As Single, ByVal y As Single, ByVal rw As Single, ByVal rh As Single) As Long
Private Declare PtrSafe Function GdipFillEllipse Lib "gdiplus" (ByVal gr As LongPtr, ByVal brush As LongPtr, ByVal x As Single, ByVal y As Single, ByVal rw As Single, ByVal rh As Single) As Long
Private Declare PtrSafe Function GdipDrawEllipse Lib "gdiplus" (ByVal gr As LongPtr, ByVal pen As LongPtr, ByVal x As Single, ByVal y As Single, ByVal rw As Single, ByVal rh As Single) As Long
Private Declare PtrSafe Function GdipCreatePath Lib "gdiplus" (ByVal fillMode As Long, ByRef gpath As LongPtr) As Long
Private Declare PtrSafe Function GdipDeletePath Lib "gdiplus" (ByVal gpath As LongPtr) As Long
Private Declare PtrSafe Function GdipAddPathArc Lib "gdiplus" (ByVal gpath As LongPtr, ByVal x As Single, ByVal y As Single, ByVal rw As Single, ByVal rh As Single, ByVal startAngle As Single, ByVal sweepAngle As Single) As Long
Private Declare PtrSafe Function GdipAddPathRectangle Lib "gdiplus" (ByVal gpath As LongPtr, ByVal x As Single, ByVal y As Single, ByVal rw As Single, ByVal rh As Single) As Long
Private Declare PtrSafe Function GdipClosePathFigure Lib "gdiplus" (ByVal gpath As LongPtr) As Long
Private Declare PtrSafe Function GdipFillPath Lib "gdiplus" (ByVal gr As LongPtr, ByVal brush As LongPtr, ByVal gpath As LongPtr) As Long
Private Declare PtrSafe Function GdipDrawPath Lib "gdiplus" (ByVal gr As LongPtr, ByVal pen As LongPtr, ByVal gpath As LongPtr) As Long
Private Declare PtrSafe Function GdipCreateFontFamilyFromName Lib "gdiplus" (ByVal familyName As LongPtr, ByVal fontCollection As LongPtr, ByRef family As LongPtr) As Long
Private Declare PtrSafe Function GdipDeleteFontFamily Lib "gdiplus" (ByVal family As LongPtr) As Long
Private Declare PtrSafe Function GdipCreateFont Lib "gdiplus" (ByVal family As LongPtr, ByVal emSize As Single, ByVal fStyle As Long, ByVal unit As Long, ByRef fnt As LongPtr) As Long
Private Declare PtrSafe Function GdipDeleteFont Lib "gdiplus" (ByVal fnt As LongPtr) As Long
Private Declare PtrSafe Function GdipGetEmHeight Lib "gdiplus" (ByVal family As LongPtr, ByVal fStyle As Long, ByRef emHeight As Integer) As Long
Private Declare PtrSafe Function GdipGetCellAscent Lib "gdiplus" (ByVal family As LongPtr, ByVal fStyle As Long, ByRef cellAscent As Integer) As Long
Private Declare PtrSafe Function GdipGetCellDescent Lib "gdiplus" (ByVal family As LongPtr, ByVal fStyle As Long, ByRef cellDescent As Integer) As Long
Private Declare PtrSafe Function GdipStringFormatGetGenericTypographic Lib "gdiplus" (ByRef fmt As LongPtr) As Long
Private Declare PtrSafe Function GdipCloneStringFormat Lib "gdiplus" (ByVal fmt As LongPtr, ByRef newFmt As LongPtr) As Long
Private Declare PtrSafe Function GdipSetStringFormatAlign Lib "gdiplus" (ByVal fmt As LongPtr, ByVal align As Long) As Long
Private Declare PtrSafe Function GdipSetStringFormatLineAlign Lib "gdiplus" (ByVal fmt As LongPtr, ByVal align As Long) As Long
Private Declare PtrSafe Function GdipSetStringFormatFlags Lib "gdiplus" (ByVal fmt As LongPtr, ByVal flags As Long) As Long
Private Declare PtrSafe Function GdipDeleteStringFormat Lib "gdiplus" (ByVal fmt As LongPtr) As Long
Private Declare PtrSafe Function GdipDrawString Lib "gdiplus" (ByVal gr As LongPtr, ByVal wstr As LongPtr, ByVal strLen As Long, ByVal fnt As LongPtr, ByRef layoutRect As pvRF, ByVal fmt As LongPtr, ByVal brush As LongPtr) As Long
Private Declare PtrSafe Function GdipMeasureString Lib "gdiplus" (ByVal gr As LongPtr, ByVal wstr As LongPtr, ByVal strLen As Long, ByVal fnt As LongPtr, ByRef layoutRect As pvRF, ByVal fmt As LongPtr, ByRef boundingBox As pvRF, ByVal codepointsFitted As LongPtr, ByVal linesFilled As LongPtr) As Long
Private Declare PtrSafe Function GdipSaveGraphics Lib "gdiplus" (ByVal gr As LongPtr, ByRef gState As Long) As Long
Private Declare PtrSafe Function GdipRestoreGraphics Lib "gdiplus" (ByVal gr As LongPtr, ByVal gState As Long) As Long
Private Declare PtrSafe Function GdipResetWorldTransform Lib "gdiplus" (ByVal gr As LongPtr) As Long
Private Declare PtrSafe Function GdipTranslateWorldTransform Lib "gdiplus" (ByVal gr As LongPtr, ByVal dx As Single, ByVal dy As Single, ByVal order As Long) As Long
Private Declare PtrSafe Function GdipRotateWorldTransform Lib "gdiplus" (ByVal gr As LongPtr, ByVal angle As Single, ByVal order As Long) As Long
Private Declare PtrSafe Function GdipScaleWorldTransform Lib "gdiplus" (ByVal gr As LongPtr, ByVal sx As Single, ByVal sy As Single, ByVal order As Long) As Long
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, ByRef pclsid As pvGUID) As Long

' ---- render state (one render at a time)
Private mTok As LongPtr
Private mBmp As LongPtr
Private mG As LongPtr
Private mFamSeg As LongPtr
Private mFamAri As LongPtr
Private mFmt As LongPtr
Private mW As Double
Private mH As Double
Private mZoom As Double
Private mPanX As Double
Private mPanY As Double
' _fit parameters
Private fXmin As Double
Private fYmin As Double
Private fSx As Double
Private fSy As Double
Private fOx As Double
Private fOy As Double
' current font (QPainter::setFont state)
Private mFontPx As Double
Private mFontBold As Boolean
Private mFontArial As Boolean
Private mToggle As Object
Private mSS As Double            ' report supersampling (world scale); 1 for on-screen previews
Private mExport As Boolean        ' report export: no interactive hints
Private mPageRot As Double        ' report plan: whole-page turn (deg, clockwise) so north is up; 0 otherwise
Private Const PV_PLAN_GROW As Double = 1.4   ' max image growth for a north-up (rotated) report plan
Private mTin As clsGroundTIN

'==========================================================================
'  Theme helpers
'==========================================================================
Public Function HexToRGB(ByVal hexStr As String) As Long
    Dim s As String
    s = Replace(Trim$(hexStr), "#", "")
    If Len(s) < 6 Then s = Right$("000000" & s, 6)
    HexToRGB = RGB(CLng("&H" & Mid$(s, 1, 2)), CLng("&H" & Mid$(s, 3, 2)), CLng("&H" & Mid$(s, 5, 2)))
End Function

Private Function pvLight(ByVal hx As String) As String
    ' LIGHT_MAP
    Select Case UCase$(hx)
    Case "#E6EDF3": pvLight = "#1F2328"
    Case "#F0F6FC": pvLight = "#1F2328"
    Case "#C9D1D9": pvLight = "#424A53"
    Case "#8B949E": pvLight = "#59636E"
    Case "#6E7681": pvLight = "#818B98"
    Case "#0D1117": pvLight = "#FFFFFF"
    Case "#161B22": pvLight = "#F6F8FA"
    Case "#21262D": pvLight = "#EAEEF2"
    Case "#30363D": pvLight = "#D0D7DE"
    Case "#2F81F7": pvLight = "#0969DA"
    Case "#58A6FF": pvLight = "#0969DA"
    Case "#1F6FEB": pvLight = "#B6E3FF"
    Case "#238636": pvLight = "#1F883D"
    Case "#2EA043": pvLight = "#1A7F37"
    Case "#1B3A24": pvLight = "#94D3A2"
    Case "#F85149": pvLight = "#CF222E"
    Case "#3FB950": pvLight = "#1A7F37"
    Case "#D29922": pvLight = "#9A6700"
    Case "#39C5CF": pvLight = "#1B7C83"
    Case "#7EE787": pvLight = "#2DA44E"
    Case "#C9A86A": pvLight = "#9A6B2E"
    Case "#B1BAC4": pvLight = "#6E7781"
    Case "#0F2A17": pvLight = "#DAFBE1"
    Case "#2E2208": pvLight = "#FFF8C5"
    Case "#3A1214": pvLight = "#FFEBE9"
    Case "#0C2340": pvLight = "#DDF4FF"
    Case Else: pvLight = hx
    End Select
End Function

Public Function TC(ByVal hexDark As String) As Long
    If gDark Then
        TC = HexToRGB(hexDark)
    Else
        TC = HexToRGB(pvLight(hexDark))
    End If
End Function

Public Function StatusColors(ByVal status As String) As Variant
    Dim fg As String, bg As String
    Select Case UCase$(status)
    Case "PASS"
        fg = "#3FB950": bg = "#0F2A17"
    Case "WARN"
        fg = "#D29922": bg = "#2E2208"
    Case "FAIL"
        fg = "#F85149": bg = "#3A1214"
    Case Else
        fg = "#58A6FF": bg = "#0C2340"
    End Select
    StatusColors = Array(TC(fg), TC(bg))
End Function

'==========================================================================
'  Public renderers
'==========================================================================
Public Function RenderPreview(ByVal mode As String, d As clsBasinDesign, ByVal wPx As Long, ByVal hPx As Long, _
                              ByVal zoom As Double, ByVal panX As Double, ByVal panY As Double, _
                              Optional tin As clsGroundTIN) As String
    Dim fp As String, emsg As String, md As String
    RenderPreview = ""
    md = LCase$(Trim$(mode))
    If Not pvBegin(wPx, hPx) Then Exit Function
    mZoom = zoom
    If mZoom <= 0 Then mZoom = 1#
    mPanX = panX
    mPanY = panY
    pvSetFont PV_PT10, False, False
    GdipGraphicsClear mG, pvTA("#0D1117", 255)
    Set mTin = Nothing
    If Not d Is Nothing Then
        On Error Resume Next
        Set mTin = d.Tin
        If Err.Number <> 0 Then Set mTin = tin
        Err.Clear
        On Error GoTo EH
        Select Case md
        Case "plan"
            pvPlan d, False
        Case "dims"
            pvPlan d, True
        Case "table"
            pvTable d
        Case Else
            pvSection d
        End Select
        On Error GoTo 0
    End If
Finish:
    fp = pvNextFile("swm_prev_" & md)
    If pvSave(fp) Then RenderPreview = fp
    pvFinish
    Set mTin = Nothing
    Exit Function
EH:
    emsg = Err.Description
    Resume ShowErr
ShowErr:
    On Error Resume Next
    pvResetXf
    pvSetFont PV_PT10, False, False
    pvTextIn "Preview error: " & emsg, 0#, 0#, mW, mH, 1, pvTA("#F85149", 255)
    On Error GoTo 0
    GoTo Finish
End Function

Public Function RenderLogo(ByVal wPx As Long, ByVal hPx As Long) As String
    ' logo_pixmap(): VDOT_logo.png/.bmp beside the project if present, else LOGO_SVG
    ' (white rounded card with the embedded VDOT PNG), centred, aspect preserved.
    Dim img As LongPtr, src As String, useSvg As Boolean, fp As String
    Dim iw As Long, ih As Long, sw As Double, sh As Double, k As Double
    Dim dw As Double, dh As Double, ox As Double, oy As Double
    RenderLogo = ""
    If Not pvBegin(wPx, hPx) Then Exit Function
    GdipGraphicsClear mG, pvTA("#0D1117", 255)
    img = 0
    src = pvLogoFile()
    useSvg = (Len(src) = 0)
    If useSvg Then src = pvLogoTemp()
    If Len(src) > 0 Then
        If GdipLoadImageFromFile(StrPtr(src), img) <> 0 Then img = 0
    End If
    If img = 0 And Not useSvg Then
        ' external file unreadable -> embedded logo
        useSvg = True
        src = pvLogoTemp()
        If Len(src) > 0 Then
            If GdipLoadImageFromFile(StrPtr(src), img) <> 0 Then img = 0
        End If
    End If
    If img = 0 Then
        ' Python fallback: QLabel text "VDOT" in the title style
        pvSetFont PV_PT16, True, False
        pvTextIn "VDOT", 0#, 0#, mW, mH, 1, pvTA("#F0F6FC", 255)
    Else
        If useSvg Then
            sw = 365#: sh = 115#
        Else
            GdipGetImageWidth img, iw
            GdipGetImageHeight img, ih
            sw = pvMax(CDbl(iw), 1#): sh = pvMax(CDbl(ih), 1#)
        End If
        k = pvMin(mW / sw, mH / sh)
        dw = sw * k: dh = sh * k
        ox = (mW - dw) / 2#: oy = (mH - dh) / 2#
        If useSvg Then
            pvRoundRect ox + 0.5 * k, oy + 0.5 * k, 364# * k, 114# * k, 14# * k, True, _
                        pvArgbC(HexToRGB("#D0D7DE"), 255), k, True, pvArgb(255, 255, 255, 255)
            GdipDrawImageRect mG, img, CSng(ox + 12# * k), CSng(oy + 12# * k), CSng(341# * k), CSng(91# * k)
        Else
            GdipDrawImageRect mG, img, CSng(ox), CSng(oy), CSng(dw), CSng(dh)
        End If
        GdipDisposeImage img
        img = 0
    End If
    fp = pvNextFile("swm_logo")
    If pvSave(fp) Then RenderLogo = fp
    pvFinish
End Function

'==========================================================================
'  PDF report images: light theme, ss x supersampled PNG (logical size wPx x hPx)
'==========================================================================
Public Function RenderReportImage(ByVal mode As String, d As clsBasinDesign, ByVal wPx As Long, ByVal hPx As Long, _
                                  ByVal ss As Double, ByVal fp As String) As Boolean
    Dim md As String, oldDark As Boolean, rot As Double, w As Double, h As Double, iw As Double, ih As Double
    RenderReportImage = False
    md = LCase$(Trim$(mode))
    oldDark = gDark
    gDark = False
    rot = 0#: w = wPx: h = hPx: iw = wPx: ih = hPx
    Set mTin = d.Tin
    If md = "dims" Then pvReportPlanFrame d, CDbl(wPx), CDbl(hPx), rot, w, h, iw, ih
    If Not pvBegin(CLng(iw * ss), CLng(ih * ss)) Then
        gDark = oldDark
        Set mTin = Nothing
        Exit Function
    End If
    mW = w: mH = h
    mSS = ss
    mExport = True
    pvResetXf
    If rot <> 0# Then
        ' north up: turn the whole plan rotation deg counter-clockwise about the image centre
        GdipTranslateWorldTransform mG, CSng(iw / 2#), CSng(ih / 2#), 0
        GdipRotateWorldTransform mG, CSng(-rot), 0
        GdipTranslateWorldTransform mG, CSng(-w / 2#), CSng(-h / 2#), 0
        mPageRot = -rot
    End If
    pvSetFont PV_PT10, False, False
    GdipGraphicsClear mG, pvArgb(255, 255, 255, 255)
    Set mTin = d.Tin
    On Error Resume Next
    Select Case md
    Case "dims"
        pvPlan d, True
    Case "table"
        pvTable d
    Case Else
        pvSection d
    End Select
    Err.Clear
    On Error GoTo 0
    RenderReportImage = pvSave(fp, True)
    pvFinish
    mSS = 1#: mExport = False: mPageRot = 0#
    Set mTin = Nothing
    gDark = oldDark
End Function

Private Sub pvReportPlanFrame(d As clsBasinDesign, ByVal wmax As Double, ByVal hmax As Double, _
                              rot As Double, w As Double, h As Double, iw As Double, ih As Double)
    ' report_plan_frame: north-up plan. Local +X is rotation deg CCW from east, so the page turns rotation deg
    ' CCW. The widget (w x h) is sized so the turned drawing (iw x ih) fills PV_PLAN_GROW x (wmax x hmax), never
    ' at a larger scale than the unrotated plan.
    Dim xmin As Double, xmax As Double, ymin As Double, ymax As Double, aoiL As Variant, hasAoi As Boolean
    Dim DX As Double, DY As Double, pl As Double, pt As Double, pr As Double, pb As Double
    Dim c As Double, s As Double, a As Double, k As Double, k2 As Double, WW As Double, HH As Double
    rot = CDbl(d.P.Item("rotation"))
    rot = rot - 360# * Int(rot / 360#)
    w = wmax: h = hmax: iw = wmax: ih = hmax
    If Abs(rot) < 0.000000001 Or Abs(rot - 360#) < 0.000000001 Then
        rot = 0#
        Exit Sub
    End If
    pvPlanExtent d, xmin, xmax, ymin, ymax, aoiL, hasAoi
    DX = pvMax(xmax - xmin, 0.000001): DY = pvMax(ymax - ymin, 0.000001)
    pl = 34# + 3# * PV_DIMTIER: pt = 44# + 3# * PV_DIMTIER: pr = 28#: pb = 56#
    a = rot * 3.14159265358979 / 180#
    c = Abs(Cos(a)): s = Abs(Sin(a))
    WW = wmax * PV_PLAN_GROW: HH = hmax * PV_PLAN_GROW
    k = (WW - (pl + pr) * c - (pt + pb) * s) / (DX * c + DY * s)
    k2 = (HH - (pl + pr) * s - (pt + pb) * c) / (DX * s + DY * c): If k2 < k Then k = k2
    k2 = (wmax - pl - pr) / DX: If k2 < k Then k = k2
    k2 = (hmax - pt - pb) / DY: If k2 < k Then k = k2
    If k < 0.05 Then k = 0.05
    w = pvCeil(DX * k + pl + pr): h = pvCeil(DY * k + pt + pb)
    iw = pvCeil(w * c + h * s): ih = pvCeil(w * s + h * c)
End Sub

Private Function pvCeil(ByVal v As Double) As Double
    pvCeil = -Int(-v)
End Function

Private Function pvUpright(ByVal rotDeg As Double) As Double
    ' upright_rot: text angle (deg, clockwise) kept readable from the bottom or right once the page is turned
    Dim e As Double
    pvUpright = rotDeg
    If mPageRot = 0# Then Exit Function
    e = rotDeg + mPageRot
    e = e - 360# * Int(e / 360#)
    If e > 180# Then e = e - 360#
    If e > 89.5 Or e < -90.5 Then pvUpright = rotDeg + 180#
End Function

Private Sub pvResetXf()
    GdipResetWorldTransform mG
    If mSS <> 1# And mSS > 0# Then GdipScaleWorldTransform mG, CSng(mSS), CSng(mSS), 0
End Sub

'==========================================================================
'  GDI+ session
'==========================================================================
Private Function pvBegin(ByVal wPx As Long, ByVal hPx As Long) As Boolean
    Dim si As pvGdipIn, fmt0 As LongPtr
    pvBegin = False
    pvFinish
    If wPx < 1 Then wPx = 1
    If hPx < 1 Then hPx = 1
    mW = wPx: mH = hPx
    mSS = 1#: mExport = False
    mZoom = 1#: mPanX = 0#: mPanY = 0#
    ' GDI+ stays started between renders (ShutdownPreview releases it)
    If mTok = 0 Then
        si.GdiplusVersion = 1
        If GdiplusStartup(mTok, si, 0) <> 0 Then
            mTok = 0
            Exit Function
        End If
    End If
    If GdipCreateBitmapFromScan0(wPx, hPx, 0, PIXFMT_24RGB, 0, mBmp) <> 0 Then
        mBmp = 0
        pvFinish
        Exit Function
    End If
    If GdipGetImageGraphicsContext(mBmp, mG) <> 0 Then
        mG = 0
        pvFinish
        Exit Function
    End If
    GdipSetSmoothingMode mG, 4          ' SmoothingModeAntiAlias
    GdipSetTextRenderingHint mG, 4      ' TextRenderingHintAntiAlias
    GdipSetInterpolationMode mG, 7      ' HighQualityBicubic
    mFamSeg = pvFamily("Segoe UI")
    If mFamSeg = 0 Then mFamSeg = pvFamily("Tahoma")
    mFamAri = pvFamily("Arial")
    If mFamAri = 0 Then mFamAri = pvFamily("Microsoft Sans Serif")
    fmt0 = 0
    If GdipStringFormatGetGenericTypographic(fmt0) = 0 Then
        If GdipCloneStringFormat(fmt0, mFmt) <> 0 Then mFmt = 0
    End If
    ' NoWrap | NoClip | MeasureTrailingSpaces
    If mFmt <> 0 Then GdipSetStringFormatFlags mFmt, &H1000& Or &H4000& Or &H800&
    pvBegin = True
End Function

Private Sub pvFinish()
    If mFmt <> 0 Then GdipDeleteStringFormat mFmt
    If mFamSeg <> 0 Then GdipDeleteFontFamily mFamSeg
    If mFamAri <> 0 Then GdipDeleteFontFamily mFamAri
    If mG <> 0 Then GdipDeleteGraphics mG
    If mBmp <> 0 Then GdipDisposeImage mBmp
    mFmt = 0: mFamSeg = 0: mFamAri = 0: mG = 0: mBmp = 0
End Sub

Public Sub ShutdownPreview()
    pvFinish
    If mTok <> 0 Then GdiplusShutdown mTok
    mTok = 0
End Sub

Private Function pvFamily(ByVal nm As String) As LongPtr
    Dim fam As LongPtr
    fam = 0
    If GdipCreateFontFamilyFromName(StrPtr(nm), 0, fam) = 0 Then pvFamily = fam Else pvFamily = 0
End Function

Private Function pvNextFile(ByVal stem As String) As String
    Dim k As Long, tmp As String
    If mToggle Is Nothing Then Set mToggle = CreateObject("Scripting.Dictionary")
    k = 0
    If mToggle.Exists(stem) Then k = 1 - CLng(mToggle.Item(stem))
    mToggle.Item(stem) = k
    tmp = Environ$("TEMP")
    If Len(tmp) = 0 Then tmp = CurDir$
    If Right$(tmp, 1) = "\" Then tmp = Left$(tmp, Len(tmp) - 1)
    If k = 0 Then
        pvNextFile = tmp & "\" & stem & "_a.bmp"
    Else
        pvNextFile = tmp & "\" & stem & "_b.bmp"
    End If
End Function

Private Function pvFileExists(ByVal fp As String) As Boolean
    Dim at As Long
    pvFileExists = False
    If Len(fp) = 0 Then Exit Function
    On Error Resume Next
    at = -1
    at = GetAttr(fp)
    If Err.Number = 0 Then
        If at <> -1 Then pvFileExists = ((at And vbDirectory) = 0)
    End If
    Err.Clear
End Function

Private Function pvSave(ByVal fp As String, Optional ByVal png As Boolean = False) As Boolean
    Dim clsid As pvGUID
    pvSave = False
    If mBmp = 0 Then Exit Function
    If pvFileExists(fp) Then
        On Error Resume Next
        Kill fp
        Err.Clear
        On Error GoTo 0
    End If
    If CLSIDFromString(StrPtr(IIf(png, PNG_CLSID, BMP_CLSID)), clsid) <> 0 Then Exit Function
    pvSave = (GdipSaveImageToFile(mBmp, StrPtr(fp), clsid, 0) = 0)
End Function

'==========================================================================
'  Small helpers
'==========================================================================
Private Function pvN(a As Variant) As Long
    Dim u As Long
    pvN = 0
    If Not IsArray(a) Then Exit Function
    On Error Resume Next
    u = 0
    u = UBound(a) - LBound(a) + 1
    If Err.Number <> 0 Then u = 0
    Err.Clear
    If u > 0 Then pvN = u
End Function

Private Function pvMax(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then pvMax = a Else pvMax = b
End Function

Private Function pvMin(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then pvMin = a Else pvMin = b
End Function

Private Function pvHypot(ByVal a As Double, ByVal b As Double) As Double
    pvHypot = Sqr(a * a + b * b)
End Function

Private Function pvFmt(ByVal x As Double, ByVal nd As Long) As String
    ' Python "%.<nd>f"
    Dim s As String
    If nd <= 0 Then
        s = Format$(x, "0")
    Else
        s = Format$(x, "0." & String$(nd, "0"))
    End If
    pvFmt = Replace(s, ",", ".")
End Function

Private Function pvArgb(ByVal a As Long, ByVal r As Long, ByVal g As Long, ByVal b As Long) As Long
    Dim v As Double
    v = CDbl(a And 255) * 16777216# + CDbl(r And 255) * 65536# + CDbl(g And 255) * 256# + CDbl(b And 255)
    If v >= 2147483648# Then v = v - 4294967296#
    pvArgb = CLng(v)
End Function

Private Function pvArgbC(ByVal cref As Long, ByVal a As Long) As Long
    ' COLORREF (BGR) + alpha -> GDI+ ARGB
    pvArgbC = pvArgb(a, cref And &HFF&, (cref \ &H100&) And &HFF&, (cref \ &H10000) And &HFF&)
End Function

Private Function pvTA(ByVal hexDark As String, ByVal a As Long) As Long
    ' QColor(tc(hex)) with alpha
    pvTA = pvArgbC(TC(hexDark), a)
End Function

Private Function pvArgbArr(rgbArr As Variant) As Long
    ' QColor(*rgb) from Array(r, g, b[, a])
    Dim lb As Long, n As Long, a As Long
    pvArgbArr = pvArgb(255, 0, 0, 0)
    n = pvN(rgbArr)
    If n < 3 Then Exit Function
    lb = LBound(rgbArr)
    a = 255
    If n >= 4 Then a = CLng(rgbArr(lb + 3))
    pvArgbArr = pvArgb(a, CLng(rgbArr(lb)), CLng(rgbArr(lb + 1)), CLng(rgbArr(lb + 2)))
End Function

Private Sub pvExtend(pts As Variant, ByRef xmin As Double, ByRef xmax As Double, ByRef ymin As Double, ByRef ymax As Double)
    Dim i As Long, n As Long, x As Double, y As Double
    n = pvN(pts)
    For i = 0 To n - 1
        x = CDbl(pts(i)(0)): y = CDbl(pts(i)(1))
        If x < xmin Then xmin = x
        If x > xmax Then xmax = x
        If y < ymin Then ymin = y
        If y > ymax Then ymax = y
    Next i
End Sub

Private Sub pvBBox(pts As Variant, ByRef x0 As Double, ByRef y0 As Double, ByRef x1 As Double, ByRef y1 As Double)
    ' PreviewWidget._bbox
    x0 = 1E+300: y0 = 1E+300: x1 = -1E+300: y1 = -1E+300
    pvExtend pts, x0, x1, y0, y1
    If x0 > x1 Then
        x0 = 0#: y0 = 0#: x1 = 0#: y1 = 0#
    End If
End Sub

'==========================================================================
'  Coordinate mapping (PreviewWidget._fit)
'==========================================================================
Private Sub pvFit(ByVal xmin As Double, ByVal xmax As Double, ByVal ymin As Double, ByVal ymax As Double, _
                  ByVal padL As Double, ByVal padT As Double, ByVal padR As Double, ByVal padB As Double, _
                  ByVal equalAx As Boolean)
    Dim ww As Double, hh As Double
    ww = pvMax(mW - padL - padR, 20#)
    hh = pvMax(mH - padT - padB, 20#)
    fSx = ww / pvMax(xmax - xmin, 0.000001)
    fSy = hh / pvMax(ymax - ymin, 0.000001)
    If equalAx Then
        If fSy < fSx Then fSx = fSy Else fSy = fSx
    End If
    fOx = padL + (ww - (xmax - xmin) * fSx) / 2#
    fOy = padB + (hh - (ymax - ymin) * fSy) / 2#
    fXmin = xmin
    fYmin = ymin
End Sub

Private Function pvSX(ByVal x As Double) As Double
    pvSX = (fOx + (x - fXmin) * fSx - mW / 2#) * mZoom + mW / 2# + mPanX
End Function

Private Function pvSY(ByVal y As Double) As Double
    pvSY = (mH - (fOy + (y - fYmin) * fSy) - mH / 2#) * mZoom + mH / 2# + mPanY
End Function

Private Function pvToS(pts As Variant, spts() As pvPF) As Long
    ' world (local) points -> screen points; returns the count
    Dim i As Long, n As Long
    n = pvN(pts)
    pvToS = n
    If n = 0 Then Exit Function
    ReDim spts(0 To n - 1)
    For i = 0 To n - 1
        spts(i).X = CSng(pvSX(CDbl(pts(i)(0))))
        spts(i).Y = CSng(pvSY(CDbl(pts(i)(1))))
    Next i
End Function

'==========================================================================
'  Drawing primitives
'==========================================================================
Private Function pvPen(ByVal argb As Long, ByVal wid As Double, ByVal dash As Long) As LongPtr
    ' dash: 0 = solid (SquareCap like Qt), 1 = Qt.DashLine, 2 = Qt.DotLine
    Dim pen As LongPtr, da(0 To 1) As Single
    pen = 0
    If GdipCreatePen1(argb, CSng(wid), UNIT_WORLD, pen) <> 0 Then
        pvPen = 0
        Exit Function
    End If
    GdipSetPenLineJoin pen, 1           ' Qt default BevelJoin
    Select Case dash
    Case 1
        da(0) = 5!: da(1) = 1!          ' Qt [4, 2] + square caps
        GdipSetPenDashArray pen, da(0), 2
    Case 2
        da(0) = 2!: da(1) = 1!          ' Qt [1, 2] + square caps
        GdipSetPenDashArray pen, da(0), 2
    Case Else
        GdipSetPenLineCap197819 pen, 1, 1, 0
    End Select
    pvPen = pen
End Function

Private Sub pvLine(ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double, _
                   ByVal argb As Long, ByVal wid As Double, Optional ByVal dash As Long = 0)
    Dim pen As LongPtr
    pen = pvPen(argb, wid, dash)
    If pen <> 0 Then
        GdipDrawLine mG, pen, CSng(x1), CSng(y1), CSng(x2), CSng(y2)
        GdipDeletePen pen
    End If
End Sub

Private Sub pvPolyS(spts() As pvPF, ByVal n As Long, ByVal hasPen As Boolean, ByVal penArgb As Long, _
                    ByVal penW As Double, ByVal penDash As Long, ByVal hasBrush As Boolean, ByVal brushArgb As Long)
    Dim pen As LongPtr, br As LongPtr
    If n < 2 Then Exit Sub
    If hasBrush Then
        If n >= 3 Then
            br = 0
            If GdipCreateSolidFill(brushArgb, br) = 0 Then
                GdipFillPolygon mG, br, spts(0), n, 0
                GdipDeleteBrush br
            End If
        End If
    End If
    If hasPen Then
        pen = pvPen(penArgb, penW, penDash)
        If pen <> 0 Then
            GdipDrawPolygon mG, pen, spts(0), n
            GdipDeletePen pen
        End If
    End If
End Sub

Private Sub pvPolyL(pts As Variant, ByVal hasPen As Boolean, ByVal penArgb As Long, ByVal penW As Double, _
                    ByVal penDash As Long, ByVal hasBrush As Boolean, ByVal brushArgb As Long)
    ' PreviewWidget._poly (local coordinates)
    Dim spts() As pvPF, n As Long
    n = pvToS(pts, spts)
    If n >= 2 Then pvPolyS spts, n, hasPen, penArgb, penW, penDash, hasBrush, brushArgb
End Sub

Private Sub pvLinesS(spts() As pvPF, ByVal n As Long, ByVal argb As Long, ByVal wid As Double, ByVal dash As Long)
    Dim pen As LongPtr
    If n < 2 Then Exit Sub
    pen = pvPen(argb, wid, dash)
    If pen <> 0 Then
        GdipDrawLines mG, pen, spts(0), n
        GdipDeletePen pen
    End If
End Sub

Private Sub pvFillRect(ByVal x As Double, ByVal y As Double, ByVal rw As Double, ByVal rh As Double, ByVal argb As Long)
    Dim br As LongPtr
    br = 0
    If GdipCreateSolidFill(argb, br) = 0 Then
        GdipFillRectangle mG, br, CSng(x), CSng(y), CSng(rw), CSng(rh)
        GdipDeleteBrush br
    End If
End Sub

Private Sub pvEllipse(ByVal cx As Double, ByVal cy As Double, ByVal rx As Double, ByVal ry As Double, _
                      ByVal penArgb As Long, ByVal penW As Double, ByVal brushArgb As Long)
    Dim br As LongPtr, pen As LongPtr
    br = 0
    If GdipCreateSolidFill(brushArgb, br) = 0 Then
        GdipFillEllipse mG, br, CSng(cx - rx), CSng(cy - ry), CSng(2# * rx), CSng(2# * ry)
        GdipDeleteBrush br
    End If
    pen = pvPen(penArgb, penW, 0)
    If pen <> 0 Then
        GdipDrawEllipse mG, pen, CSng(cx - rx), CSng(cy - ry), CSng(2# * rx), CSng(2# * ry)
        GdipDeletePen pen
    End If
End Sub

Private Sub pvRoundRect(ByVal x As Double, ByVal y As Double, ByVal rw As Double, ByVal rh As Double, ByVal rad As Double, _
                        ByVal hasPen As Boolean, ByVal penArgb As Long, ByVal penW As Double, _
                        ByVal hasBrush As Boolean, ByVal brushArgb As Long)
    Dim gp As LongPtr, pen As LongPtr, br As LongPtr, d2 As Double
    If rw < 0 Then
        x = x + rw: rw = -rw
    End If
    If rh < 0 Then
        y = y + rh: rh = -rh
    End If
    If rad > rw / 2# Then rad = rw / 2#
    If rad > rh / 2# Then rad = rh / 2#
    gp = 0
    If GdipCreatePath(0, gp) <> 0 Then Exit Sub
    If rad <= 0.01 Then
        GdipAddPathRectangle gp, CSng(x), CSng(y), CSng(rw), CSng(rh)
    Else
        d2 = 2# * rad
        GdipAddPathArc gp, CSng(x), CSng(y), CSng(d2), CSng(d2), 180!, 90!
        GdipAddPathArc gp, CSng(x + rw - d2), CSng(y), CSng(d2), CSng(d2), 270!, 90!
        GdipAddPathArc gp, CSng(x + rw - d2), CSng(y + rh - d2), CSng(d2), CSng(d2), 0!, 90!
        GdipAddPathArc gp, CSng(x), CSng(y + rh - d2), CSng(d2), CSng(d2), 90!, 90!
        GdipClosePathFigure gp
    End If
    If hasBrush Then
        br = 0
        If GdipCreateSolidFill(brushArgb, br) = 0 Then
            GdipFillPath mG, br, gp
            GdipDeleteBrush br
        End If
    End If
    If hasPen Then
        pen = pvPen(penArgb, penW, 0)
        If pen <> 0 Then
            GdipDrawPath mG, pen, gp
            GdipDeletePen pen
        End If
    End If
    GdipDeletePath gp
End Sub

Private Function pvPushRot(ByVal cx As Double, ByVal cy As Double, ByVal rotDeg As Double) As Long
    ' qp.save(); qp.translate(c); qp.rotate(rot)
    Dim st As Long
    st = 0
    GdipSaveGraphics mG, st
    GdipTranslateWorldTransform mG, CSng(cx), CSng(cy), 0
    If rotDeg <> 0# Then GdipRotateWorldTransform mG, CSng(rotDeg), 0
    pvPushRot = st
End Function

Private Sub pvPop(ByVal st As Long)
    GdipRestoreGraphics mG, st
End Sub

'==========================================================================
'  Text
'==========================================================================
Private Sub pvSetFont(ByVal px As Double, ByVal bold As Boolean, ByVal arial As Boolean)
    mFontPx = px
    mFontBold = bold
    mFontArial = arial
End Sub

Private Function pvFam() As LongPtr
    Dim fam As LongPtr
    If mFontArial Then fam = mFamAri Else fam = mFamSeg
    If fam = 0 Then
        If mFontArial Then fam = mFamSeg Else fam = mFamAri
    End If
    pvFam = fam
End Function

Private Function pvFont() As LongPtr
    Dim fam As LongPtr, fnt As LongPtr, st As Long
    pvFont = 0
    fam = pvFam()
    If fam = 0 Then Exit Function
    If mFontBold Then st = 1 Else st = 0
    fnt = 0
    If GdipCreateFont(fam, CSng(mFontPx), st, UNIT_PIXEL, fnt) = 0 Then pvFont = fnt
End Function

Private Sub pvMetrics(ByRef ascP As Double, ByRef dsc As Double)
    ' QFontMetrics ascent / descent in pixels
    Dim fam As LongPtr, st As Long, em As Integer, ca As Integer, cd As Integer
    ascP = mFontPx * 1.0791: dsc = mFontPx * 0.251
    fam = pvFam()
    If fam = 0 Then Exit Sub
    If mFontBold Then st = 1 Else st = 0
    If GdipGetEmHeight(fam, st, em) <> 0 Then Exit Sub
    If em = 0 Then Exit Sub
    If GdipGetCellAscent(fam, st, ca) = 0 Then ascP = mFontPx * CDbl(CLng(ca) And &HFFFF&) / CDbl(CLng(em) And &HFFFF&)
    If GdipGetCellDescent(fam, st, cd) = 0 Then dsc = mFontPx * CDbl(CLng(cd) And &HFFFF&) / CDbl(CLng(em) And &HFFFF&)
End Sub

Private Function pvTextW(ByVal txt As String) As Double
    ' QFontMetrics.horizontalAdvance
    Dim fnt As LongPtr, rc As pvRF, bb As pvRF
    pvTextW = 0#
    If Len(txt) = 0 Then Exit Function
    If mFmt = 0 Then Exit Function
    fnt = pvFont()
    If fnt = 0 Then Exit Function
    rc.X = 0!: rc.Y = 0!: rc.W = 100000!: rc.H = 10000!
    GdipSetStringFormatAlign mFmt, 0
    GdipSetStringFormatLineAlign mFmt, 0
    If GdipMeasureString(mG, StrPtr(txt), Len(txt), fnt, rc, mFmt, bb, 0, 0) = 0 Then pvTextW = bb.W
    GdipDeleteFont fnt
End Function

Private Sub pvDrawStr(ByVal txt As String, ByVal x As Double, ByVal topY As Double, ByVal boxW As Double, _
                      ByVal hAlign As Long, ByVal argb As Long)
    ' text line whose ascent starts at topY; hAlign 0 = left, 1 = centre, 2 = right within [x, x + boxW]
    Dim fnt As LongPtr, br As LongPtr, rc As pvRF, ascP As Double, dsc As Double
    If Len(txt) = 0 Then Exit Sub
    If mFmt = 0 Then Exit Sub
    fnt = pvFont()
    If fnt = 0 Then Exit Sub
    pvMetrics ascP, dsc
    rc.X = CSng(x): rc.Y = CSng(topY): rc.W = CSng(boxW): rc.H = CSng((ascP + dsc) * 2# + 4#)
    GdipSetStringFormatAlign mFmt, hAlign
    GdipSetStringFormatLineAlign mFmt, 0
    br = 0
    If GdipCreateSolidFill(argb, br) = 0 Then
        GdipDrawString mG, StrPtr(txt), Len(txt), fnt, rc, mFmt, br
        GdipDeleteBrush br
    End If
    GdipDeleteFont fnt
End Sub

Private Sub pvTextBL(ByVal txt As String, ByVal x As Double, ByVal yBase As Double, ByVal argb As Long)
    ' QPainter.drawText(x, y, txt): y = baseline
    Dim ascP As Double, dsc As Double
    pvMetrics ascP, dsc
    pvDrawStr txt, x, yBase - ascP, 100000#, 0, argb
End Sub

Private Sub pvTextIn(ByVal txt As String, ByVal rx As Double, ByVal ry As Double, ByVal rw As Double, ByVal rh As Double, _
                     ByVal hAlign As Long, ByVal argb As Long)
    ' QPainter.drawText(QRectF, align | AlignVCenter, txt)
    Dim ascP As Double, dsc As Double
    pvMetrics ascP, dsc
    pvDrawStr txt, rx, ry + (rh - (ascP + dsc)) / 2#, rw, hAlign, argb
End Sub

'==========================================================================
'  Dimension drafting (screen space)
'==========================================================================
Private Sub pvDimLabel(ByVal cx As Double, ByVal cy As Double, ByVal txt As String, Optional ByVal rotDeg As Double = 0#)
    ' PreviewWidget._dim_label
    Dim ww As Double, hh As Double, ascP As Double, dsc As Double, st As Long
    pvMetrics ascP, dsc
    ww = CDbl(Int(pvTextW(txt) + 0.5)) + 8#
    hh = CDbl(Int(ascP + 0.5) + Int(dsc + 0.5)) + 2#
    st = pvPushRot(cx, cy, pvUpright(rotDeg))
    pvRoundRect -ww / 2#, -hh / 2#, ww, hh, 3#, False, 0, 0#, True, pvTA("#0D1117", 225)
    pvTextIn txt, -ww / 2#, -hh / 2#, ww, hh, 1, pvTA(PV_DIMCOL, 255)
    pvPop st
End Sub

Private Sub pvArrow(ByVal tx As Double, ByVal ty As Double, ByVal ux As Double, ByVal uy As Double, Optional ByVal sz As Double = 8#)
    ' PreviewWidget._arrow: filled arrowhead at tip pointing along (ux, uy)
    Dim pts(0 To 2) As pvPF, qx As Double, qy As Double
    qx = -uy: qy = ux
    pts(0).X = CSng(tx): pts(0).Y = CSng(ty)
    pts(1).X = CSng(tx - ux * sz + qx * sz * 0.38): pts(1).Y = CSng(ty - uy * sz + qy * sz * 0.38)
    pts(2).X = CSng(tx - ux * sz - qx * sz * 0.38): pts(2).Y = CSng(ty - uy * sz - qy * sz * 0.38)
    pvPolyS pts, 3, False, 0, 0#, 0, True, pvTA(PV_DIMCOL, 255)
End Sub

Private Sub pvDimLinear(ByVal p1x As Double, ByVal p1y As Double, ByVal p2x As Double, ByVal p2y As Double, _
                        ByVal f1x As Double, ByVal f1y As Double, ByVal f2x As Double, ByVal f2y As Double, _
                        ByVal txt As String, ByVal vertical As Boolean)
    ' PreviewWidget._dim_linear
    Dim col As Long, s As Double, i As Long, LL As Double, ux As Double, uy As Double
    Dim ptx As Double, pty As Double, ftx As Double, fty As Double, mx As Double, my As Double
    col = pvTA(PV_DIMCOL, 255)
    For i = 0 To 1
        If i = 0 Then
            ptx = p1x: pty = p1y: ftx = f1x: fty = f1y
        Else
            ptx = p2x: pty = p2y: ftx = f2x: fty = f2y
        End If
        If vertical Then
            If ptx < ftx Then s = 1# Else s = -1#
            pvLine ftx - 3# * s, fty, ptx - 3# * s, pty, col, 0.8
        Else
            If pty < fty Then s = 1# Else s = -1#
            pvLine ftx, fty - 3# * s, ptx, pty - 3# * s, col, 0.8
        End If
    Next i
    pvLine p1x, p1y, p2x, p2y, col, 1.1
    LL = pvHypot(p2x - p1x, p2y - p1y)
    If LL < 0.000001 Then Exit Sub
    ux = (p2x - p1x) / LL
    uy = (p2y - p1y) / LL
    pvArrow p1x, p1y, -ux, -uy
    pvArrow p2x, p2y, ux, uy
    mx = (p1x + p2x) / 2#
    my = (p1y + p2y) / 2#
    If vertical Then
        pvDimLabel mx, my, txt, -90#
    Else
        pvDimLabel mx, my, txt, 0#
    End If
End Sub

'==========================================================================
'  PLAN / DIMENSIONS (PreviewWidget._plan)
'==========================================================================
Private Sub pvPlanExtent(d As clsBasinDesign, xmin As Double, xmax As Double, ymin As Double, ymax As Double, _
                         aoiL As Variant, hasAoi As Boolean)
    ' PreviewWidget.plan_extent: toe, outside crest, outfall end and the AOI (local axes)
    Dim q As Variant, aoiArr() As Variant, i As Long, n As Long
    xmin = 1E+300: xmax = -1E+300: ymin = 1E+300: ymax = -1E+300
    pvExtend d.toe, xmin, xmax, ymin, ymax
    pvExtend d.crest_out, xmin, xmax, ymin, ymax
    If CDbl(d.x_end) + 30# < xmin Then xmin = CDbl(d.x_end) + 30#
    If CDbl(d.x_end) + 30# > xmax Then xmax = CDbl(d.x_end) + 30#
    hasAoi = False
    If Not mTin Is Nothing Then
        q = mTin.Aoi
        n = pvN(q)
        If n > 0 Then
            ReDim aoiArr(0 To n - 1)
            For i = 0 To n - 1
                aoiArr(i) = d.to_local(CDbl(q(i)(0)), CDbl(q(i)(1)))
            Next i
            aoiL = aoiArr
            hasAoi = True
            pvExtend aoiL, xmin, xmax, ymin, ymax
        End If
    End If
    If xmin > xmax Then
        xmin = 0#: xmax = 1#
    End If
    If ymin > ymax Then
        ymin = 0#: ymax = 1#
    End If
End Sub

Private Sub pvPlan(d As clsBasinDesign, ByVal dims As Boolean)
    Dim pp As Object, rr As Object
    Dim toe As Variant, crestOut As Variant, rTopIn As Variant, floorR As Variant
    Dim aoiL As Variant, aoiArr() As Variant, q As Variant, cv As Variant, loc As Variant, wp As Variant
    Dim xmin As Double, xmax As Double, ymin As Double, ymax As Double
    Dim xa As Double, xb As Double, ya As Double, yb As Double, zr As Double
    Dim i As Long, n As Long, hasAoi As Boolean, anyIn As Boolean, major As Boolean
    Dim spts() As pvPF, argb As Long, wid As Double
    Dim lx As Double, ly As Double

    Set pp = d.P
    Set rr = d.R
    toe = d.toe
    crestOut = d.crest_out
    rTopIn = d.R_top_in
    floorR = d.R0

    pvPlanExtent d, xmin, xmax, ymin, ymax, aoiL, hasAoi

    If dims Then
        pvFit xmin, xmax, ymin, ymax, 34# + 3# * PV_DIMTIER, 44# + 3# * PV_DIMTIER, 28#, 56#, True
    Else
        pvFit xmin, xmax, ymin, ymax, 28#, 28#, 28#, 28#, True
    End If

    ' ---- existing ground contours + AOI
    If Not mTin Is Nothing Then
        xa = xmin - 20#: xb = xmax + 20#: ya = ymin - 20#: yb = ymax + 20#
        If Not mTin.Contours Is Nothing Then
            For Each cv In mTin.Contours
                n = pvN(cv)
                If n > 0 Then
                    ReDim spts(0 To n - 1)
                    anyIn = False
                    For i = 0 To n - 1
                        loc = d.to_local(CDbl(cv(i)(0)), CDbl(cv(i)(1)))
                        lx = CDbl(loc(0)): ly = CDbl(loc(1))
                        If lx >= xa And lx <= xb And ly >= ya And ly <= yb Then anyIn = True
                        spts(i).X = CSng(pvSX(lx))
                        spts(i).Y = CSng(pvSY(ly))
                    Next i
                    If anyIn Then
                        zr = Round(CDbl(cv(0)(2)), 2)
                        major = (Abs(zr / 5# - Round(zr / 5#)) < 0.000001)
                        If gDark Then
                            If major Then argb = pvArgb(200, 150, 120, 90) Else argb = pvArgb(110, 150, 120, 90)
                        Else
                            If major Then argb = pvArgb(200, 120, 120, 120) Else argb = pvArgb(120, 120, 120, 120)
                        End If
                        If major Then wid = 1.3 Else wid = 0.8
                        pvLinesS spts, n, argb, wid, 0
                    End If
                End If
            Next cv
        End If
        If hasAoi Then pvPolyL aoiL, True, pvTA("#39C5CF", 255), 1.5, 1, False, 0
    End If

    ' ---- basin footprint
    pvPolyL toe, True, pvArgb(255, 255, 0, 0), 1.5, 1, True, pvArgb(60, 104, 150, 72)
    pvPolyL crestOut, True, pvTA("#7EE787", 255), 1.5, 0, True, pvArgb(110, 104, 150, 72)
    pvPolyL rTopIn, True, pvTA("#7EE787", 255), 1.5, 0, True, pvArgb(120, 176, 150, 104)
    If CBool(d.has_bench) Then
        pvPolyL d.bench_out, True, pvTA("#C9A86A", 255), 1#, 0, True, pvArgb(150, 176, 150, 104)
    End If
    If CBool(d.wet) Then
        If CBool(pp.Item("water")) Then
            wp = d.water_poly(CDbl(pp.Item("z_pool")))
            If pvN(wp) >= 3 Then pvPolyL wp, False, 0, 0#, 0, True, pvArgb(140, 38, 98, 160)
        End If
    End If
    pvPolyL floorR, True, pvTA("#C9A86A", 255), 1.2, 0, False, 0

    ' ---- proposed contours
    If CBool(pp.Item("contours")) Then pvPlanContours d, pp

    ' ---- forebay berm
    If CBool(pp.Item("forebay")) Then
        lx = CDbl(rr.Item("fb_x"))
        pvLine pvSX(lx), pvSY(-CDbl(pp.Item("W")) * 0.5), pvSX(lx), pvSY(CDbl(pp.Item("W")) * 0.5), pvTA("#B1BAC4", 255), 3#
    End If

    pvPlanOutlet d, pp, rr

    If dims Then pvPlanDims d

    pvSetFont PV_PT8, False, False
    If dims Then
        If mExport Then Exit Sub
        pvFillRect 0#, 0#, mW, 42#, pvTA("#0D1117", 220)
        pvTextBL "PLAN DIMENSIONS (ft)  | zoom " & CStr(CLng(mZoom * 100#)) & "%", 10#, 16#, pvTA("#8B949E", 255)
        If Len(gDimsHint) > 0 Then
            pvTextBL gDimsHint, 10#, 32#, pvTA("#8B949E", 255)
        Else
            pvTextBL "Mouse wheel = zoom at cursor  " & ChrW(&H2022) & "  drag = pan  " & ChrW(&H2022) & _
                     "  double-click / Fit = reset", 10#, 32#, pvTA("#8B949E", 255)
        End If
        Exit Sub
    End If
    Dim hdr As String
    hdr = "PLAN (local axes) - flow ->  | riser, barrel, aux. spillway (amber)"
    If CBool(pp.Item("contours")) Then hdr = hdr & "  | proposed contours (tan)"
    If Not mTin Is Nothing Then hdr = hdr & "  | existing contours (brown), AOI (cyan)"
    pvTextBL hdr, 10#, 16#, pvTA("#8B949E", 255)
End Sub

Private Sub pvPlanContours(d As clsBasinDesign, pp As Object)
    ' proposed contour lines + rotated labels (part of _plan)
    Dim ca As Variant, ctLines As Collection, ctLabels As Collection, it As Variant
    Dim spts() As pvPF, n As Long, major As Boolean, argb As Long, wid As Double
    Dim pxFt As Double, fs As Double, st As Long

    Set ctLines = New Collection
    Set ctLabels = New Collection
    On Error Resume Next
    ca = d.contour_annotation()
    If Err.Number = 0 Then
        Set ctLines = ca(0)
        Set ctLabels = ca(1)
    End If
    If Err.Number <> 0 Then
        Set ctLines = New Collection
        Set ctLabels = New Collection
    End If
    Err.Clear
    On Error GoTo 0
    If ctLines Is Nothing Then Set ctLines = New Collection
    If ctLabels Is Nothing Then Set ctLabels = New Collection

    For Each it In ctLines
        major = CBool(it(1))
        If gDark Then
            If major Then argb = pvArgb(235, 240, 200, 150) Else argb = pvArgb(150, 225, 190, 150)
        Else
            If major Then argb = pvArgb(235, 122, 74, 24) Else argb = pvArgb(170, 150, 100, 50)
        End If
        If major Then wid = 1.4 Else wid = 0.8
        n = pvToS(it(2), spts)
        If n >= 2 Then pvLinesS spts, n, argb, wid, 0
    Next it

    pxFt = Abs(pvSX(1#) - pvSX(0#))
    fs = pvMax(6#, pvMin(11#, CDbl(pp.Item("ct_text_h")) * pxFt))
    pvSetFont CDbl(CLng(fs)), False, False
    For Each it In ctLabels
        major = CBool(it(5))
        If gDark Then
            If major Then argb = pvArgb(255, 255, 220, 170) Else argb = pvArgb(255, 235, 205, 170)
        Else
            If major Then argb = pvArgb(255, 110, 60, 15) Else argb = pvArgb(255, 140, 90, 40)
        End If
        st = pvPushRot(pvSX(CDbl(it(0))), pvSY(CDbl(it(1))), pvUpright(-CDbl(it(3))))
        pvTextIn CStr(it(4)), -40#, -fs, 80#, 2# * fs, 1, argb
        pvPop st
    Next it
End Sub

Private Sub pvPlanOutlet(d As clsBasinDesign, pp As Object, rr As Object)
    ' aux. spillway, riser and barrel (part of _plan)
    Dim eg As Variant, c As Variant, de As Variant, ne As Variant, esArr(0 To 3) As Variant
    Dim bw As Double, hw As Double, sl As Double, sn As Double, k As Long
    Dim ro As Variant, lo As Double, wo As Double, rx As Double, rsr(0 To 3) As Variant

    eg = d.es_geom
    If IsArray(eg) Then
        c = eg(0): de = eg(1): ne = eg(2): bw = CDbl(eg(3))
        hw = CDbl(pp.Item("top_w")) / 2# + 12#
        For k = 0 To 3
            sl = Choose(k + 1, -1#, 1#, 1#, -1#)
            sn = Choose(k + 1, -1#, -1#, 1#, 1#)
            esArr(k) = Array(CDbl(c(0)) + CDbl(de(0)) * sl * bw / 2# + CDbl(ne(0)) * sn * hw, _
                             CDbl(c(1)) + CDbl(de(1)) * sl * bw / 2# + CDbl(ne(1)) * sn * hw)
        Next k
        pvPolyL esArr, True, pvTA("#D29922", 255), 1.5, 0, True, pvArgb(90, 210, 153, 34)
    End If

    ro = rr.Item("riser_outer")
    lo = CDbl(ro(0)): wo = CDbl(ro(1))
    rx = CDbl(d.riser_x)
    If d.Circ Then
        Dim rc(0 To 35) As Variant, kc As Long
        For kc = 0 To 35
            rc(kc) = Array(rx + lo / 2# * Cos(2# * PI_D * kc / 36#), lo / 2# * Sin(2# * PI_D * kc / 36#))
        Next kc
        pvPolyL rc, True, pvTA("#F0F6FC", 255), 1#, 0, True, pvTA("#B1BAC4", 255)
    Else
        rsr(0) = Array(rx - lo / 2#, -wo / 2#)
        rsr(1) = Array(rx + lo / 2#, -wo / 2#)
        rsr(2) = Array(rx + lo / 2#, wo / 2#)
        rsr(3) = Array(rx - lo / 2#, wo / 2#)
        pvPolyL rsr, True, pvTA("#F0F6FC", 255), 1#, 0, True, pvTA("#B1BAC4", 255)
    End If

    pvLine pvSX(CDbl(d.x_start)), pvSY(0#), pvSX(CDbl(d.x_end)), pvSY(0#), pvTA("#E6EDF3", 255), pvMax(2#, CDbl(d.OD) * 2#)
End Sub

Private Sub pvPlanDims(d As clsBasinDesign)
    ' PreviewWidget._plan_dims
    Dim pp As Object, rr As Object, feats As Variant, names As Variant, pts As Variant
    Dim ox0 As Double, oy0 As Double, ox1 As Double, oy1 As Double
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double
    Dim ix0 As Double, iy0 As Double, ix1 As Double, iy1 As Double
    Dim cx0 As Double, cy0 As Double, cx1 As Double, cy1 As Double
    Dim bx0 As Double, by0 As Double, bx1 As Double, by1 As Double
    Dim gx0 As Double, gy0 As Double, gx1 As Double, gy1 As Double
    Dim topS As Double, leftS As Double, yl As Double, xl As Double, i As Long, col As Long
    Dim sax As Double, say As Double, sbx As Double, sby As Double, tipx As Double, tipy As Double
    Dim xm As Double, rf As Double, rt As Double, cenx As Double, ceny As Double, ang As Double
    Dim scx As Double, scy As Double, pfx As Double, pfy As Double, ptx As Double, pty As Double
    Dim LL As Double, ux As Double, uy As Double, v As Variant

    Set pp = d.P
    Set rr = d.R
    pvSetFont PV_DIMFONTPX, True, False
    col = pvTA(PV_DIMCOL, 255)
    names = Array("BOTTOM", "TOP OF EMB.", "OVERALL")
    feats = Array(d.R0, d.R_top_in, d.toe)
    pts = d.toe
    pvBBox pts, ox0, oy0, ox1, oy1
    topS = pvSY(oy1)            ' screen y of the outermost top edge
    leftS = pvSX(ox0)           ' screen x of the outermost left edge
    For i = 0 To 2
        pts = feats(i)
        pvBBox pts, x0, y0, x1, y1
        yl = topS - 20# - PV_DIMTIER * i
        sax = pvSX(x0): say = pvSY(y1): sbx = pvSX(x1): sby = pvSY(y1)
        pvDimLinear sax, yl, sbx, yl, sax, say, sbx, sby, names(i) & "  " & pvFmt(x1 - x0, 1) & "'", False
        xl = leftS - 20# - PV_DIMTIER * i
        sax = pvSX(x0): say = pvSY(y1): sbx = pvSX(x0): sby = pvSY(y0)
        pvDimLinear xl, say, xl, sby, sax, say, sbx, sby, names(i) & "  " & pvFmt(y1 - y0, 1) & "'", True
    Next i

    ' embankment top width, across the crest on the low (-y) side
    pts = d.R_top_in
    pvBBox pts, ix0, iy0, ix1, iy1
    pts = d.crest_out
    pvBBox pts, cx0, cy0, cx1, cy1
    xm = ix0 + 0.3 * (ix1 - ix0)
    sax = pvSX(xm): say = pvSY(iy0): sbx = pvSX(xm): sby = pvSY(cy0)
    pvLine sax, say, sbx, sby, col, 1.1
    pvArrow sax, say, 0#, -1#
    pvArrow sbx, sby, 0#, 1#
    tipx = pvSX(xm): tipy = pvSY(oy0)
    pvLine sbx, sby, tipx, tipy + 12#, col, 0.8, 2
    pvDimLabel tipx, tipy + 24#, "TOP WIDTH  " & pvFmt(CDbl(pp.Item("top_w")), 1) & "'"

    ' safety bench width, same side further along
    If CBool(d.has_bench) Then
        pts = d.bench_in
        pvBBox pts, bx0, by0, bx1, by1
        pts = d.bench_out
        pvBBox pts, gx0, gy0, gx1, gy1
        xm = ix0 + 0.65 * (ix1 - ix0)
        sax = pvSX(xm): say = pvSY(by0): sbx = pvSX(xm): sby = pvSY(gy0)
        pvLine sax, say, sbx, sby, col, 1.1
        pvArrow sax, say, 0#, -1#
        pvArrow sbx, sby, 0#, 1#
        tipx = pvSX(xm): tipy = pvSY(oy0)
        pvLine sbx, sby, tipx, tipy + 12#, col, 0.8, 2
        pvDimLabel tipx, tipy + 24#, "BENCH  " & pvFmt(CDbl(pp.Item("bench_w")), 1) & "'  @ El. " & pvFmt(CDbl(d.z_bench), 2)
    End If

    ' corner radii (floor and top of embankment share the fillet centre)
    rf = 0#
    If rr.Exists("corner_r") Then
        v = rr.Item("corner_r")
        If Not IsObject(v) Then
            If Not IsEmpty(v) Then
                If Not IsNull(v) Then rf = CDbl(v)
            End If
        End If
    End If
    If rf > 0.05 Then
        rt = rf + CDbl(pp.Item("m_in")) * (CDbl(d.z_top) - CDbl(d.z_out))
        pts = d.R0
        pvBBox pts, bx0, by0, bx1, by1
        cenx = bx1 - rf: ceny = by0 + rf          ' lower-right corner of the floor
        ang = -45# * PV_PI / 180#
        scx = pvSX(cenx): scy = pvSY(ceny)
        pfx = pvSX(cenx + rf * Cos(ang)): pfy = pvSY(ceny + rf * Sin(ang))
        ptx = pvSX(cenx + rt * Cos(ang)): pty = pvSY(ceny + rt * Sin(ang))
        pvLine scx, scy, ptx, pty, col, 1#
        pvEllipse scx, scy, 2#, 2#, col, 1#, col
        LL = pvHypot(ptx - scx, pty - scy)
        If LL = 0# Then LL = 1#
        ux = (ptx - scx) / LL: uy = (pty - scy) / LL
        pvArrow pfx, pfy, ux, uy
        pvArrow ptx, pty, ux, uy
        pvDimLabel pfx - 44# * ux, pfy - 18#, "R " & pvFmt(rf, 1) & "'"
        pvDimLabel ptx + 34# * ux, pty + 16# * uy + 6#, "R " & pvFmt(rt, 1) & "'"
    End If
End Sub

'==========================================================================
'  SECTION (PreviewWidget._section)
'==========================================================================
Private Sub pvSection(d As clsBasinDesign)
    Dim pp As Object, prof As Variant, wp As Variant, zsp As Variant
    Dim n As Long, i As Long, k As Long, ns As Long, spts() As pvPF
    Dim xmin As Double, xmax As Double, zmin As Double, zmax As Double, xl As Double, xr As Double
    Dim xx As Double, z As Double, x1 As Double, x2 As Double, zt As Double
    Dim zz As Variant, cols As Variant, labs As Variant, argb As Long, penC As Long, brC As Long
    Dim t As Double, lo As Double, x0 As Double, bp As Double, invIn As Double, baseT As Double, zRis As Double
    Dim wa As Double, wb As Double, invOut As Double, od As Double, xs0 As Double, xe0 As Double
    Dim poly(0 To 3) As pvPF

    Set pp = d.P
    prof = d.section_profile()
    n = pvN(prof)
    If n = 0 Then Err.Raise vbObjectError + 513, "modPreview", "list index out of range"
    invIn = CDbl(pp.Item("inv_in"))
    baseT = CDbl(pp.Item("base_t"))
    zt = CDbl(d.z_top)

    xmin = 1E+300: xmax = -1E+300: zmin = 1E+300: zmax = -1E+300
    pvExtend prof, xmin, xmax, zmin, zmax
    If CDbl(d.x_end) + 25# < xmin Then xmin = CDbl(d.x_end) + 25#
    If CDbl(d.x_end) + 25# > xmax Then xmax = CDbl(d.x_end) + 25#
    If invIn - baseT - 1# < zmin Then zmin = invIn - baseT - 1#
    If invIn - baseT - 1# > zmax Then zmax = invIn - baseT - 1#
    If zt + 1.5 < zmin Then zmin = zt + 1.5
    If zt + 1.5 > zmax Then zmax = zt + 1.5
    pvFit xmin, xmax, zmin, zmax, 28#, 28#, 28#, 28#, False
    xl = xmin: xr = xmax

    ' existing ground along the axis
    If mTin Is Nothing Then ns = 1 Else ns = 120
    ReDim spts(0 To ns)
    For i = 0 To ns
        xx = xl + (xr - xl) * i / ns
        spts(i).X = CSng(pvSX(xx))
        spts(i).Y = CSng(pvSY(CDbl(d.zg(xx, 0#))))
    Next i
    pvLinesS spts, ns + 1, pvTA("#6E7681", 255), 1#, 1

    ' water levels (current font = widget font, Segoe UI 10pt)
    pvSetFont PV_PT10, False, False
    zz = Array(CDbl(pp.Item("z_100")), CDbl(pp.Item("z_des")), CDbl(pp.Item("z_wq")))
    cols = Array("#235FC8", "#4696DC", "#78C8EB")
    labs = Array("Q100", "Design", "WQ")
    For k = 0 To 2
        z = CDbl(zz(k))
        wp = d.water_poly(z)
        If pvN(wp) >= 3 Then
            x1 = 1E+300: x2 = -1E+300
            For i = 0 To pvN(wp) - 1
                If CDbl(wp(i)(0)) < x1 Then x1 = CDbl(wp(i)(0))
                If CDbl(wp(i)(0)) > x2 Then x2 = CDbl(wp(i)(0))
            Next i
            argb = pvArgbC(HexToRGB(CStr(cols(k))), 255)
            pvLine pvSX(x1), pvSY(z), pvSX(x2), pvSY(z), argb, 1.5
            pvTextBL labs(k) & " " & pvFmt(z, 2), pvSX(x1) + 4#, pvSY(z) - 3#, argb
        End If
    Next k

    ' basin profile
    n = pvToS(prof, spts)
    pvLinesS spts, n, pvTA("#7EE787", 255), 2#, 0

    ' riser walls, base and barrel
    t = d.RiserT
    lo = d.RiserLi + 2# * t
    x0 = CDbl(d.riser_x) - lo / 2#
    zRis = CDbl(pp.Item("z_riser"))
    penC = pvTA("#F0F6FC", 255)
    brC = pvTA("#B1BAC4", 255)
    For k = 0 To 1
        If k = 0 Then
            wa = x0: wb = x0 + t
        Else
            wa = x0 + lo - t: wb = x0 + lo
        End If
        pvSetQuad poly, pvSX(wa), pvSY(invIn), pvSX(wb), pvSY(invIn), pvSX(wb), pvSY(zRis), pvSX(wa), pvSY(zRis)
        pvPolyS poly, 4, True, penC, 1#, 0, True, brC
    Next k
    If CBool(pp.Item("trash_rack")) And d.Circ Then
        Dim rkR As Double, rkC As Double, rkD As Double, rxx As Double
        rkR = pvMax(CDbl(d.RackSpec.Item("A")) / 24#, lo / 2# + 0.06)
        rkC = CDbl(d.RackSpec.Item("C")) / 12#: rkD = CDbl(d.RackSpec.Item("D")) / 12#
        rxx = CDbl(d.riser_x)
        pvSetQuad poly, pvSX(rxx - rkR), pvSY(zRis - rkC), pvSX(rxx + rkR), pvSY(zRis - rkC), _
                  pvSX(rxx + rkR), pvSY(zRis + rkD), pvSX(rxx - rkR), pvSY(zRis + rkD)
        pvPolyS poly, 4, True, pvTA("#8B949E", 255), 1#, 0, False, 0
    End If
    bp = CDbl(pp.Item("base_proj"))
    pvSetQuad poly, pvSX(x0 - bp), pvSY(invIn - baseT), pvSX(x0 + lo + bp), pvSY(invIn - baseT), _
              pvSX(x0 + lo + bp), pvSY(invIn), pvSX(x0 - bp), pvSY(invIn)
    pvPolyS poly, 4, True, penC, 1#, 0, True, brC
    invOut = CDbl(d.inv_out)
    od = CDbl(d.OD)
    xs0 = CDbl(d.x_start)
    xe0 = CDbl(d.x_end)
    pvSetQuad poly, pvSX(xs0), pvSY(invIn), pvSX(xe0), pvSY(invOut), pvSX(xe0), pvSY(invOut + od), pvSX(xs0), pvSY(invIn + od)
    pvPolyS poly, 4, True, penC, 1#, 0, True, pvArgb(160, 214, 212, 204)

    ' top of embankment / aux. spillway
    argb = pvTA("#F85149", 255)
    pvLine pvSX(xl), pvSY(zt), pvSX(xr), pvSY(zt), argb, 1#, 1
    pvTextBL "Top " & pvFmt(zt, 2), pvSX(xr) - 90#, pvSY(zt) - 3#, argb
    zsp = d.z_sp
    If Not IsNull(zsp) Then
        If Not IsEmpty(zsp) Then
            argb = pvTA("#D29922", 255)
            pvLine pvSX(xl), pvSY(CDbl(zsp)), pvSX(xr), pvSY(CDbl(zsp)), argb, 1#, 1
            pvTextBL "Aux. spillway " & pvFmt(CDbl(zsp), 2), pvSX(xr) - 120#, pvSY(CDbl(zsp)) - 3#, argb
        End If
    End If
    pvSetFont PV_PT8, False, False
    pvTextBL "SECTION along basin axis through riser & barrel (vertical exaggeration)", 10#, 16#, pvTA("#8B949E", 255)
    pvSectionBermDims d, prof
End Sub

Private Sub pvSetQuad(poly() As pvPF, ByVal ax As Double, ByVal ay As Double, ByVal bx As Double, ByVal byy As Double, _
                      ByVal cx As Double, ByVal cy As Double, ByVal ex As Double, ByVal ey As Double)
    poly(0).X = CSng(ax): poly(0).Y = CSng(ay)
    poly(1).X = CSng(bx): poly(1).Y = CSng(byy)
    poly(2).X = CSng(cx): poly(2).Y = CSng(cy)
    poly(3).X = CSng(ex): poly(3).Y = CSng(ey)
End Sub

Private Sub pvSectionBermDims(d As clsBasinDesign, prof As Variant)
    ' PreviewWidget._section_berm_dims: horizontal dimensions on the flat berms (crest, safety bench)
    Dim i As Long, n As Long, col As Long, hasB As Boolean, zt As Double, zBen As Double
    Dim xa As Double, za As Double, xb As Double, zb As Double, lab As String, below As Boolean
    Dim sax As Double, say As Double, sbx As Double, sby As Double, yl As Double, k As Long, ptx As Double, pty As Double

    zt = CDbl(d.z_top)
    hasB = CBool(d.has_bench)
    If hasB Then zBen = CDbl(d.z_bench)
    pvSetFont 13#, True, False
    col = pvTA(PV_DIMCOL, 255)
    n = pvN(prof)
    For i = 1 To n - 1
        xa = CDbl(prof(i - 1)(0)): za = CDbl(prof(i - 1)(1))
        xb = CDbl(prof(i)(0)): zb = CDbl(prof(i)(1))
        lab = ""
        If Abs(zb - za) <= 0.02 And Abs(xb - xa) >= 0.5 Then
            If Abs(za - zt) < 0.02 Then
                lab = "TOP"
            ElseIf hasB Then
                If Abs(za - zBen) < 0.02 Then lab = "BENCH"
            End If
        End If
        If Len(lab) > 0 Then
            sax = pvSX(pvMin(xa, xb)): say = pvSY(za)
            sbx = pvSX(pvMax(xa, xb)): sby = pvSY(za)
            below = (lab = "BENCH")       ' keep clear of the water-surface labels above the bench
            If below Then yl = say + 22# Else yl = say - 22#
            For k = 0 To 1
                If k = 0 Then
                    ptx = sax: pty = say
                Else
                    ptx = sbx: pty = sby
                End If
                If below Then
                    pvLine ptx, pty + 3#, ptx, yl + 4#, col, 0.8
                Else
                    pvLine ptx, pty - 3#, ptx, yl - 4#, col, 0.8
                End If
            Next k
            pvLine sax, yl, sbx, yl, col, 1.1
            If sbx - sax > 14# Then
                pvArrow sax, yl, -1#, 0#, 7#
                pvArrow sbx, yl, 1#, 0#, 7#
            Else      ' too short for inside arrows - point in from outside
                pvArrow sax, yl, 1#, 0#, 7#
                pvArrow sbx, yl, -1#, 0#, 7#
                pvLine sax - 12#, yl, sax, yl, col, 1.1
                pvLine sbx, yl, sbx + 12#, yl, col, 1.1
            End If
            If below Then
                pvDimLabel 0.5 * (sax + sbx), yl + 13#, lab & " " & pvFmt(Abs(xb - xa), 1) & "'"
            Else
                pvDimLabel 0.5 * (sax + sbx), yl - 13#, lab & " " & pvFmt(Abs(xb - xa), 1) & "'"
            End If
        End If
    Next i
End Sub

'==========================================================================
'  CALC TABLE (TablePreview.paintEvent)
'==========================================================================
Private Sub pvTable(d As clsBasinDesign)
    Dim tl As Variant, prims As Collection, pr As Variant, tw As Double, th As Double
    Dim sc As Double, ox As Double, oy As Double, ok As Boolean
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double, rad As Double
    Dim px As Double, jt As String, al As Long, wbox As Double, tx As Double, fillV As Variant, edgeV As Variant

    ok = False
    On Error Resume Next
    tl = modTable.calc_table_layout(d)
    If Err.Number = 0 Then
        Set prims = tl(0)
        tw = CDbl(tl(1))
        th = CDbl(tl(2))
        If Err.Number = 0 Then ok = True
    End If
    Err.Clear
    On Error GoTo 0
    If Not ok Then Exit Sub
    If prims Is Nothing Then Exit Sub
    If tw <= 0# Or th <= 0# Then Exit Sub

    sc = pvMin((mW - 24#) / tw, (mH - 24#) / th)
    ox = (mW - tw * sc) / 2#
    oy = (mH - th * sc) / 2#
    If mZoom <> 1# Or mPanX <> 0# Or mPanY <> 0# Then
        ' zoom around the image centre, then pan (applies to the whole table)
        GdipTranslateWorldTransform mG, CSng(mW / 2# + mPanX), CSng(mH / 2# + mPanY), 0
        GdipScaleWorldTransform mG, CSng(mZoom), CSng(mZoom), 0
        GdipTranslateWorldTransform mG, CSng(-mW / 2#), CSng(-mH / 2#), 0
    End If

    For Each pr In prims
        Select Case CStr(pr(0))
        Case "rect"
            x0 = CDbl(pr(1)): y0 = CDbl(pr(2)): x1 = CDbl(pr(3)): y1 = CDbl(pr(4))
            fillV = pr(5): edgeV = pr(6)
            rad = 0#
            If Not IsEmpty(pr(7)) Then
                If Not IsNull(pr(7)) Then rad = CDbl(pr(7))
            End If
            pvRoundRect ox + x0 * sc, oy + y0 * sc, (x1 - x0) * sc, (y1 - y0) * sc, rad * sc, _
                        (pvN(edgeV) >= 3), pvArgbArr(edgeV), 0.8, (pvN(fillV) >= 3), pvArgbArr(fillV)
        Case "line"
            x0 = CDbl(pr(1)): y0 = CDbl(pr(2)): x1 = CDbl(pr(3)): y1 = CDbl(pr(4))
            pvLine ox + x0 * sc, oy + y0 * sc, ox + x1 * sc, oy + y1 * sc, pvArgbArr(pr(5)), 0.6 + 0.6 * CDbl(pr(6))
        Case Else
            px = CDbl(pr(4)) * sc / 0.72          ' MicroStation text height ~ cap height
            If px >= 2# Then
                pvSetFont pvMax(1#, CDbl(CLng(px))), CBool(pr(7)), True
                wbox = 4000#
                jt = UCase$(CStr(pr(6)))
                tx = ox + CDbl(pr(1)) * sc
                Select Case jt
                Case "L"
                    al = 0
                Case "C"
                    al = 1: tx = tx - wbox / 2#
                Case Else
                    al = 2: tx = tx - wbox
                End Select
                pvTextIn CStr(pr(3)), tx, oy + CDbl(pr(2)) * sc - px, wbox, 2# * px, al, pvArgbArr(pr(5))
            End If
        End Select
    Next pr
    pvResetXf
End Sub

'==========================================================================
'  Logo (LOGO_SVG / VDOT_logo.png)
'==========================================================================
Private Function pvLogoFile() As String
    ' VDOT_logo.png / VDOT_logo.bmp in gLogoDir or next to the .mvba
    Dim dirs As Collection, dv As Variant, nm As Variant, fp As String, dd As String
    pvLogoFile = ""
    Set dirs = New Collection
    If Len(gLogoDir) > 0 Then dirs.Add gLogoDir
    dd = pvProjectDir()
    If Len(dd) > 0 Then dirs.Add dd
    For Each dv In dirs
        dd = CStr(dv)
        If Right$(dd, 1) = "\" Then dd = Left$(dd, Len(dd) - 1)
        For Each nm In Array("VDOT_logo.png", "VDOT_logo.bmp")
            fp = dd & "\" & CStr(nm)
            If pvFileExists(fp) Then
                pvLogoFile = fp
                Exit Function
            End If
        Next nm
    Next dv
End Function

Public Function pvProjectDir() As String
    ' folder of the VDOT_SWM_Basin_Generator .mvba (late bound; empty when unavailable)
    Dim app As Object, ide As Object, prjs As Object, prj As Object, fn As String, i As Long, cnt As Long
    pvProjectDir = ""
    On Error Resume Next
    Set app = Application
    If app Is Nothing Then Exit Function
    Set ide = app.VBE
    If ide Is Nothing Then Exit Function
    Set prjs = ide.VBProjects
    If prjs Is Nothing Then Exit Function
    cnt = 0
    cnt = prjs.Count
    For i = 1 To cnt
        Set prj = Nothing
        Set prj = prjs.Item(i)
        If Not prj Is Nothing Then
            fn = ""
            fn = prj.fileName
            If InStr(1, fn, "VDOT_SWM_Basin_Generator", vbTextCompare) > 0 Then
                If InStrRev(fn, "\") > 1 Then pvProjectDir = Left$(fn, InStrRev(fn, "\") - 1)
                Exit Function
            End If
        End If
    Next i
    Err.Clear
End Function

Private Function pvLogoTemp() As String
    ' writes the embedded VDOT logo PNG (VDOT_LOGO_PNG_B64) to %TEMP% once
    Dim b() As Byte, fp As String, fn As Integer, tmp As String
    pvLogoTemp = ""
    On Error GoTo Fail
    b = pvB64(pvLogoB64())
    tmp = Environ$("TEMP")
    If Len(tmp) = 0 Then tmp = CurDir$
    If Right$(tmp, 1) = "\" Then tmp = Left$(tmp, Len(tmp) - 1)
    fp = tmp & "\swm_vdot_logo.png"
    If pvFileExists(fp) Then
        If FileLen(fp) = UBound(b) + 1 Then
            pvLogoTemp = fp
            Exit Function
        End If
        Kill fp
    End If
    fn = FreeFile
    Open fp For Binary Access Write As #fn
    Put #fn, 1, b
    Close #fn
    pvLogoTemp = fp
    Exit Function
Fail:
    Resume FailOut
FailOut:
    pvLogoTemp = ""
    On Error Resume Next
    If fn <> 0 Then Close #fn
End Function

Private Function pvB64(ByVal s As String) As Byte()
    Dim outB() As Byte, map(0 To 255) As Long, p2(0 To 15) As Long
    Dim i As Long, n As Long, c As Long, v As Long, bits As Long, acc As Long, o As Long
    For i = 0 To 255
        map(i) = -1
    Next i
    For i = 0 To 25
        map(65 + i) = i
        map(97 + i) = 26 + i
    Next i
    For i = 0 To 9
        map(48 + i) = 52 + i
    Next i
    map(43) = 62
    map(47) = 63
    p2(0) = 1
    For i = 1 To 15
        p2(i) = p2(i - 1) * 2
    Next i
    n = Len(s)
    ReDim outB(0 To (n \ 4) * 3 + 3)
    o = 0: acc = 0: bits = 0
    For i = 1 To n
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c < 256 Then v = map(c) Else v = -1
        If v >= 0 Then
            acc = ((acc And &HFFFF&) * 64) Or v
            bits = bits + 6
            If bits >= 8 Then
                bits = bits - 8
                outB(o) = CByte((acc \ p2(bits)) And 255)
                o = o + 1
            End If
        End If
    Next i
    If o = 0 Then o = 1
    ReDim Preserve outB(0 To o - 1)
    pvB64 = outB
End Function

Public Function pvLogoB64() As String
    ' VDOT_LOGO_PNG_B64 from the Python source (341 x 91 PNG)
    Dim s As String
    s = s & "iVBORw0KGgoAAAANSUhEUgAAAVUAAABbCAYAAADDcRbqAAAkLklEQVR42u19d5gUVfb2e25VdZjpCQxhyGFE0gAzBEVUJCgqJkyg"
    s = s & "IKhr+q1xdXXXHHBdUBe/VYzrrrqrGHZds6CiAioriEockIzkQdLk7q6uuuf7o3oIErqa7p543+dpeGCmb1XdOve955773nOImZEo"
    s = s & "rFXfstxYBLl9Hbh8J8AACAAz4AtA5HaC1q4X9F6nEhQUFBQaMPSjJtIVc9j6cRrstT+AS7aD7QhAAhAaqpmTAYAlIG1AaBBZuax1"
    s = s & "HQjjhAuLtU59W6nuV1BQaGigeD1Va818MzLjecNe8wNYMsjjBzQDoCiVVrdH1ayKfT+zTHC4CmR4oPceBs+Im14UzTv9n3oNCgoK"
    s = s & "jZJUw+/+mSP/exvMEuQLOMwp5X7sGetq5HizLMHBcoj0LHjOugXGSZeosICCgkLjIVV764rPwq/fe7q9aTkoPdshRmkndmWhAXYE"
    s = s & "HCyHcfJo+EZPUMSqoKDQ8EnVWj6bQ6/fDQ5WgfwZgG0l6dIMwInBcsVOGL1Phe+aZxWxKigoNFxStRZ9yqGpdwFCB3Rv4t7p4W5C"
    s = s & "0yHLd0HrNRRp1z6niFVBQaHhkaq19EsO/fN2h0yF5uzipxKaDi7fCWPgRfCN+XNSiHXxz3tW7ikLdYEmwHE40IKAwfm59Ybci3cH"
    s = s & "f/fTppInSY/9nESAjEh0yA28dkzLjMv3/9mspcUMkcLHrpbaufxdQxB8GpV5dG1zIN2Yl9cy4+r6NLhWbyl7u7zKPNm0uWXQlnX/"
    s = s & "htmxjzRdRLy6tj474JneITdwW7zN/Lh2986yKrMpCQLXhxcVj10e6fvMMHTt0KRqb1i8Mvjc1V2c5bmeekKthtDBFTvgvfAueIb8"
    s = s & "JuHRPXXWWh4/cRYQ8EU31FxuplWG8Nxtg3D9Wd3qBbEOfWAGz563EUj3AtKFGdsScyePwAnd9k0cs5cW89A/TAd8xj4FR60bb3SU"
    s = s & "awTD0JDh1dEk3UCrbD/ycgPo3iYLBR2y0bNDk0ntWgTuqc13sHVn5V3Tvt88aVZRMZZuLsXWkhDKghFYlg3EsZdbu+TCzvsRBAiC"
    s = s & "16Mhx2+gQ7N09O3UBGf0aY3zTugQ8w0W3jaNFy/fDvhTaEvJtkskQKzRSCYsiUC2/2BSleU7xwWfGvcal2wHPGkpW/IfhtGcB4uE"
    s = s & "4b/5lVVah4KuibZ45p++4Bnfb4Ee8MK2+cCOY94n96rmdQAyYqN5phfFr4yq86Q6bf5GPudPs2AEPLD5yC9e1whmWQi/Pac7nv/t"
    s = s & "gAOebc6y7Tz4vhkQPgOy2iYO0T/uByclTqrM4GqVHrPzsRmwpfM3M6AJpGd4kd82E8PyczGibxuc0qtljb63+15dwC/MWI1du6sc"
    s = s & "QtIFoAlAECjq+RNRPSGXX/W5ZMCSzocI3dtn4b7RvTF2SN5hH+ikuz7jeSt/geYzYHO98FUT9/AFwJZEiyz/weL/8LsTX5M7NoLS"
    s = s & "cwBp1crdsZQIvzupS9ptbyXc4mOX9Vk1c9G2LtKWe8flQQSw/6QCQPfo2F5cjjv/9SM/dkW/Oj0a7v/PUpAgSAbkEbxUQYBlSmRm"
    s = s & "+XDfxfkPHGo8yeggkvv3ydEOisN97yibI3K8J9LIUeZF52DJQGXExvyVOzC/aDsefbcI3dtn8yUDO2D8kLyX81pnpjRkMOiuT3jO"
    s = s & "wq1Apg96lh/M7NgZGNjP3rgekguRM0EIQwOR8yw/bSvHZY/NxqINe/jxw4wNyQwpGRT9uzGAJMDRsSP2/0Hkx4/YWvApKL1JLRBq"
    s = s & "9RuxQf4A5PpFMOe8mfAbKchr2vW6M7rALjchNHf8aNsSIuDBM9NWYM2W0jfq6ot8fdYaXrh8O4Rfhx3DeIUgyMowbju3G9o0C/yp"
    s = s & "HjoDUceJYUuGJRmWJZ3BSwTh90DP8oF8Hvy0uQwPTV2Iwt9/fNX1z87l1VtK307FPY2cOIvnLNwKT7N0kCBYtoQdHVgOsdZ7Bwxc"
    s = s & "3d+287fw6tCz/fjLG4vw/PQVjYMx48QBpGpOnwLypNVcDPVwIQBpA74AIl/+IyktPji691XNWqSBTdvVPgwDELqGqkoT9761eExd"
    s = s & "fXkP/bcI5NVjOpOCCHbYQtu2WXjo0kKKGVuqP67UPi87OvCZGcKjQ8/yodxmvDB9BfrdPu3ih15flNSne//bDfzhnJ9h5KTBjEhw"
    s = s & "I6EXKRlSAiLDh3veXIzte6puUDR6GFINT5/CcscmwPDWfnCZGdB94N3bEP7gsYRvpnm2/5UHR/WCrIrsjXHFgmUztIAXb3+9HnOW"
    s = s & "Fde5IfPMxz/xmvV7IHyemHtTJAAOWXjg4p6NY+CzQ7BEBD3Tj3KbMWHqAvS99SOev2qnmYxrPP3ZSpAmIBuhryaZIQwNJTurMPWr"
    s = s & "9c8qGj0EqcrSX66z5r0DSsved9pp/w+JBDUHR/PmLMCfici3b8Petur9RJu76ezu1KtbM8igCc2tbIgIzIQ7X19c517cpPeWgXw6"
    s = s & "OIaqQRMEWWWiV9dmuPaMrnTEFQIa3P4BLFuCBEHPTsPC9bsw+J5PjX99uSYhKtyyo/L+uat3gX16o4kZHuz3MMgQ+OjHLY3BlBB3"
    s = s & "lirrx4/+Jku2g7zp4GDZr9aB5GSe0r2A7nE6TNaUxEoDBytgTn96pP/qpxNu7onxfXH6g5+7/n1bMrR0D75dvBX//nodX3JKXp0w"
    s = s & "l4ffWsRbt5ZBz/bDsmMParYZE8cUutgkjH/1raV4Vzu6Ib03vsdHufCxbAnN70XIlrjy/81BcWmI77yw51Hd/IL1ux8OloUhAl7X"
    s = s & "pKoJqhdcI6NxazfeKhsaijaVHPJZdUEpfWa39/nrMFiqZNhEAEefWQeAyFdTQf4MiDbdIHI7QWS3BNIyASsMLtsF+ct6yK2rIfcU"
    s = s & "AySiyVSQ+tirtEG+TFhFs2Atn816jyEJdcnwvm1o5Ekd+YNvfoaWGZVYxRqQkkEeHfe+uRiXnJKHuiD0/+vHKyDSPTE3pzRBsCtN"
    s = s & "DOvXBucc346SHfpmS8IKpXBDs3qLXzhaVegCQhMQ0V1/lvGRrC0ZJAREhhd3/eN7CAL/4YL4iXXF5lJASuc+3F67ygRsrvus6tGc"
    s = s & "D7tQzWmEXeVhLF63e2VBXs5e+WNJlQmrPAzLkkh6fKQ6+52hAV7N/T4AAdK0IE07dbZqSezWNejW1pUfG0OvgNZr2GStafs/HOl7"
    s = s & "kUWfsPXd+7BXzXVCAp70GtGxkjBgTn8Geo8hCbf1+LjCD2Ys2DIybEkQxT7xIZmh+Qys3VCCx94tOmrvJll49L2iJ0t2BaFn+2J7"
    s = s & "qczQdMKksYWRpM/KERudWgQwqFuL6A784daAvN9IIBdKa957kUjERnnEwp5yE9tLQyguCaKyIgxpSWdQ+QxoRJBxkCszO7K5DB/+"
    s = s & "+I8f0LZpGo+JcwWyaXfVr/d4Y7pVZ/Vvg2aZPsiDFgR0iB1COni1eMSdRDdtHOr/6UA7F4Slm/Zg4fo9IEOLvQEqCHbQxtY9lV0K"
    s = s & "kLP3/0cd1w6FbbKgG1rUm6QYu6F0GDEzH/Tskh1nYcWWUsxfuxNkxN6oJSJwxEJBx2wUdMhxVAwUczb/VT9xzGtIWyIr3QNdb931"
    s = s & "HLR2p7E3CkeQUTgC1k/fsDl9CuyNy5ysVZJTt3XMEvCmwd64DOZXr7Jn8OUJkVqXttnn33JON37szSXQsn2uvFUpJUSaB4+9twxX"
    s = s & "Dsm7ITcn7bnaINS1W0tffXHGaoiAN7aXqhHsshAuG94Zx3dt7knmfWhEsMI2Bndvjld+d1KNTTKbd1ROWLG59IFvlm/Hp4u3Yf7a"
    s = s & "3bBDFpBuQBMiZp/s72VJAoTfwLXPzEVBxyZf92jf5BS397GjLBydWdxpPdm28ZfL+37To2POKajj+OsHy3jh8h3QvLqL0JLjqu8q"
    s = s & "PXDv78HLClNuEy99tornFxVD8xox71MTBCtoYcyJHXHnqF5Uo5Iqt9C7D6K0298mz+DLwFWlByaiThGxki+AyMyXIct+uS5hb+/y"
    s = s & "ftSmTSZk2IZwcd/MgDAE9uyqxIS3l9babufD/y0aH6wIg3Q64uxMANiWSAt48fAlBS/HdVQvDphWzS5n2zZPf/C0Pq1pwmV96LvH"
    s = s & "z6LvJ51Rds2Zx8IjGXZVBJpGce1gky5QGYzgqmfnDornPkJh2wl/xPGd0qA1CPUAVabteixT1IGrMmte014ZtuPgHGd5EIzImtep"
    s = s & "xgvvhfeS96K7AbPy6I80upZYeSBLfoH5+Yt/S0aTj4wpAIdMR9jg6kAAQwR8+MeM1Shav/uHmjaixet2rXzjq/WOl2rH9lJleRg3"
    s = s & "juiCvFZuTxQRwHQ0MtFaQ/8uzbP+fvNJNG/SmZuH9GwBuzQETcQXY9UDPny3pBjPfPyTa440I3bcm3qaoAjqAUQ8L5Vr8z5r5js1"
    s = s & "TqoA4Bk0jryXPAQOV6ZWTyFtkD8L1rz3YG9e/nWizV15amca0LsV7MqIK4kVAyBBiIQt3PXGon41bUT3v7W4ixW2YupsBQG2aaN5"
    s = s & "bgYev7I/HV1mifqFPsc2azdr4pn0+4t6wi4PIw6HFVJKkN/AI+8uc0/Gce06q0NHaMwnqo4WxoALyTvyDicUIEQK71aAbRPm9KeS"
    s = s & "spR6Ynxf53yzSzWRbTO0gAfT5m3EjAVbamy0fFNUzB/N2+Ts+MfwUkkQOGjh7gvz0RgI9YD3efVx9MBlhbArwtBduiWSAeE1sH1b"
    s = s & "OSa/V8RxyBIaKCglv1qr91nDN5o0BvQMuYKMk0aBK3c7BwZSKbFaPgeRJZ8nzAIn5efS2CGdYFeEINysG/dKfATufH1Rjb2k+/69"
    s = s & "JJoFj2Iu3WQwgmM7NcFt5/WguG20AXDFhLF96LLhnWGVh1zHWFkyyKfjxS/X1vLgRx3Kg9fAJoD6SKoA4Bs9gbR2+U6MlUQK46te"
    s = s & "RD5Nzn7RxLEFkzMyfeCI7c5blQwtzcCin37BSzNWp9wCP/5uI3+9cCs0F7pUEo7U6ZFLezf88XQETL11ELVvnQUZtmLHCNlJgEJe"
    s = s & "Has37MHnC7eq9XpDnAC4npIqAHhGPbDcCQHI1CkBPH7Ym1fAnPlSwl3VPjfjD3+8oAdkZThOz8bAg28vQepT+y2Bm8oFjtA/goG9"
    s = s & "W2H0oE6NviTNhEt7gUNW7Lk9SroCANkS78zb0Ig9v4bqUXP99VQBQO/QO98YFJVapSoMwBLkz4Q565+QJdtuT3h5PbqAjunUBHbI"
    s = s & "crX76cThdGzZXIb7X1+Ysjf22sw1vGjFTmhpRszjkI7GmvHo2EI13gBceeqx1DnOd8peAzOX/ZJk1UNjmN+o9q7Jde8WU7JG9557"
    s = s & "O4nmHYBIODW6G2ZAM8BluxCZ8cLkZDQ5aWwh2LRd366UTs7VJz9egQ3F5X9Nibf13yKQR4t5GliP5ko9/8QOiWW9b2Djf+zJHYGw"
    s = s & "5WrvVDIDhoZ12yuwbMOeuWpaUmRep0gVAIxTrwbMqtSpAaQNSstCZP5HsH9evDLR5kad3ImG9msNuzLsTmLFAOkCFWVh3PfW4luT"
    s = s & "/XhTPlrOa9fvhvDpR0wcQVGC9/h0TLy09yy1pbEP5/RrU0Vew/VJK00Q7KoIFv+8+4TkPTg3nF3AOmUJfFRJgOo1qXoGjiLRths4"
    s = s & "HEydSpwIbFswP5nSJRnNTb68X7FuaE5aM7iVWHnxxux1mL9yh5nMR3v0/eWgNA845nFUAVlh4prhndG9Q86wmhwXdZ0mjuvSPL1N"
    s = s & "izRwxN3JOYrWDCnaVJaCDCAqtqokVcnwVodeCURCqVMCSAnyZ8BaOReRBdMSttq+nZu2uvr0YyHLw65LrziFCiTufH2RkazHevDN"
    s = s & "RbxtaxmERz9ikh+n3LSN7Jw03Hdx7zvUQDsYPVpnAhGXYZ1oNdF128sb8UYVKaOp06Ta/zzSuhwPDpWnLgzAEqT7YX76fFKamzC6"
    s = s & "941Nm6WBI9LVQHRyrnoxe8EWvPftzwmPoG27Km+fMs1J7SfdJKCuDOOOkd3RqmnaE0lxqBoYjmmVAdjs6l2yky0GW3YHU0BUpFb9"
    s = s & "yb44N5Ld/4PCACNuKXYElKnKYsWAxwdZvBbmjBcSvkhuTtpz917c05FYuTyVUx1fvfvNxCsETHq3aHLJ7iBEjNRr1XWn2rfPxr2j"
    s = s & "eiv34jBom+2Ljil3cXIIgdJKMzXxP7VP1Cic6pSTqp7Xt5XR/2xwVVlqT1r5M2B+9Srkrk0TE23utvPyKb9Lc1hV7kqvSGYIv4GV"
    s = s & "a3bhyQ+XHfXoWbO17I2/f7EGIuDmOKpTd2rCqF5q5XcEZKd7o8/l/rVUWlIpTxXqLqkCgHH69Q9TRjZgW6kbuZoBrihF+LPn7k5G"
    s = s & "c38Z3yeuTO0sGSLNiz+/U4SdpcFxRxV6+M+SMaGKMEQMsb+zS22isHtzXHnascpLjbGR596fZEAIhEypYpTKTa7bpKo1bfugMeRy"
    s = s & "cKgU0FLoraZlwv5xOux1P5Qm2tyI/m3p7IHtYVeEXXqrgPAI7NxRiT//t+i1eK+3cO3OTW99vR4i4HNVdwqSMWlsnySuUONP/acG"
    s = s & "KpQ8ql7cJzU8UgUA72n/R6LVsanNC0AEZkZ42pTMJHmrs7x+p2Ipuc656sELn67Cik0lnyGu1H5L2lqmHTNpSnXdqdOPa4cz+7VR"
    s = s & "LAAXuU/jGXrM8HqE6jiFuk+qAOA58wZwxEydblVKkC8Dcs0PsL5/P+Ept3v7JsNuOqsbZIXpKouVk3NVQygYwd1vLDrd7XW+WrqN"
    s = s & "p323EVrgyElTKFpjSTcEHh1bsDn5G9QNb0NlT6XpeqOqercqoAslqVKoH6RqFI4gvetAIFSWUokVPH6EP0tKgQBM/k1/atkyAzIc"
    s = s & "cSUgry5r/f7/NmD2EncZj+57a4kr2Y3QCLLCxGVD8tCnc7N2qVlONaxBtXl3VdTK2d2ZfsnIDniSSDuKpBrbfFHj6xzP2bcsh6an"
    s = s & "VmJl+CB/+Rnh6VOScpGHL+0NDkXcRy2IACL88fXYEqsP523kOYu3Qktz4aVaEoFMHyaM7v2kGiHusKbY0Ui7MTdyZkW0zUlTHadQ"
    s = s & "f0hVa987Xz9uZGqzWEkb5M9E5Js3YO/4+ZlEm7v29C7UP7+lU1xOkOucq98XbcOrM9fwkVP7LQXpsftBRI+j3nx2V3RomXGbMl13"
    s = s & "WL6lDPCII+ZPOLD2NtC5ZUYSF/RKgIVGtgdXKxF54/Tf3kqZzQDLTKHESgcHyxH55Jkbk5MXoO9+CnF3UQjyGnjg30sP+zv/+nI1"
    s = s & "L1mxA8J/5KQfggBpRtCyVQATx/VR60mX+LpoG2/fWQWha65eG0eLV/Zqn91oY5TMXE/mC1Ke6gF8l93yKc+wK8HhihR7q1mwFs2A"
    s = s & "tXpewq9/cK+WdMmgjrArTFfaR8kM4dWxYWMJHvn3Ej50yellIG/s1H5EBA5GcO9FPVM4mhqepOr9+ZuBiIRweTLOthl6uoGCjtkf"
    s = s & "NNaJiIga3kMx1+/M/27hGXoViTbdwOGq1EmsADAIkWlTktLWo+MKnw1keMCW5WqelJIh0g385cNl2LKj4v79f/bXD5bxug0lMVP7"
    s = s & "CSLIkIVunZvhprO7k9Iouseb/9sA+PWYCb73lmaO2Di2VSa6tM0+P3k+EjeCjR+q6zNFjaZfqFVBnmfEDYBtpu5hWYJ8AVjrFyIy"
    s = s & "9z8JW3fHlpk33XF+j6jEyt1ZcqFrKCsJ4YH/LH14/5899sFykF+PmdqPyKk79eejrTvVSDHx7aVcvK0cmkeDm3SqggAyLQzLb6E6"
    s = s & "DyqmWm9J1eg1nPT8QeBgirNYedJhfv73pDT34KWF1KF9NmTIgnCZxUoEvPjXl2vw/cpfKgHg3tcW8HYXA94R+ocxqE8rXHhix9TO"
    s = s & "s8QNRv2zekvp24++WwSR7oV0edRYAmBd4KIB7ZI8NlU1VVWjqqa91bNu/oYMD2IGFhOUWPGuzQh/OJmTV3rFchV/4micyg5b+NM7"
    s = s & "RWnFuyp/N+XTVaB0b8ykKcwACVJ1p+LEmCe+ubi80gQ0cjWcBBE4ZKFLh2wMLWhNSsxZH4iY6maBqrpAqlqbHqfoJ1yUYomVBfgz"
    s = s & "Efnff2AXr3kj4UE7OI8G9WkNu9J0LbFCmgczlm7H2RNnP1kRtGJWSNUEQVaEcdHJHXFij1y14+8Sp933Gf+4aie0NI+rWOrejF+m"
    s = s & "hWuG5qkOVKj/pAoA3uHXjacmLR2JVap2H4UODlfB/OTpMclo7onL+1ZpuohjsiSEbcaCdbtB0ZItR5yDpYQvXccjlxZMq5nVVP3e"
    s = s & "/f9h1Y7S3rd8yF8u2gYtw+e6LhURIE0LTZun4zendh6vzkjVp+U/qeX/YY00o9lUz7CrwOHyFBcKzIS9ZCasn77mZNQ/uuK0Y2CX"
    s = s & "h6Bp7oeZ8OgxtYDVdaeuO6MLurbLPqdmXkL9PPe/ZWfl/X985Qc+6d4ZmUs3lkDL8MK23YeSNCHAVRH8/txuaJbln+o6RaA6+496"
    s = s & "VaOKGxmpAoDnlPGkte8FhFOYxYoBFjrM6U8npblHLi24IzvH77r0yt5SyLE8p4iFnGbpuOfCnjeijsv/agtfLy3mG56fx71v+/jh"
    s = s & "v/x3KUwiCJ8RM059gPELghWKIK9jDu652H31BF2L3z5tyUZ9oCrJ6gRYgyFVR2J1E2DbqQsBsAR502BvLIL5zesJW0+rpulP3HtR"
    s = s & "T8gq07XA3M1Al5Um7jy/B3KbpD1XozM/xTdBeY2aMZ/tu6tu+G7FL/yPz1bxb56aw11ufJ8H3z8Dz3+8AruDFrRMHyiqC47b+CM2"
    s = s & "nrumf3x2qsUR9ol2apN0z4z6QAjpXi1ur07Uh1BBDTrgel16dL3HYNJ6DWVr6UyQPwuQdoqINYDIly9BLzxjnMhoNjWR5u64oCe9"
    s = s & "NHMdr9xU6gj55dFzdbXQP69jDv54YU+qq7E0yQx4BJZtKsXz01ayzXxkeZmL8FfItBG2JcrDFkrKTeyqCGN7aRjbSoLYXhJCaUUY"
    s = s & "MO1qVgN5dWh+gi05Lu+0GoZOiOyuwu2XFOCMfm3j6us0v5MQiNwe+xSEV75Yc3rH3ADbzj/rRoIxPvCdaoIwu6g4mivB5UqFGIE0"
    s = s & "T90PAXMjJdWot/qBvWruyJQQarUl6B7IPcWIfPHia94L7pmaaJOPjy/EeQ/PhEiwO0kA0rTx0OieQJ1eIgLw6pi/dhfmL/vlEBZL"
    s = s & "h/8/OpyR73eUsJp1NA3QCNAEyKND8+kAO9eXzO4qJBySUAUiJUGcNqA9Jv+mf9wU1zLbt7ecNdwFbvH4u0XRjjucFGi//tl/EuJf"
    s = s & "rybYBUnQERglxvU9GuDSOWAwoBGaZ3mhQsB1mFS1Vl3ON04czeaXr4DSm6TGW63OYjX3HejHXzBTa9N9WCLNnXt8ezpzQDv+9LuN"
    s = s & "0ALud54PldG/X34LjB/amerFisrQoXn1FIwQ3suxzrFtBjPDSoIpGJpApCyIwmOb4vMJw4+qnzs0S4+zRDKgBbyomWP1idUal9Jd"
    s = s & "XJWiv6t5dbTJSZtR51UK1IhJFQC85/2BrIWfMVeWAJqRmh0RoYHDlTCnPz3Uf23iocvJ4/vOm7lo2wmW5ITM+tExBbW3jOL4MxpZ"
    s = s & "dv2R8xgaIVJahT5dmuGTB4cf9SZgfrssQBeQcdyvLblhSaKiuRJym/rQrV32GVCKhrofY/YMvwacSiVAtKy1tewrWEVfJmyJ+R2b"
    s = s & "DLz+rC6QFeG4JFZ7vdQKE2cPaI/T+qi6U0k3ckEQBET2VOHM49thwZPnUW4T/1HPpMMKWlOTJn5IS4Ia6dvSCCDTRr9OOVDa23pC"
    s = s & "qsaJl5LWqTCaHlCkLL5KugfmJ88mpbknrz6eclukQ4Yt14Ntb90pj8DEsQXLlfg7icZNBF0TkKEIZCiCOy8txCcPDU8KDZ7eqyUQ"
    s = s & "slydqGuIYCKwlBg9sH3tmiorTzXOTaubQSxTN86ZAU8a7M0/wZz9SlKu8tAlBU6yFZcTgSYIsjyMK0/tjN6dcvJVxD/xp9AEQdMI"
    s = s & "0rRglVShoEM2vpgwHI9e2S9pD/n7c7tHoAlnYm5kvKoJgh00cUzHJhhXm/F/qptmW6dJVe96IukFp4ODZSnMCyBB3gyYM/8JWVL8"
    s = s & "u0Sb++2IrlTYvQXsqth5AYgAadvIyPbhgVE9J6mF+tGF9gQRdEHQhFOi3K40YZeFcWxuAE/99gQseuo8OrUwuYlSju/awnPnhfmw"
    s = s & "dlVBE6JReKwUPfhgWxKQEi9ce5wywPqo2/WMuPFl8qc7SVFSMi1JQDfApTthfv63pBTUe2J8H0cPG81QFa0DeNBHFwKyMoLbzu2O"
    s = s & "di0y7qntZb9zX4e5X+Cwz5GKjyDa94kSpiac5byuOSRGRGCbIcMWrLIQ7PIQAobAiP5tMPWOQVj1wgV0y8geKWO7R6/oRzeP6gWr"
    s = s & "LAi7KgKQQzrVBF99/3v7FDXfj0d8dzjEv6M2W33v1X2uaQRmwCoLIV0Ab95xSq3G/4+qHxvz7v8BrN8i72rj5DFXmZ/9DRRoGiXX"
    s = s & "JL+eaF4Aa/4HsAdcuEhr3yuhXHvDClvTRSd34ndmrgUyfcBBZ9GdNxwJmWjdOgMTxhRSnag4YUvHC0lYbUEJx2b35keQvK8choyK"
    s = s & "VKtdVEMgK8OLvBYB9M/LweAeLXBKfu6kdi0CNTZBTbluAJ3aqyVPfn85/rdmJ6xguDoG4ehtBR3ihCDVTPyaqs+8x3sddjJxMgM2"
    s = s & "O/ZLhECmFyOH5uHuUb3m5XdoMrA27dVmBlsSEUs693gERBiAJWGnKr1ofSNVAPCefStZCz5hWbYLpKdIYkUEWBGYnz5b4L/uhYSb"
    s = s & "e2xc4Wvfr9gxvipqkHvvmfbFpawKEw9fUlAn+tjQCU0zvBDewyR82StIpwOF7/yrPvy1kJ9cxnB5n/CdiGDojofk82hI9+rI8ulo"
    s = s & "kulDboYXbZuloVOzdOS1zECn3PQbc3PSn6vNvhs5sAONHNgBi9buWjdn+fZOP67fg/XbK1BcHkZlMIKwZUPK/es/7afu5/0micOR"
    s = s & "Hx9B03/Q945E2L/63V9/n/fZps+jITPNg9ZZPnRtnYH+nZvilB65T9aVSr5pHh05mV54Al5YUsZMmhOREukeDTWTm6ieJFAw57/H"
    s = s & "4dfvTd2BAEd7AwTL4btmCvT8oUrapKCg0PBiqtXwHH8BaZ37gUMVKc9iFf7kaWUZCgoKDZtUoxKrSEpL6EazWMlNP8Gc8bzKgaag"
    s = s & "oNCwSVXvfLxH73smOJjK0is2yJ8F84uXYG8q+kGZiIKCQoMlVQDwnHnDZErLAuwIUiaSIAHYFsJv3t9PmYiCgkKDJlXRtP0fjMHj"
    s = s & "wKGylJa1hjcd9tZVCL16hwoDKCgoNFxSBQDvGTeQyD0GMEOpqxIgbVBaNiI/fpy00tYKCgqKVOtwGOB6cCSYOiVAlFhFeg7ML1+G"
    s = s & "Oe1JRawKCgoNl1SNvueQ3vUEIFSeuk0rOKWiKT0b4Rl/Q+it+xWxKigoNExSBQDPWbeshxCpL+spJSg9B5G576LqybFsb1o2V5mO"
    s = s & "goIC6vOJqsMh9Nb9HJn7Lig9O3UnrfavFhCqAHm8MAZeDOPkMZNE03b3KDNSUFBoMKRq79l6V/CJ0ZMQMQHSaiBJhQBYgoNloMym"
    s = s & "0HsMgt5zKESbHg+InDZ/OsjJLdl2u9y8fLLe81R17FVBQZFq/YD5xYsc/vCvKcpidXivFXYEHK50UrulNwFl5YICTQBNB2wLXFUK"
    s = s & "uWMDRHYLpN31kSJVBQVFqvUHVY+ez3LnRsDwpj7Gun/Wn+qYrrQcIpX23uuT4QUHy+Eb+wiMgRcrUlVQgNqoQv3JC3A92AqnVmKF"
    s = s & "Q2RgkbZzWIA0wPCBvOkgXwDkzwCIobXKU4SqoKBItf5BLziD9O4ngYOplVgdOcWV3PcBgUMV0AePV1amoKBItd5KrH4kXY+SWq3W"
    s = s & "RAbCFdA69IbnpDHKS1VQUKRaP6G169lfH3A+uKoUEHotV3mW8Jx3u7IwBQVFqvXcWz3tultFZlPADqNWagdrOrhyN4whl0PvPEB5"
    s = s & "qQoKilTr+QNlt3zKc9ZNtRNb1XRwVQm0LgPgPfcORagKCopUGwaMgZeQcdy54PKdjma0pnSr4QqInDbwjXvsVmVaCgpQOtWGhuBT"
    s = s & "Y9lav9gpFmhbqSVUswrwB+C//u8ztNbdzlCmpaCgPNUGB+9VT12ltc8HV+xKnceq6UCoHJSeDf+1zy1WhKqgoDzVBv+QwRf/j62l"
    s = s & "s50jpKQlJ/EKCYAIXLkbWttu8F3xxMuiRd7VyqQUFBSpNooHDU+fwpFZ/wRbEZAvwylvxRzfkVaifSe2zCA4EoLR/xz4xj+uNqUU"
    s = s & "FBQaF6kCgP3zwk3mp8+3tVbPA2wb5EkDdMNdAUGWgGWCzRAgBERuR3iGXwej37mKUBUUFBonqVbDWvktW9+/D3vND+DSHWBp7dW0"
    s = s & "EiiaPDDaL+z8QZ40iJxWEJ36Qs8fDL2XSuWnoKCgSPVggl02m+1NReA9xVGHlRwiJcc7Ff5MUMtjIFp3Wa61752vTEZBQeFI+P86"
    s = s & "EyCQLT5pPQAAAABJRU5ErkJggg=="
    pvLogoB64 = s
End Function
