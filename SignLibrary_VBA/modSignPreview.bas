Attribute VB_Name = "modSignPreview"
Option Explicit

' =============================================================================
' Native 64-bit Windows GDI Sign Preview Renderer for MicroStation VBA
' Renders MUTCD 11th Ed. / VDOT VWAPM signs directly to an in-memory StdPicture
' (Zero Python, Zero temp files, <5ms per sign)
' Created by Robert Ratliff
' =============================================================================

Private Type POINTAPI
    x As Long
    y As Long
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Private Type PICTDESC_BMP
    cbSizeofstruct As Long
    picType As Long
    hbitmap As LongPtr
    hpal As LongPtr
End Type

Private Type GUID_TYPE
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

#If VBA7 Then
    Private Declare PtrSafe Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As LongPtr) As LongPtr
    Private Declare PtrSafe Function DeleteDC Lib "gdi32" (ByVal hdc As LongPtr) As Long
    Private Declare PtrSafe Function CreateDIBSection Lib "gdi32" (ByVal hdc As LongPtr, ByRef pbmi As BITMAPINFOHEADER, ByVal iUsage As Long, ByRef ppvBits As LongPtr, ByVal hSection As LongPtr, ByVal dwOffset As Long) As LongPtr
    Private Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal hdc As LongPtr, ByVal hObject As LongPtr) As LongPtr
    Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal hObject As LongPtr) As Long
    Private Declare PtrSafe Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As LongPtr
    Private Declare PtrSafe Function CreatePen Lib "gdi32" (ByVal nPenStyle As Long, ByVal nWidth As Long, ByVal crColor As Long) As LongPtr
    Private Declare PtrSafe Function GetStockObject Lib "gdi32" (ByVal nIndex As Long) As LongPtr
    Private Declare PtrSafe Function Rectangle Lib "gdi32" (ByVal hdc As LongPtr, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Long
    Private Declare PtrSafe Function RoundRect Lib "gdi32" (ByVal hdc As LongPtr, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal X3 As Long, ByVal Y3 As Long) As Long
    Private Declare PtrSafe Function Ellipse Lib "gdi32" (ByVal hdc As LongPtr, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Long
    Private Declare PtrSafe Function Polygon Lib "gdi32" (ByVal hdc As LongPtr, ByRef lpPoint As POINTAPI, ByVal nCount As Long) As Long
    Private Declare PtrSafe Function Polyline Lib "gdi32" (ByVal hdc As LongPtr, ByRef lpPoint As POINTAPI, ByVal nCount As Long) As Long
    Private Declare PtrSafe Function MoveToEx Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpPoint As LongPtr) As Long
    Private Declare PtrSafe Function LineTo Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long
    Private Declare PtrSafe Function SetBkMode Lib "gdi32" (ByVal hdc As LongPtr, ByVal nBkMode As Long) As Long
    Private Declare PtrSafe Function SetTextColor Lib "gdi32" (ByVal hdc As LongPtr, ByVal crColor As Long) As Long
    Private Declare PtrSafe Function SetTextAlign Lib "gdi32" (ByVal hdc As LongPtr, ByVal wFlags As Long) As Long
    Private Declare PtrSafe Function CreateFontW Lib "gdi32" (ByVal nHeight As Long, ByVal nWidth As Long, ByVal nEscapement As Long, ByVal nOrientation As Long, ByVal fnWeight As Long, ByVal fdwItalic As Long, ByVal fdwUnderline As Long, ByVal fdwStrikeOut As Long, ByVal fdwCharSet As Long, ByVal fdwOutputPrecision As Long, ByVal fdwClipPrecision As Long, ByVal fdwQuality As Long, ByVal fdwPitchAndFamily As Long, ByVal lpszFace As LongPtr) As LongPtr
    Private Declare PtrSafe Function TextOutW Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpString As LongPtr, ByVal nCount As Long) As Long
    Private Declare PtrSafe Function DrawTextW Lib "user32" (ByVal hdc As LongPtr, ByVal lpStr As LongPtr, ByVal nCount As Long, ByRef lpRect As RECT, ByVal wFormat As Long) As Long
    Private Declare PtrSafe Function FillRect Lib "user32" (ByVal hdc As LongPtr, ByRef lpRect As RECT, ByVal hBrush As LongPtr) As Long
    Private Declare PtrSafe Function OleCreatePictureIndirect Lib "oleaut32" (ByRef lpPictDesc As PICTDESC_BMP, ByRef riid As GUID_TYPE, ByVal fOwn As Long, ByRef lplpvObj As Any) As Long
#End If

Private Const PS_SOLID As Long = 0
Private Const PS_NULL As Long = 5
Private Const NULL_BRUSH As Long = 5
Private Const TRANSPARENT As Long = 1
Private Const DT_VCENTER As Long = &H4
Private Const DT_SINGLELINE As Long = &H20
Private Const FW_BOLD As Long = 700
Private Const ANTIALIASED_QUALITY As Long = 4
Private Const DT_CENTER As Long = &H1
Private Const DT_WORDBREAK As Long = &H10
Private Const DT_CALCRECT As Long = &H400
Private Const DT_NOPREFIX As Long = &H800
Private Const TA_CENTER As Long = 6
Private Const TA_BASELINE As Long = 24
Private Const TA_TOP As Long = 0
Private Const TA_LEFT As Long = 0
Private Const PICTYPE_BITMAP As Long = 1

Private Function MakeStdPictureFromHBitmap(ByVal hBmp As LongPtr) As StdPicture
    Dim pd As PICTDESC_BMP
    Dim iid As GUID_TYPE
    Dim pic As StdPicture

    pd.cbSizeofstruct = LenB(pd)
    pd.picType = PICTYPE_BITMAP
    pd.hbitmap = hBmp
    pd.hpal = 0

    ' IID_IDispatch {00020400-0000-0000-C000-000000000046}
    iid.Data1 = &H20400
    iid.Data2 = 0
    iid.Data3 = 0
    iid.Data4(0) = &HC0
    iid.Data4(7) = &H46

    If OleCreatePictureIndirect(pd, iid, 1, pic) = 0 Then
        Set MakeStdPictureFromHBitmap = pic
    Else
        DeleteObject hBmp
    End If
End Function

Private Sub DrawFilledPoly(ByVal hdc As LongPtr, ByRef pts() As POINTAPI, ByVal nPts As Long, _
                           ByVal fillCol As Long, ByVal penCol As Long, ByVal penW As Long)
    Dim hBr As LongPtr, hOldBr As LongPtr
    Dim hPen As LongPtr, hOldPen As LongPtr

    If fillCol >= 0 Then
        hBr = CreateSolidBrush(fillCol)
    Else
        hBr = GetStockObject(NULL_BRUSH)
    End If
    If penW > 0 And penCol >= 0 Then
        hPen = CreatePen(PS_SOLID, penW, penCol)
    Else
        hPen = CreatePen(PS_NULL, 0, 0)
    End If

    hOldBr = SelectObject(hdc, hBr)
    hOldPen = SelectObject(hdc, hPen)
    Polygon hdc, pts(0), nPts
    SelectObject hdc, hOldBr
    SelectObject hdc, hOldPen
    If fillCol >= 0 Then DeleteObject hBr
    DeleteObject hPen
End Sub

Private Sub DrawThickLine(ByVal hdc As LongPtr, ByVal X1 As Long, ByVal Y1 As Long, _
                          ByVal X2 As Long, ByVal Y2 As Long, ByVal col As Long, ByVal w As Long)
    Dim hPen As LongPtr, hOldPen As LongPtr
    hPen = CreatePen(PS_SOLID, w, col)
    hOldPen = SelectObject(hdc, hPen)
    MoveToEx hdc, X1, Y1, 0
    LineTo hdc, X2, Y2
    SelectObject hdc, hOldPen
    DeleteObject hPen
End Sub

Private Sub DrawPolylineGdi(ByVal hdc As LongPtr, ByRef pts() As POINTAPI, ByVal nPts As Long, _
                            ByVal col As Long, ByVal w As Long)
    If nPts < 2 Then Exit Sub
    Dim hPen As LongPtr, hOldPen As LongPtr
    Dim i As Long
    hPen = CreatePen(PS_SOLID, IIf(w < 1, 1, w), col)
    hOldPen = SelectObject(hdc, hPen)
    MoveToEx hdc, pts(0).X, pts(0).Y, 0
    For i = 1 To nPts - 1
        LineTo hdc, pts(i).X, pts(i).Y
    Next i
    SelectObject hdc, hOldPen
    DeleteObject hPen
End Sub

Private Sub DrawFilledCircle(ByVal hdc As LongPtr, ByVal cx As Long, ByVal cy As Long, _
                             ByVal r As Long, ByVal fillCol As Long, ByVal penCol As Long, ByVal penW As Long)
    Dim hBr As LongPtr, hOldBr As LongPtr
    Dim hPen As LongPtr, hOldPen As LongPtr
    If fillCol >= 0 Then
        hBr = CreateSolidBrush(fillCol)
    Else
        hBr = GetStockObject(NULL_BRUSH)
    End If
    If penW > 0 And penCol >= 0 Then
        hPen = CreatePen(PS_SOLID, penW, penCol)
    Else
        hPen = CreatePen(PS_NULL, 0, 0)
    End If
    hOldBr = SelectObject(hdc, hBr)
    hOldPen = SelectObject(hdc, hPen)
    Ellipse hdc, cx - r, cy - r, cx + r, cy + r
    SelectObject hdc, hOldBr
    SelectObject hdc, hOldPen
    If fillCol >= 0 Then DeleteObject hBr
    DeleteObject hPen
End Sub

Private Sub DrawCenteredTextBox(ByVal hdc As LongPtr, ByVal txt As String, _
                                ByVal rx1 As Long, ByVal ry1 As Long, ByVal rx2 As Long, ByVal ry2 As Long, _
                                ByVal fgCol As Long, Optional ByVal maxFontPx As Long = 34, _
                                Optional ByVal fontFace As String = "Arial", _
                                Optional ByVal fontWeight As Long = FW_BOLD, _
                                Optional ByVal widthRatio As Double = 0#)
    Dim cleanTxt As String
    cleanTxt = Replace$(txt, "\n", vbCrLf)
    cleanTxt = Replace$(cleanTxt, "|", vbCrLf)
    cleanTxt = Trim$(cleanTxt)
    If Len(cleanTxt) = 0 Then Exit Sub

    Dim boxW As Long, boxH As Long
    boxW = rx2 - rx1
    boxH = ry2 - ry1
    If boxW < 10 Or boxH < 10 Then Exit Sub

    SetBkMode hdc, TRANSPARENT
    SetTextColor hdc, fgCol
    SetTextAlign hdc, TA_LEFT Or TA_TOP

    Dim fPx As Long, fWid As Long
    Dim hFont As LongPtr, hOldFont As LongPtr
    Dim rc As RECT
    Dim calcH As Long

    For fPx = maxFontPx To 8 Step -2
        If widthRatio > 0# Then fWid = CLng(fPx * widthRatio * 0.56) Else fWid = 0
        hFont = CreateFontW(-fPx, fWid, 0, 0, fontWeight, 0, 0, 0, 0, 0, 0, ANTIALIASED_QUALITY, 0, StrPtr(fontFace))
        hOldFont = SelectObject(hdc, hFont)
        rc.Left = rx1: rc.Top = ry1: rc.Right = rx2: rc.Bottom = ry2
        calcH = DrawTextW(hdc, StrPtr(cleanTxt), Len(cleanTxt), rc, DT_CENTER Or DT_WORDBREAK Or DT_NOPREFIX Or DT_CALCRECT)
        SelectObject hdc, hOldFont
        DeleteObject hFont
        If calcH <= boxH And (rc.Right - rc.Left) <= boxW Then Exit For
    Next fPx

    If fPx < 8 Then fPx = 8
    If widthRatio > 0# Then fWid = CLng(fPx * widthRatio * 0.56) Else fWid = 0
    hFont = CreateFontW(-fPx, fWid, 0, 0, fontWeight, 0, 0, 0, 0, 0, 0, ANTIALIASED_QUALITY, 0, StrPtr(fontFace))
    hOldFont = SelectObject(hdc, hFont)

    rc.Left = rx1: rc.Top = ry1: rc.Right = rx2: rc.Bottom = ry2
    calcH = DrawTextW(hdc, StrPtr(cleanTxt), Len(cleanTxt), rc, DT_CENTER Or DT_WORDBREAK Or DT_NOPREFIX Or DT_CALCRECT)
    Dim yOff As Long
    yOff = (boxH - calcH) \ 2
    If yOff < 0 Then yOff = 0

    rc.Left = rx1: rc.Top = ry1 + yOff: rc.Right = rx2: rc.Bottom = ry2
    DrawTextW hdc, StrPtr(cleanTxt), Len(cleanTxt), rc, DT_CENTER Or DT_WORDBREAK Or DT_NOPREFIX

    SelectObject hdc, hOldFont
    DeleteObject hFont
End Sub

Private Sub DrawRotatedLabel(ByVal hdc As LongPtr, ByVal txt As String, _
                             ByVal cx As Long, ByVal cy As Long, ByVal fPx As Long, _
                             ByVal degCCW As Double, ByVal fgCol As Long)
    Dim esc As Long
    esc = CLng(degCCW * 10#)
    Dim hFont As LongPtr, hOldFont As LongPtr
    hFont = CreateFontW(-fPx, 0, esc, esc, FW_BOLD, 0, 0, 0, 0, 0, 0, ANTIALIASED_QUALITY, 0, StrPtr("Arial"))
    hOldFont = SelectObject(hdc, hFont)
    SetBkMode hdc, TRANSPARENT
    SetTextColor hdc, fgCol
    SetTextAlign hdc, TA_CENTER Or TA_BASELINE
    TextOutW hdc, cx, cy + (fPx \ 3), StrPtr(txt), Len(txt)
    SelectObject hdc, hOldFont
    DeleteObject hFont
End Sub

Private Sub DrawFhwaSilhouetteGdi(ByVal hdc As LongPtr, ByVal symName As String, _
                                  ByVal cx As Double, ByVal cy As Double, ByVal s As Double, _
                                  ByVal fgCol As Long, ByVal bgCol As Long)
    Dim dataStr As String
    dataStr = GetFhwaSilhouetteData(symName)
    If Len(dataStr) = 0 Then Exit Sub

    Dim loops() As String
    loops = Split(dataStr, "|")
    Dim li As Long
    For li = LBound(loops) To UBound(loops)
        Dim lp As String
        lp = Trim$(loops(li))
        If Len(lp) > 2 Then
            Dim isHole As Boolean
            isHole = (Left$(lp, 2) = "H:")
            Dim coordStr As String
            coordStr = Mid$(lp, 3)
            Dim pairs() As String
            pairs = Split(coordStr, ";")
            Dim n As Long
            n = UBound(pairs) - LBound(pairs) + 1
            If n >= 3 Then
                Dim pts() As POINTAPI
                ReDim pts(0 To n - 1)
                Dim pi As Long
                For pi = 0 To n - 1
                    Dim xy() As String
                    xy = Split(pairs(pi), ",")
                    pts(pi).x = CLng(cx + Val(xy(0)) * s)
                    pts(pi).y = CLng(cy - Val(xy(1)) * s)
                Next pi
                If isHole Then
                    DrawFilledPoly hdc, pts, n, bgCol, -1, 0
                Else
                    DrawFilledPoly hdc, pts, n, fgCol, -1, 0
                End If
            End If
        End If
    Next li
End Sub

Private Sub DrawCrossbuckPreview(ByVal hdc As LongPtr, ByVal cx As Double, ByVal cy As Double, _
                                 ByVal sw As Double, ByVal bgCol As Long, ByVal fgCol As Long, ByVal brdCol As Long)
    Dim L As Double, hw As Double, k As Double
    L = sw * 0.46
    hw = sw * 0.088
    k = 0.707106781186548

    Dim pts(0 To 11) As POINTAPI
    Dim i As Long
    ' 12-vertex 90-degree X crossbuck
    Dim vx(0 To 11) As Double, vy(0 To 11) As Double
    vx(0) = (-L - hw) * k: vy(0) = (L - hw) * k
    vx(1) = (-L + hw) * k: vy(1) = (L + hw) * k
    vx(2) = 0#:            vy(2) = (2# * hw) * k
    vx(3) = (L - hw) * k:  vy(3) = (L + hw) * k
    vx(4) = (L + hw) * k:  vy(4) = (L - hw) * k
    vx(5) = (2# * hw) * k: vy(5) = 0#
    vx(6) = (L + hw) * k:  vy(6) = (-L + hw) * k
    vx(7) = (L - hw) * k:  vy(7) = (-L - hw) * k
    vx(8) = 0#:            vy(8) = (-2# * hw) * k
    vx(9) = (-L + hw) * k: vy(9) = (-L - hw) * k
    vx(10) = (-L - hw) * k: vy(10) = (-L + hw) * k
    vx(11) = (-2# * hw) * k: vy(11) = 0#

    For i = 0 To 11
        pts(i).x = CLng(cx + vx(i))
        pts(i).y = CLng(cy - vy(i))
    Next i
    DrawFilledPoly hdc, pts, 12, bgCol, brdCol, 2

    ' Inner inset border
    Dim Li As Double, hwi As Double
    Li = L * 0.94: hwi = hw * 0.76
    vx(0) = (-Li - hwi) * k: vy(0) = (Li - hwi) * k
    vx(1) = (-Li + hwi) * k: vy(1) = (Li + hwi) * k
    vx(2) = 0#:              vy(2) = (2# * hwi) * k
    vx(3) = (Li - hwi) * k:  vy(3) = (Li + hwi) * k
    vx(4) = (Li + hwi) * k:  vy(4) = (Li - hwi) * k
    vx(5) = (2# * hwi) * k:  vy(5) = 0#
    vx(6) = (Li + hwi) * k:  vy(6) = (-Li + hwi) * k
    vx(7) = (Li - hwi) * k:  vy(7) = (-Li - hwi) * k
    vx(8) = 0#:              vy(8) = (-2# * hwi) * k
    vx(9) = (-Li + hwi) * k: vy(9) = (-Li - hwi) * k
    vx(10) = (-Li - hwi) * k: vy(10) = (-Li + hwi) * k
    vx(11) = (-2# * hwi) * k: vy(11) = 0#
    For i = 0 To 11
        pts(i).x = CLng(cx + vx(i))
        pts(i).y = CLng(cy - vy(i))
    Next i
    DrawFilledPoly hdc, pts, 12, -1, brdCol, 1

    Dim fPx As Long
    fPx = CLng(sw * 0.1)
    If fPx < 9 Then fPx = 9
    Dim off As Double
    off = L * 0.52 * k
    DrawRotatedLabel hdc, "RAIL", CLng(cx - off), CLng(cy - off), fPx, -45#, fgCol
    DrawRotatedLabel hdc, "ROAD", CLng(cx + off), CLng(cy + off), fPx, -45#, fgCol
    DrawRotatedLabel hdc, "CROSSING", CLng(cx), CLng(cy), fPx, 45#, fgCol
End Sub

Private Sub DrawRectGdi(ByVal hdc As LongPtr, ByVal rx As Double, ByVal ry As Double, _
                        ByVal rw As Double, ByVal rh As Double, ByVal fillCol As Long)
    Dim pts(0 To 3) As POINTAPI
    pts(0).x = CLng(rx - rw * 0.5): pts(0).y = CLng(ry - rh * 0.5)
    pts(1).x = CLng(rx + rw * 0.5): pts(1).y = CLng(ry - rh * 0.5)
    pts(2).x = CLng(rx + rw * 0.5): pts(2).y = CLng(ry + rh * 0.5)
    pts(3).x = CLng(rx - rw * 0.5): pts(3).y = CLng(ry + rh * 0.5)
    DrawFilledPoly hdc, pts, 4, fillCol, -1, 0
End Sub

Private Sub DrawBarGdi(ByVal hdc As LongPtr, ByVal x0 As Double, ByVal y0 As Double, _
                       ByVal x1 As Double, ByVal y1 As Double, ByVal barW As Double, ByVal fillCol As Long)
    Dim dx As Double, dy As Double, ln As Double, nx As Double, ny As Double
    dx = x1 - x0: dy = y1 - y0
    ln = Sqr(dx * dx + dy * dy)
    If ln < 0.0001 Then Exit Sub
    nx = -dy / ln * (barW * 0.5)
    ny = dx / ln * (barW * 0.5)
    Dim pts(0 To 3) As POINTAPI
    pts(0).x = CLng(x0 + nx): pts(0).y = CLng(y0 + ny)
    pts(1).x = CLng(x1 + nx): pts(1).y = CLng(y1 + ny)
    pts(2).x = CLng(x1 - nx): pts(2).y = CLng(y1 - ny)
    pts(3).x = CLng(x0 - nx): pts(3).y = CLng(y0 - ny)
    DrawFilledPoly hdc, pts, 4, fillCol, -1, 0
End Sub

Private Sub DrawArrowGdi(ByVal hdc As LongPtr, ByVal ax As Double, ByVal ay As Double, _
                         ByVal aw As Double, ByVal ah As Double, ByVal dirName As String, ByVal col As Long)
    Dim pts(0 To 6) As POINTAPI
    Dim hw As Double, hh As Double, st As Double
    hw = aw * 0.5: hh = ah * 0.5
    Select Case LCase$(dirName)
        Case "right"
            st = hh * 0.36
            pts(0).x = CLng(ax - hw):        pts(0).y = CLng(ay - st)
            pts(1).x = CLng(ax + hw * 0.12): pts(1).y = CLng(ay - st)
            pts(2).x = CLng(ax + hw * 0.12): pts(2).y = CLng(ay - hh)
            pts(3).x = CLng(ax + hw):        pts(3).y = CLng(ay)
            pts(4).x = CLng(ax + hw * 0.12): pts(4).y = CLng(ay + hh)
            pts(5).x = CLng(ax + hw * 0.12): pts(5).y = CLng(ay + st)
            pts(6).x = CLng(ax - hw):        pts(6).y = CLng(ay + st)
        Case "left"
            st = hh * 0.36
            pts(0).x = CLng(ax + hw):        pts(0).y = CLng(ay - st)
            pts(1).x = CLng(ax - hw * 0.12): pts(1).y = CLng(ay - st)
            pts(2).x = CLng(ax - hw * 0.12): pts(2).y = CLng(ay - hh)
            pts(3).x = CLng(ax - hw):        pts(3).y = CLng(ay)
            pts(4).x = CLng(ax - hw * 0.12): pts(4).y = CLng(ay + hh)
            pts(5).x = CLng(ax - hw * 0.12): pts(5).y = CLng(ay + st)
            pts(6).x = CLng(ax + hw):        pts(6).y = CLng(ay + st)
        Case "down"
            st = hw * 0.36
            pts(0).x = CLng(ax - st): pts(0).y = CLng(ay - hh)
            pts(1).x = CLng(ax + st): pts(1).y = CLng(ay - hh)
            pts(2).x = CLng(ax + st): pts(2).y = CLng(ay + hh * 0.12)
            pts(3).x = CLng(ax + hw): pts(3).y = CLng(ay + hh * 0.12)
            pts(4).x = CLng(ax):      pts(4).y = CLng(ay + hh)
            pts(5).x = CLng(ax - hw): pts(5).y = CLng(ay + hh * 0.12)
            pts(6).x = CLng(ax - st): pts(6).y = CLng(ay + hh * 0.12)
        Case Else ' up
            st = hw * 0.36
            pts(0).x = CLng(ax - st): pts(0).y = CLng(ay + hh)
            pts(1).x = CLng(ax + st): pts(1).y = CLng(ay + hh)
            pts(2).x = CLng(ax + st): pts(2).y = CLng(ay - hh * 0.12)
            pts(3).x = CLng(ax + hw): pts(3).y = CLng(ay - hh * 0.12)
            pts(4).x = CLng(ax):      pts(4).y = CLng(ay - hh)
            pts(5).x = CLng(ax - hw): pts(5).y = CLng(ay - hh * 0.12)
            pts(6).x = CLng(ax - st): pts(6).y = CLng(ay - hh * 0.12)
    End Select
    DrawFilledPoly hdc, pts, 7, col, -1, 0
End Sub

Private Sub DrawSymbolPreview(ByVal hdc As LongPtr, ByVal sym As String, _
                              ByVal cx As Double, ByVal cy As Double, ByVal sw As Double, ByVal sh As Double, _
                              ByVal bgCol As Long, ByVal fgCol As Long, Optional ByVal hasLeg As Boolean = False)
    Dim s As Double
    s = IIf(sw < sh, sw, sh)
    Dim symL As String
    symL = LCase$(Trim$(sym))
    Dim colRed As Long, colGrn As Long, colYel As Long, colBlk As Long, colWht As Long
    colRed = RGB(193, 18, 31)
    colGrn = RGB(0, 107, 84)
    colYel = RGB(255, 205, 0)
    colBlk = RGB(17, 17, 17)
    colWht = RGB(255, 255, 255)
    Dim cyTop As Double
    cyTop = IIf(hasLeg, cy - sh * 0.14, cy)

    Select Case symL
        Case "deer", "flagger", "workers", "ped", "pedestrian", "school_ped", "school"
            Dim silKey As String
            silKey = symL
            If symL = "ped" Then silKey = "pedestrian"
            If symL = "school_ped" Then silKey = "school"
            DrawFhwaSilhouetteGdi hdc, silKey, cx, cy, s * 0.88, fgCol, bgCol

        Case "ev_charging"
            Dim evS As Double: evS = s * 0.62
            DrawRectGdi hdc, cx - evS * 0.10, cyTop, evS * 0.44, evS * 0.62, fgCol
            DrawRectGdi hdc, cx - evS * 0.10, cyTop + evS * 0.34, evS * 0.56, evS * 0.10, fgCol
            DrawRectGdi hdc, cx - evS * 0.10, cyTop - evS * 0.15, evS * 0.28, evS * 0.18, bgCol
            DrawThickLine hdc, CLng(cx - evS * 0.06), CLng(cyTop - evS * 0.01), CLng(cx - evS * 0.16), CLng(cyTop + evS * 0.09), bgCol, CLng(evS * 0.07)
            DrawThickLine hdc, CLng(cx - evS * 0.16), CLng(cyTop + evS * 0.09), CLng(cx - evS * 0.04), CLng(cyTop + evS * 0.09), bgCol, CLng(evS * 0.07)
            DrawThickLine hdc, CLng(cx - evS * 0.04), CLng(cyTop + evS * 0.09), CLng(cx - evS * 0.14), CLng(cyTop + evS * 0.21), bgCol, CLng(evS * 0.07)
            DrawThickLine hdc, CLng(cx + evS * 0.12), CLng(cyTop + evS * 0.06), CLng(cx + evS * 0.30), CLng(cyTop + evS * 0.18), fgCol, CLng(evS * 0.06)
            DrawThickLine hdc, CLng(cx + evS * 0.30), CLng(cyTop + evS * 0.18), CLng(cx + evS * 0.32), CLng(cyTop - evS * 0.08), fgCol, CLng(evS * 0.06)
            DrawRectGdi hdc, cx + evS * 0.32, cyTop - evS * 0.15, evS * 0.14, evS * 0.14, fgCol
            DrawThickLine hdc, CLng(cx + evS * 0.29), CLng(cyTop - evS * 0.22), CLng(cx + evS * 0.29), CLng(cyTop - evS * 0.30), fgCol, CLng(evS * 0.04)
            DrawThickLine hdc, CLng(cx + evS * 0.35), CLng(cyTop - evS * 0.22), CLng(cx + evS * 0.35), CLng(cyTop - evS * 0.30), fgCol, CLng(evS * 0.04)

        Case "no_phone"
            Dim npR As Double: npR = s * 0.26
            DrawRectGdi hdc, cx, cyTop, npR * 0.72, npR * 1.18, colBlk
            DrawRectGdi hdc, cx, cyTop - npR * 0.06, npR * 0.54, npR * 0.80, colWht
            DrawFilledCircle hdc, CLng(cx), CLng(cyTop), CLng(npR), -1, colRed, CLng(npR * 0.22)
            DrawThickLine hdc, CLng(cx - npR * 0.68), CLng(cyTop - npR * 0.68), CLng(cx + npR * 0.68), CLng(cyTop + npR * 0.68), colRed, CLng(npR * 0.20)

        Case "bike", "bike_lane_control"
            Dim bkS As Double: bkS = IIf(hasLeg, s * 0.44, s * 0.52)
            Dim bkY As Double: bkY = IIf(hasLeg, cy - sh * 0.12, cy)
            DrawFilledCircle hdc, CLng(cx - bkS * 0.32), CLng(bkY + bkS * 0.14), CLng(bkS * 0.19), -1, fgCol, CLng(bkS * 0.07)
            DrawFilledCircle hdc, CLng(cx + bkS * 0.32), CLng(bkY + bkS * 0.14), CLng(bkS * 0.19), -1, fgCol, CLng(bkS * 0.07)
            DrawThickLine hdc, CLng(cx - bkS * 0.32), CLng(bkY + bkS * 0.14), CLng(cx - bkS * 0.04), CLng(bkY + bkS * 0.14), fgCol, CLng(bkS * 0.06)
            DrawThickLine hdc, CLng(cx - bkS * 0.32), CLng(bkY + bkS * 0.14), CLng(cx - bkS * 0.12), CLng(bkY - bkS * 0.14), fgCol, CLng(bkS * 0.06)
            DrawThickLine hdc, CLng(cx - bkS * 0.12), CLng(bkY - bkS * 0.14), CLng(cx + bkS * 0.18), CLng(bkY - bkS * 0.14), fgCol, CLng(bkS * 0.06)
            DrawThickLine hdc, CLng(cx - bkS * 0.04), CLng(bkY + bkS * 0.14), CLng(cx + bkS * 0.18), CLng(bkY - bkS * 0.14), fgCol, CLng(bkS * 0.06)
            DrawThickLine hdc, CLng(cx + bkS * 0.14), CLng(bkY - bkS * 0.25), CLng(cx + bkS * 0.32), CLng(bkY + bkS * 0.14), fgCol, CLng(bkS * 0.06)
            DrawThickLine hdc, CLng(cx - bkS * 0.20), CLng(bkY - bkS * 0.20), CLng(cx - bkS * 0.04), CLng(bkY - bkS * 0.20), fgCol, CLng(bkS * 0.06)
            DrawThickLine hdc, CLng(cx + bkS * 0.10), CLng(bkY - bkS * 0.25), CLng(cx + bkS * 0.24), CLng(bkY - bkS * 0.25), fgCol, CLng(bkS * 0.06)
            If symL = "bike_lane_control" Then
                DrawArrowGdi hdc, cx, bkY - bkS * 0.34, bkS * 0.20, bkS * 0.24, "up", fgCol
            End If

        Case "bike_passing"
            Dim bpCarXP As Double: bpCarXP = cx - sw * 0.255
            Dim bpCwP As Double: bpCwP = sw * 0.28
            Dim bpChP As Double: bpChP = sh * 0.21
            Dim bpBotP As Double: bpBotP = cy + sh * 0.325
            DrawRectGdi hdc, bpCarXP - bpCwP * 0.35, bpBotP - bpChP * 0.12, bpCwP * 0.18, bpChP * 0.24, fgCol
            DrawRectGdi hdc, bpCarXP + bpCwP * 0.35, bpBotP - bpChP * 0.12, bpCwP * 0.18, bpChP * 0.24, fgCol
            DrawRectGdi hdc, bpCarXP, bpBotP - bpChP * 0.37, bpCwP, bpChP * 0.42, fgCol
            DrawRectGdi hdc, bpCarXP - bpCwP * 0.515, bpBotP - bpChP * 0.575, bpCwP * 0.11, bpChP * 0.09, fgCol
            DrawRectGdi hdc, bpCarXP + bpCwP * 0.515, bpBotP - bpChP * 0.575, bpCwP * 0.11, bpChP * 0.09, fgCol
            Dim bpCabP(0 To 3) As POINTAPI
            bpCabP(0).X = CLng(bpCarXP - bpCwP * 0.42): bpCabP(0).Y = CLng(bpBotP - bpChP * 0.54)
            bpCabP(1).X = CLng(bpCarXP + bpCwP * 0.42): bpCabP(1).Y = CLng(bpBotP - bpChP * 0.54)
            bpCabP(2).X = CLng(bpCarXP + bpCwP * 0.30): bpCabP(2).Y = CLng(bpBotP - bpChP * 1#)
            bpCabP(3).X = CLng(bpCarXP - bpCwP * 0.30): bpCabP(3).Y = CLng(bpBotP - bpChP * 1#)
            DrawFilledPoly hdc, bpCabP, 4, fgCol, -1, 0
            Dim bpWinP(0 To 3) As POINTAPI
            bpWinP(0).X = CLng(bpCarXP - bpCwP * 0.33): bpWinP(0).Y = CLng(bpBotP - bpChP * 0.59)
            bpWinP(1).X = CLng(bpCarXP + bpCwP * 0.33): bpWinP(1).Y = CLng(bpBotP - bpChP * 0.59)
            bpWinP(2).X = CLng(bpCarXP + bpCwP * 0.23): bpWinP(2).Y = CLng(bpBotP - bpChP * 0.91)
            bpWinP(3).X = CLng(bpCarXP - bpCwP * 0.23): bpWinP(3).Y = CLng(bpBotP - bpChP * 0.91)
            DrawFilledPoly hdc, bpWinP, 4, colWht, -1, 0
            DrawRectGdi hdc, bpCarXP - bpCwP * 0.33, bpBotP - bpChP * 0.385, bpCwP * 0.18, bpChP * 0.11, colWht
            DrawRectGdi hdc, bpCarXP + bpCwP * 0.33, bpBotP - bpChP * 0.385, bpCwP * 0.18, bpChP * 0.11, colWht
            DrawRectGdi hdc, bpCarXP, bpBotP - bpChP * 0.36, bpCwP * 0.20, bpChP * 0.10, colWht
            Dim bpMyP As Double: bpMyP = bpBotP - bpChP * 0.46
            Dim bpAxLP As Double: bpAxLP = cx - sw * 0.085
            Dim bpAxRP As Double: bpAxRP = cx + sw * 0.085
            Dim bpAhWP As Double: bpAhWP = sw * 0.055
            Dim bpAhHP As Double: bpAhHP = s * 0.055
            DrawThickLine hdc, CLng(bpAxLP + bpAhWP * 0.75), CLng(bpMyP), CLng(bpAxRP - bpAhWP * 0.75), CLng(bpMyP), fgCol, CLng(IIf(s * 0.032 < 2, 2, s * 0.032))
            Dim bpAlP(0 To 2) As POINTAPI
            bpAlP(0).X = CLng(bpAxLP): bpAlP(0).Y = CLng(bpMyP)
            bpAlP(1).X = CLng(bpAxLP + bpAhWP): bpAlP(1).Y = CLng(bpMyP - bpAhHP)
            bpAlP(2).X = CLng(bpAxLP + bpAhWP): bpAlP(2).Y = CLng(bpMyP + bpAhHP)
            DrawFilledPoly hdc, bpAlP, 3, fgCol, -1, 0
            Dim bpArP(0 To 2) As POINTAPI
            bpArP(0).X = CLng(bpAxRP): bpArP(0).Y = CLng(bpMyP)
            bpArP(1).X = CLng(bpAxRP - bpAhWP): bpArP(1).Y = CLng(bpMyP - bpAhHP)
            bpArP(2).X = CLng(bpAxRP - bpAhWP): bpArP(2).Y = CLng(bpMyP + bpAhHP)
            DrawFilledPoly hdc, bpArP, 3, fgCol, -1, 0
            Dim bpBxP As Double: bpBxP = cx + sw * 0.255
            Dim bpByP As Double: bpByP = bpBotP - bpChP * 0.48
            Dim bpBsP As Double: bpBsP = sw * 0.26
            DrawFilledCircle hdc, CLng(bpBxP - bpBsP * 0.32), CLng(bpByP + bpBsP * 0.14), CLng(bpBsP * 0.19), -1, fgCol, CLng(IIf(bpBsP * 0.07 < 1, 1, bpBsP * 0.07))
            DrawFilledCircle hdc, CLng(bpBxP + bpBsP * 0.32), CLng(bpByP + bpBsP * 0.14), CLng(bpBsP * 0.19), -1, fgCol, CLng(IIf(bpBsP * 0.07 < 1, 1, bpBsP * 0.07))
            DrawThickLine hdc, CLng(bpBxP - bpBsP * 0.32), CLng(bpByP + bpBsP * 0.14), CLng(bpBxP - bpBsP * 0.04), CLng(bpByP + bpBsP * 0.14), fgCol, CLng(IIf(bpBsP * 0.06 < 1, 1, bpBsP * 0.06))
            DrawThickLine hdc, CLng(bpBxP - bpBsP * 0.32), CLng(bpByP + bpBsP * 0.14), CLng(bpBxP - bpBsP * 0.12), CLng(bpByP - bpBsP * 0.14), fgCol, CLng(IIf(bpBsP * 0.06 < 1, 1, bpBsP * 0.06))
            DrawThickLine hdc, CLng(bpBxP - bpBsP * 0.12), CLng(bpByP - bpBsP * 0.14), CLng(bpBxP + bpBsP * 0.18), CLng(bpByP - bpBsP * 0.14), fgCol, CLng(IIf(bpBsP * 0.06 < 1, 1, bpBsP * 0.06))
            DrawThickLine hdc, CLng(bpBxP - bpBsP * 0.04), CLng(bpByP + bpBsP * 0.14), CLng(bpBxP + bpBsP * 0.18), CLng(bpByP - bpBsP * 0.14), fgCol, CLng(IIf(bpBsP * 0.06 < 1, 1, bpBsP * 0.06))
            DrawThickLine hdc, CLng(bpBxP + bpBsP * 0.14), CLng(bpByP - bpBsP * 0.25), CLng(bpBxP + bpBsP * 0.32), CLng(bpByP + bpBsP * 0.14), fgCol, CLng(IIf(bpBsP * 0.06 < 1, 1, bpBsP * 0.06))
            DrawThickLine hdc, CLng(bpBxP - bpBsP * 0.20), CLng(bpByP - bpBsP * 0.20), CLng(bpBxP - bpBsP * 0.04), CLng(bpByP - bpBsP * 0.20), fgCol, CLng(IIf(bpBsP * 0.06 < 1, 1, bpBsP * 0.06))
            DrawThickLine hdc, CLng(bpBxP + bpBsP * 0.10), CLng(bpByP - bpBsP * 0.25), CLng(bpBxP + bpBsP * 0.24), CLng(bpByP - bpBsP * 0.25), fgCol, CLng(IIf(bpBsP * 0.06 < 1, 1, bpBsP * 0.06))

        Case "ped_push_walk", "ped_push_cross"
            Dim ppSyP As Double: ppSyP = cy + sh * 0.08
            Dim ppWxP As Double, ppWhP As Double, ppWtP As Long
            If symL = "ped_push_walk" Then
                ppWxP = cx: ppWhP = sh * 0.26
            Else
                ppWxP = cx - sw * 0.19: ppWhP = sh * 0.22
            End If
            ppWtP = CLng(IIf(ppWhP * 0.095 < 2, 2, ppWhP * 0.095))
            DrawFilledCircle hdc, CLng(ppWxP + ppWhP * 0.02), CLng(ppSyP - ppWhP * 0.36), CLng(IIf(ppWhP * 0.115 < 2, 2, ppWhP * 0.115)), fgCol, -1, 0
            DrawThickLine hdc, CLng(ppWxP), CLng(ppSyP - ppWhP * 0.22), CLng(ppWxP - ppWhP * 0.03), CLng(ppSyP + ppWhP * 0.06), fgCol, ppWtP
            DrawThickLine hdc, CLng(ppWxP - ppWhP * 0.01), CLng(ppSyP - ppWhP * 0.14), CLng(ppWxP + ppWhP * 0.16), CLng(ppSyP - ppWhP * 0.02), fgCol, ppWtP
            DrawThickLine hdc, CLng(ppWxP - ppWhP * 0.01), CLng(ppSyP - ppWhP * 0.14), CLng(ppWxP - ppWhP * 0.17), CLng(ppSyP - ppWhP * 0.01), fgCol, ppWtP
            DrawThickLine hdc, CLng(ppWxP - ppWhP * 0.03), CLng(ppSyP + ppWhP * 0.06), CLng(ppWxP + ppWhP * 0.15), CLng(ppSyP + ppWhP * 0.42), fgCol, ppWtP
            DrawThickLine hdc, CLng(ppWxP - ppWhP * 0.03), CLng(ppSyP + ppWhP * 0.06), CLng(ppWxP - ppWhP * 0.17), CLng(ppSyP + ppWhP * 0.42), fgCol, ppWtP
            If symL = "ped_push_cross" Then
                Dim ppHxP As Double: ppHxP = cx + sw * 0.19
                Dim ppHhP As Double: ppHhP = sh * 0.21
                Dim ppFwP As Double: ppFwP = ppHhP * 0.085
                DrawRectGdi hdc, ppHxP, ppSyP + ppHhP * 0.18, ppHhP * 0.44, ppHhP * 0.42, fgCol
                DrawRectGdi hdc, ppHxP - ppHhP * 0.17, ppSyP - ppHhP * 0.15, ppFwP, ppHhP * 0.38, fgCol
                DrawRectGdi hdc, ppHxP - ppHhP * 0.06, ppSyP - ppHhP * 0.18, ppFwP, ppHhP * 0.44, fgCol
                DrawRectGdi hdc, ppHxP + ppHhP * 0.05, ppSyP - ppHhP * 0.175, ppFwP, ppHhP * 0.43, fgCol
                DrawRectGdi hdc, ppHxP + ppHhP * 0.16, ppSyP - ppHhP * 0.135, ppFwP, ppHhP * 0.35, fgCol
                DrawRectGdi hdc, ppHxP - ppHhP * 0.27, ppSyP + ppHhP * 0.12, ppHhP * 0.14, ppHhP * 0.22, fgCol
            End If
            Dim ppAyP As Double: ppAyP = cy + sh * 0.33
            Dim ppAxLP As Double: ppAxLP = cx - sw * 0.25
            Dim ppAxRP As Double: ppAxRP = cx + sw * 0.25
            Dim ppAhWP As Double: ppAhWP = sw * 0.15
            Dim ppAhHP As Double: ppAhHP = sh * 0.06
            DrawThickLine hdc, CLng(ppAxLP), CLng(ppAyP), CLng(ppAxRP - ppAhWP * 0.75), CLng(ppAyP), fgCol, CLng(IIf(sh * 0.032 < 2, 2, sh * 0.032))
            Dim ppArP(0 To 2) As POINTAPI
            ppArP(0).X = CLng(ppAxRP): ppArP(0).Y = CLng(ppAyP)
            ppArP(1).X = CLng(ppAxRP - ppAhWP): ppArP(1).Y = CLng(ppAyP - ppAhHP)
            ppArP(2).X = CLng(ppAxRP - ppAhWP): ppArP(2).Y = CLng(ppAyP + ppAhHP)
            DrawFilledPoly hdc, ppArP, 3, fgCol, -1, 0

        Case "one_way_left", "one_way_right"
            Dim d As Double
            d = IIf(symL = "one_way_left", -1#, 1#)
            Dim ap(0 To 6) As POINTAPI
            ap(0).x = CLng(cx + d * sw * 0.44): ap(0).y = CLng(cy)
            ap(1).x = CLng(cx + d * sw * 0.08): ap(1).y = CLng(cy - sh * 0.38)
            ap(2).x = CLng(cx + d * sw * 0.08): ap(2).y = CLng(cy - sh * 0.24)
            ap(3).x = CLng(cx - d * sw * 0.44): ap(3).y = CLng(cy - sh * 0.24)
            ap(4).x = CLng(cx - d * sw * 0.44): ap(4).y = CLng(cy + sh * 0.24)
            ap(5).x = CLng(cx + d * sw * 0.08): ap(5).y = CLng(cy + sh * 0.24)
            ap(6).x = CLng(cx + d * sw * 0.08): ap(6).y = CLng(cy + sh * 0.38)
            DrawFilledPoly hdc, ap, 7, colWht, -1, 0
            Dim txOff As Long
            txOff = CLng(-d * sw * 0.12)
            DrawCenteredTextBox hdc, "ONE WAY", CLng(cx + txOff - sw * 0.32), CLng(cy - sh * 0.22), _
                                CLng(cx + txOff + sw * 0.32), CLng(cy + sh * 0.22), colBlk, CLng(sh * 0.32)

        Case "do_not_enter"
            Dim dneRP As Double: dneRP = IIf(sw < sh, sw, sh) * 0.465
            DrawFilledCircle hdc, CLng(cx), CLng(cy), CLng(dneRP), colRed, -1, 0
            DrawRectGdi hdc, cx, cy, dneRP * 1.52, dneRP * 0.31, colWht
            DrawCenteredTextBox hdc, "DO NOT", CLng(cx - dneRP * 0.72), CLng(cy - dneRP * 0.74), CLng(cx + dneRP * 0.72), CLng(cy - dneRP * 0.20), colWht, CLng(dneRP * 0.28)
            DrawCenteredTextBox hdc, "ENTER", CLng(cx - dneRP * 0.72), CLng(cy + dneRP * 0.20), CLng(cx + dneRP * 0.72), CLng(cy + dneRP * 0.74), colWht, CLng(dneRP * 0.28)

        Case "rr", "rr_circle"
            DrawThickLine hdc, CLng(cx - s * 0.3), CLng(cy - s * 0.3), CLng(cx + s * 0.3), CLng(cy + s * 0.3), fgCol, CLng(s * 0.08)
            DrawThickLine hdc, CLng(cx - s * 0.3), CLng(cy + s * 0.3), CLng(cx + s * 0.3), CLng(cy - s * 0.3), fgCol, CLng(s * 0.08)
            DrawCenteredTextBox hdc, "R", CLng(cx - s * 0.42), CLng(cy - s * 0.15), CLng(cx - s * 0.10), CLng(cy + s * 0.15), fgCol, CLng(s * 0.24)
            DrawCenteredTextBox hdc, "R", CLng(cx + s * 0.10), CLng(cy - s * 0.15), CLng(cx + s * 0.42), CLng(cy + s * 0.15), fgCol, CLng(s * 0.24)

        Case "chevron"
            Dim ch(0 To 5) As POINTAPI
            ch(0).x = CLng(cx - sw * 0.26): ch(0).y = CLng(cy - sh * 0.38)
            ch(1).x = CLng(cx + sw * 0.02): ch(1).y = CLng(cy - sh * 0.38)
            ch(2).x = CLng(cx + sw * 0.32): ch(2).y = CLng(cy)
            ch(3).x = CLng(cx + sw * 0.02): ch(3).y = CLng(cy + sh * 0.38)
            ch(4).x = CLng(cx - sw * 0.26): ch(4).y = CLng(cy + sh * 0.38)
            ch(5).x = CLng(cx + sw * 0.04): ch(5).y = CLng(cy)
            DrawFilledPoly hdc, ch, 6, fgCol, -1, 0

        Case "stop_ahead"
            Dim so(0 To 7) As POINTAPI, sr As Double, sc2 As Double
            sr = s * 0.17: sc2 = sr * 0.4142
            so(0).x = CLng(cx - sc2): so(0).y = CLng(cy + s * 0.10 - sr)
            so(1).x = CLng(cx + sc2): so(1).y = CLng(cy + s * 0.10 - sr)
            so(2).x = CLng(cx + sr):  so(2).y = CLng(cy + s * 0.10 - sc2)
            so(3).x = CLng(cx + sr):  so(3).y = CLng(cy + s * 0.10 + sc2)
            so(4).x = CLng(cx + sc2): so(4).y = CLng(cy + s * 0.10 + sr)
            so(5).x = CLng(cx - sc2): so(5).y = CLng(cy + s * 0.10 + sr)
            so(6).x = CLng(cx - sr):  so(6).y = CLng(cy + s * 0.10 + sc2)
            so(7).x = CLng(cx - sr):  so(7).y = CLng(cy + s * 0.10 - sc2)
            DrawFilledPoly hdc, so, 8, colRed, colWht, 2
            DrawArrowGdi hdc, cx, cy - s * 0.22, s * 0.18, s * 0.24, "up", colBlk

        Case "yield_ahead"
            Dim yt(0 To 2) As POINTAPI
            yt(0).x = CLng(cx - s * 0.18): yt(0).y = CLng(cy - s * 0.02)
            yt(1).x = CLng(cx + s * 0.18): yt(1).y = CLng(cy - s * 0.02)
            yt(2).x = CLng(cx):            yt(2).y = CLng(cy + s * 0.26)
            DrawFilledPoly hdc, yt, 3, colRed, -1, 0
            yt(0).x = CLng(cx - s * 0.10): yt(0).y = CLng(cy + s * 0.03)
            yt(1).x = CLng(cx + s * 0.10): yt(1).y = CLng(cy + s * 0.03)
            yt(2).x = CLng(cx):            yt(2).y = CLng(cy + s * 0.18)
            DrawFilledPoly hdc, yt, 3, colWht, -1, 0
            DrawArrowGdi hdc, cx, cy - s * 0.22, s * 0.18, s * 0.24, "up", colBlk

        Case "signal"
            DrawRectGdi hdc, cx, cy, s * 0.26, s * 0.60, colBlk
            DrawFilledCircle hdc, CLng(cx), CLng(cy - s * 0.18), CLng(s * 0.08), RGB(220, 38, 38), -1, 0
            DrawFilledCircle hdc, CLng(cx), CLng(cy), CLng(s * 0.08), RGB(250, 204, 21), -1, 0
            DrawFilledCircle hdc, CLng(cx), CLng(cy + s * 0.18), CLng(s * 0.08), RGB(22, 163, 74), -1, 0

        Case "hill", "truck"
            Dim trY As Double: trY = IIf(hasLeg, cyTop, cy)
            DrawRectGdi hdc, cx - s * 0.08, trY - s * 0.04, s * 0.34, s * 0.20, fgCol
            DrawRectGdi hdc, cx + s * 0.17, trY, s * 0.15, s * 0.14, fgCol
            DrawFilledCircle hdc, CLng(cx - s * 0.16), CLng(trY + s * 0.10), CLng(s * 0.065), fgCol, -1, 0
            DrawFilledCircle hdc, CLng(cx + s * 0.15), CLng(trY + s * 0.10), CLng(s * 0.065), fgCol, -1, 0

        Case "truck_green"
            DrawFilledCircle hdc, CLng(cx), CLng(cy), CLng(s * 0.36), -1, colGrn, CLng(s * 0.08)
            DrawRectGdi hdc, cx - s * 0.06, cy - s * 0.02, s * 0.28, s * 0.16, colBlk
            DrawRectGdi hdc, cx + s * 0.14, cy + s * 0.01, s * 0.12, s * 0.11, colBlk
            DrawFilledCircle hdc, CLng(cx - s * 0.14), CLng(cy + s * 0.09), CLng(s * 0.05), colBlk, -1, 0
            DrawFilledCircle hdc, CLng(cx + s * 0.12), CLng(cy + s * 0.09), CLng(s * 0.05), colBlk, -1, 0

        Case "no_left", "no_right", "no_u", "no_u_left", "no_trucks", "no_parking", "no_parking_top", "hm_no", "no_bike", "no_ped"
            ' Draw underlying black symbol FIRST so red prohibition ring & slash overlay cleanly
            If symL = "no_parking_top" Then
                Dim nptPcy As Double: nptPcy = cy - sh * 0.17
                Dim nptPr As Double: nptPr = s * 0.30
                DrawFilledCircle hdc, CLng(cx), CLng(nptPcy), CLng(nptPr), -1, colRed, CLng(nptPr * 0.24)
                DrawThickLine hdc, CLng(cx - nptPr * 0.68), CLng(nptPcy - nptPr * 0.68), CLng(cx + nptPr * 0.68), CLng(nptPcy + nptPr * 0.68), colRed, CLng(nptPr * 0.22)
                Exit Sub
            End If
            If symL = "no_left" Or symL = "no_right" Then
                Dim dirX As Double: dirX = IIf(symL = "no_left", -1#, 1#)
                DrawThickLine hdc, CLng(cx - dirX * s * 0.06), CLng(cy + s * 0.21), CLng(cx - dirX * s * 0.06), CLng(cy - s * 0.06), colBlk, CLng(s * 0.07)
                DrawArrowGdi hdc, cx + dirX * s * 0.08, cy - s * 0.06, s * 0.28, s * 0.20, IIf(dirX > 0, "right", "left"), colBlk
            ElseIf symL = "no_u" Then
                DrawThickLine hdc, CLng(cx + s * 0.11), CLng(cy + s * 0.20), CLng(cx + s * 0.11), CLng(cy - s * 0.12), colBlk, CLng(s * 0.07)
                DrawThickLine hdc, CLng(cx + s * 0.11), CLng(cy - s * 0.12), CLng(cx - s * 0.11), CLng(cy - s * 0.12), colBlk, CLng(s * 0.07)
                DrawArrowGdi hdc, cx - s * 0.11, cy + s * 0.04, s * 0.18, s * 0.30, "down", colBlk
            ElseIf symL = "no_u_left" Then
                DrawThickLine hdc, CLng(cx + s * 0.13), CLng(cy + s * 0.20), CLng(cx + s * 0.13), CLng(cy - s * 0.12), colBlk, CLng(s * 0.065)
                DrawThickLine hdc, CLng(cx + s * 0.13), CLng(cy - s * 0.12), CLng(cx - s * 0.06), CLng(cy - s * 0.12), colBlk, CLng(s * 0.065)
                DrawArrowGdi hdc, cx - s * 0.06, cy + s * 0.04, s * 0.15, s * 0.28, "down", colBlk
                DrawArrowGdi hdc, cx - s * 0.15, cy - s * 0.06, s * 0.22, s * 0.16, "left", colBlk
            ElseIf symL = "no_trucks" Then
                DrawRectGdi hdc, cx - s * 0.07, cy - s * 0.03, s * 0.26, s * 0.16, colBlk
                DrawRectGdi hdc, cx + s * 0.13, cy, s * 0.11, s * 0.11, colBlk
                DrawFilledCircle hdc, CLng(cx - s * 0.13), CLng(cy + s * 0.08), CLng(s * 0.045), colBlk, -1, 0
                DrawFilledCircle hdc, CLng(cx + s * 0.12), CLng(cy + s * 0.08), CLng(s * 0.045), colBlk, -1, 0
            ElseIf symL = "no_bike" Then
                DrawFilledCircle hdc, CLng(cx - s * 0.14), CLng(cy + s * 0.08), CLng(s * 0.09), -1, colBlk, CLng(s * 0.03)
                DrawFilledCircle hdc, CLng(cx + s * 0.14), CLng(cy + s * 0.08), CLng(s * 0.09), -1, colBlk, CLng(s * 0.03)
                DrawThickLine hdc, CLng(cx - s * 0.14), CLng(cy + s * 0.08), CLng(cx - s * 0.02), CLng(cy + s * 0.08), colBlk, CLng(s * 0.03)
                DrawThickLine hdc, CLng(cx - s * 0.14), CLng(cy + s * 0.08), CLng(cx - s * 0.05), CLng(cy - s * 0.07), colBlk, CLng(s * 0.03)
                DrawThickLine hdc, CLng(cx - s * 0.05), CLng(cy - s * 0.07), CLng(cx + s * 0.09), CLng(cy - s * 0.07), colBlk, CLng(s * 0.03)
                DrawThickLine hdc, CLng(cx - s * 0.02), CLng(cy + s * 0.08), CLng(cx + s * 0.09), CLng(cy - s * 0.07), colBlk, CLng(s * 0.03)
                DrawThickLine hdc, CLng(cx + s * 0.07), CLng(cy - s * 0.12), CLng(cx + s * 0.14), CLng(cy + s * 0.08), colBlk, CLng(s * 0.03)
            ElseIf symL = "no_ped" Then
                DrawFhwaSilhouetteGdi hdc, "pedestrian", cx, cy, s * 0.68, colBlk, bgCol
            End If
            DrawFilledCircle hdc, CLng(cx), CLng(cy), CLng(s * 0.35), -1, colRed, CLng(s * 0.08)
            DrawThickLine hdc, CLng(cx - s * 0.24), CLng(cy - s * 0.24), CLng(cx + s * 0.24), CLng(cy + s * 0.24), colRed, CLng(s * 0.075)

        Case "hm_green"
            DrawFilledCircle hdc, CLng(cx), CLng(cy), CLng(s * 0.36), -1, colGrn, CLng(s * 0.08)

        Case "roundabout"
            ' MUTCD W2-6 3 counter-clockwise circular arrows
            Dim rrP As Double, bDegP As Long, a1P As Double, aMidP As Double, a2P As Double
            rrP = s * 0.20
            For bDegP = 20 To 260 Step 120
                a1P = bDegP * 3.14159265358979 / 180#
                aMidP = (bDegP + 42) * 3.14159265358979 / 180#
                a2P = (bDegP + 82) * 3.14159265358979 / 180#
                DrawThickLine hdc, CLng(cx + rrP * Cos(a1P)), CLng(cy - rrP * Sin(a1P)), CLng(cx + rrP * Cos(aMidP)), CLng(cy - rrP * Sin(aMidP)), fgCol, CLng(s * 0.055)
                DrawThickLine hdc, CLng(cx + rrP * Cos(aMidP)), CLng(cy - rrP * Sin(aMidP)), CLng(cx + rrP * Cos(a2P)), CLng(cy - rrP * Sin(a2P)), fgCol, CLng(s * 0.055)
                Dim rTipP As Double: rTipP = (bDegP + 96) * 3.14159265358979 / 180#
                Dim rBaseP As Double: rBaseP = (bDegP + 72) * 3.14159265358979 / 180#
                Dim rap(0 To 2) As POINTAPI
                rap(0).x = CLng(cx + rrP * Cos(rTipP)): rap(0).y = CLng(cy - rrP * Sin(rTipP))
                rap(1).x = CLng(cx + (rrP * 1.38) * Cos(rBaseP)): rap(1).y = CLng(cy - (rrP * 1.38) * Sin(rBaseP))
                rap(2).x = CLng(cx + (rrP * 0.62) * Cos(rBaseP)): rap(2).y = CLng(cy - (rrP * 0.62) * Sin(rBaseP))
                DrawFilledPoly hdc, rap, 3, fgCol, -1, 0
            Next bDegP

        Case "cross_road", "crossroad"
            DrawBarGdi hdc, cx, cy - s * 0.32, cx, cy + s * 0.32, s * 0.11, fgCol
            DrawBarGdi hdc, cx - s * 0.32, cy, cx + s * 0.32, cy, s * 0.11, fgCol

        Case "t_intersection", "t_inter"
            ' Official MUTCD W2-4: top bar & stem kept well inside diamond border (matches DGN drawing)
            DrawBarGdi hdc, cx - s * 0.21, cy - s * 0.10, cx + s * 0.21, cy - s * 0.10, s * 0.10, fgCol
            DrawBarGdi hdc, cx, cy - s * 0.10, cx, cy + s * 0.25, s * 0.10, fgCol

        Case "y_intersection"
            ' Official MUTCD W2-5: stem + symmetric 45-deg branches kept well inside diamond border (matches DGN drawing)
            DrawBarGdi hdc, cx, cy + s * 0.26, cx, cy + s * 0.01, s * 0.10, fgCol
            DrawBarGdi hdc, cx, cy + s * 0.01, cx - s * 0.165, cy - s * 0.165, s * 0.095, fgCol
            DrawBarGdi hdc, cx, cy + s * 0.01, cx + s * 0.165, cy - s * 0.165, s * 0.095, fgCol
            DrawFilledCircle hdc, CLng(cx), CLng(cy + s * 0.01), CLng(s * 0.052), fgCol, -1, 0

        Case "side_road"
            DrawBarGdi hdc, cx - s * 0.06, cy - s * 0.24, cx - s * 0.06, cy + s * 0.24, s * 0.095, fgCol
            DrawBarGdi hdc, cx - s * 0.06, cy, cx + s * 0.23, cy, s * 0.095, fgCol

        Case "side_road_acute"
            DrawBarGdi hdc, cx - s * 0.07, cy - s * 0.24, cx - s * 0.07, cy + s * 0.24, s * 0.095, fgCol
            DrawBarGdi hdc, cx - s * 0.07, cy + s * 0.04, cx + s * 0.17, cy - s * 0.15, s * 0.095, fgCol

        Case "arrow_right"
            DrawArrowGdi hdc, cx, IIf(hasLeg, cy + sh * 0.14, cy), sw * 0.62, s * 0.34, "right", fgCol
        Case "arrow_left"
            DrawArrowGdi hdc, cx, IIf(hasLeg, cy + sh * 0.14, cy), sw * 0.62, s * 0.34, "left", fgCol
        Case "arrow_up"
            DrawArrowGdi hdc, cx, IIf(hasLeg, cyTop, cy), s * 0.34, sh * 0.56, "up", fgCol
        Case "arrow_down"
            DrawArrowGdi hdc, cx, cy, s * 0.34, sh * 0.56, "down", fgCol

        Case "arrow_diag_up", "arrow_diag_down"
            Dim dRad As Double: dRad = IIf(symL = "arrow_diag_up", -45#, 135#) * 3.14159265358979 / 180#
            Dim dLen As Double: dLen = IIf(hasLeg, s * 0.48, s * 0.72)
            Dim dWid As Double: dWid = IIf(hasLeg, s * 0.32, s * 0.44)
            Dim yB As Double: yB = IIf(hasLeg, cy + sh * 0.19, cy)
            Dim dhw As Double, dhh As Double, dst As Double, dca As Double, dsa As Double, di As Long
            dhw = dLen * 0.5: dhh = dWid * 0.5: dst = dhh * 0.34
            dca = Cos(dRad): dsa = Sin(dRad)
            Dim dbx(0 To 6) As Double, dby(0 To 6) As Double
            dbx(0) = -dhw:       dby(0) = -dst
            dbx(1) = dhw * 0.12: dby(1) = -dst
            dbx(2) = dhw * 0.12: dby(2) = -dhh
            dbx(3) = dhw:        dby(3) = 0#
            dbx(4) = dhw * 0.12: dby(4) = dhh
            dbx(5) = dhw * 0.12: dby(5) = dst
            dbx(6) = -dhw:       dby(6) = dst
            Dim dPts(0 To 6) As POINTAPI
            For di = 0 To 6
                dPts(di).x = CLng(cx + dbx(di) * dca - dby(di) * dsa)
                dPts(di).y = CLng(yB + dbx(di) * dsa + dby(di) * dca)
            Next di
            DrawFilledPoly hdc, dPts, 7, fgCol, -1, 0

        Case "arrow_adv_diag"
            Dim adY0 As Double: adY0 = IIf(hasLeg, cy + sh * 0.36, cy + s * 0.28)
            Dim adYb As Double: adYb = IIf(hasLeg, cy + sh * 0.19, cy + s * 0.06)
            Dim adX0 As Double: adX0 = cx - s * 0.10
            Dim adW As Double: adW = s * 0.095
            DrawBarGdi hdc, adX0, adY0, adX0, adYb, adW, fgCol
            DrawFilledCircle hdc, CLng(adX0), CLng(adYb), CLng(adW * 0.5), fgCol, -1, 0
            DrawBarGdi hdc, adX0, adYb, adX0 + s * 0.14, adYb - s * 0.14, adW, fgCol
            Dim adHW As Double: adHW = s * 0.115 * 0.70710678
            Dim adBaseX As Double: adBaseX = adX0 + s * 0.11
            Dim adBaseY As Double: adBaseY = adYb - s * 0.11
            Dim adPts(0 To 2) As POINTAPI
            adPts(0).x = CLng(adX0 + s * 0.22): adPts(0).y = CLng(adYb - s * 0.22)
            adPts(1).x = CLng(adBaseX - adHW):  adPts(1).y = CLng(adBaseY - adHW)
            adPts(2).x = CLng(adBaseX + adHW):  adPts(2).y = CLng(adBaseY + adHW)
            DrawFilledPoly hdc, adPts, 3, fgCol, -1, 0

        Case "double_arrow_horiz"
            Dim dahY As Double: dahY = IIf(hasLeg, cy + sh * 0.19, cy)
            Dim dahH As Double: dahH = IIf(hasLeg, sh * 0.30, s * 0.34)
            DrawArrowGdi hdc, cx - sw * 0.19, dahY, sw * 0.38, dahH, "left", fgCol
            DrawArrowGdi hdc, cx + sw * 0.19, dahY, sw * 0.38, dahH, "right", fgCol

        Case "double_arrow"
            Dim daSgn As Long, daSg As Double
            Dim daH(0 To 2) As POINTAPI
            For daSgn = -1 To 1 Step 2
                daSg = CDbl(daSgn)
                DrawBarGdi hdc, cx + daSg * s * 0.03, cy - s * 0.13, cx + daSg * s * 0.145, cy + s * 0.07, s * 0.072, fgCol
                daH(0).x = CLng(cx + daSg * s * 0.205): daH(0).y = CLng(cy + s * 0.165)
                daH(1).x = CLng(cx + daSg * s * 0.065): daH(1).y = CLng(cy + s * 0.135)
                daH(2).x = CLng(cx + daSg * s * 0.215): daH(2).y = CLng(cy + s * 0.025)
                DrawFilledPoly hdc, daH, 3, fgCol, -1, 0
            Next daSgn

        Case "turn_left", "turn_right"
            Dim td As Double: td = IIf(InStr(1, symL, "right") > 0, 1#, -1#)
            Dim ty As Double: ty = IIf(hasLeg, cy + sh * 0.14, cy)
            DrawThickLine hdc, CLng(cx - td * s * 0.08), CLng(ty + s * 0.22), CLng(cx - td * s * 0.08), CLng(ty - s * 0.06), fgCol, CLng(s * 0.09)
            DrawArrowGdi hdc, cx + td * s * 0.08, ty - s * 0.06, s * 0.36, s * 0.24, IIf(td > 0, "right", "left"), fgCol

        Case "curve_left", "curve_right"
            Dim cvd As Double: cvd = IIf(symL = "curve_right", 1#, -1#)
            DrawThickLine hdc, CLng(cx - cvd * s * 0.10), CLng(cy + s * 0.25), CLng(cx - cvd * s * 0.10), CLng(cy + s * 0.04), fgCol, CLng(s * 0.09)
            DrawThickLine hdc, CLng(cx - cvd * s * 0.10), CLng(cy + s * 0.04), CLng(cx + cvd * s * 0.08), CLng(cy - s * 0.14), fgCol, CLng(s * 0.09)
            Dim cvp(0 To 2) As POINTAPI
            cvp(0).x = CLng(cx + cvd * s * 0.22): cvp(0).y = CLng(cy - s * 0.24)
            cvp(1).x = CLng(cx + cvd * s * 0.01): cvp(1).y = CLng(cy - s * 0.22)
            cvp(2).x = CLng(cx + cvd * s * 0.16): cvp(2).y = CLng(cy - s * 0.05)
            DrawFilledPoly hdc, cvp, 3, fgCol, -1, 0

        Case "reverse_curve_left", "reverse_curve_right"
            Dim rd2 As Double: rd2 = IIf(symL = "reverse_curve_right", 1#, -1#)
            DrawThickLine hdc, CLng(cx - rd2 * s * 0.12), CLng(cy + s * 0.26), CLng(cx - rd2 * s * 0.12), CLng(cy + s * 0.04), fgCol, CLng(s * 0.08)
            DrawThickLine hdc, CLng(cx - rd2 * s * 0.12), CLng(cy + s * 0.04), CLng(cx + rd2 * s * 0.12), CLng(cy - s * 0.08), fgCol, CLng(s * 0.08)
            DrawArrowGdi hdc, cx + rd2 * s * 0.12, cy - s * 0.18, s * 0.20, s * 0.24, "up", fgCol

        Case "merge_right"
            DrawArrowGdi hdc, cx - s * 0.06, cy, s * 0.18, s * 0.48, "up", fgCol
            DrawThickLine hdc, CLng(cx + s * 0.16), CLng(cy + s * 0.17), CLng(cx - s * 0.05), CLng(cy - s * 0.04), fgCol, CLng(s * 0.068)

        Case "added_lane"
            DrawArrowGdi hdc, cx - s * 0.12, cy, s * 0.15, s * 0.46, "up", fgCol
            DrawThickLine hdc, CLng(cx), CLng(cy + s * 0.21), CLng(cx), CLng(cy + s * 0.03), fgCol, CLng(s * 0.028)
            DrawRectGdi hdc, cx, cy - s * 0.05, s * 0.028, s * 0.06, fgCol
            DrawRectGdi hdc, cx, cy - s * 0.15, s * 0.028, s * 0.06, fgCol
            DrawThickLine hdc, CLng(cx + s * 0.18), CLng(cy + s * 0.16), CLng(cx + s * 0.11), CLng(cy + s * 0.03), fgCol, CLng(s * 0.058)
            DrawArrowGdi hdc, cx + s * 0.11, cy - s * 0.08, s * 0.14, s * 0.30, "up", fgCol

        Case "lane_ends"
            DrawThickLine hdc, CLng(cx - s * 0.13), CLng(cy + s * 0.21), CLng(cx - s * 0.13), CLng(cy - s * 0.21), fgCol, CLng(s * 0.062)
            DrawThickLine hdc, CLng(cx + s * 0.14), CLng(cy + s * 0.21), CLng(cx + s * 0.14), CLng(cy + s * 0.03), fgCol, CLng(s * 0.062)
            DrawThickLine hdc, CLng(cx + s * 0.14), CLng(cy + s * 0.03), CLng(cx + s * 0.05), CLng(cy - s * 0.08), fgCol, CLng(s * 0.062)
            DrawThickLine hdc, CLng(cx + s * 0.05), CLng(cy - s * 0.08), CLng(cx + s * 0.05), CLng(cy - s * 0.21), fgCol, CLng(s * 0.062)
            DrawRectGdi hdc, cx + s * 0.005, cy + s * 0.17, s * 0.032, s * 0.052, fgCol
            DrawRectGdi hdc, cx + s * 0.005, cy + s * 0.09, s * 0.032, s * 0.052, fgCol
            DrawRectGdi hdc, cx + s * 0.005, cy + s * 0.01, s * 0.032, s * 0.052, fgCol

        Case "dual_merge_center"
            ' Official MUTCD 11th Ed. W4-8 (Section 2C.48, Figure 2C-11): Single-Lane Transition
            Dim w48L(0 To 7) As POINTAPI, w48R(0 To 7) As POINTAPI
            w48L(0).x = CLng(cx - s * 0.21): w48L(0).y = CLng(cy + s * 0.22)
            w48L(1).x = CLng(cx - s * 0.13): w48L(1).y = CLng(cy + s * 0.22)
            w48L(2).x = CLng(cx - s * 0.13): w48L(2).y = CLng(cy - s * 0.02)
            w48L(3).x = CLng(cx - s * 0.05): w48L(3).y = CLng(cy - s * 0.10)
            w48L(4).x = CLng(cx - s * 0.05): w48L(4).y = CLng(cy - s * 0.26)
            w48L(5).x = CLng(cx - s * 0.13): w48L(5).y = CLng(cy - s * 0.26)
            w48L(6).x = CLng(cx - s * 0.13): w48L(6).y = CLng(cy - s * 0.13)
            w48L(7).x = CLng(cx - s * 0.21): w48L(7).y = CLng(cy - s * 0.05)
            DrawFilledPoly hdc, w48L, 8, fgCol, -1, 0
            Dim k48 As Long
            For k48 = 0 To 7
                w48R(k48).x = CLng(2# * cx - w48L(k48).x)
                w48R(k48).y = w48L(k48).y
            Next k48
            DrawFilledPoly hdc, w48R, 8, fgCol, -1, 0
            DrawRectGdi hdc, cx, cy + s * 0.19, s * 0.036, s * 0.06, fgCol
            DrawRectGdi hdc, cx, cy + s * 0.10, s * 0.036, s * 0.06, fgCol
            DrawRectGdi hdc, cx, cy + s * 0.01, s * 0.036, s * 0.06, fgCol

        Case "divided_hwy", "divided_hwy_ends"
            Dim dhStartP As Boolean: dhStartP = (symL = "divided_hwy")
            Dim dhRwP As Double: dhRwP = s * 0.06
            Dim dhYFlatP As Double, dhYNcP As Double
            Dim dhPierP(0 To 14) As POINTAPI
            Dim dhKP As Long, dhAngP As Double
            If dhStartP Then
                dhYFlatP = cy - s * 0.30: dhYNcP = cy - s * 0.13
                dhPierP(0).X = CLng(cx - dhRwP): dhPierP(0).Y = CLng(dhYFlatP)
                dhPierP(1).X = CLng(cx + dhRwP): dhPierP(1).Y = CLng(dhYFlatP)
                dhPierP(2).X = CLng(cx + dhRwP): dhPierP(2).Y = CLng(dhYNcP)
                For dhKP = 1 To 12
                    dhAngP = 3.14159265358979 * (CDbl(dhKP) / 12#)
                    dhPierP(2 + dhKP).X = CLng(cx + dhRwP * Cos(dhAngP))
                    dhPierP(2 + dhKP).Y = CLng(dhYNcP + dhRwP * Sin(dhAngP))
                Next dhKP
            Else
                dhYFlatP = cy + s * 0.30: dhYNcP = cy + s * 0.13
                dhPierP(0).X = CLng(cx + dhRwP): dhPierP(0).Y = CLng(dhYFlatP)
                dhPierP(1).X = CLng(cx - dhRwP): dhPierP(1).Y = CLng(dhYFlatP)
                dhPierP(2).X = CLng(cx - dhRwP): dhPierP(2).Y = CLng(dhYNcP)
                For dhKP = 1 To 12
                    dhAngP = 3.14159265358979 + 3.14159265358979 * (CDbl(dhKP) / 12#)
                    dhPierP(2 + dhKP).X = CLng(cx + dhRwP * Cos(dhAngP))
                    dhPierP(2 + dhKP).Y = CLng(dhYNcP + dhRwP * Sin(dhAngP))
                Next dhKP
            End If
            DrawFilledPoly hdc, dhPierP, 15, fgCol, -1, 0

            Dim dhXwP As Double: dhXwP = s * 0.175
            Dim dhXnP As Double: dhXnP = s * 0.095
            Dim dhHwP As Double: dhHwP = s * 0.082
            Dim dhHlP As Double: dhHlP = s * 0.135
            Dim dhWP As Long: dhWP = CLng(s * 0.062): If dhWP < 2 Then dhWP = 2
            Dim dhSideP As Long, dhY0P As Double, dhY1P As Double, dhDyP As Double, dhYcP As Double, dhTP As Double, dhXaP As Double
            Dim dhLPts(0 To 16) As POINTAPI, dhAhP(0 To 2) As POINTAPI
            For dhSideP = -1 To 1 Step 2
                If dhSideP = -1 Then
                    dhY0P = IIf(dhStartP, s * 0.25, s * 0.27)
                    dhY1P = IIf(dhStartP, -s * 0.17, -s * 0.165)
                Else
                    dhY0P = IIf(dhStartP, -s * 0.27, -s * 0.25)
                    dhY1P = IIf(dhStartP, s * 0.165, s * 0.17)
                End If
                For dhKP = 0 To 16
                    dhDyP = dhY0P + (dhY1P - dhY0P) * (CDbl(dhKP) / 16#)
                    dhYcP = IIf(dhStartP, dhDyP, -dhDyP)
                    If dhYcP <= -s * 0.08 Then
                        dhXaP = dhXnP
                    ElseIf dhYcP >= s * 0.11 Then
                        dhXaP = dhXwP
                    Else
                        dhTP = (dhYcP - (-s * 0.08)) / (s * 0.19)
                        dhXaP = dhXnP + (dhXwP - dhXnP) * 0.5 * (1# - Cos(3.14159265358979 * dhTP))
                    End If
                    dhLPts(dhKP).X = CLng(cx + dhSideP * dhXaP)
                    dhLPts(dhKP).Y = CLng(cy - dhDyP)
                Next dhKP
                DrawPolylineGdi hdc, dhLPts, 17, fgCol, dhWP
                If dhSideP = -1 Then
                    dhAhP(0).X = dhLPts(16).X: dhAhP(0).Y = CLng(cy - (dhY1P - dhHlP))
                    dhAhP(1).X = CLng(dhLPts(16).X - dhHwP): dhAhP(1).Y = CLng(cy - (dhY1P + s * 0.01))
                    dhAhP(2).X = CLng(dhLPts(16).X + dhHwP): dhAhP(2).Y = CLng(cy - (dhY1P + s * 0.01))
                Else
                    dhAhP(0).X = dhLPts(16).X: dhAhP(0).Y = CLng(cy - (dhY1P + dhHlP))
                    dhAhP(1).X = CLng(dhLPts(16).X - dhHwP): dhAhP(1).Y = CLng(cy - (dhY1P - s * 0.01))
                    dhAhP(2).X = CLng(dhLPts(16).X + dhHwP): dhAhP(2).Y = CLng(cy - (dhY1P - s * 0.01))
                End If
                DrawFilledPoly hdc, dhAhP, 3, fgCol, -1, 0
            Next dhSideP

        Case "two_way"
            DrawArrowGdi hdc, cx - s * 0.14, cy, s * 0.15, s * 0.44, "down", fgCol
            DrawArrowGdi hdc, cx + s * 0.14, cy, s * 0.15, s * 0.44, "up", fgCol

        Case "two_way_left_only", "two_way_left_center"
            Dim twYmP As Double, twBhP As Double, twBwP As Double, twTP As Double, twRP As Double
            If symL = "two_way_left_only" Then
                twYmP = cy - sh * 0.14: twBhP = sh * 0.44
            Else
                twYmP = cy + sh * 0.015: twBhP = sh * 0.32
            End If
            twBwP = sw * 0.72
            twTP = twBwP * 0.11: If twBhP * 0.19 < twTP Then twTP = twBhP * 0.19
            twRP = twBwP * 0.18: If twBhP * 0.28 < twRP Then twRP = twBhP * 0.28
            Dim twWP As Long: twWP = CLng(twTP): If twWP < 2 Then twWP = 2
            Dim twHhP As Double: twHhP = twTP * 1.35
            ' Upper arrow
            Dim uX0P As Double: uX0P = cx - twBwP * 0.14
            Dim uY0P As Double: uY0P = twYmP - twBhP * 0.46
            Dim uYhP As Double: uYhP = twYmP - twBhP * 0.14
            Dim uXtP As Double: uXtP = cx + twBwP * 0.46
            Dim uXbP As Double: uXbP = uXtP - twBwP * 0.18
            DrawThickLine hdc, CLng(uX0P), CLng(uY0P), CLng(uX0P), CLng(uYhP - twRP), fgCol, twWP
            Dim twPxP As Double, twPyP As Double, twNxP As Double, twNyP As Double, twkP As Long
            twPxP = uX0P: twPyP = uYhP - twRP
            For twkP = 1 To 8
                Dim tA1 As Double: tA1 = 3.14159265358979 - (1.5707963267949) * (CDbl(twkP) / 8#)
                twNxP = uX0P + twRP + twRP * Cos(tA1)
                twNyP = uYhP - twRP + twRP * Sin(tA1)
                DrawThickLine hdc, CLng(twPxP), CLng(twPyP), CLng(twNxP), CLng(twNyP), fgCol, twWP
                twPxP = twNxP: twPyP = twNyP
            Next twkP
            DrawThickLine hdc, CLng(uX0P + twRP), CLng(uYhP), CLng(uXbP), CLng(uYhP), fgCol, twWP
            Dim uHp(0 To 2) As POINTAPI
            uHp(0).x = CLng(uXtP): uHp(0).y = CLng(uYhP)
            uHp(1).x = CLng(uXbP - twTP * 0.2): uHp(1).y = CLng(uYhP - twHhP)
            uHp(2).x = CLng(uXbP - twTP * 0.2): uHp(2).y = CLng(uYhP + twHhP)
            DrawFilledPoly hdc, uHp, 3, fgCol, -1, 0
            ' Lower arrow
            Dim lX0P As Double: lX0P = cx + twBwP * 0.14
            Dim lY0P As Double: lY0P = twYmP + twBhP * 0.46
            Dim lYhP As Double: lYhP = twYmP + twBhP * 0.14
            Dim lXtP As Double: lXtP = cx - twBwP * 0.46
            Dim lXbP As Double: lXbP = lXtP + twBwP * 0.18
            DrawThickLine hdc, CLng(lX0P), CLng(lY0P), CLng(lX0P), CLng(lYhP + twRP), fgCol, twWP
            twPxP = lX0P: twPyP = lYhP + twRP
            For twkP = 1 To 8
                Dim tA2 As Double: tA2 = -(1.5707963267949) * (CDbl(twkP) / 8#)
                twNxP = lX0P - twRP + twRP * Cos(tA2)
                twNyP = lYhP + twRP + twRP * Sin(tA2)
                DrawThickLine hdc, CLng(twPxP), CLng(twPyP), CLng(twNxP), CLng(twNyP), fgCol, twWP
                twPxP = twNxP: twPyP = twNyP
            Next twkP
            DrawThickLine hdc, CLng(lX0P - twRP), CLng(lYhP), CLng(lXbP), CLng(lYhP), fgCol, twWP
            Dim lHp(0 To 2) As POINTAPI
            lHp(0).x = CLng(lXtP): lHp(0).y = CLng(lYhP)
            lHp(1).x = CLng(lXbP + twTP * 0.2): lHp(1).y = CLng(lYhP - twHhP)
            lHp(2).x = CLng(lXbP + twTP * 0.2): lHp(2).y = CLng(lYhP + twHhP)
            DrawFilledPoly hdc, lHp, 3, fgCol, -1, 0

        Case "two_way_3lane", "two_way_3lane_r"
            DrawArrowGdi hdc, cx - s * 0.16, cy, s * 0.12, s * 0.34, "down", fgCol
            DrawArrowGdi hdc, cx, cy, s * 0.12, s * 0.46, IIf(symL = "two_way_3lane_r", "up", "down"), fgCol
            DrawArrowGdi hdc, cx + s * 0.16, cy, s * 0.12, s * 0.34, "up", fgCol

        Case "lane_left", "lane_right"
            Dim lrd As Double: lrd = IIf(symL = "lane_right", 1#, -1#)
            DrawArrowGdi hdc, cx - lrd * sw * 0.14, cy, sw * 0.26, sh * 0.68, "up", fgCol
            DrawArrowGdi hdc, cx + lrd * sw * 0.18, cy - sh * 0.10, sw * 0.34, sh * 0.24, IIf(lrd > 0, "right", "left"), fgCol

        Case "keep_right", "keep_left"
            Dim krSgn As Double: krSgn = IIf(symL = "keep_right", 1#, -1#)
            Dim krMx As Double: krMx = cx - krSgn * sw * 0.14
            Dim krRw As Double: krRw = sw * 0.075
            Dim krTop As Double: krTop = cy - sh * 0.37
            Dim krNc As Double: krNc = cy - sh * 0.16
            DrawRectGdi hdc, krMx, krTop + sh * 0.021, sw * 0.26, sh * 0.042, fgCol
            DrawRectGdi hdc, krMx, (krTop + krNc) * 0.5, krRw * 2#, krNc - krTop, fgCol
            DrawFilledCircle hdc, CLng(krMx), CLng(krNc), CLng(krRw), fgCol, -1, 0
            Dim krX0 As Double: krX0 = cx - krSgn * sw * 0.01
            Dim krX1 As Double: krX1 = cx + krSgn * sw * 0.21
            Dim krY0 As Double: krY0 = cy - sh * 0.025
            Dim krY1 As Double: krY1 = cy - sh * 0.24
            Dim krW As Long: krW = CLng(sw * 0.095)
            If krW < 2 Then krW = 2
            Dim krPx As Double, krPy As Double, krNx As Double, krNy As Double, kri As Long
            krPx = krX0: krPy = krY0
            For kri = 1 To 12
                Dim krt As Double: krt = CDbl(kri) / 12#
                krNx = krX0 + (krX1 - krX0) * 0.5 * (1# - Cos(3.14159265358979 * krt))
                krNy = krY0 + (krY1 - krY0) * krt
                DrawThickLine hdc, CLng(krPx), CLng(krPy), CLng(krNx), CLng(krNy), fgCol, krW
                krPx = krNx: krPy = krNy
            Next kri
            DrawThickLine hdc, CLng(krX1), CLng(krY1), CLng(krX1), CLng(cy - sh * 0.27), fgCol, krW
            Dim khp(0 To 4) As POINTAPI
            khp(0).x = CLng(krX1):              khp(0).y = CLng(cy - sh * 0.385)
            khp(1).x = CLng(krX1 + sw * 0.12):  khp(1).y = CLng(cy - sh * 0.235)
            khp(2).x = CLng(krX1 + sw * 0.047): khp(2).y = CLng(cy - sh * 0.258)
            khp(3).x = CLng(krX1 - sw * 0.047): khp(3).y = CLng(cy - sh * 0.258)
            khp(4).x = CLng(krX1 - sw * 0.12):  khp(4).y = CLng(cy - sh * 0.235)
            DrawFilledPoly hdc, khp, 5, fgCol, -1, 0

        Case "low_clearance"
            DrawArrowGdi hdc, cx, cy - s * 0.28, s * 0.16, s * 0.18, "down", fgCol
            DrawArrowGdi hdc, cx, cy + s * 0.28, s * 0.16, s * 0.18, "up", fgCol

        Case "speed_feedback"
            DrawRectGdi hdc, cx, cy + sh * 0.14, sw * 0.68, sh * 0.36, colBlk
            DrawCenteredTextBox hdc, "35", CLng(cx - sw * 0.30), CLng(cy - sh * 0.02), CLng(cx + sw * 0.30), CLng(cy + sh * 0.30), colYel, CLng(sh * 0.24)

        Case "interstate", "us_route"
            ' Shield crowns and classic U.S. Route shield cutouts are drawn directly in Case "shield"

        Case "wheelchair"
            ' Official MUTCD International Symbol of Accessibility (ISA)
            Dim wcHasLeg As Boolean: wcHasLeg = hasLeg
            Dim wcCy As Double: wcCy = IIf(wcHasLeg, cy + sh * 0.19, cy)
            Dim wcS As Double: wcS = IIf(wcHasLeg, s * 0.62, s)
            Dim wcCol As Long: wcCol = fgCol
            If wcHasLeg Then
                DrawRectGdi hdc, cx, wcCy, wcS * 0.92, wcS * 0.92, RGB(0, 63, 135)
                wcCol = RGB(255, 255, 255)
            End If
            ' Open C-arc wheel ribbon (122 deg CCW to 338 deg; GDI Y-down)
            Dim wcWxP As Double: wcWxP = cx - wcS * 0.065
            Dim wcWyP As Double: wcWyP = wcCy + wcS * 0.140
            Dim wcRoP As Double: wcRoP = wcS * 0.215
            Dim wcRiP As Double: wcRiP = wcS * 0.155
            Dim wcArcP(0 To 45) As POINTAPI
            Dim wcIP As Long, wcAngP As Double
            For wcIP = 0 To 22
                wcAngP = (122# + 216# * CDbl(wcIP) / 22#) * 3.14159265358979 / 180#
                wcArcP(wcIP).X = CLng(wcWxP + wcRoP * Cos(wcAngP))
                wcArcP(wcIP).Y = CLng(wcWyP - wcRoP * Sin(wcAngP))
                wcArcP(45 - wcIP).X = CLng(wcWxP + wcRiP * Cos(wcAngP))
                wcArcP(45 - wcIP).Y = CLng(wcWyP - wcRiP * Sin(wcAngP))
            Next wcIP
            DrawFilledPoly hdc, wcArcP, 46, wcCol, -1, 0
            ' Solid head + torso, forward arm, seat, lower leg, foot
            Dim wcTP As Long: wcTP = CLng(IIf(wcS * 0.068 < 2, 2, wcS * 0.068))
            Dim wcArmP As Long: wcArmP = CLng(IIf(wcS * 0.058 < 2, 2, wcS * 0.058))
            DrawFilledCircle hdc, CLng(cx - wcS * 0.075), CLng(wcCy - wcS * 0.295), CLng(wcS * 0.072), wcCol, -1, 0
            DrawThickLine hdc, CLng(cx - wcS * 0.075), CLng(wcCy - wcS * 0.195), CLng(cx - wcS * 0.075), CLng(wcCy + wcS * 0.055), wcCol, wcTP
            DrawThickLine hdc, CLng(cx - wcS * 0.075), CLng(wcCy - wcS * 0.075), CLng(cx + wcS * 0.115), CLng(wcCy - wcS * 0.075), wcCol, wcArmP
            DrawThickLine hdc, CLng(cx - wcS * 0.075), CLng(wcCy + wcS * 0.055), CLng(cx + wcS * 0.165), CLng(wcCy + wcS * 0.055), wcCol, wcTP
            DrawThickLine hdc, CLng(cx + wcS * 0.165), CLng(wcCy + wcS * 0.055), CLng(cx + wcS * 0.250), CLng(wcCy + wcS * 0.295), wcCol, wcTP
            DrawThickLine hdc, CLng(cx + wcS * 0.250), CLng(wcCy + wcS * 0.295), CLng(cx + wcS * 0.315), CLng(wcCy + wcS * 0.270), wcCol, wcArmP

        Case "restroom"
            DrawThickLine hdc, CLng(cx), CLng(cy - s * 0.28), CLng(cx), CLng(cy + s * 0.28), fgCol, CLng(s * 0.04)
            DrawFilledCircle hdc, CLng(cx - s * 0.18), CLng(cy - s * 0.20), CLng(s * 0.06), fgCol, -1, 0
            DrawRectGdi hdc, cx - s * 0.18, cy + s * 0.02, s * 0.12, s * 0.24, fgCol
            DrawFilledCircle hdc, CLng(cx + s * 0.18), CLng(cy - s * 0.20), CLng(s * 0.06), fgCol, -1, 0
            DrawRectGdi hdc, cx + s * 0.18, cy + s * 0.04, s * 0.15, s * 0.22, fgCol

        Case "airplane"
            DrawThickLine hdc, CLng(cx - s * 0.28), CLng(cy), CLng(cx + s * 0.28), CLng(cy), fgCol, CLng(s * 0.08)
            DrawThickLine hdc, CLng(cx), CLng(cy - s * 0.28), CLng(cx + s * 0.04), CLng(cy + s * 0.28), fgCol, CLng(s * 0.09)
            DrawThickLine hdc, CLng(cx - s * 0.22), CLng(cy - s * 0.12), CLng(cx - s * 0.20), CLng(cy + s * 0.12), fgCol, CLng(s * 0.06)

        Case "anchor"
            DrawFilledCircle hdc, CLng(cx), CLng(cy - s * 0.22), CLng(s * 0.06), -1, fgCol, 2
            DrawThickLine hdc, CLng(cx), CLng(cy - s * 0.16), CLng(cx), CLng(cy + s * 0.24), fgCol, CLng(s * 0.07)
            DrawThickLine hdc, CLng(cx - s * 0.16), CLng(cy - s * 0.08), CLng(cx + s * 0.16), CLng(cy - s * 0.08), fgCol, CLng(s * 0.06)
            DrawThickLine hdc, CLng(cx - s * 0.22), CLng(cy + s * 0.10), CLng(cx), CLng(cy + s * 0.24), fgCol, CLng(s * 0.07)
            DrawThickLine hdc, CLng(cx + s * 0.22), CLng(cy + s * 0.10), CLng(cx), CLng(cy + s * 0.24), fgCol, CLng(s * 0.07)

        Case "fish"
            Dim fp(0 To 5) As POINTAPI
            fp(0).x = CLng(cx + s * 0.26): fp(0).y = CLng(cy)
            fp(1).x = CLng(cx + s * 0.02): fp(1).y = CLng(cy - s * 0.15)
            fp(2).x = CLng(cx - s * 0.15): fp(2).y = CLng(cy - s * 0.04)
            fp(3).x = CLng(cx - s * 0.28): fp(3).y = CLng(cy - s * 0.15)
            fp(4).x = CLng(cx - s * 0.28): fp(4).y = CLng(cy + s * 0.15)
            fp(5).x = CLng(cx - s * 0.15): fp(5).y = CLng(cy + s * 0.04)
            DrawFilledPoly hdc, fp, 6, fgCol, -1, 0
            DrawFilledCircle hdc, CLng(cx + s * 0.12), CLng(cy - s * 0.03), CLng(s * 0.03), bgCol, -1, 0

        Case "tent"
            Dim tp(0 To 2) As POINTAPI
            tp(0).x = CLng(cx):            tp(0).y = CLng(cy - s * 0.26)
            tp(1).x = CLng(cx + s * 0.28): tp(1).y = CLng(cy + s * 0.22)
            tp(2).x = CLng(cx - s * 0.28): tp(2).y = CLng(cy + s * 0.22)
            DrawFilledPoly hdc, tp, 3, fgCol, -1, 0
            tp(0).x = CLng(cx):            tp(0).y = CLng(cy + s * 0.02)
            tp(1).x = CLng(cx + s * 0.09): tp(1).y = CLng(cy + s * 0.22)
            tp(2).x = CLng(cx - s * 0.09): tp(2).y = CLng(cy + s * 0.22)
            DrawFilledPoly hdc, tp, 3, bgCol, -1, 0

        Case "picnic"
            DrawThickLine hdc, CLng(cx - s * 0.24), CLng(cy - s * 0.12), CLng(cx + s * 0.24), CLng(cy - s * 0.12), fgCol, CLng(s * 0.07)
            DrawThickLine hdc, CLng(cx - s * 0.30), CLng(cy + s * 0.06), CLng(cx + s * 0.30), CLng(cy + s * 0.06), fgCol, CLng(s * 0.06)
            DrawThickLine hdc, CLng(cx - s * 0.14), CLng(cy - s * 0.12), CLng(cx - s * 0.24), CLng(cy + s * 0.20), fgCol, CLng(s * 0.06)
            DrawThickLine hdc, CLng(cx + s * 0.14), CLng(cy - s * 0.12), CLng(cx + s * 0.24), CLng(cy + s * 0.20), fgCol, CLng(s * 0.06)

        Case "first_aid"
            DrawRectGdi hdc, cx, cy, s * 0.44, s * 0.16, fgCol
            DrawRectGdi hdc, cx, cy, s * 0.16, s * 0.44, fgCol

        Case "pm_yield"
            Dim pk As Long, ox2 As Double, yp(0 To 2) As POINTAPI
            For pk = -1 To 1
                ox2 = cx + pk * sw * 0.26
                yp(0).x = CLng(ox2 - sw * 0.09): yp(0).y = CLng(cy - sh * 0.24)
                yp(1).x = CLng(ox2 + sw * 0.09): yp(1).y = CLng(cy - sh * 0.24)
                yp(2).x = CLng(ox2):             yp(2).y = CLng(cy + sh * 0.24)
                DrawFilledPoly hdc, yp, 3, fgCol, -1, 0
            Next pk

        Case "pm_hump"
            Dim hk As Long, oy2 As Double
            For hk = -1 To 1 Step 2
                oy2 = cy + hk * sh * 0.16
                DrawThickLine hdc, CLng(cx - sw * 0.26), CLng(oy2 + sh * 0.12), CLng(cx), CLng(oy2 - sh * 0.12), fgCol, CLng(s * 0.07)
                DrawThickLine hdc, CLng(cx), CLng(oy2 - sh * 0.12), CLng(cx + sw * 0.26), CLng(oy2 + sh * 0.12), fgCol, CLng(s * 0.07)
            Next hk

        Case "om_dots_yellow", "om_dots_red"
            Dim dotCol As Long
            dotCol = IIf(symL = "om_dots_red", RGB(220, 38, 38), RGB(250, 204, 21))
            Dim dr As Long, dc As Long
            For dr = -1 To 1
                For dc = -1 To 1
                    If Abs(dr) + Abs(dc) <= 1 Then
                        DrawFilledCircle hdc, CLng(cx + dc * s * 0.18), CLng(cy + dr * s * 0.18), CLng(s * 0.07), dotCol, -1, 0
                    End If
                Next dc
            Next dr

        Case "om_dots_v"
            Dim dv As Long
            For dv = -1 To 1
                DrawFilledCircle hdc, CLng(cx), CLng(cy + dv * sh * 0.26), CLng(sw * 0.24), RGB(250, 204, 21), -1, 0
            Next dv
    End Select
End Sub

Public Function RenderSignPreviewPicture(ByRef sDef As SignDef, ByVal customLegend As String, _
                                         ByVal imgW As Long, ByVal imgH As Long, _
                                         Optional ByVal canvasBgRgb As Long = 16777215, _
                                         Optional ByVal useClearview As Boolean = False) As StdPicture
    Dim hdc As LongPtr
    Dim bmi As BITMAPINFOHEADER
    Dim hBmp As LongPtr, hOldBmp As LongPtr
    Dim pBits As LongPtr

    hdc = CreateCompatibleDC(0)
    bmi.biSize = LenB(bmi)
    bmi.biWidth = imgW
    bmi.biHeight = -imgH  ' Top-down DIB
    bmi.biPlanes = 1
    bmi.biBitCount = 32
    bmi.biCompression = 0

    hBmp = CreateDIBSection(hdc, bmi, 0, pBits, 0, 0)
    hOldBmp = SelectObject(hdc, hBmp)

    ' Fill canvas background (default pure white #FFFFFF for light-mode preview card)
    Dim rcBg As RECT
    rcBg.Left = 0: rcBg.Top = 0: rcBg.Right = imgW: rcBg.Bottom = imgH
    Dim hCardBr As LongPtr
    hCardBr = CreateSolidBrush(canvasBgRgb)
    FillRect hdc, rcBg, hCardBr
    DeleteObject hCardBr

    DrawSignGraphicOnDC hdc, sDef, customLegend, 8, 8, imgW - 16, imgH - 16, useClearview

    SelectObject hdc, hOldBmp
    DeleteDC hdc

    Set RenderSignPreviewPicture = MakeStdPictureFromHBitmap(hBmp)
End Function

Public Function RenderSignCardPicture(ByRef sDef As SignDef, ByVal isSelected As Boolean, _
                                      ByVal cardW As Long, ByVal cardH As Long) As StdPicture
    Dim hdc As LongPtr
    Dim bmi As BITMAPINFOHEADER
    Dim hBmp As LongPtr, hOldBmp As LongPtr
    Dim pBits As LongPtr

    hdc = CreateCompatibleDC(0)
    bmi.biSize = LenB(bmi)
    bmi.biWidth = cardW
    bmi.biHeight = -cardH
    bmi.biPlanes = 1
    bmi.biBitCount = 32
    bmi.biCompression = 0

    hBmp = CreateDIBSection(hdc, bmi, 0, pBits, 0, 0)
    hOldBmp = SelectObject(hdc, hBmp)

    ' Outer grid background (#F1F5F9)
    Dim rcAll As RECT
    rcAll.Left = 0: rcAll.Top = 0: rcAll.Right = cardW: rcAll.Bottom = cardH
    Dim hOuter As LongPtr
    hOuter = CreateSolidBrush(RGB(241, 245, 249))
    FillRect hdc, rcAll, hOuter
    DeleteObject hOuter

    ' Rounded card box (white, or soft indigo tint #EEF2FF when selected)
    Dim fillCol As Long, brdCol As Long, brdW As Long
    If isSelected Then
        fillCol = RGB(238, 242, 255)
        brdCol = RGB(79, 70, 229)
        brdW = 2
    Else
        fillCol = RGB(255, 255, 255)
        brdCol = RGB(226, 232, 240)
        brdW = 1
    End If

    Dim hBr As LongPtr, hOldBr As LongPtr
    Dim hPen As LongPtr, hOldPen As LongPtr
    hBr = CreateSolidBrush(fillCol)
    hPen = CreatePen(PS_SOLID, brdW, brdCol)
    hOldBr = SelectObject(hdc, hBr)
    hOldPen = SelectObject(hdc, hPen)
    RoundRect hdc, 1, 1, cardW - 1, cardH - 1, 12, 12
    SelectObject hdc, hOldBr
    SelectObject hdc, hOldPen
    DeleteObject hBr
    DeleteObject hPen

    ' Top-left standard pill badge (MUTCD blue or VDOT gold)
    Dim isVdot As Boolean
    isVdot = (InStr(1, sDef.Standard, "VDOT", vbTextCompare) > 0)
    Dim pillBg As Long, pillFg As Long, pillTxt As String
    If isVdot Then
        pillBg = RGB(254, 243, 199)
        pillFg = RGB(180, 83, 9)
        pillTxt = "VDOT"
    Else
        pillBg = RGB(219, 234, 254)
        pillFg = RGB(29, 78, 216)
        pillTxt = "MUTCD"
    End If

    hBr = CreateSolidBrush(pillBg)
    hPen = CreatePen(PS_NULL, 0, 0)
    hOldBr = SelectObject(hdc, hBr)
    hOldPen = SelectObject(hdc, hPen)
    RoundRect hdc, 8, 7, 56, 23, 6, 6
    SelectObject hdc, hOldBr
    SelectObject hdc, hOldPen
    DeleteObject hBr
    DeleteObject hPen

    DrawCenteredTextBox hdc, pillTxt, 8, 8, 56, 22, pillFg, 10

    ' Top-right subtle star glyph
    DrawCenteredTextBox hdc, ChrW(&H2606), cardW - 24, 6, cardW - 6, 23, RGB(148, 163, 184), 13

    ' Center sign graphic thumbnail
    DrawSignGraphicOnDC hdc, sDef, "", 12, 26, cardW - 24, cardH - 64

    ' Bottom bold code
    DrawCenteredTextBox hdc, sDef.Code, 6, cardH - 36, cardW - 6, cardH - 20, RGB(15, 23, 42), 12

    ' Bottom muted description (truncated nicely)
    Dim shortName As String
    shortName = sDef.Name
    If Len(shortName) > 20 Then shortName = Left$(shortName, 18) & ".."
    DrawCenteredTextBox hdc, shortName, 6, cardH - 19, cardW - 6, cardH - 5, RGB(100, 116, 139), 10

    SelectObject hdc, hOldBmp
    DeleteDC hdc

    Set RenderSignCardPicture = MakeStdPictureFromHBitmap(hBmp)
End Function

Private Sub DrawSignGraphicOnDC(ByVal hdc As LongPtr, ByRef sDef As SignDef, ByVal customLegend As String, _
                                ByVal boxX As Long, ByVal boxY As Long, ByVal boxW As Long, ByVal boxH As Long, _
                                Optional ByVal useClearview As Boolean = False)
    Dim bgCol As Long, fgCol As Long, brdCol As Long
    bgCol = HexToRGBLong(sDef.BgColor)
    fgCol = HexToRGBLong(sDef.FgColor)
    brdCol = HexToRGBLong(sDef.BorderColor)

    Dim pad As Double
    pad = 4#
    Dim availW As Double, availH As Double
    availW = boxW - 2# * pad
    availH = boxH - 2# * pad
    If availW < 10# Or availH < 10# Then Exit Sub

    Dim aspect As Double
    If sDef.HeightIn > 0# Then
        aspect = sDef.WidthIn / sDef.HeightIn
    Else
        aspect = 1#
    End If
    If aspect < 0.35 Then aspect = 0.35
    If aspect > 3.2 Then aspect = 3.2

    Dim sw As Double, sh As Double
    If availW / availH > aspect Then
        sh = availH
        sw = sh * aspect
    Else
        sw = availW
        sh = sw / aspect
    End If

    Dim cx As Double, cy As Double
    cx = boxX + boxW * 0.5
    cy = boxY + boxH * 0.5
    Dim x1 As Long, y1 As Long, x2 As Long, y2 As Long
    x1 = CLng(cx - sw * 0.5): y1 = CLng(cy - sh * 0.5)
    x2 = CLng(cx + sw * 0.5): y2 = CLng(cy + sh * 0.5)

    Dim shp As String
    shp = LCase$(Trim$(sDef.Shape))

    Dim pts() As POINTAPI
    Dim ins As Double
    ins = IIf(sw < sh, sw, sh) * 0.065

    Select Case shp
        Case "octagon"
            Dim c As Double
            c = sw * 0.2929
            ReDim pts(0 To 7)
            pts(0).x = CLng(x1 + c): pts(0).y = y1
            pts(1).x = CLng(x2 - c): pts(1).y = y1
            pts(2).x = x2:           pts(2).y = CLng(y1 + c)
            pts(3).x = x2:           pts(3).y = CLng(y2 - c)
            pts(4).x = CLng(x2 - c): pts(4).y = y2
            pts(5).x = CLng(x1 + c): pts(5).y = y2
            pts(6).x = x1:           pts(6).y = CLng(y2 - c)
            pts(7).x = x1:           pts(7).y = CLng(y1 + c)
            DrawFilledPoly hdc, pts, 8, bgCol, brdCol, 2

            Dim ci As Double: ci = (sw - 2 * ins) * 0.2929
            pts(0).x = CLng(x1 + ins + ci): pts(0).y = CLng(y1 + ins)
            pts(1).x = CLng(x2 - ins - ci): pts(1).y = CLng(y1 + ins)
            pts(2).x = CLng(x2 - ins):      pts(2).y = CLng(y1 + ins + ci)
            pts(3).x = CLng(x2 - ins):      pts(3).y = CLng(y2 - ins - ci)
            pts(4).x = CLng(x2 - ins - ci): pts(4).y = CLng(y2 - ins)
            pts(5).x = CLng(x1 + ins + ci): pts(5).y = CLng(y2 - ins)
            pts(6).x = CLng(x1 + ins):      pts(6).y = CLng(y2 - ins - ci)
            pts(7).x = CLng(x1 + ins):      pts(7).y = CLng(y1 + ins + ci)
            DrawFilledPoly hdc, pts, 8, -1, brdCol, 2

        Case "diamond"
            ReDim pts(0 To 3)
            pts(0).x = CLng(cx): pts(0).y = y1
            pts(1).x = x2:       pts(1).y = CLng(cy)
            pts(2).x = CLng(cx): pts(2).y = y2
            pts(3).x = x1:       pts(3).y = CLng(cy)
            DrawFilledPoly hdc, pts, 4, bgCol, brdCol, 2

            pts(0).x = CLng(cx):        pts(0).y = CLng(y1 + ins)
            pts(1).x = CLng(x2 - ins):  pts(1).y = CLng(cy)
            pts(2).x = CLng(cx):        pts(2).y = CLng(y2 - ins)
            pts(3).x = CLng(x1 + ins):  pts(3).y = CLng(cy)
            DrawFilledPoly hdc, pts, 4, -1, brdCol, 2

        Case "yield"
            ReDim pts(0 To 2)
            pts(0).x = x1:       pts(0).y = y1
            pts(1).x = x2:       pts(1).y = y1
            pts(2).x = CLng(cx): pts(2).y = y2
            DrawFilledPoly hdc, pts, 3, RGB(193, 18, 31), RGB(255, 255, 255), 2

            Dim yi As Double: yi = sw * 0.16
            pts(0).x = CLng(x1 + yi): pts(0).y = CLng(y1 + yi * 0.72)
            pts(1).x = CLng(x2 - yi): pts(1).y = CLng(y1 + yi * 0.72)
            pts(2).x = CLng(cx):      pts(2).y = CLng(y2 - yi * 1.15)
            DrawFilledPoly hdc, pts, 3, RGB(255, 255, 255), -1, 0

        Case "pentagon"
            ReDim pts(0 To 4)
            pts(0).x = CLng(cx):       pts(0).y = y1
            pts(1).x = x2:             pts(1).y = CLng(y1 + sh * 0.42)
            pts(2).x = CLng(x2 - sw * 0.1): pts(2).y = y2
            pts(3).x = CLng(x1 + sw * 0.1): pts(3).y = y2
            pts(4).x = x1:             pts(4).y = CLng(y1 + sh * 0.42)
            DrawFilledPoly hdc, pts, 5, bgCol, brdCol, 2

            pts(0).x = CLng(cx):            pts(0).y = CLng(y1 + ins)
            pts(1).x = CLng(x2 - ins):      pts(1).y = CLng(y1 + sh * 0.42 + ins * 0.4)
            pts(2).x = CLng(x2 - sw * 0.1 - ins * 0.8): pts(2).y = CLng(y2 - ins)
            pts(3).x = CLng(x1 + sw * 0.1 + ins * 0.8): pts(3).y = CLng(y2 - ins)
            pts(4).x = CLng(x1 + ins):      pts(4).y = CLng(y1 + sh * 0.42 + ins * 0.4)
            DrawFilledPoly hdc, pts, 5, -1, brdCol, 2

        Case "pennant"
            ReDim pts(0 To 2)
            pts(0).x = x1: pts(0).y = y1
            pts(1).x = x2: pts(1).y = CLng(cy)
            pts(2).x = x1: pts(2).y = y2
            DrawFilledPoly hdc, pts, 3, bgCol, brdCol, 2

            pts(0).x = CLng(x1 + ins):        pts(0).y = CLng(y1 + ins * 1.45)
            pts(1).x = CLng(x2 - ins * 2.4):  pts(1).y = CLng(cy)
            pts(2).x = CLng(x1 + ins):        pts(2).y = CLng(y2 - ins * 1.45)
            DrawFilledPoly hdc, pts, 3, -1, brdCol, 2

        Case "circle"
            DrawFilledCircle hdc, CLng(cx), CLng(cy), CLng(sw * 0.49), bgCol, brdCol, 2
            DrawFilledCircle hdc, CLng(cx), CLng(cy), CLng(sw * 0.43), -1, brdCol, 2

        Case "crossbuck"
            DrawCrossbuckPreview hdc, cx, cy, IIf(sw < sh, sw, sh), bgCol, fgCol, brdCol

        Case "shield"
            Dim sHw As Double, sHh As Double, sT As Double, sU As Double, sI As Long, sP As Long
            sHw = sw * 0.5: sHh = sh * 0.5
            If LCase$(Trim$(sDef.Symbol)) = "us_route" Then
                ' Cutout U.S. Route shield: white outer margin + thick black inner border band + white field + "US" header
                Dim uRx(0 To 28) As Double, uRy(0 To 28) As Double, uIdx As Long, uK As Long, uLyr As Long
                Dim uSc As Double, uHw As Double, uHh As Double
                ReDim pts(0 To 55)
                For uLyr = 0 To 2
                    If uLyr = 0 Then
                        uSc = 1#
                    ElseIf uLyr = 1 Then
                        uSc = 0.935
                    Else
                        uSc = 0.855
                    End If
                    uHw = sHw * uSc: uHh = sHh * uSc
                    uRx(0) = 0#: uRy(0) = 1# * uHh: uIdx = 1
                    For sI = 1 To 6
                        sT = CDbl(sI) / 6#: sU = 1# - sT
                        uRx(uIdx) = (2# * sU * sT * 0.3# + sT * sT * 0.59) * uHw
                        uRy(uIdx) = (sU * sU * 1# + 2# * sU * sT * 0.78 + sT * sT * 1#) * uHh
                        uIdx = uIdx + 1
                    Next sI
                    For sI = 1 To 3
                        sT = CDbl(sI) / 3#: sU = 1# - sT
                        uRx(uIdx) = (sU * sU * 0.59 + 2# * sU * sT * 0.795 + sT * sT * 1#) * uHw
                        uRy(uIdx) = (sU * sU * 1# + 2# * sU * sT * 0.79 + sT * sT * 0.58) * uHh
                        uIdx = uIdx + 1
                    Next sI
                    For sI = 1 To 7
                        sT = CDbl(sI) / 7#: sU = 1# - sT
                        uRx(uIdx) = (sU * sU * 1# + 2# * sU * sT * 0.72 + sT * sT * 0.93) * uHw
                        uRy(uIdx) = (sU * sU * 0.58 + 2# * sU * sT * 0.3# + sT * sT * (-0.02)) * uHh
                        uIdx = uIdx + 1
                    Next sI
                    For sI = 1 To 8
                        sT = CDbl(sI) / 8#: sU = 1# - sT
                        uRx(uIdx) = (sU * sU * sU * 0.93 + 3# * sU * sU * sT * 1.03 + 3# * sU * sT * sT * 0.9# + sT * sT * sT * 0.44) * uHw
                        uRy(uIdx) = (sU * sU * sU * (-0.02) + 3# * sU * sU * sT * (-0.3#) + 3# * sU * sT * sT * (-0.78) + sT * sT * sT * (-0.84)) * uHh
                        uIdx = uIdx + 1
                    Next sI
                    For sI = 1 To 4
                        sT = CDbl(sI) / 4#: sU = 1# - sT
                        uRx(uIdx) = (sU * sU * 0.44 + 2# * sU * sT * 0.16) * uHw
                        uRy(uIdx) = (sU * sU * (-0.84) + 2# * sU * sT * (-0.86) + sT * sT * (-1#)) * uHh
                        uIdx = uIdx + 1
                    Next sI
                    For uK = 0 To 28
                        pts(uK).x = CLng(cx + uRx(uK)): pts(uK).y = CLng(cy - uRy(uK))
                    Next uK
                    sP = 29
                    For uK = 27 To 1 Step -1
                        pts(sP).x = CLng(cx - uRx(uK)): pts(sP).y = CLng(cy - uRy(uK))
                        sP = sP + 1
                    Next uK
                    If uLyr = 0 Then
                        DrawFilledPoly hdc, pts, 56, RGB(255, 255, 255), RGB(34, 34, 34), 1
                    ElseIf uLyr = 1 Then
                        DrawFilledPoly hdc, pts, 56, RGB(17, 17, 17), -1, 0
                    Else
                        DrawFilledPoly hdc, pts, 56, RGB(255, 255, 255), -1, 0
                    End If
                Next uLyr
                DrawCenteredTextBox hdc, "US", CLng(cx - sw * 0.28), CLng(y1 + sh * 0.14), CLng(cx + sw * 0.28), CLng(y1 + sh * 0.36), RGB(17, 17, 17), CLng(sh * 0.19)
            Else
            ' Official MUTCD M1-1 smooth 40-vertex Interstate shield + exact-clipped red crown
            ReDim pts(0 To 39)
            sP = 0
            For sI = 0 To 6
                sT = CDbl(sI) / 6#: sU = 1# - sT
                pts(sP).x = CLng(cx + (sU * sU * (-0.8#) + 2# * sU * sT * (-0.4#)) * sHw)
                pts(sP).y = CLng(cy - (sU * sU * 0.96 + 2# * sU * sT * 0.8# + sT * sT * 1#) * sHh)
                sP = sP + 1
            Next sI
            For sI = 1 To 6
                sT = CDbl(sI) / 6#: sU = 1# - sT
                pts(sP).x = CLng(cx + (2# * sU * sT * 0.4# + sT * sT * 0.8#) * sHw)
                pts(sP).y = CLng(cy - (sU * sU * 1# + 2# * sU * sT * 0.8# + sT * sT * 0.96) * sHh)
                sP = sP + 1
            Next sI
            For sI = 1 To 14
                sT = CDbl(sI) / 14#: sU = 1# - sT
                pts(sP).x = CLng(cx + (sU * sU * sU * 0.8# + 3# * sU * sU * sT * 1.06 + 3# * sU * sT * sT * 0.9#) * sHw)
                pts(sP).y = CLng(cy - (sU * sU * sU * 0.96 + 3# * sU * sU * sT * 0.32 + 3# * sU * sT * sT * (-0.56) + sT * sT * sT * (-0.98)) * sHh)
                sP = sP + 1
            Next sI
            For sI = 1 To 13
                sT = CDbl(sI) / 14#: sU = 1# - sT
                pts(sP).x = CLng(cx + (3# * sU * sU * sT * (-0.9#) + 3# * sU * sT * sT * (-1.06) + sT * sT * sT * (-0.8#)) * sHw)
                pts(sP).y = CLng(cy - (sU * sU * sU * (-0.98) + 3# * sU * sU * sT * (-0.56) + 3# * sU * sT * sT * 0.32 + sT * sT * sT * 0.96) * sHh)
                sP = sP + 1
            Next sI
            DrawFilledPoly hdc, pts, 40, bgCol, brdCol, 2
            If LCase$(Trim$(sDef.Symbol)) = "interstate" Or InStr(1, sDef.Code, "M1-1", vbTextCompare) > 0 Then
                Dim cr(0 To 22) As POINTAPI, cHw As Double, cHh As Double, cDivT As Double, cLo As Double, cHi As Double, cMid As Double, cU As Double, crY As Double
                cHw = sHw * 0.94: cHh = sHh * 0.94
                cLo = 0#: cHi = 0.55
                For sI = 1 To 18
                    cMid = 0.5 * (cLo + cHi): cU = 1# - cMid
                    crY = (cU * cU * cU * 0.96 + 3# * cU * cU * cMid * 0.32 + 3# * cU * cMid * cMid * (-0.56) + cMid * cMid * cMid * (-0.98))
                    If crY > 0.44 Then cLo = cMid Else cHi = cMid
                Next sI
                cDivT = 0.5 * (cLo + cHi)
                sP = 0
                For sI = 0 To 6
                    sT = CDbl(sI) / 6#: sU = 1# - sT
                    cr(sP).x = CLng(cx + (sU * sU * (-0.8#) + 2# * sU * sT * (-0.4#)) * cHw)
                    cr(sP).y = CLng(cy - (sU * sU * 0.96 + 2# * sU * sT * 0.8# + sT * sT * 1#) * cHh)
                    sP = sP + 1
                Next sI
                For sI = 1 To 6
                    sT = CDbl(sI) / 6#: sU = 1# - sT
                    cr(sP).x = CLng(cx + (2# * sU * sT * 0.4# + sT * sT * 0.8#) * cHw)
                    cr(sP).y = CLng(cy - (sU * sU * 1# + 2# * sU * sT * 0.8# + sT * sT * 0.96) * cHh)
                    sP = sP + 1
                Next sI
                For sI = 1 To 5
                    sT = cDivT * (CDbl(sI) / 5#): sU = 1# - sT
                    cr(sP).x = CLng(cx + (sU * sU * sU * 0.8# + 3# * sU * sU * sT * 1.06 + 3# * sU * sT * sT * 0.9#) * cHw)
                    cr(sP).y = CLng(cy - (sU * sU * sU * 0.96 + 3# * sU * sU * sT * 0.32 + 3# * sU * sT * sT * (-0.56) + sT * sT * sT * (-0.98)) * cHh)
                    sP = sP + 1
                Next sI
                For sI = 5 To 1 Step -1
                    sT = cDivT * (CDbl(sI) / 5#): sU = 1# - sT
                    cr(sP).x = CLng(cx - (sU * sU * sU * 0.8# + 3# * sU * sU * sT * 1.06 + 3# * sU * sT * sT * 0.9#) * cHw)
                    cr(sP).y = CLng(cy - (sU * sU * sU * 0.96 + 3# * sU * sU * sT * 0.32 + 3# * sU * sT * sT * (-0.56) + sT * sT * sT * (-0.98)) * cHh)
                    sP = sP + 1
                Next sI
                DrawFilledPoly hdc, cr, sP, RGB(200, 16, 46), -1, 0
                DrawThickLine hdc, cr(18).x, cr(18).y, cr(17).x, cr(17).y, RGB(255, 255, 255), 2
                DrawFilledPoly hdc, pts, 40, -1, brdCol, 2
            End If
            End If

        Case "marker_striped"
            DrawRectGdi hdc, cx, cy, sw, sh, bgCol
            DrawStripedMarkerGdi hdc, sDef.Code, x1, y1, x2, y2, RGB(17, 17, 17)
            Dim hBrM As LongPtr, hOldBrM As LongPtr, hPenM As LongPtr, hOldPenM As LongPtr
            hBrM = GetStockObject(NULL_BRUSH)
            hPenM = CreatePen(PS_SOLID, 2, brdCol)
            hOldBrM = SelectObject(hdc, hBrM)
            hOldPenM = SelectObject(hdc, hPenM)
            Rectangle hdc, x1, y1, x2, y2
            SelectObject hdc, hOldBrM
            SelectObject hdc, hOldPenM
            DeleteObject hPenM

        Case Else
            ' Rounded rectangle (rect, square, vrect, hrect, trapezoid)
            Dim hBr As LongPtr, hOldBr As LongPtr
            Dim hPen As LongPtr, hOldPen As LongPtr
            Dim rad As Long: rad = CLng(IIf(sw < sh, sw, sh) * 0.14)
            hBr = CreateSolidBrush(bgCol)
            hPen = CreatePen(PS_SOLID, 2, brdCol)
            hOldBr = SelectObject(hdc, hBr)
            hOldPen = SelectObject(hdc, hPen)
            RoundRect hdc, x1, y1, x2, y2, rad, rad
            SelectObject hdc, hOldBr
            SelectObject hdc, hOldPen
            DeleteObject hBr
            DeleteObject hPen

            hBr = GetStockObject(NULL_BRUSH)
            hPen = CreatePen(PS_SOLID, 2, brdCol)
            hOldBr = SelectObject(hdc, hBr)
            hOldPen = SelectObject(hdc, hPen)
            RoundRect hdc, CLng(x1 + ins), CLng(y1 + ins), CLng(x2 - ins), CLng(y2 - ins), CLng(rad * 0.7), CLng(rad * 0.7)
            SelectObject hdc, hOldBr
            SelectObject hdc, hOldPen
            DeleteObject hPen
    End Select

    ' Resolve FHWA Standard Alphabet (Series B-F) or ClearviewHwy 5-W (IA-5)
    Dim serName As String, fFace As String, fWidthR As Double, fWeight As Long, fMixed As Boolean
    serName = GetFhwaFontSeries(sDef, useClearview)
    GetFhwaFontRenderSpec serName, fFace, fWidthR, fWeight, fMixed

    ' Resolve legend text first so symbol knows whether to offset
    Dim legTxt As String
    If Len(Trim$(customLegend)) > 0 Then
        legTxt = customLegend
    Else
        legTxt = sDef.Legend
    End If
    If Len(Trim$(legTxt)) > 0 Then
        legTxt = FormatLegendForFhwa(legTxt, sDef, useClearview)
    End If
    Dim hasLeg As Boolean
    hasLeg = (Len(Trim$(legTxt)) > 0)

    ' Draw symbol if present
    Dim hasSym As Boolean
    hasSym = (Len(Trim$(sDef.Symbol)) > 0 And LCase$(Trim$(sDef.Symbol)) <> "none")
    If hasSym And shp <> "crossbuck" Then
        DrawSymbolPreview hdc, sDef.Symbol, cx, cy, sw, sh, bgCol, fgCol, hasLeg
    End If

    Dim symL As String
    symL = LCase$(Trim$(sDef.Symbol))
    Dim skipText As Boolean
    skipText = (shp = "crossbuck" Or symL = "one_way_left" Or symL = "one_way_right" Or _
                symL = "do_not_enter" Or symL = "rr" Or symL = "rr_circle")

    If Not skipText And hasLeg Then
        Dim tPadX As Long, tPadY As Long
        If shp = "diamond" Then
            If hasSym And (symL = "bike" Or symL = "bike_lane_control" Or symL = "bike_passing" Or symL = "ev_charging" Or symL = "no_phone" Or symL = "keep_right" Or symL = "keep_left" Or symL = "no_parking_top" Or symL = "truck" Or symL = "arrow_up") Then
                DrawDiamondTextBox hdc, legTxt, cx, cy, sw, sh, cy + sh * 0.05, cy + sh * 0.34, fgCol, CLng(sh * 0.14), fFace, fWeight, fWidthR
            ElseIf hasSym And (symL = "arrow_right" Or symL = "arrow_left" Or symL = "arrow_diag_up" Or symL = "arrow_diag_down" Or symL = "arrow_adv_diag" Or symL = "turn_right" Or symL = "turn_left" Or symL = "speed_feedback") Then
                DrawDiamondTextBox hdc, legTxt, cx, cy, sw, sh, cy - sh * 0.34, cy - sh * 0.04, fgCol, CLng(sh * 0.15), fFace, fWeight, fWidthR
            Else
                DrawDiamondTextBox hdc, legTxt, cx, cy, sw, sh, cy - sh * 0.32, cy + sh * 0.32, fgCol, CLng(sh * 0.22), fFace, fWeight, fWidthR
            End If
            skipText = True
        ElseIf shp = "pennant" Then
            DrawCenteredTextBox hdc, legTxt, CLng(x1 + sw * 0.09), CLng(y1 + sh * 0.28), CLng(x1 + sw * 0.55), CLng(y2 - sh * 0.28), fgCol, CLng(sh * 0.18), fFace, fWeight, fWidthR
            skipText = True
        ElseIf shp = "yield" Then
            tPadX = CLng(sw * 0.27): tPadY = CLng(sh * 0.15)
            DrawCenteredTextBox hdc, legTxt, x1 + tPadX, y1 + tPadY, x2 - tPadX, CLng(y1 + sh * 0.48), RGB(193, 18, 31), CLng(sh * 0.16), fFace, fWeight, fWidthR
            skipText = True
        ElseIf shp = "shield" And (symL = "interstate" Or InStr(1, sDef.Code, "M1-1", vbTextCompare) > 0) Then
            DrawCenteredTextBox hdc, "INTERSTATE", x1 + 4, CLng(y1 + sh * 0.06), x2 - 4, CLng(y1 + sh * 0.26), RGB(255, 255, 255), CLng(sh * 0.11), "Arial Narrow", FW_BOLD, 0.66
            Dim shParts() As String: shParts = Split(legTxt, vbLf)
            Dim shNumTxt As String: shNumTxt = shParts(UBound(shParts))
            DrawCenteredTextBox hdc, shNumTxt, x1 + 6, CLng(y1 + sh * 0.30), x2 - 6, CLng(y2 - sh * 0.12), RGB(255, 255, 255), CLng(sh * IIf(Len(Trim$(shNumTxt)) >= 3, 0.30, 0.36)), fFace, fWeight, fWidthR
            skipText = True
        ElseIf shp = "shield" And symL = "us_route" Then
            Dim usParts() As String: usParts = Split(legTxt, vbLf)
            Dim usNumTxt As String: usNumTxt = usParts(UBound(usParts))
            DrawCenteredTextBox hdc, usNumTxt, CLng(x1 + sw * 0.16), CLng(y1 + sh * 0.36), CLng(x2 - sw * 0.16), CLng(y2 - sh * 0.16), RGB(17, 17, 17), CLng(sh * IIf(Len(Trim$(usNumTxt)) >= 3, 0.32, 0.38)), fFace, fWeight, fWidthR
            skipText = True
        Else
            tPadX = CLng(sw * 0.12): tPadY = CLng(sh * 0.12)
        End If
        If Not skipText Then
            If hasSym Then
                If symL = "ev_charging" Or symL = "no_phone" Or symL = "bike" Or symL = "bike_lane_control" Or symL = "keep_right" Or symL = "keep_left" Or symL = "no_parking_top" Or symL = "two_way_left_only" Or symL = "truck" Or symL = "arrow_up" Then
                    ' Symbol at top -> legend in bottom band
                    DrawCenteredTextBox hdc, legTxt, x1 + tPadX, CLng(y2 - sh * 0.38), x2 - tPadX, y2 - tPadY, fgCol, CLng(sh * 0.17), fFace, fWeight, fWidthR
                ElseIf symL = "two_way_left_center" Then
                    DrawCenteredTextBox hdc, "CENTER" & vbLf & "LANE", x1 + tPadX, y1 + tPadY, x2 - tPadX, CLng(y1 + sh * 0.36), fgCol, CLng(sh * 0.13), fFace, fWeight, fWidthR
                    DrawCenteredTextBox hdc, "ONLY", x1 + tPadX, CLng(y2 - sh * 0.28), x2 - tPadX, y2 - tPadY, fgCol, CLng(sh * 0.14), fFace, fWeight, fWidthR
                ElseIf symL = "arrow_right" Or symL = "arrow_left" Or symL = "arrow_diag_up" Or symL = "arrow_diag_down" Or symL = "arrow_adv_diag" Or symL = "double_arrow_horiz" Or symL = "turn_right" Or symL = "turn_left" Or symL = "speed_feedback" Or symL = "wheelchair" Or symL = "bike_passing" Or symL = "ped_push_walk" Or symL = "ped_push_cross" Then
                    ' Symbol at bottom -> legend in top band
                    DrawCenteredTextBox hdc, legTxt, x1 + tPadX, y1 + tPadY, x2 - tPadX, CLng(y1 + sh * 0.46), fgCol, CLng(sh * 0.20), fFace, fWeight, fWidthR
                Else
                    ' Centered legend (no_parking, hm_green, hm_no, low_clearance, us_route, etc.)
                    DrawCenteredTextBox hdc, legTxt, x1 + tPadX, y1 + tPadY, x2 - tPadX, y2 - tPadY, fgCol, CLng(sh * 0.26), fFace, fWeight, fWidthR
                End If
            Else
                Dim pvShsH() As Double, pvShsSer As String, pvLns() As String, pvNL As Long
                pvLns = Split(Replace$(legTxt, vbCrLf, vbLf), vbLf)
                pvNL = UBound(pvLns) - LBound(pvLns) + 1
                If sDef.HeightIn > 0# And GetRegulatoryTextSpec(sDef, pvNL, pvShsH, pvShsSer) Then
                    Dim pFace As String, pWR As Double, pWt As Long, pMix As Boolean
                    GetFhwaFontRenderSpec pvShsSer, pFace, pWR, pWt, pMix
                    Dim boxL As Long, boxT As Long, boxR As Long, boxB As Long
                    boxL = x1 + tPadX: boxT = y1 + tPadY: boxR = x2 - tPadX: boxB = y2 - tPadY
                    Dim pxPerIn As Double: pxPerIn = CDbl(sh) / sDef.HeightIn
                    Dim pPx() As Double: ReDim pPx(0 To pvNL - 1)
                    Dim pMinPx As Double: pMinPx = 1E+30
                    Dim pi As Long
                    For pi = 0 To pvNL - 1
                        pPx(pi) = pvShsH(pi) * pxPerIn * 1.18
                        If pPx(pi) < 5# Then pPx(pi) = 5#
                        If pPx(pi) < pMinPx Then pMinPx = pPx(pi)
                    Next pi
                    Dim pGap As Double: pGap = pMinPx * 0.22
                    If pGap < 1# Then pGap = 1#
                    Dim pTotH As Double: pTotH = 0#
                    For pi = 0 To pvNL - 1: pTotH = pTotH + pPx(pi): Next pi
                    If pvNL > 1 Then pTotH = pTotH + pGap * CDbl(pvNL - 1)
                    Dim maxBoxH As Double: maxBoxH = CDbl(boxB - boxT) * 0.96
                    If pTotH > maxBoxH And pTotH > 0# Then
                        Dim pKV As Double: pKV = maxBoxH / pTotH
                        For pi = 0 To pvNL - 1
                            pPx(pi) = pPx(pi) * pKV
                            If pPx(pi) < 5# Then pPx(pi) = 5#
                        Next pi
                        pGap = pGap * pKV
                        pTotH = maxBoxH
                    End If
                    Dim pY As Double: pY = CDbl(boxT + boxB) / 2# - pTotH / 2#
                    For pi = 0 To pvNL - 1
                        DrawCenteredTextBox hdc, pvLns(pi), boxL, CLng(pY), boxR, CLng(pY + pPx(pi) * 1.08), fgCol, CLng(pPx(pi)), pFace, pWt, pWR
                        pY = pY + pPx(pi) + pGap
                    Next pi
                Else
                    DrawCenteredTextBox hdc, legTxt, x1 + tPadX, y1 + tPadY, x2 - tPadX, y2 - tPadY, fgCol, CLng(sh * 0.28), fFace, fWeight, fWidthR
                End If
            End If
        End If
    End If
End Sub

Private Sub DrawDiamondTextBox(ByVal hdc As LongPtr, ByVal txt As String, _
                               ByVal cx As Double, ByVal cy As Double, ByVal sw As Double, ByVal sh As Double, _
                               ByVal yTop As Double, ByVal yBot As Double, ByVal txtCol As Long, ByVal maxPx As Long, _
                               Optional ByVal fontFace As String = "Arial", _
                               Optional ByVal fontWeight As Long = FW_BOLD, _
                               Optional ByVal widthRatio As Double = 0#)
    If Len(Trim$(txt)) = 0 Then Exit Sub
    Dim lines() As String, nL As Long, i As Long
    lines = Split(txt, vbLf)
    nL = UBound(lines) - LBound(lines) + 1
    Dim boxH As Double: boxH = yBot - yTop
    If boxH < 8# Then Exit Sub

    Dim px As Long, fWid As Long, fits As Boolean, totalH As Double, startY As Double, lineY As Double, availW As Double
    Dim rcMeas As RECT
    Dim hFont As LongPtr, hOldFont As LongPtr
    If maxPx < 6 Then maxPx = 6
    For px = maxPx To 5 Step -1
        If widthRatio > 0# Then fWid = CLng(px * widthRatio * 0.56) Else fWid = 0
        hFont = CreateFontW(-px, fWid, 0, 0, fontWeight, 0, 0, 0, 0, 0, 0, 4, 0, StrPtr(fontFace))
        hOldFont = SelectObject(hdc, hFont)
        totalH = nL * (px * 1.12)
        fits = (totalH <= boxH)
        If fits Then
            startY = (yTop + yBot - totalH) * 0.5
            For i = 0 To nL - 1
                lineY = startY + (i + 0.5) * (px * 1.12)
                Dim dyEdge As Double
                dyEdge = Abs(lineY - cy) + px * 0.42
                availW = sw * (0.80 - 2# * (dyEdge / sh))
                If availW < 4# Then
                    fits = False: Exit For
                End If
                rcMeas.Left = 0: rcMeas.Top = 0: rcMeas.Right = 0: rcMeas.Bottom = 0
                DrawTextW hdc, StrPtr(lines(i)), Len(lines(i)), rcMeas, DT_CALCRECT Or DT_SINGLELINE Or DT_NOPREFIX
                If (rcMeas.Right - rcMeas.Left) > availW Then
                    fits = False: Exit For
                End If
            Next i
        End If
        SelectObject hdc, hOldFont
        DeleteObject hFont
        If fits Then Exit For
    Next px
    If px < 5 Then px = 5

    If widthRatio > 0# Then fWid = CLng(px * widthRatio * 0.56) Else fWid = 0
    hFont = CreateFontW(-px, fWid, 0, 0, fontWeight, 0, 0, 0, 0, 0, 0, 4, 0, StrPtr(fontFace))
    hOldFont = SelectObject(hdc, hFont)
    SetBkMode hdc, TRANSPARENT
    SetTextColor hdc, txtCol
    totalH = nL * (px * 1.12)
    startY = (yTop + yBot - totalH) * 0.5
    Dim rc As RECT
    For i = 0 To nL - 1
        rc.Left = CLng(cx - sw * 0.45): rc.Right = CLng(cx + sw * 0.45)
        rc.Top = CLng(startY + i * (px * 1.12)): rc.Bottom = CLng(rc.Top + px * 1.25)
        DrawTextW hdc, StrPtr(lines(i)), Len(lines(i)), rc, DT_CENTER Or DT_VCENTER Or DT_SINGLELINE Or DT_NOPREFIX
    Next i
    SelectObject hdc, hOldFont
    DeleteObject hFont
End Sub

Private Sub ClipPolyToRectGdi(ByRef inX() As Double, ByRef inY() As Double, ByVal inN As Long, _
                              ByVal minX As Double, ByVal maxX As Double, _
                              ByVal minY As Double, ByVal maxY As Double, _
                              ByRef outPts() As POINTAPI, ByRef outN As Long)
    Dim curX() As Double, curY() As Double, curN As Long
    Dim nxtX() As Double, nxtY() As Double, nxtN As Long
    ReDim curX(0 To inN + 16): ReDim curY(0 To inN + 16)
    Dim i As Long
    For i = 0 To inN - 1
        curX(i) = inX(i): curY(i) = inY(i)
    Next i
    curN = inN

    Dim edge As Long
    For edge = 0 To 3
        If curN < 3 Then Exit For
        ReDim nxtX(0 To curN * 2 + 4): ReDim nxtY(0 To curN * 2 + 4)
        nxtN = 0
        Dim sx As Double, sy As Double, ex As Double, ey As Double
        Dim sIn As Boolean, eIn As Boolean, t As Double, ix As Double, iy As Double
        sx = curX(curN - 1): sy = curY(curN - 1)
        For i = 0 To curN - 1
            ex = curX(i): ey = curY(i)
            Select Case edge
                Case 0: sIn = (sx >= minX): eIn = (ex >= minX)
                Case 1: sIn = (sx <= maxX): eIn = (ex <= maxX)
                Case 2: sIn = (sy >= minY): eIn = (ey >= minY)
                Case 3: sIn = (sy <= maxY): eIn = (ey <= maxY)
            End Select
            If sIn <> eIn Then
                Select Case edge
                    Case 0: t = (minX - sx) / (ex - sx): ix = minX: iy = sy + t * (ey - sy)
                    Case 1: t = (maxX - sx) / (ex - sx): ix = maxX: iy = sy + t * (ey - sy)
                    Case 2: t = (minY - sy) / (ey - sy): ix = sx + t * (ex - sx): iy = minY
                    Case 3: t = (maxY - sy) / (ey - sy): ix = sx + t * (ex - sx): iy = maxY
                End Select
                nxtX(nxtN) = ix: nxtY(nxtN) = iy: nxtN = nxtN + 1
            End If
            If eIn Then
                nxtX(nxtN) = ex: nxtY(nxtN) = ey: nxtN = nxtN + 1
            End If
            sx = ex: sy = ey
        Next i
        ReDim curX(0 To nxtN + 4): ReDim curY(0 To nxtN + 4)
        For i = 0 To nxtN - 1
            curX(i) = nxtX(i): curY(i) = nxtY(i)
        Next i
        curN = nxtN
    Next edge

    outN = curN
    If outN >= 3 Then
        ReDim outPts(0 To outN - 1)
        For i = 0 To outN - 1
            outPts(i).x = CLng(curX(i))
            outPts(i).y = CLng(curY(i))
        Next i
    End If
End Sub

Private Sub DrawStripedMarkerGdi(ByVal hdc As LongPtr, ByVal code As String, _
                                 ByVal x1 As Long, ByVal y1 As Long, _
                                 ByVal x2 As Long, ByVal y2 As Long, _
                                 ByVal colBlack As Long)
    ' MUTCD 2C.70 Type 3 Object Markers (12x36) in GDI (+Y down)
    ' OM3-L: \ (downward to right), OM3-R: / (downward to left), OM3-C: ^ (chevron downward to both sides)
    Dim sw As Double, sh As Double, cx As Double, cy As Double, hw As Double
    sw = CDbl(x2 - x1): sh = CDbl(y2 - y1)
    cx = (CDbl(x1) + CDbl(x2)) * 0.5
    cy = (CDbl(y1) + CDbl(y2)) * 0.5
    hw = sw * 0.5
    Dim bandY As Double, periodY As Double
    bandY = sw * 0.35355339
    periodY = 2# * bandY
    Dim kMax As Long
    kMax = CLng((sh + sw) / periodY) + 2

    Dim isCenter As Boolean, isRight As Boolean
    isCenter = (InStr(1, code, "OM3-C", vbTextCompare) > 0)
    isRight = (InStr(1, code, "OM3-R", vbTextCompare) > 0)

    Dim k As Long, sy0 As Double, sy1 As Double
    Dim px(0 To 3) As Double, py(0 To 3) As Double
    Dim pts() As POINTAPI, pn As Long

    For k = -kMax To kMax
        sy0 = cy + CDbl(k) * periodY
        sy1 = sy0 + bandY
        If isCenter Then
            ' Left half [x1, cx]: / sloping down-left (left edge lower = larger Y, center higher = smaller Y)
            px(0) = CDbl(x1): py(0) = sy0 + hw
            px(1) = cx:       py(1) = sy0
            px(2) = cx:       py(2) = sy1
            px(3) = CDbl(x1): py(3) = sy1 + hw
            ClipPolyToRectGdi px, py, 4, CDbl(x1), cx, CDbl(y1), CDbl(y2), pts, pn
            If pn >= 3 Then DrawFilledPoly hdc, pts, pn, colBlack, -1, 0
            ' Right half [cx, x2]: \ sloping down-right (center higher = smaller Y, right edge lower = larger Y)
            px(0) = cx:       py(0) = sy0
            px(1) = CDbl(x2): py(1) = sy0 + hw
            px(2) = CDbl(x2): py(2) = sy1 + hw
            px(3) = cx:       py(3) = sy1
            ClipPolyToRectGdi px, py, 4, cx, CDbl(x2), CDbl(y1), CDbl(y2), pts, pn
            If pn >= 3 Then DrawFilledPoly hdc, pts, pn, colBlack, -1, 0
        ElseIf isRight Then
            ' OM3-R: / downward to left (left edge larger Y, right edge smaller Y)
            px(0) = CDbl(x1): py(0) = sy0 + hw
            px(1) = CDbl(x2): py(1) = sy0 - hw
            px(2) = CDbl(x2): py(2) = sy1 - hw
            px(3) = CDbl(x1): py(3) = sy1 + hw
            ClipPolyToRectGdi px, py, 4, CDbl(x1), CDbl(x2), CDbl(y1), CDbl(y2), pts, pn
            If pn >= 3 Then DrawFilledPoly hdc, pts, pn, colBlack, -1, 0
        Else
            ' OM3-L: \ downward to right (left edge smaller Y, right edge larger Y)
            px(0) = CDbl(x1): py(0) = sy0 - hw
            px(1) = CDbl(x2): py(1) = sy0 + hw
            px(2) = CDbl(x2): py(2) = sy1 + hw
            px(3) = CDbl(x1): py(3) = sy1 - hw
            ClipPolyToRectGdi px, py, 4, CDbl(x1), CDbl(x2), CDbl(y1), CDbl(y2), pts, pn
            If pn >= 3 Then DrawFilledPoly hdc, pts, pn, colBlack, -1, 0
        End If
    Next k
End Sub
