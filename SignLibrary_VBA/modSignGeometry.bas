Attribute VB_Name = "modSignGeometry"
Option Explicit

' =============================================================================
' MicroStation VBA Sign Geometry & Tag Metadata Builder
' Matches sign_library.py (MUTCD 11th Ed. + VDOT VWAPM 2026)
' Created by Robert Ratliff
' =============================================================================

Public Const SIGN_TAGSET_NAME As String = "SignLibrary"
Public Const ITEM_LIB_NAME As String = "SignLibrary"
Public Const ITEM_TYPE_NAME As String = "TrafficSign"
Public Const TED_LEVEL_PROPOSED As String = "TRAF_GN_DES_SI"
Public Const TED_LEVEL_EXISTING As String = "TRAF_EX_DES_SI"
Private Const PI_VAL As Double = 3.14159265358979

Public Function GetUorsPerInch() As Double
    ' ActiveModelReference.UORsPerMasterUnit / inches per master unit
    ' Works cleanly across Feet (12 in/ft), Inches (1 in/in), and Meters (39.37007874 in/m)
    Dim uName As String
    uName = LCase$(ActiveModelReference.MasterUnit.Label)
    If InStr(uName, "m") > 0 And InStr(uName, "mm") = 0 And InStr(uName, "mi") = 0 Then
        GetUorsPerInch = 0.0254
    ElseIf InStr(uName, "mm") > 0 Then
        GetUorsPerInch = 25.4
    ElseIf InStr(uName, "in") > 0 Or InStr(uName, """") > 0 Then
        GetUorsPerInch = 1#
    Else
        ' Default: US Survey Feet / International Feet (1 inch = 1/12 master unit)
        GetUorsPerInch = 1# / 12#
    End If
End Function

Public Function DgnColorFromHex(ByVal hexCol As String) As Long
    On Error GoTo Fallback
    DgnColorFromHex = ActiveModelReference.InternalColorFromRGBColor(HexToRGBLong(hexCol))
    Exit Function
Fallback:
    DgnColorFromHex = 0
End Function

Private Function RotPt(ByVal lx As Double, ByVal ly As Double, ByVal angRad As Double, ByRef origin As Point3d) As Point3d
    Dim ca As Double, sa As Double
    ca = Cos(angRad)
    sa = Sin(angRad)
    RotPt.X = origin.X + (lx * ca - ly * sa)
    RotPt.Y = origin.Y + (lx * sa + ly * ca)
    RotPt.Z = origin.Z
End Function

Private Function MakePolygonShape(ByRef xs() As Double, ByRef ys() As Double, _
                                  ByRef origin As Point3d, ByVal angRad As Double, _
                                  ByVal strokeCol As Long, ByVal fillCol As Long, _
                                  Optional ByVal doFill As Boolean = True, _
                                  Optional ByVal lineWeight As Long = 2) As ShapeElement
    Set MakePolygonShape = MakePolyShape(xs, ys, UBound(xs) - LBound(xs) + 1, origin, angRad, strokeCol, fillCol, doFill, lineWeight)
End Function

Private Function MakePolyShape(ByRef xs() As Double, ByRef ys() As Double, ByVal nPts As Long, _
                               ByRef origin As Point3d, ByVal angRad As Double, _
                               ByVal strokeCol As Long, ByVal fillCol As Long, _
                               Optional ByVal doFill As Boolean = True, _
                               Optional ByVal lineWeight As Long = 2) As ShapeElement
    Dim pts() As Point3d
    Dim i As Long, j As Long
    Dim area2 As Double
    area2 = 0#
    If nPts >= 3 Then
        For i = 0 To nPts - 1
            j = (i + 1) Mod nPts
            area2 = area2 + (xs(i) * ys(j) - xs(j) * ys(i))
        Next i
    End If
    ReDim pts(0 To nPts - 1)
    If area2 < 0# Then
        For i = 0 To nPts - 1
            pts(i) = RotPt(xs(nPts - 1 - i), ys(nPts - 1 - i), angRad, origin)
        Next i
    Else
        For i = 0 To nPts - 1
            pts(i) = RotPt(xs(i), ys(i), angRad, origin)
        Next i
    End If
    Dim shp As ShapeElement
    Set shp = CreateShapeElement1(Nothing, pts, IIf(doFill, msdFillModeFilled, msdFillModeNotFilled))
    shp.Color = strokeCol
    shp.LineWeight = lineWeight
    If doFill Then
        shp.FillColor = fillCol
    End If
    Set MakePolyShape = shp
End Function

Private Function MakeRectShape(ByVal cx As Double, ByVal cy As Double, ByVal rw As Double, ByVal rh As Double, _
                               ByRef origin As Point3d, ByVal angRad As Double, _
                               ByVal strokeCol As Long, ByVal fillCol As Long, _
                               Optional ByVal doFill As Boolean = True, _
                               Optional ByVal lineWeight As Long = 1) As ShapeElement
    Dim xs(0 To 3) As Double, ys(0 To 3) As Double
    Dim hw As Double, hh As Double
    hw = rw / 2#: hh = rh / 2#
    xs(0) = cx - hw: ys(0) = cy - hh
    xs(1) = cx + hw: ys(1) = cy - hh
    xs(2) = cx + hw: ys(2) = cy + hh
    xs(3) = cx - hw: ys(3) = cy + hh
    Set MakeRectShape = MakePolyShape(xs, ys, 4, origin, angRad, strokeCol, fillCol, doFill, lineWeight)
End Function

Private Function MakeCircleShape(ByVal cx As Double, ByVal cy As Double, ByVal r As Double, _
                                 ByVal segs As Long, ByRef origin As Point3d, ByVal angRad As Double, _
                                 ByVal strokeCol As Long, ByVal fillCol As Long, _
                                 Optional ByVal doFill As Boolean = True, _
                                 Optional ByVal lineWeight As Long = 1) As ShapeElement
    Dim xs() As Double, ys() As Double
    Dim i As Long, a As Double
    ReDim xs(0 To segs - 1): ReDim ys(0 To segs - 1)
    For i = 0 To segs - 1
        a = 2# * PI_VAL * CDbl(i) / CDbl(segs)
        xs(i) = cx + r * Cos(a)
        ys(i) = cy + r * Sin(a)
    Next i
    Set MakeCircleShape = MakePolyShape(xs, ys, segs, origin, angRad, strokeCol, fillCol, doFill, lineWeight)
End Function

Private Function MakeBarShape(ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double, _
                              ByVal thick As Double, ByRef origin As Point3d, ByVal angRad As Double, _
                              ByVal fillCol As Long) As ShapeElement
    Dim dx As Double, dy As Double, L As Double, nx As Double, ny As Double
    dx = x2 - x1: dy = y2 - y1
    L = Sqr(dx * dx + dy * dy)
    If L < 0.000001 Then Exit Function
    nx = -dy / L * (thick / 2#)
    ny = dx / L * (thick / 2#)
    Dim xs(0 To 3) As Double, ys(0 To 3) As Double
    xs(0) = x1 + nx: ys(0) = y1 + ny
    xs(1) = x2 + nx: ys(1) = y2 + ny
    xs(2) = x2 - nx: ys(2) = y2 - ny
    xs(3) = x1 - nx: ys(3) = y1 - ny
    Set MakeBarShape = MakePolyShape(xs, ys, 4, origin, angRad, fillCol, fillCol, True, 0)
End Function

Private Function MakeRibbonShape(ByRef px() As Double, ByRef py() As Double, ByVal nPts As Long, _
                                 ByVal thick As Double, ByRef origin As Point3d, ByVal angRad As Double, _
                                 ByVal fillCol As Long) As ShapeElement
    ' Build a single continuous closed polygon ribbon of constant width along centerline (px, py)
    ' with mitered bisector joints (clamped to avoid spikes) - zero gaps or corner notches!
    If nPts < 2 Then Exit Function
    Dim hw As Double: hw = thick * 0.5
    Dim lx() As Double, ly() As Double, rx() As Double, ry() As Double
    ReDim lx(0 To nPts - 1): ReDim ly(0 To nPts - 1)
    ReDim rx(0 To nPts - 1): ReDim ry(0 To nPts - 1)

    Dim i As Long
    Dim dx1 As Double, dy1 As Double, l1 As Double, nx1 As Double, ny1 As Double
    Dim dx2 As Double, dy2 As Double, l2 As Double, nx2 As Double, ny2 As Double
    Dim bx As Double, by As Double, bl As Double, dotN As Double, mLen As Double

    For i = 0 To nPts - 1
        If i = 0 Then
            dx1 = px(1) - px(0): dy1 = py(1) - py(0)
            l1 = Sqr(dx1 * dx1 + dy1 * dy1)
            If l1 < 0.000001 Then l1 = 1#
            nx1 = -dy1 / l1: ny1 = dx1 / l1
            lx(i) = px(i) + nx1 * hw: ly(i) = py(i) + ny1 * hw
            rx(i) = px(i) - nx1 * hw: ry(i) = py(i) - ny1 * hw
        ElseIf i = nPts - 1 Then
            dx1 = px(i) - px(i - 1): dy1 = py(i) - py(i - 1)
            l1 = Sqr(dx1 * dx1 + dy1 * dy1)
            If l1 < 0.000001 Then l1 = 1#
            nx1 = -dy1 / l1: ny1 = dx1 / l1
            lx(i) = px(i) + nx1 * hw: ly(i) = py(i) + ny1 * hw
            rx(i) = px(i) - nx1 * hw: ry(i) = py(i) - ny1 * hw
        Else
            dx1 = px(i) - px(i - 1): dy1 = py(i) - py(i - 1)
            l1 = Sqr(dx1 * dx1 + dy1 * dy1)
            If l1 < 0.000001 Then l1 = 1#
            nx1 = -dy1 / l1: ny1 = dx1 / l1

            dx2 = px(i + 1) - px(i): dy2 = py(i + 1) - py(i)
            l2 = Sqr(dx2 * dx2 + dy2 * dy2)
            If l2 < 0.000001 Then l2 = 1#
            nx2 = -dy2 / l2: ny2 = dx2 / l2

            bx = nx1 + nx2: by = ny1 + ny2
            bl = Sqr(bx * bx + by * by)
            If bl < 0.000001 Then
                bx = nx1: by = ny1: mLen = hw
            Else
                bx = bx / bl: by = by / bl
                dotN = bx * nx1 + by * ny1
                If dotN < 0.55 Then dotN = 0.55
                mLen = hw / dotN
                If mLen > hw * 1.45 Then mLen = hw * 1.45
            End If
            lx(i) = px(i) + bx * mLen: ly(i) = py(i) + by * mLen
            rx(i) = px(i) - bx * mLen: ry(i) = py(i) - by * mLen
        End If
    Next i

    Dim ox() As Double, oy() As Double, tot As Long
    tot = nPts * 2
    ReDim ox(0 To tot - 1): ReDim oy(0 To tot - 1)
    For i = 0 To nPts - 1
        ox(i) = lx(i): oy(i) = ly(i)
        ox(tot - 1 - i) = rx(i): oy(tot - 1 - i) = ry(i)
    Next i
    Set MakeRibbonShape = MakePolyShape(ox, oy, tot, origin, angRad, fillCol, fillCol, True, 0)
End Function

Private Sub AppendElem(ByRef arr() As Element, ByRef cnt As Long, ByVal el As Element)
    If el Is Nothing Then Exit Sub
    cnt = cnt + 1
    ReDim Preserve arr(0 To cnt - 1)
    Set arr(cnt - 1) = el
End Sub

Private Sub GetShapeVertices(ByVal shpType As String, ByVal w As Double, ByVal h As Double, _
                             ByVal inset As Double, ByRef xs() As Double, ByRef ys() As Double, ByRef nPts As Long)
    Dim hw As Double, hh As Double, r As Double, c As Double, s As Double, i As Long, a As Double
    hw = (w * inset) / 2#
    hh = (h * inset) / 2#
    Select Case LCase$(shpType)
        Case "octagon"
            r = IIf(hw < hh, hw, hh)
            c = r * Tan(PI_VAL / 8#)
            nPts = 8: ReDim xs(0 To 7): ReDim ys(0 To 7)
            xs(0) = -c: ys(0) = hh:  xs(1) = c: ys(1) = hh
            xs(2) = r:  ys(2) = c:   xs(3) = r: ys(3) = -c
            xs(4) = c:  ys(4) = -hh: xs(5) = -c: ys(5) = -hh
            xs(6) = -r: ys(6) = -c:  xs(7) = -r: ys(7) = c
        Case "diamond"
            nPts = 4: ReDim xs(0 To 3): ReDim ys(0 To 3)
            xs(0) = 0#: ys(0) = hh:  xs(1) = hw: ys(1) = 0#
            xs(2) = 0#: ys(2) = -hh: xs(3) = -hw: ys(3) = 0#
        Case "yield"
            nPts = 3: ReDim xs(0 To 2): ReDim ys(0 To 2)
            xs(0) = -hw: ys(0) = hh: xs(1) = hw: ys(1) = hh: xs(2) = 0#: ys(2) = -hh
        Case "pennant"
            nPts = 3: ReDim xs(0 To 2): ReDim ys(0 To 2)
            xs(0) = -hw: ys(0) = hh: xs(1) = hw: ys(1) = 0#: xs(2) = -hw: ys(2) = -hh
        Case "pentagon"
            nPts = 5: ReDim xs(0 To 4): ReDim ys(0 To 4)
            xs(0) = 0#: ys(0) = hh: xs(1) = hw: ys(1) = hh * 0.2
            xs(2) = hw * 0.78: ys(2) = -hh: xs(3) = -hw * 0.78: ys(3) = -hh
            xs(4) = -hw: ys(4) = hh * 0.2
        Case "circle"
            r = IIf(hw < hh, hw, hh)
            nPts = 28: ReDim xs(0 To 27): ReDim ys(0 To 27)
            For i = 0 To 27
                a = 2# * PI_VAL * CDbl(i) / 28#
                xs(i) = r * Cos(a): ys(i) = r * Sin(a)
            Next i
        Case "shield"
            ' Official MUTCD M1-1 smooth 40-vertex Interstate shield (twin top scallops + curved sides)
            Dim st As Double, su As Double, si As Long, spIdx As Long
            nPts = 40: ReDim xs(0 To 39): ReDim ys(0 To 39)
            spIdx = 0
            ' Left top scallop: (-0.80,0.96) -> ctrl (-0.40,0.80) -> (0,1.00)
            For si = 0 To 6
                st = CDbl(si) / 6#: su = 1# - st
                xs(spIdx) = (su * su * (-0.8#) + 2# * su * st * (-0.4#) + st * st * 0#) * hw
                ys(spIdx) = (su * su * 0.96 + 2# * su * st * 0.8# + st * st * 1#) * hh
                spIdx = spIdx + 1
            Next si
            ' Right top scallop: (0,1.00) -> ctrl (0.40,0.80) -> (0.80,0.96)
            For si = 1 To 6
                st = CDbl(si) / 6#: su = 1# - st
                xs(spIdx) = (su * su * 0# + 2# * su * st * 0.4# + st * st * 0.8#) * hw
                ys(spIdx) = (su * su * 1# + 2# * su * st * 0.8# + st * st * 0.96) * hh
                spIdx = spIdx + 1
            Next si
            ' Right outer curve: (0.80,0.96) -> c1 (1.06,0.32) -> c2 (0.90,-0.56) -> (0,-0.98)
            For si = 1 To 14
                st = CDbl(si) / 14#: su = 1# - st
                xs(spIdx) = (su * su * su * 0.8# + 3# * su * su * st * 1.06 + 3# * su * st * st * 0.9# + st * st * st * 0#) * hw
                ys(spIdx) = (su * su * su * 0.96 + 3# * su * su * st * 0.32 + 3# * su * st * st * (-0.56) + st * st * st * (-0.98)) * hh
                spIdx = spIdx + 1
            Next si
            ' Left outer curve: (0,-0.98) -> c1 (-0.90,-0.56) -> c2 (-1.06,0.32) -> (-0.80,0.96)
            For si = 1 To 13
                st = CDbl(si) / 14#: su = 1# - st
                xs(spIdx) = (su * su * su * 0# + 3# * su * su * st * (-0.9#) + 3# * su * st * st * (-1.06) + st * st * st * (-0.8#)) * hw
                ys(spIdx) = (su * su * su * (-0.98) + 3# * su * su * st * (-0.56) + 3# * su * st * st * 0.32 + st * st * st * 0.96) * hh
                spIdx = spIdx + 1
            Next si
        Case "crossbuck"
            ' Official MUTCD R15-1 12-vertex 90-degree X-Crossbuck
            Dim L As Double, t As Double, c45 As Double, n As Double
            s = IIf(w < h, w, h)
            L = s * IIf(inset >= 0.99, 0.5, 0.482)
            t = s * IIf(inset >= 0.99, 0.094, 0.078)
            c45 = Sqr(0.5): n = t * Sqr(2#)
            nPts = 12: ReDim xs(0 To 11): ReDim ys(0 To 11)
            xs(0) = L * c45 - t * c45:  ys(0) = L * c45 + t * c45
            xs(1) = L * c45 + t * c45:  ys(1) = L * c45 - t * c45
            xs(2) = n:                  ys(2) = 0#
            xs(3) = L * c45 + t * c45:  ys(3) = -L * c45 + t * c45
            xs(4) = L * c45 - t * c45:  ys(4) = -L * c45 - t * c45
            xs(5) = 0#:                 ys(5) = -n
            xs(6) = -L * c45 + t * c45: ys(6) = -L * c45 - t * c45
            xs(7) = -L * c45 - t * c45: ys(7) = -L * c45 + t * c45
            xs(8) = -n:                 ys(8) = 0#
            xs(9) = -L * c45 - t * c45: ys(9) = L * c45 - t * c45
            xs(10) = -L * c45 + t * c45: ys(10) = L * c45 + t * c45
            xs(11) = 0#:                ys(11) = n
        Case Else
            nPts = 4: ReDim xs(0 To 3): ReDim ys(0 To 3)
            xs(0) = -hw: ys(0) = -hh: xs(1) = hw: ys(1) = -hh
            xs(2) = hw:  ys(2) = hh:  xs(3) = -hw: ys(3) = hh
    End Select
End Sub

Private Function MakeArrowShape(ByVal cx As Double, ByVal cy As Double, ByVal aw As Double, ByVal ah As Double, _
                                ByVal dirName As String, ByRef origin As Point3d, ByVal angRad As Double, _
                                ByVal fillCol As Long) As ShapeElement
    Dim xs(0 To 6) As Double, ys(0 To 6) As Double
    Dim hw As Double, hh As Double, st As Double
    hw = aw / 2#: hh = ah / 2#
    Select Case LCase$(dirName)
        Case "arrow_right"
            st = hh * 0.34
            xs(0) = cx - hw: ys(0) = cy - st: xs(1) = cx + hw * 0.15: ys(1) = cy - st
            xs(2) = cx + hw * 0.15: ys(2) = cy - hh: xs(3) = cx + hw: ys(3) = cy
            xs(4) = cx + hw * 0.15: ys(4) = cy + hh: xs(5) = cx + hw * 0.15: ys(5) = cy + st
            xs(6) = cx - hw: ys(6) = cy + st
        Case "arrow_left"
            st = hh * 0.34
            xs(0) = cx + hw: ys(0) = cy - st: xs(1) = cx - hw * 0.15: ys(1) = cy - st
            xs(2) = cx - hw * 0.15: ys(2) = cy - hh: xs(3) = cx - hw: ys(3) = cy
            xs(4) = cx - hw * 0.15: ys(4) = cy + hh: xs(5) = cx - hw * 0.15: ys(5) = cy + st
            xs(6) = cx + hw: ys(6) = cy + st
        Case "arrow_down"
            st = hw * 0.34
            xs(0) = cx - st: ys(0) = cy + hh: xs(1) = cx - st: ys(1) = cy - hh * 0.15
            xs(2) = cx - hw: ys(2) = cy - hh * 0.15: xs(3) = cx: ys(3) = cy - hh
            xs(4) = cx + hw: ys(4) = cy - hh * 0.15: xs(5) = cx + st: ys(5) = cy - hh * 0.15
            xs(6) = cx + st: ys(6) = cy + hh
        Case Else ' arrow_up
            st = hw * 0.34
            xs(0) = cx - st: ys(0) = cy - hh: xs(1) = cx - st: ys(1) = cy + hh * 0.15
            xs(2) = cx - hw: ys(2) = cy + hh * 0.15: xs(3) = cx: ys(3) = cy + hh
            xs(4) = cx + hw: ys(4) = cy + hh * 0.15: xs(5) = cx + st: ys(5) = cy + hh * 0.15
            xs(6) = cx + st: ys(6) = cy - hh
    End Select
    Set MakeArrowShape = MakePolyShape(xs, ys, 7, origin, angRad, fillCol, fillCol, True, 0)
End Function

Private Function MakeDiagArrowShape(ByVal cx As Double, ByVal cy As Double, ByVal arrowLen As Double, _
                                    ByVal arrowW As Double, ByVal diagDeg As Double, _
                                    ByRef origin As Point3d, ByVal angRad As Double, _
                                    ByVal fillCol As Long) As ShapeElement
    Dim hw As Double, hh As Double, st As Double
    hw = arrowLen * 0.5: hh = arrowW * 0.5: st = hh * 0.34
    Dim bx(0 To 6) As Double, by(0 To 6) As Double
    bx(0) = -hw:        by(0) = -st
    bx(1) = hw * 0.12:  by(1) = -st
    bx(2) = hw * 0.12:  by(2) = -hh
    bx(3) = hw:         by(3) = 0#
    bx(4) = hw * 0.12:  by(4) = hh
    bx(5) = hw * 0.12:  by(5) = st
    bx(6) = -hw:        by(6) = st
    Dim rad As Double, ca As Double, sa As Double, i As Long
    rad = diagDeg * 3.14159265358979 / 180#
    ca = Cos(rad): sa = Sin(rad)
    Dim xs(0 To 6) As Double, ys(0 To 6) As Double
    For i = 0 To 6
        xs(i) = cx + bx(i) * ca - by(i) * sa
        ys(i) = cy + bx(i) * sa + by(i) * ca
    Next i
    Set MakeDiagArrowShape = MakePolyShape(xs, ys, 7, origin, angRad, fillCol, fillCol, True, 0)
End Function

Private Function ResolveDgnFont(ByVal seriesName As String, ByRef wScaleOut As Double, _
                                ByVal fallbackWidthRatio As Double) As Font
    Dim candidates As Variant
    Select Case seriesName
        Case "ClearviewHwy 5-W"
            candidates = Array("ClearviewHwy 5-W", "ClearviewHwy 5-W-R", "Bahnschrift SemiBold", "Segoe UI Semibold", "Arial")
        Case "FHWA Series B"
            candidates = Array("Highway B", "Highway Gothic Narrow", "Roadgeek 2005 Series B", "FHWA Series B", "Arial Narrow", "Arial")
        Case "FHWA Series C"
            candidates = Array("Highway C", "Highway Gothic Condensed", "Roadgeek 2005 Series C", "FHWA Series C", "Arial Narrow", "Arial")
        Case "FHWA Series E"
            candidates = Array("Highway E", "Highway Gothic Wide", "Roadgeek 2005 Series E", "FHWA Series E", "Arial")
        Case "FHWA Series E(M)"
            candidates = Array("Highway E Mod", "Highway Gothic Expanded", "Roadgeek 2005 Series EM", "FHWA Series E(M)", "Arial")
        Case "FHWA Series F"
            candidates = Array("Highway F", "Roadgeek 2005 Series F", "FHWA Series F", "Highway Gothic Wide", "Arial Black", "Arial")
        Case Else ' FHWA Series D
            candidates = Array("Highway D", "Highway Gothic", "Roadgeek 2005 Series D", "FHWA Series D", "Arial")
    End Select
    wScaleOut = fallbackWidthRatio
    Dim i As Long, fnt As Font, fam As String
    For i = LBound(candidates) To UBound(candidates)
        fam = CStr(candidates(i))
        On Error Resume Next
        Set fnt = Nothing
        Set fnt = ActiveDesignFile.Fonts(fam)
        On Error GoTo 0
        If Not fnt Is Nothing Then
            ' Native Highway/FHWA/Clearview/Roadgeek fonts already encode their series aspect ratio (1:1).
            ' Arial Narrow is already ~0.82x condensed; compensate so glyphs are not double-narrowed.
            If Left$(fam, 8) = "Highway " Or Left$(fam, 9) = "Clearview" Or Left$(fam, 8) = "Roadgeek" Or Left$(fam, 5) = "FHWA " Then
                wScaleOut = 1#
            ElseIf LCase$(fam) = "arial narrow" Then
                wScaleOut = fallbackWidthRatio / 0.82
                If wScaleOut > 1# Then wScaleOut = 1#
            Else
                wScaleOut = fallbackWidthRatio
            End If
            Set ResolveDgnFont = fnt
            Exit Function
        End If
    Next i
End Function

Private Function MakeTextElem(ByVal txt As String, ByVal lx As Double, ByVal ly As Double, _
                              ByRef origin As Point3d, ByVal angRad As Double, _
                              ByVal txtH As Double, ByVal colIdx As Long, _
                              Optional ByVal extraRotRad As Double = 0#, _
                              Optional ByVal seriesName As String = "FHWA Series D", _
                              Optional ByVal maxW As Double = 0#) As TextElement
    Dim pt As Point3d
    pt = RotPt(lx, ly, angRad, origin)
    Dim rm As Matrix3d
    rm = Matrix3dFromAxisAndRotationAngle(2, angRad + extraRotRad)
    Dim te As TextElement
    Set te = CreateTextElement1(Nothing, txt, pt, Matrix3dIdentity)

    Dim winFace As String, widthRatio As Double, gdiWt As Long, isMix As Boolean
    GetFhwaFontRenderSpec seriesName, winFace, widthRatio, gdiWt, isMix

    Dim wScale As Double, fnt As Font
    Set fnt = ResolveDgnFont(seriesName, wScale, widthRatio)

    ' MicroStation VBA returns a copy from te.TextStyle; must mutate copy and assign back!
    Dim ts As TextStyle
    Set ts = te.TextStyle
    ts.Height = txtH
    ts.Width = txtH * wScale
    ts.Justification = msdTextJustificationCenterCenter
    ts.NodeJustification = msdTextJustificationCenterCenter
    ts.IsBold = (seriesName <> "ClearviewHwy 5-W" And wScale < 0.999)
    If Not fnt Is Nothing Then Set ts.Font = fnt
    te.TextStyle = ts

    ' Measure real MicroStation TrueType width unrotated; if it exceeds maxW, scale to fit
    ' cleanly inside the inner border and re-center in case TrueType width scaling shifted origin.
    If maxW > 0# Then
        Dim fitMaxW As Double: fitMaxW = maxW * 0.92
        Dim actualW As Double
        actualW = te.Range.High.X - te.Range.Low.X
        If actualW > fitMaxW And actualW > 0.000001 Then
            Set ts = te.TextStyle
            ts.Width = ts.Width * (fitMaxW / actualW)
            If ts.Height > 0.000001 And (ts.Width / ts.Height) < 0.52 Then
                ts.Height = ts.Width / 0.52
            End If
            te.TextStyle = ts
        End If
    End If

    Dim curCx As Double, curCy As Double, adjPt As Point3d
    curCx = 0.5 * (te.Range.Low.X + te.Range.High.X)
    curCy = 0.5 * (te.Range.Low.Y + te.Range.High.Y)
    adjPt = pt
    adjPt.X = pt.X + (pt.X - curCx)
    adjPt.Y = pt.Y + (pt.Y - curCy)
    te.Origin = adjPt

    If Abs(angRad + extraRotRad) > 0.000001 Then
        te.RotateAboutZ pt, angRad + extraRotRad
    End If
    te.Color = colIdx
    Set MakeTextElem = te
End Function

Private Sub AddFhwaSilhouette(ByRef elems() As Element, ByRef cnt As Long, _
                              ByVal symName As String, ByVal sc As Double, ByVal yOff As Double, _
                              ByRef origin As Point3d, ByVal angRad As Double, _
                              ByVal fgCol As Long, ByVal bgCol As Long)
    Dim raw As String
    raw = GetFhwaSilhouetteData(symName)
    If Len(raw) = 0 Then Exit Sub
    Dim polys() As String, pIdx As Long
    polys = Split(raw, "|")
    For pIdx = LBound(polys) To UBound(polys)
        Dim part As String
        part = polys(pIdx)
        If Len(part) > 3 Then
            Dim isHole As Boolean
            isHole = (Left$(part, 2) = "H:")
            Dim coords() As String
            coords = Split(Mid$(part, 3), ";")
            Dim n As Long
            n = UBound(coords) - LBound(coords) + 1
            If n >= 3 Then
                Dim xs() As Double, ys() As Double, k As Long, xy() As String
                ReDim xs(0 To n - 1): ReDim ys(0 To n - 1)
                For k = 0 To n - 1
                    xy = Split(coords(k), ",")
                    xs(k) = Val(xy(0)) * sc
                    ys(k) = yOff + Val(xy(1)) * sc
                Next k
                Dim cFill As Long
                cFill = IIf(isHole, bgCol, fgCol)
                AppendElem elems, cnt, MakePolyShape(xs, ys, n, origin, angRad, cFill, cFill, True, 0)
            End If
        End If
    Next pIdx
End Sub

Private Sub AddSymbolElements(ByRef elems() As Element, ByRef cnt As Long, _
                              ByRef sDef As SignDef, ByVal w As Double, ByVal h As Double, _
                              ByRef origin As Point3d, ByVal angRad As Double, _
                              ByVal fgCol As Long, ByVal bgCol As Long)
    Dim sym As String
    sym = LCase$(Trim$(sDef.Symbol))
    If Len(sym) = 0 Then Exit Sub

    Dim s As Double, colRed As Long, colWhite As Long, colBlack As Long, colGreen As Long, colYellow As Long, colBlue As Long
    s = IIf(w < h, w, h)
    colRed = DgnColorFromHex("#C8102E")
    colWhite = DgnColorFromHex("#FFFFFF")
    colBlack = DgnColorFromHex("#111111")
    colGreen = DgnColorFromHex("#006B54")
    colYellow = DgnColorFromHex("#FFCD00")
    colBlue = DgnColorFromHex("#003F87")
    Dim hasLeg As Boolean
    hasLeg = (Len(Trim$(sDef.Legend)) > 0)

    Select Case sym
        Case "deer", "flagger", "workers", "ped", "pedestrian", "school_ped", "school"
            Dim sc As Double, yOff As Double, silKey As String
            silKey = sym
            If sym = "ped" Then silKey = "pedestrian"
            If sym = "school_ped" Then silKey = "school"
            sc = IIf(silKey = "school", s * 0.62, s * 0.68)
            yOff = IIf(silKey = "school", -s * 0.06, 0#)
            AddFhwaSilhouette elems, cnt, silKey, sc, yOff, origin, angRad, fgCol, bgCol

        Case "one_way_left", "one_way_right"
            Dim ax0 As Double, ax1 As Double, sh As Double, hh As Double, hx As Double
            ax0 = -w * 0.44: ax1 = w * 0.44
            sh = h * 0.25: hh = h * 0.39
            Dim ox(0 To 6) As Double, oy(0 To 6) As Double
            If sym = "one_way_right" Then
                hx = w * 0.18
                ox(0) = ax0: oy(0) = -sh: ox(1) = hx: oy(1) = -sh: ox(2) = hx: oy(2) = -hh
                ox(3) = ax1: oy(3) = 0#:  ox(4) = hx: oy(4) = hh:  ox(5) = hx: oy(5) = sh
                ox(6) = ax0: oy(6) = sh
            Else
                hx = -w * 0.18
                ox(0) = ax1: oy(0) = -sh: ox(1) = hx: oy(1) = -sh: ox(2) = hx: oy(2) = -hh
                ox(3) = ax0: oy(3) = 0#:  ox(4) = hx: oy(4) = hh:  ox(5) = hx: oy(5) = sh
                ox(6) = ax1: oy(6) = sh
            End If
            AppendElem elems, cnt, MakePolyShape(ox, oy, 7, origin, angRad, colWhite, colWhite, True, 0)

        Case "do_not_enter"
            Dim dneR As Double: dneR = IIf(w < h, w, h) * 0.465
            AppendElem elems, cnt, MakeCircleShape(0#, 0#, dneR, 36, origin, angRad, colRed, colRed, True, 0)
            AppendElem elems, cnt, MakeRectShape(0#, 0#, dneR * 1.52, dneR * 0.31, origin, angRad, colWhite, colWhite, True, 0)

        Case "rr"
            Dim d As Double
            d = s * 0.31
            AppendElem elems, cnt, MakeBarShape(-d, -d, d, d, s * 0.085, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-d, d, d, -d, s * 0.085, origin, angRad, fgCol)

        Case "keep_right", "keep_left"
            ' Official MUTCD R4-7 / R4-8: rounded-nose median island + smooth S-curved pass-around arrow
            Dim krS As Double: krS = IIf(sym = "keep_right", 1#, -1#)
            Dim krTop As Double: krTop = h * 0.37
            Dim krNc As Double: krNc = h * 0.16
            Dim krMx As Double: krMx = -krS * w * 0.14
            Dim krRw As Double: krRw = w * 0.075
            AppendElem elems, cnt, MakeRectShape(krMx, krTop - h * 0.021, w * 0.26, h * 0.042, origin, angRad, fgCol, fgCol, True, 0)
            Dim kpX(0 To 15) As Double, kpY(0 To 15) As Double
            kpX(0) = krMx + krRw: kpY(0) = krTop
            kpX(1) = krMx - krRw: kpY(1) = krTop
            kpX(2) = krMx - krRw: kpY(2) = krNc
            Dim kpi As Long
            For kpi = 1 To 12
                Dim kAng As Double: kAng = PI_VAL + PI_VAL * (CDbl(kpi) / 12#)
                kpX(2 + kpi) = krMx + krRw * Cos(kAng)
                kpY(2 + kpi) = krNc + krRw * Sin(kAng)
            Next kpi
            kpX(15) = krMx + krRw: kpY(15) = krNc
            AppendElem elems, cnt, MakePolyShape(kpX, kpY, 16, origin, angRad, fgCol, fgCol, True, 0)
            ' Smooth S-curved pass-around arrow shaft
            Dim krX0 As Double: krX0 = -krS * w * 0.01
            Dim krX1 As Double: krX1 = krS * w * 0.21
            Dim krY0 As Double: krY0 = h * 0.025
            Dim krY1 As Double: krY1 = h * 0.24
            Dim krT As Double: krT = w * 0.095
            Dim krPx As Double, krPy As Double, krNx As Double, krNy As Double
            krPx = krX0: krPy = krY0
            For kpi = 1 To 12
                Dim kt As Double: kt = CDbl(kpi) / 12#
                krNx = krX0 + (krX1 - krX0) * 0.5 * (1# - Cos(PI_VAL * kt))
                krNy = krY0 + (krY1 - krY0) * kt
                AppendElem elems, cnt, MakeBarShape(krPx, krPy, krNx, krNy, krT, origin, angRad, fgCol)
                krPx = krNx: krPy = krNy
            Next kpi
            AppendElem elems, cnt, MakeBarShape(krX1, krY1, krX1, h * 0.27, krT, origin, angRad, fgCol)
            ' Bold MUTCD upward arrowhead
            Dim khX(0 To 4) As Double, khY(0 To 4) As Double
            khX(0) = krX1:             khY(0) = h * 0.385
            khX(1) = krX1 - w * 0.12:  khY(1) = h * 0.235
            khX(2) = krX1 - w * 0.047: khY(2) = h * 0.258
            khX(3) = krX1 + w * 0.047: khY(3) = h * 0.258
            khX(4) = krX1 + w * 0.12:  khY(4) = h * 0.235
            AppendElem elems, cnt, MakePolyShape(khX, khY, 5, origin, angRad, fgCol, fgCol, True, 0)

        Case "arrow_right", "arrow_left", "arrow_up", "arrow_down"
            If hasLeg Then
                If LCase$(sDef.Shape) = "diamond" Then
                    ' Diamond + legend (e.g. W20-V28 Rumble Strips): sit in wide mid-lower diamond well inside border
                    AppendElem elems, cnt, MakeArrowShape(0#, -h * 0.09, w * 0.44, h * 0.22, sym, origin, angRad, fgCol)
                Else
                    AppendElem elems, cnt, MakeArrowShape(0#, -h * 0.22, w * 0.56, h * 0.28, sym, origin, angRad, fgCol)
                End If
            Else
                AppendElem elems, cnt, MakeArrowShape(0#, 0#, w * 0.68, h * 0.60, sym, origin, angRad, fgCol)
            End If

        Case "double_arrow_horiz"
            Dim dy2 As Double
            dy2 = IIf(hasLeg, -h * 0.20, 0#)
            AppendElem elems, cnt, MakeArrowShape(-w * 0.20, dy2, w * 0.36, h * 0.32, "arrow_left", origin, angRad, fgCol)
            AppendElem elems, cnt, MakeArrowShape(w * 0.20, dy2, w * 0.36, h * 0.32, "arrow_right", origin, angRad, fgCol)

        Case "turn_right", "turn_left"
            ' Official MUTCD W1-1: continuous smooth-elbow 90-degree turn ribbon + arrowhead
            Dim sgnX As Double, thk As Double, tSc As Double, tYo As Double
            sgnX = IIf(InStr(sym, "left") > 0, -1#, 1#)
            If hasLeg Then
                tSc = s * 0.58: tYo = -h * 0.16
            Else
                tSc = s: tYo = 0#
            End If
            thk = tSc * 0.105
            Dim trX(0 To 7) As Double, trY(0 To 7) As Double, trK As Long, trA As Double
            Dim trR As Double: trR = tSc * 0.085
            Dim trCx As Double: trCx = -sgnX * tSc * 0.13 + sgnX * trR
            Dim trCy As Double: trCy = tYo + tSc * 0.09 - trR
            trX(0) = -sgnX * tSc * 0.13: trY(0) = tYo - tSc * 0.27
            For trK = 0 To 5
                trA = PI_VAL - (CDbl(trK) / 5#) * (PI_VAL * 0.5)
                trX(trK + 1) = trCx + sgnX * trR * Cos(trA)
                trY(trK + 1) = trCy + trR * Sin(trA)
            Next trK
            trX(7) = sgnX * tSc * 0.14: trY(7) = tYo + tSc * 0.09
            AppendElem elems, cnt, MakeRibbonShape(trX, trY, 8, thk, origin, angRad, fgCol)
            Dim tahX(0 To 2) As Double, tahY(0 To 2) As Double
            tahX(0) = sgnX * tSc * 0.30: tahY(0) = tYo + tSc * 0.09
            tahX(1) = sgnX * tSc * 0.11: tahY(1) = tYo + tSc * 0.09 + tSc * 0.135
            tahX(2) = sgnX * tSc * 0.11: tahY(2) = tYo + tSc * 0.09 - tSc * 0.135
            AppendElem elems, cnt, MakePolyShape(tahX, tahY, 3, origin, angRad, fgCol, fgCol, True, 0)

        Case "curve_right", "curve_left"
            ' Official MUTCD W1-2: continuous smooth circular-arc 45-degree curve ribbon + arrowhead
            Dim cvS As Double: cvS = IIf(sym = "curve_left", -1#, 1#)
            Dim cvThk As Double: cvThk = s * 0.105
            Dim cvPx(0 To 11) As Double, cvPy(0 To 11) As Double, cvI As Long, cvT As Double
            ' Smooth stem from (-0.11, -0.28) curving along circular arc of radius 0.24 to 45 deg
            Dim cvR As Double: cvR = s * 0.24
            Dim cvCx As Double: cvCx = cvS * (-s * 0.11 + cvR)
            Dim cvCy As Double: cvCy = -s * 0.07
            cvPx(0) = -cvS * s * 0.11: cvPy(0) = -s * 0.28
            For cvI = 0 To 8
                cvT = PI_VAL - (CDbl(cvI) / 8#) * (PI_VAL * 0.25)
                cvPx(cvI + 1) = cvCx + cvS * cvR * Cos(cvT)
                cvPy(cvI + 1) = cvCy + cvR * Sin(cvT)
            Next cvI
            ' Short straight tangent extension at 45 deg into arrowhead base
            Dim cvEndX As Double: cvEndX = cvPx(9)
            Dim cvEndY As Double: cvEndY = cvPy(9)
            Dim c45v As Double: c45v = 0.70710678
            cvPx(10) = cvEndX + cvS * s * 0.06 * c45v: cvPy(10) = cvEndY + s * 0.06 * c45v
            cvPx(11) = cvEndX + cvS * s * 0.10 * c45v: cvPy(11) = cvEndY + s * 0.10 * c45v
            AppendElem elems, cnt, MakeRibbonShape(cvPx, cvPy, 12, cvThk, origin, angRad, fgCol)
            ' Crisp 45-degree aligned arrowhead seamlessly overlapping ribbon tip
            Dim cvBx As Double: cvBx = cvPx(10)
            Dim cvBy As Double: cvBy = cvPy(10)
            Dim cvx(0 To 2) As Double, cvy(0 To 2) As Double
            cvx(0) = cvBx + cvS * s * 0.19 * c45v: cvy(0) = cvBy + s * 0.19 * c45v
            cvx(1) = cvBx - cvS * s * 0.135 * c45v: cvy(1) = cvBy + s * 0.135 * c45v
            cvx(2) = cvBx + cvS * s * 0.135 * c45v: cvy(2) = cvBy - s * 0.135 * c45v
            AppendElem elems, cnt, MakePolyShape(cvx, cvy, 3, origin, angRad, fgCol, fgCol, True, 0)

        Case "roundabout"
            ' MUTCD W2-6 3 smooth counter-clockwise circular-arc arrows
            Dim rr As Double, bDeg As Long, rk As Long, rA As Double
            rr = s * 0.20
            Dim rbX(0 To 8) As Double, rbY(0 To 8) As Double
            For bDeg = 20 To 260 Step 120
                For rk = 0 To 8
                    rA = (CDbl(bDeg) + CDbl(rk) * 10#) * PI_VAL / 180#
                    rbX(rk) = rr * Cos(rA): rbY(rk) = rr * Sin(rA)
                Next rk
                AppendElem elems, cnt, MakeRibbonShape(rbX, rbY, 9, s * 0.058, origin, angRad, fgCol)
                Dim rTipA As Double: rTipA = (bDeg + 98) * PI_VAL / 180#
                Dim rBaseA As Double: rBaseA = (bDeg + 72) * PI_VAL / 180#
                Dim rax(0 To 2) As Double, ray(0 To 2) As Double
                rax(0) = rr * Cos(rTipA): ray(0) = rr * Sin(rTipA)
                rax(1) = (rr * 1.38) * Cos(rBaseA): ray(1) = (rr * 1.38) * Sin(rBaseA)
                rax(2) = (rr * 0.62) * Cos(rBaseA): ray(2) = (rr * 0.62) * Sin(rBaseA)
                AppendElem elems, cnt, MakePolyShape(rax, ray, 3, origin, angRad, fgCol, fgCol, True, 0)
            Next bDeg

        Case "truck"
            If UCase$(sDef.Code) = "W7-1" Then
                ' Official MUTCD W7-1: steep triangular hill + tilted truck with cab, windshield & wheels on the slope
                Dim wx(0 To 2) As Double, wy(0 To 2) As Double
                wx(0) = -s * 0.27: wy(0) = -s * 0.17
                wx(1) = s * 0.27:  wy(1) = -s * 0.17
                wx(2) = -s * 0.27: wy(2) = s * 0.025
                AppendElem elems, cnt, MakePolyShape(wx, wy, 3, origin, angRad, fgCol, fgCol, True, 0)
                ' Slope angle ~ -19.86 deg; rotate truck elements around slope midpoint (0, -0.0725*s)
                Dim slAng As Double: slAng = Atn((-0.195) / 0.54)
                Dim slOrig As Point3d: slOrig = RotPt(0#, -s * 0.0725, angRad, origin)
                Dim totAng As Double: totAng = angRad + slAng
                ' Trailer body
                AppendElem elems, cnt, MakeRectShape(-s * 0.075, s * 0.12, s * 0.22, s * 0.125, slOrig, totAng, fgCol, fgCol, True, 0)
                ' Chassis bar
                AppendElem elems, cnt, MakeRectShape(s * 0.01, s * 0.048, s * 0.30, s * 0.024, slOrig, totAng, fgCol, fgCol, True, 0)
                ' Tractor cab with angled front hood
                Dim cbX(0 To 4) As Double, cbY(0 To 4) As Double
                cbX(0) = s * 0.052: cbY(0) = s * 0.048
                cbX(1) = s * 0.165: cbY(1) = s * 0.048
                cbX(2) = s * 0.165: cbY(2) = s * 0.105
                cbX(3) = s * 0.125: cbY(3) = s * 0.155
                cbX(4) = s * 0.052: cbY(4) = s * 0.155
                AppendElem elems, cnt, MakePolyShape(cbX, cbY, 5, slOrig, totAng, fgCol, fgCol, True, 0)
                ' Cab windshield cutout (yellow)
                Dim wsX(0 To 3) As Double, wsY(0 To 3) As Double
                wsX(0) = s * 0.075: wsY(0) = s * 0.105
                wsX(1) = s * 0.145: wsY(1) = s * 0.105
                wsX(2) = s * 0.120: wsY(2) = s * 0.142
                wsX(3) = s * 0.075: wsY(3) = s * 0.142
                AppendElem elems, cnt, MakePolyShape(wsX, wsY, 4, slOrig, totAng, bgCol, bgCol, True, 0)
                ' Two wheels rolling on the slope
                AppendElem elems, cnt, MakeCircleShape(-s * 0.125, s * 0.032, s * 0.031, 14, slOrig, totAng, fgCol, fgCol, True, 0)
                AppendElem elems, cnt, MakeCircleShape(s * 0.115, s * 0.032, s * 0.031, 14, slOrig, totAng, fgCol, fgCol, True, 0)
            Else
                AppendElem elems, cnt, MakeRectShape(-s * 0.05, s * 0.06, s * 0.26, s * 0.14, origin, angRad, fgCol, fgCol, True, 0)
                AppendElem elems, cnt, MakeRectShape(s * 0.14, s * 0.03, s * 0.11, s * 0.10, origin, angRad, fgCol, fgCol, True, 0)
                AppendElem elems, cnt, MakeCircleShape(-s * 0.11, -s * 0.04, s * 0.035, 12, origin, angRad, fgCol, fgCol, True, 0)
                AppendElem elems, cnt, MakeCircleShape(s * 0.13, -s * 0.04, s * 0.035, 12, origin, angRad, fgCol, fgCol, True, 0)
            End If

        Case "interstate"
            Dim ix(0 To 3) As Double, iy(0 To 3) As Double
            ix(0) = -w * 0.43: iy(0) = h * 0.42: ix(1) = w * 0.43: iy(1) = h * 0.42
            ix(2) = w * 0.45:  iy(2) = h * 0.22: ix(3) = -w * 0.45: iy(3) = h * 0.22
            AppendElem elems, cnt, MakePolyShape(ix, iy, 4, origin, angRad, colWhite, colRed, True, 1)

        Case "first_aid"
            AppendElem elems, cnt, MakeRectShape(0#, 0#, s * 0.20, s * 0.64, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(0#, 0#, s * 0.64, s * 0.20, origin, angRad, fgCol, fgCol, True, 0)

        Case "tent"
            Dim tx(0 To 2) As Double, ty(0 To 2) As Double
            tx(0) = 0#: ty(0) = s * 0.30: tx(1) = s * 0.36: ty(1) = -s * 0.28: tx(2) = -s * 0.36: ty(2) = -s * 0.28
            AppendElem elems, cnt, MakePolyShape(tx, ty, 3, origin, angRad, fgCol, fgCol, True, 0)
            tx(0) = 0#: ty(0) = -s * 0.02: tx(1) = s * 0.12: ty(1) = -s * 0.28: tx(2) = -s * 0.12: ty(2) = -s * 0.28
            AppendElem elems, cnt, MakePolyShape(tx, ty, 3, origin, angRad, bgCol, bgCol, True, 0)

        Case "picnic"
            AppendElem elems, cnt, MakeBarShape(-s * 0.28, s * 0.12, s * 0.28, s * 0.12, s * 0.07, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-s * 0.34, -s * 0.06, s * 0.34, -s * 0.06, s * 0.07, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-s * 0.16, s * 0.12, -s * 0.28, -s * 0.26, s * 0.07, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(s * 0.16, s * 0.12, s * 0.28, -s * 0.26, s * 0.07, origin, angRad, fgCol)

        Case "low_clearance"
            AppendElem elems, cnt, MakeArrowShape(0#, s * 0.26, s * 0.22, s * 0.18, "arrow_down", origin, angRad, fgCol)
            AppendElem elems, cnt, MakeArrowShape(0#, -s * 0.26, s * 0.22, s * 0.18, "arrow_up", origin, angRad, fgCol)

        Case "hm_green", "hm_no", "no_parking", "no_parking_top", "no_trucks", "no_left", "no_right", "no_u", "no_u_left", "no_bike", "no_ped"
            ' Draw black underlying symbol FIRST so red prohibition circle & slash overlay cleanly
            If sym = "no_parking_top" Then
                Dim nptCy As Double: nptCy = h * 0.17
                Dim nptR As Double: nptR = s * 0.34
                AppendElem elems, cnt, MakeTextElem("P", 0#, nptCy, origin, angRad, nptR * 1.05, colBlack)
                Dim nptK As Long, nptA0 As Double, nptA1 As Double, nptRi As Double
                nptRi = nptR * 0.78
                Dim nptRx(0 To 3) As Double, nptRy(0 To 3) As Double
                For nptK = 0 To 23
                    nptA0 = (2# * PI_VAL * CDbl(nptK)) / 24#
                    nptA1 = (2# * PI_VAL * CDbl(nptK + 1)) / 24#
                    nptRx(0) = nptR * Cos(nptA0):  nptRy(0) = nptCy + nptR * Sin(nptA0)
                    nptRx(1) = nptR * Cos(nptA1):  nptRy(1) = nptCy + nptR * Sin(nptA1)
                    nptRx(2) = nptRi * Cos(nptA1): nptRy(2) = nptCy + nptRi * Sin(nptA1)
                    nptRx(3) = nptRi * Cos(nptA0): nptRy(3) = nptCy + nptRi * Sin(nptA0)
                    AppendElem elems, cnt, MakePolyShape(nptRx, nptRy, 4, origin, angRad, colRed, colRed, True, 0)
                Next nptK
                Dim nptD As Double: nptD = nptR * 0.68
                AppendElem elems, cnt, MakeBarShape(-nptD, nptCy + nptD, nptD, nptCy - nptD, nptR * 0.22, origin, angRad, colRed)
                Exit Sub
            End If
            If sym = "no_left" Or sym = "no_right" Then
                Dim nDir As Double: nDir = IIf(sym = "no_left", -1#, 1#)
                Dim nlX(0 To 5) As Double, nlY(0 To 5) As Double, nlK As Long, nlA As Double
                Dim nlR As Double: nlR = s * 0.06
                nlX(0) = -nDir * s * 0.06: nlY(0) = -s * 0.22
                For nlK = 0 To 3
                    nlA = PI_VAL - (CDbl(nlK) / 3#) * (PI_VAL * 0.5)
                    nlX(nlK + 1) = (-nDir * s * 0.06 + nDir * nlR) + nDir * nlR * Cos(nlA)
                    nlY(nlK + 1) = (s * 0.06 - nlR) + nlR * Sin(nlA)
                Next nlK
                nlX(5) = nDir * s * 0.12: nlY(5) = s * 0.06
                AppendElem elems, cnt, MakeRibbonShape(nlX, nlY, 6, s * 0.072, origin, angRad, colBlack)
                Dim nlhX(0 To 2) As Double, nlhY(0 To 2) As Double
                nlhX(0) = nDir * s * 0.23: nlhY(0) = s * 0.06
                nlhX(1) = nDir * s * 0.09: nlhY(1) = s * 0.16
                nlhX(2) = nDir * s * 0.09: nlhY(2) = -s * 0.04
                AppendElem elems, cnt, MakePolyShape(nlhX, nlhY, 3, origin, angRad, colBlack, colBlack, True, 0)
            ElseIf sym = "no_u" Then
                Dim nuX(0 To 10) As Double, nuY(0 To 10) As Double, nuK As Long, nuA As Double
                nuX(0) = s * 0.11: nuY(0) = -s * 0.20
                For nuK = 0 To 8
                    nuA = (CDbl(nuK) / 8#) * PI_VAL
                    nuX(nuK + 1) = s * 0.11 * Cos(nuA)
                    nuY(nuK + 1) = s * 0.05 + s * 0.11 * Sin(nuA)
                Next nuK
                nuX(10) = -s * 0.11: nuY(10) = -s * 0.09
                AppendElem elems, cnt, MakeRibbonShape(nuX, nuY, 11, s * 0.072, origin, angRad, colBlack)
                Dim nuhX(0 To 2) As Double, nuhY(0 To 2) As Double
                nuhX(0) = -s * 0.11: nuhY(0) = -s * 0.21
                nuhX(1) = -s * 0.21: nuhY(1) = -s * 0.07
                nuhX(2) = -s * 0.01: nuhY(2) = -s * 0.07
                AppendElem elems, cnt, MakePolyShape(nuhX, nuhY, 3, origin, angRad, colBlack, colBlack, True, 0)
            ElseIf sym = "no_u_left" Then
                Dim nulX(0 To 10) As Double, nulY(0 To 10) As Double, nulK As Long, nulA As Double
                Dim nulCx As Double: nulCx = s * 0.045
                Dim nulCy As Double: nulCy = s * 0.055
                Dim nulR As Double: nulR = s * 0.095
                nulX(0) = nulCx + nulR: nulY(0) = -s * 0.20
                For nulK = 0 To 8
                    nulA = (CDbl(nulK) / 8#) * PI_VAL
                    nulX(nulK + 1) = nulCx + nulR * Cos(nulA)
                    nulY(nulK + 1) = nulCy + nulR * Sin(nulA)
                Next nulK
                nulX(10) = nulCx - nulR: nulY(10) = -s * 0.09
                AppendElem elems, cnt, MakeRibbonShape(nulX, nulY, 11, s * 0.068, origin, angRad, colBlack)
                Dim nulhX(0 To 2) As Double, nulhY(0 To 2) As Double
                nulhX(0) = nulCx - nulR: nulhY(0) = -s * 0.21
                nulhX(1) = nulCx - nulR - s * 0.08: nulhY(1) = -s * 0.075
                nulhX(2) = nulCx - nulR + s * 0.08: nulhY(2) = -s * 0.075
                AppendElem elems, cnt, MakePolyShape(nulhX, nulhY, 3, origin, angRad, colBlack, colBlack, True, 0)
                AppendElem elems, cnt, MakeBarShape(nulCx - nulR + s * 0.015, nulCy + s * 0.01, -s * 0.17, nulCy + s * 0.01, s * 0.068, origin, angRad, colBlack)
                Dim nulbX(0 To 2) As Double, nulbY(0 To 2) As Double
                nulbX(0) = -s * 0.27: nulbY(0) = nulCy + s * 0.01
                nulbX(1) = -s * 0.145: nulbY(1) = nulCy + s * 0.09
                nulbX(2) = -s * 0.145: nulbY(2) = nulCy - s * 0.07
                AppendElem elems, cnt, MakePolyShape(nulbX, nulbY, 3, origin, angRad, colBlack, colBlack, True, 0)
            ElseIf sym = "no_trucks" Then
                AppendElem elems, cnt, MakeRectShape(-s * 0.07, s * 0.03, s * 0.26, s * 0.16, origin, angRad, colBlack, colBlack, True, 0)
                AppendElem elems, cnt, MakeRectShape(s * 0.13, 0#, s * 0.11, s * 0.11, origin, angRad, colBlack, colBlack, True, 0)
                AppendElem elems, cnt, MakeCircleShape(-s * 0.13, -s * 0.08, s * 0.045, 12, origin, angRad, colBlack, colBlack, True, 0)
                AppendElem elems, cnt, MakeCircleShape(s * 0.12, -s * 0.08, s * 0.045, 12, origin, angRad, colBlack, colBlack, True, 0)
            ElseIf sym = "no_bike" Then
                Dim nbS As Double: nbS = s * 0.48
                AppendElem elems, cnt, MakeCircleShape(-nbS * 0.32, -nbS * 0.14, nbS * 0.20, 16, origin, angRad, colBlack, colBlack, False, 3)
                AppendElem elems, cnt, MakeCircleShape(nbS * 0.32, -nbS * 0.14, nbS * 0.20, 16, origin, angRad, colBlack, colBlack, False, 3)
                AppendElem elems, cnt, MakeBarShape(-nbS * 0.32, -nbS * 0.14, -nbS * 0.04, -nbS * 0.14, nbS * 0.055, origin, angRad, colBlack)
                AppendElem elems, cnt, MakeBarShape(-nbS * 0.32, -nbS * 0.14, -nbS * 0.12, nbS * 0.14, nbS * 0.055, origin, angRad, colBlack)
                AppendElem elems, cnt, MakeBarShape(-nbS * 0.12, nbS * 0.14, nbS * 0.18, nbS * 0.14, nbS * 0.055, origin, angRad, colBlack)
                AppendElem elems, cnt, MakeBarShape(-nbS * 0.04, -nbS * 0.14, nbS * 0.18, nbS * 0.14, nbS * 0.055, origin, angRad, colBlack)
                AppendElem elems, cnt, MakeBarShape(nbS * 0.14, nbS * 0.26, nbS * 0.32, -nbS * 0.14, nbS * 0.055, origin, angRad, colBlack)
                AppendElem elems, cnt, MakeBarShape(-nbS * 0.20, nbS * 0.22, -nbS * 0.04, nbS * 0.22, nbS * 0.06, origin, angRad, colBlack)
                AppendElem elems, cnt, MakeBarShape(nbS * 0.10, nbS * 0.26, nbS * 0.24, nbS * 0.26, nbS * 0.06, origin, angRad, colBlack)
            ElseIf sym = "no_ped" Then
                AddFhwaSilhouette elems, cnt, "pedestrian", s * 0.68, 0#, origin, angRad, colBlack, bgCol
            End If
            Dim rc As Long
            rc = IIf(sym = "hm_green", colGreen, colRed)
            ' Thick filled annular prohibition/permissive ring (matches FHWA 2" ring on 24"x24")
            Dim rOut As Double, rIn As Double, riK As Long, riA0 As Double, riA1 As Double
            rOut = s * 0.40: rIn = s * 0.315
            Dim rxSeg(0 To 3) As Double, rySeg(0 To 3) As Double
            For riK = 0 To 27
                riA0 = (2# * PI_VAL * CDbl(riK)) / 28#
                riA1 = (2# * PI_VAL * CDbl(riK + 1)) / 28#
                rxSeg(0) = rOut * Cos(riA0): rySeg(0) = rOut * Sin(riA0)
                rxSeg(1) = rOut * Cos(riA1): rySeg(1) = rOut * Sin(riA1)
                rxSeg(2) = rIn * Cos(riA1):  rySeg(2) = rIn * Sin(riA1)
                rxSeg(3) = rIn * Cos(riA0):  rySeg(3) = rIn * Sin(riA0)
                AppendElem elems, cnt, MakePolyShape(rxSeg, rySeg, 4, origin, angRad, rc, rc, True, 0)
            Next riK
            If sym <> "hm_green" And sym <> "hm_no" And sym <> "no_parking" Then
                Dim rd As Double
                rd = s * 0.265
                AppendElem elems, cnt, MakeBarShape(-rd, rd, rd, -rd, s * 0.082, origin, angRad, colRed)
            End If

        Case "om_dots_yellow", "om_dots_red", "om_dots_v"
            Dim dc As Long
            dc = IIf(sym = "om_dots_red", colRed, colYellow)
            If sym = "om_dots_v" Then
                AppendElem elems, cnt, MakeCircleShape(0#, h * 0.28, w * 0.22, 12, origin, angRad, colBlack, dc, True, 1)
                AppendElem elems, cnt, MakeCircleShape(0#, 0#, w * 0.22, 12, origin, angRad, colBlack, dc, True, 1)
                AppendElem elems, cnt, MakeCircleShape(0#, -h * 0.28, w * 0.22, 12, origin, angRad, colBlack, dc, True, 1)
            Else
                Dim dr As Double, stp As Double, gx As Long, gy As Long
                dr = s * 0.075: stp = s * 0.18
                For gx = -1 To 1
                    For gy = -1 To 1
                        If Abs(gx) + Abs(gy) <= 1 Then
                            AppendElem elems, cnt, MakeCircleShape(gx * stp, gy * stp, dr, 12, origin, angRad, colBlack, dc, True, 1)
                        End If
                    Next gy
                Next gx
            End If

        Case "pm_yield"
            Dim yx(0 To 2) As Double, yy(0 To 2) As Double, oxp As Double, k3 As Long
            For k3 = -1 To 1
                oxp = k3 * w * 0.28
                yx(0) = oxp - w * 0.10: yy(0) = h * 0.26
                yx(1) = oxp + w * 0.10: yy(1) = h * 0.26
                yx(2) = oxp:            yy(2) = -h * 0.28
                AppendElem elems, cnt, MakePolyShape(yx, yy, 3, origin, angRad, fgCol, fgCol, True, 0)
            Next k3

        Case "pm_hump"
            Dim oyh As Double, kh As Long
            For kh = -1 To 1 Step 2
                oyh = kh * h * 0.16
                AppendElem elems, cnt, MakeBarShape(-w * 0.28, oyh - h * 0.14, 0#, oyh + h * 0.14, s * 0.08, origin, angRad, fgCol)
                AppendElem elems, cnt, MakeBarShape(0#, oyh + h * 0.14, w * 0.28, oyh - h * 0.14, s * 0.08, origin, angRad, fgCol)
            Next kh

        Case "ev_charging"
            ' MUTCD 11th Ed. EV Charging Pump + Plug + Lightning Bolt in upper zone
            Dim evY As Double
            evY = IIf(Len(Trim$(sDef.Legend)) > 0, h * 0.14, 0#)
            Dim evS As Double: evS = s * 0.56
            ' Station body
            AppendElem elems, cnt, MakeRectShape(-evS * 0.12, evY, evS * 0.44, evS * 0.62, origin, angRad, fgCol, fgCol, True, 0)
            ' Base plinth
            AppendElem elems, cnt, MakeRectShape(-evS * 0.12, evY - evS * 0.34, evS * 0.56, evS * 0.10, origin, angRad, fgCol, fgCol, True, 0)
            ' Display screen cutout
            AppendElem elems, cnt, MakeRectShape(-evS * 0.12, evY + evS * 0.16, evS * 0.28, evS * 0.18, origin, angRad, bgCol, bgCol, True, 0)
            ' Lightning bolt inside body
            AppendElem elems, cnt, MakeBarShape(-evS * 0.08, evY + evS * 0.02, -evS * 0.18, evY - evS * 0.09, evS * 0.07, origin, angRad, bgCol)
            AppendElem elems, cnt, MakeBarShape(-evS * 0.18, evY - evS * 0.09, -evS * 0.06, evY - evS * 0.09, evS * 0.07, origin, angRad, bgCol)
            AppendElem elems, cnt, MakeBarShape(-evS * 0.06, evY - evS * 0.09, -evS * 0.16, evY - evS * 0.22, evS * 0.07, origin, angRad, bgCol)
            ' Charging cable + plug on right
            AppendElem elems, cnt, MakeBarShape(evS * 0.10, evY - evS * 0.05, evS * 0.28, evY - evS * 0.18, evS * 0.06, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(evS * 0.28, evY - evS * 0.18, evS * 0.32, evY + evS * 0.08, evS * 0.06, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeRectShape(evS * 0.32, evY + evS * 0.16, evS * 0.14, evS * 0.14, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeBarShape(evS * 0.29, evY + evS * 0.23, evS * 0.29, evY + evS * 0.31, evS * 0.035, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(evS * 0.35, evY + evS * 0.23, evS * 0.35, evY + evS * 0.31, evS * 0.035, origin, angRad, fgCol)

        Case "no_phone"
            ' MUTCD 11th Ed. R16-15/R16-15a Handheld Phone inside Red Prohibition Circle-Slash
            Dim npY As Double: npY = h * 0.16
            Dim npR As Double: npR = s * 0.26
            ' Phone body & screen
            AppendElem elems, cnt, MakeRectShape(0#, npY, npR * 0.72, npR * 1.18, origin, angRad, colBlack, colBlack, True, 0)
            AppendElem elems, cnt, MakeRectShape(0#, npY + npR * 0.06, npR * 0.54, npR * 0.80, origin, angRad, colWhite, colWhite, True, 0)
            ' Red prohibition ring + slash
            AppendElem elems, cnt, MakeCircleShape(0#, npY, npR, 28, origin, angRad, colRed, colRed, False, 4)
            AppendElem elems, cnt, MakeBarShape(-npR * 0.72, npY + npR * 0.72, npR * 0.72, npY - npR * 0.72, npR * 0.20, origin, angRad, colRed)

        Case "bike", "bike_lane_control"
            Dim bkY As Double: bkY = IIf(Len(Trim$(sDef.Legend)) > 0, h * 0.12, 0#)
            Dim bkS As Double: bkS = IIf(Len(Trim$(sDef.Legend)) > 0, s * 0.44, s * 0.52)
            ' Two wheels
            AppendElem elems, cnt, MakeCircleShape(-bkS * 0.32, bkY - bkS * 0.14, bkS * 0.20, 18, origin, angRad, fgCol, fgCol, False, 3)
            AppendElem elems, cnt, MakeCircleShape(bkS * 0.32, bkY - bkS * 0.14, bkS * 0.20, 18, origin, angRad, fgCol, fgCol, False, 3)
            ' Frame triangle & fork
            AppendElem elems, cnt, MakeBarShape(-bkS * 0.32, bkY - bkS * 0.14, -bkS * 0.04, bkY - bkS * 0.14, bkS * 0.055, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-bkS * 0.32, bkY - bkS * 0.14, -bkS * 0.12, bkY + bkS * 0.14, bkS * 0.055, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-bkS * 0.12, bkY + bkS * 0.14, bkS * 0.18, bkY + bkS * 0.14, bkS * 0.055, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-bkS * 0.04, bkY - bkS * 0.14, bkS * 0.18, bkY + bkS * 0.14, bkS * 0.055, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(bkS * 0.14, bkY + bkS * 0.26, bkS * 0.32, bkY - bkS * 0.14, bkS * 0.055, origin, angRad, fgCol)
            ' Seat & handlebar
            AppendElem elems, cnt, MakeBarShape(-bkS * 0.20, bkY + bkS * 0.22, -bkS * 0.04, bkY + bkS * 0.22, bkS * 0.06, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(bkS * 0.10, bkY + bkS * 0.26, bkS * 0.24, bkY + bkS * 0.26, bkS * 0.06, origin, angRad, fgCol)
            If sym = "bike_lane_control" Then
                AppendElem elems, cnt, MakeArrowShape(0#, bkY + bkS * 0.36, bkS * 0.22, bkS * 0.24, "arrow_up", origin, angRad, fgCol)
            End If

        Case "bike_passing"
            ' Official MUTCD R4-19: rear-view car (left) + double-headed arrow (center) + bicycle (right)
            Dim bpCarX As Double: bpCarX = -w * 0.255
            Dim bpCw As Double: bpCw = w * 0.28
            Dim bpCh As Double: bpCh = h * 0.21
            Dim bpBot As Double: bpBot = -h * 0.325
            AppendElem elems, cnt, MakeRectShape(bpCarX - bpCw * 0.35, bpBot + bpCh * 0.12, bpCw * 0.18, bpCh * 0.24, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(bpCarX + bpCw * 0.35, bpBot + bpCh * 0.12, bpCw * 0.18, bpCh * 0.24, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(bpCarX, bpBot + bpCh * 0.37, bpCw, bpCh * 0.42, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(bpCarX - bpCw * 0.515, bpBot + bpCh * 0.575, bpCw * 0.11, bpCh * 0.09, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(bpCarX + bpCw * 0.515, bpBot + bpCh * 0.575, bpCw * 0.11, bpCh * 0.09, origin, angRad, fgCol, fgCol, True, 0)
            Dim bpCabX(0 To 3) As Double, bpCabY(0 To 3) As Double
            bpCabX(0) = bpCarX - bpCw * 0.42: bpCabY(0) = bpBot + bpCh * 0.54
            bpCabX(1) = bpCarX + bpCw * 0.42: bpCabY(1) = bpBot + bpCh * 0.54
            bpCabX(2) = bpCarX + bpCw * 0.30: bpCabY(2) = bpBot + bpCh * 1#
            bpCabX(3) = bpCarX - bpCw * 0.30: bpCabY(3) = bpBot + bpCh * 1#
            AppendElem elems, cnt, MakePolygonShape(bpCabX, bpCabY, origin, angRad, fgCol, fgCol, True, 0)
            Dim bpWinX(0 To 3) As Double, bpWinY(0 To 3) As Double
            bpWinX(0) = bpCarX - bpCw * 0.33: bpWinY(0) = bpBot + bpCh * 0.59
            bpWinX(1) = bpCarX + bpCw * 0.33: bpWinY(1) = bpBot + bpCh * 0.59
            bpWinX(2) = bpCarX + bpCw * 0.23: bpWinY(2) = bpBot + bpCh * 0.91
            bpWinX(3) = bpCarX - bpCw * 0.23: bpWinY(3) = bpBot + bpCh * 0.91
            AppendElem elems, cnt, MakePolygonShape(bpWinX, bpWinY, origin, angRad, colWhite, colWhite, True, 0)
            AppendElem elems, cnt, MakeRectShape(bpCarX - bpCw * 0.33, bpBot + bpCh * 0.385, bpCw * 0.18, bpCh * 0.11, origin, angRad, colWhite, colWhite, True, 0)
            AppendElem elems, cnt, MakeRectShape(bpCarX + bpCw * 0.33, bpBot + bpCh * 0.385, bpCw * 0.18, bpCh * 0.11, origin, angRad, colWhite, colWhite, True, 0)
            AppendElem elems, cnt, MakeRectShape(bpCarX, bpBot + bpCh * 0.36, bpCw * 0.20, bpCh * 0.10, origin, angRad, colWhite, colWhite, True, 0)
            ' Double-headed horizontal arrow
            Dim bpMy As Double: bpMy = bpBot + bpCh * 0.46
            Dim bpAxL As Double: bpAxL = -w * 0.085
            Dim bpAxR As Double: bpAxR = w * 0.085
            Dim bpAhW As Double: bpAhW = w * 0.055
            Dim bpAhH As Double: bpAhH = s * 0.055
            AppendElem elems, cnt, MakeBarShape(bpAxL + bpAhW * 0.75, bpMy, bpAxR - bpAhW * 0.75, bpMy, s * 0.032, origin, angRad, fgCol)
            Dim bpAlX(0 To 2) As Double, bpAlY(0 To 2) As Double
            bpAlX(0) = bpAxL: bpAlY(0) = bpMy
            bpAlX(1) = bpAxL + bpAhW: bpAlY(1) = bpMy + bpAhH
            bpAlX(2) = bpAxL + bpAhW: bpAlY(2) = bpMy - bpAhH
            AppendElem elems, cnt, MakePolygonShape(bpAlX, bpAlY, origin, angRad, fgCol, fgCol, True, 0)
            Dim bpArX(0 To 2) As Double, bpArY(0 To 2) As Double
            bpArX(0) = bpAxR: bpArY(0) = bpMy
            bpArX(1) = bpAxR - bpAhW: bpArY(1) = bpMy + bpAhH
            bpArX(2) = bpAxR - bpAhW: bpArY(2) = bpMy - bpAhH
            AppendElem elems, cnt, MakePolygonShape(bpArX, bpArY, origin, angRad, fgCol, fgCol, True, 0)
            ' Bicycle on right
            Dim bpBx As Double: bpBx = w * 0.255
            Dim bpBy As Double: bpBy = bpBot + bpCh * 0.48
            Dim bpBs As Double: bpBs = w * 0.26
            AppendElem elems, cnt, MakeCircleShape(bpBx - bpBs * 0.32, bpBy - bpBs * 0.14, bpBs * 0.20, 16, origin, angRad, fgCol, fgCol, False, 2)
            AppendElem elems, cnt, MakeCircleShape(bpBx + bpBs * 0.32, bpBy - bpBs * 0.14, bpBs * 0.20, 16, origin, angRad, fgCol, fgCol, False, 2)
            AppendElem elems, cnt, MakeBarShape(bpBx - bpBs * 0.32, bpBy - bpBs * 0.14, bpBx - bpBs * 0.04, bpBy - bpBs * 0.14, bpBs * 0.06, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(bpBx - bpBs * 0.32, bpBy - bpBs * 0.14, bpBx - bpBs * 0.12, bpBy + bpBs * 0.14, bpBs * 0.06, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(bpBx - bpBs * 0.12, bpBy + bpBs * 0.14, bpBx + bpBs * 0.18, bpBy + bpBs * 0.14, bpBs * 0.06, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(bpBx - bpBs * 0.04, bpBy - bpBs * 0.14, bpBx + bpBs * 0.18, bpBy + bpBs * 0.14, bpBs * 0.06, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(bpBx + bpBs * 0.14, bpBy + bpBs * 0.26, bpBx + bpBs * 0.32, bpBy - bpBs * 0.14, bpBs * 0.06, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(bpBx - bpBs * 0.20, bpBy + bpBs * 0.22, bpBx - bpBs * 0.04, bpBy + bpBs * 0.22, bpBs * 0.065, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(bpBx + bpBs * 0.10, bpBy + bpBs * 0.26, bpBx + bpBs * 0.24, bpBy + bpBs * 0.26, bpBs * 0.065, origin, angRad, fgCol)

        Case "ped_push_walk", "ped_push_cross"
            ' Official MUTCD R10-3b/c/d/e & R10-4b pedestrian push-button symbols
            Dim ppSy As Double: ppSy = -h * 0.08
            Dim ppWx As Double, ppWh As Double, ppWt As Double
            If sym = "ped_push_walk" Then
                ppWx = 0#: ppWh = h * 0.26
            Else
                ppWx = -w * 0.19: ppWh = h * 0.22
            End If
            ppWt = ppWh * 0.095
            ' Walking person
            AppendElem elems, cnt, MakeCircleShape(ppWx + ppWh * 0.02, ppSy + ppWh * 0.36, ppWh * 0.115, 12, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeBarShape(ppWx, ppSy + ppWh * 0.22, ppWx - ppWh * 0.03, ppSy - ppWh * 0.06, ppWt * 1.15, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(ppWx - ppWh * 0.01, ppSy + ppWh * 0.14, ppWx + ppWh * 0.16, ppSy + ppWh * 0.02, ppWt * 0.85, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(ppWx - ppWh * 0.01, ppSy + ppWh * 0.14, ppWx - ppWh * 0.17, ppSy + ppWh * 0.01, ppWt * 0.85, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(ppWx - ppWh * 0.03, ppSy - ppWh * 0.06, ppWx + ppWh * 0.15, ppSy - ppWh * 0.42, ppWt * 0.95, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(ppWx - ppWh * 0.03, ppSy - ppWh * 0.06, ppWx - ppWh * 0.17, ppSy - ppWh * 0.42, ppWt * 0.95, origin, angRad, fgCol)
            If sym = "ped_push_cross" Then
                ' Upraised hand on right
                Dim ppHx As Double: ppHx = w * 0.19
                Dim ppHh As Double: ppHh = h * 0.21
                Dim ppFw As Double: ppFw = ppHh * 0.085
                AppendElem elems, cnt, MakeRectShape(ppHx, ppSy - ppHh * 0.18, ppHh * 0.44, ppHh * 0.42, origin, angRad, fgCol, fgCol, True, 0)
                AppendElem elems, cnt, MakeRectShape(ppHx - ppHh * 0.17, ppSy + ppHh * 0.15, ppFw, ppHh * 0.38, origin, angRad, fgCol, fgCol, True, 0)
                AppendElem elems, cnt, MakeRectShape(ppHx - ppHh * 0.06, ppSy + ppHh * 0.18, ppFw, ppHh * 0.44, origin, angRad, fgCol, fgCol, True, 0)
                AppendElem elems, cnt, MakeRectShape(ppHx + ppHh * 0.05, ppSy + ppHh * 0.175, ppFw, ppHh * 0.43, origin, angRad, fgCol, fgCol, True, 0)
                AppendElem elems, cnt, MakeRectShape(ppHx + ppHh * 0.16, ppSy + ppHh * 0.135, ppFw, ppHh * 0.35, origin, angRad, fgCol, fgCol, True, 0)
                AppendElem elems, cnt, MakeRectShape(ppHx - ppHh * 0.27, ppSy - ppHh * 0.12, ppHh * 0.14, ppHh * 0.22, origin, angRad, fgCol, fgCol, True, 0)
            End If
            ' Bottom right-pointing arrow
            Dim ppAy As Double: ppAy = -h * 0.33
            Dim ppAxL As Double: ppAxL = -w * 0.25
            Dim ppAxR As Double: ppAxR = w * 0.25
            Dim ppAhW As Double: ppAhW = w * 0.15
            Dim ppAhH As Double: ppAhH = h * 0.06
            AppendElem elems, cnt, MakeBarShape(ppAxL, ppAy, ppAxR - ppAhW * 0.75, ppAy, h * 0.032, origin, angRad, fgCol)
            Dim ppArX(0 To 2) As Double, ppArY(0 To 2) As Double
            ppArX(0) = ppAxR: ppArY(0) = ppAy
            ppArX(1) = ppAxR - ppAhW: ppArY(1) = ppAy + ppAhH
            ppArX(2) = ppAxR - ppAhW: ppArY(2) = ppAy - ppAhH
            AppendElem elems, cnt, MakePolygonShape(ppArX, ppArY, origin, angRad, fgCol, fgCol, True, 0)

        Case "stop_ahead"
            ' W3-1 Red Octagon + Black Up Arrow
            Dim saX() As Double, saY() As Double, saN As Long
            GetShapeVertices "octagon", s * 0.34, s * 0.34, 1#, saX, saY, saN
            Dim saOrig As Point3d
            saOrig = RotPt(0#, -s * 0.10, angRad, origin)
            AppendElem elems, cnt, MakePolyShape(saX, saY, saN, saOrig, angRad, colWhite, colRed, True, 2)
            AppendElem elems, cnt, MakeArrowShape(0#, s * 0.24, s * 0.18, s * 0.24, "arrow_up", origin, angRad, colBlack)

        Case "yield_ahead"
            ' W3-2 Red/White Yield Triangle + Black Up Arrow
            Dim yaX() As Double, yaY() As Double, yaN As Long
            Dim yaOrig As Point3d
            yaOrig = RotPt(0#, -s * 0.10, angRad, origin)
            GetShapeVertices "yield", s * 0.36, s * 0.32, 1#, yaX, yaY, yaN
            AppendElem elems, cnt, MakePolyShape(yaX, yaY, yaN, yaOrig, angRad, colRed, colRed, True, 1)
            GetShapeVertices "yield", s * 0.22, s * 0.19, 1#, yaX, yaY, yaN
            AppendElem elems, cnt, MakePolyShape(yaX, yaY, yaN, yaOrig, angRad, colWhite, colWhite, True, 1)
            AppendElem elems, cnt, MakeArrowShape(0#, s * 0.24, s * 0.18, s * 0.24, "arrow_up", origin, angRad, colBlack)

        Case "signal"
            ' W3-3 Black Housing + Red/Yellow/Green Traffic Signal Lights
            AppendElem elems, cnt, MakeRectShape(0#, 0#, s * 0.26, s * 0.58, origin, angRad, colBlack, colBlack, True, 0)
            AppendElem elems, cnt, MakeCircleShape(0#, s * 0.17, s * 0.075, 16, origin, angRad, colRed, colRed, True, 0)
            AppendElem elems, cnt, MakeCircleShape(0#, 0#, s * 0.075, 16, origin, angRad, colYellow, colYellow, True, 0)
            AppendElem elems, cnt, MakeCircleShape(0#, -s * 0.17, s * 0.075, 16, origin, angRad, colGreen, colGreen, True, 0)

        Case "cross_road"
            AppendElem elems, cnt, MakeBarShape(0#, -s * 0.32, 0#, s * 0.32, s * 0.11, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-s * 0.32, 0#, s * 0.32, 0#, s * 0.11, origin, angRad, fgCol)

        Case "side_road"
            AppendElem elems, cnt, MakeBarShape(-s * 0.06, -s * 0.24, -s * 0.06, s * 0.24, s * 0.095, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-s * 0.06, 0#, s * 0.23, 0#, s * 0.095, origin, angRad, fgCol)

        Case "side_road_acute"
            AppendElem elems, cnt, MakeBarShape(-s * 0.07, -s * 0.24, -s * 0.07, s * 0.24, s * 0.095, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-s * 0.07, -s * 0.04, s * 0.17, s * 0.15, s * 0.095, origin, angRad, fgCol)

        Case "t_intersection"
            ' Official MUTCD W2-4: top bar & stem kept well inside diamond border
            AppendElem elems, cnt, MakeBarShape(-s * 0.21, s * 0.10, s * 0.21, s * 0.10, s * 0.10, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(0#, -s * 0.25, 0#, s * 0.10, s * 0.10, origin, angRad, fgCol)

        Case "y_intersection"
            ' Official MUTCD W2-5: stem + symmetric 45-deg branches kept well inside diamond border
            AppendElem elems, cnt, MakeBarShape(0#, -s * 0.26, 0#, -s * 0.01, s * 0.10, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(0#, -s * 0.01, -s * 0.165, s * 0.165, s * 0.095, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(0#, -s * 0.01, s * 0.165, s * 0.165, s * 0.095, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeCircleShape(0#, -s * 0.01, s * 0.052, 14, origin, angRad, fgCol, fgCol, True, 0)

        Case "reverse_curve_left", "reverse_curve_right"
            ' Official MUTCD W1-4: single continuous smooth cubic S-curve ribbon + upward arrowhead (fits cleanly in diamond)
            Dim rcDir As Double: rcDir = IIf(sym = "reverse_curve_right", 1#, -1#)
            Dim rcPx(0 To 16) As Double, rcPy(0 To 16) As Double, rcI As Long
            Dim rcT As Double, rcU As Double
            Dim p0x As Double, p0y As Double, p1x As Double, p1y As Double
            Dim p2x As Double, p2y As Double, p3x As Double, p3y As Double
            p0x = -rcDir * s * 0.105: p0y = -s * 0.15
            p1x = -rcDir * s * 0.105: p1y = s * 0.01
            p2x = rcDir * s * 0.105:  p2y = -s * 0.01
            p3x = rcDir * s * 0.105:  p3y = s * 0.13
            rcPx(0) = -rcDir * s * 0.105: rcPy(0) = -s * 0.25
            For rcI = 0 To 14
                rcT = CDbl(rcI) / 14#: rcU = 1# - rcT
                rcPx(rcI + 1) = rcU * rcU * rcU * p0x + 3# * rcU * rcU * rcT * p1x + 3# * rcU * rcT * rcT * p2x + rcT * rcT * rcT * p3x
                rcPy(rcI + 1) = rcU * rcU * rcU * p0y + 3# * rcU * rcU * rcT * p1y + 3# * rcU * rcT * rcT * p2y + rcT * rcT * rcT * p3y
            Next rcI
            rcPx(16) = rcDir * s * 0.105: rcPy(16) = s * 0.16
            AppendElem elems, cnt, MakeRibbonShape(rcPx, rcPy, 17, s * 0.085, origin, angRad, fgCol)
            Dim rchX(0 To 2) As Double, rchY(0 To 2) As Double
            rchX(0) = rcDir * s * 0.105: rchY(0) = s * 0.29
            rchX(1) = rcDir * s * 0.105 - s * 0.105: rchY(1) = s * 0.13
            rchX(2) = rcDir * s * 0.105 + s * 0.105: rchY(2) = s * 0.13
            AppendElem elems, cnt, MakePolyShape(rchX, rchY, 3, origin, angRad, fgCol, fgCol, True, 0)

        Case "chevron"
            Dim chx(0 To 5) As Double, chy(0 To 5) As Double
            chx(0) = -w * 0.28: chy(0) = h * 0.38
            chx(1) = w * 0.02:  chy(1) = h * 0.38
            chx(2) = w * 0.32:  chy(2) = 0#
            chx(3) = w * 0.02:  chy(3) = -h * 0.38
            chx(4) = -w * 0.28: chy(4) = -h * 0.38
            chx(5) = w * 0.02:  chy(5) = 0#
            AppendElem elems, cnt, MakePolyShape(chx, chy, 6, origin, angRad, fgCol, fgCol, True, 0)

        Case "double_arrow"
            ' Official MUTCD W12-1: two 45-degree downward-diverging arrows staying cleanly inside diamond
            Dim daSgn As Double, daK As Long
            Dim dahX(0 To 2) As Double, dahY(0 To 2) As Double
            For daK = 0 To 1
                daSgn = IIf(daK = 0, -1#, 1#)
                AppendElem elems, cnt, MakeBarShape(daSgn * s * 0.03, s * 0.13, daSgn * s * 0.145, -s * 0.07, s * 0.072, origin, angRad, fgCol)
                dahX(0) = daSgn * s * 0.205: dahY(0) = -s * 0.165
                dahX(1) = daSgn * s * 0.065: dahY(1) = -s * 0.135
                dahX(2) = daSgn * s * 0.215: dahY(2) = -s * 0.025
                AppendElem elems, cnt, MakePolyShape(dahX, dahY, 3, origin, angRad, fgCol, fgCol, True, 0)
            Next daK

        Case "merge_right"
            ' Official MUTCD W4-1: main vertical up arrow + smooth curved merging right ramp joining shaft below head
            AppendElem elems, cnt, MakeBarShape(-s * 0.055, -s * 0.26, -s * 0.055, s * 0.14, s * 0.075, origin, angRad, fgCol)
            Dim mrhX(0 To 2) As Double, mrhY(0 To 2) As Double
            mrhX(0) = -s * 0.055: mrhY(0) = s * 0.29
            mrhX(1) = -s * 0.165: mrhY(1) = s * 0.11
            mrhX(2) = s * 0.055:  mrhY(2) = s * 0.11
            AppendElem elems, cnt, MakePolyShape(mrhX, mrhY, 3, origin, angRad, fgCol, fgCol, True, 0)
            Dim mrPx(0 To 9) As Double, mrPy(0 To 9) As Double, mrI As Long, mrT As Double, mrU As Double
            For mrI = 0 To 9
                mrT = CDbl(mrI) / 9#: mrU = 1# - mrT
                ' Smooth quadratic curve from (+0.175, -0.21) curving tangentially into (-0.055, +0.06)
                mrPx(mrI) = mrU * mrU * (s * 0.175) + 2# * mrU * mrT * (s * 0.02) + mrT * mrT * (-s * 0.055)
                mrPy(mrI) = mrU * mrU * (-s * 0.21) + 2# * mrU * mrT * (-s * 0.05) + mrT * mrT * (s * 0.06)
            Next mrI
            AppendElem elems, cnt, MakeRibbonShape(mrPx, mrPy, 10, s * 0.070, origin, angRad, fgCol)

        Case "added_lane"
            ' Official MUTCD W4-3: left up arrow + center dividing line + smooth curved right entering up arrow
            AppendElem elems, cnt, MakeBarShape(-s * 0.125, -s * 0.24, -s * 0.125, s * 0.13, s * 0.065, origin, angRad, fgCol)
            Dim alh1X(0 To 2) As Double, alh1Y(0 To 2) As Double
            alh1X(0) = -s * 0.125: alh1Y(0) = s * 0.26
            alh1X(1) = -s * 0.210: alh1Y(1) = s * 0.11
            alh1X(2) = -s * 0.040: alh1Y(2) = s * 0.11
            AppendElem elems, cnt, MakePolyShape(alh1X, alh1Y, 3, origin, angRad, fgCol, fgCol, True, 0)
            ' Center divider: solid bottom + 2 crisp dashes
            AppendElem elems, cnt, MakeBarShape(0#, -s * 0.23, 0#, -s * 0.04, s * 0.028, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeRectShape(0#, s * 0.04, s * 0.028, s * 0.06, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(0#, s * 0.14, s * 0.028, s * 0.06, origin, angRad, fgCol, fgCol, True, 0)
            ' Smooth curved right entering shaft + arrowhead
            Dim alPx(0 To 10) As Double, alPy(0 To 10) As Double, alI As Long, alT As Double, alU As Double
            For alI = 0 To 8
                alT = CDbl(alI) / 8#: alU = 1# - alT
                alPx(alI) = alU * alU * (s * 0.195) + 2# * alU * alT * (s * 0.125) + alT * alT * (s * 0.125)
                alPy(alI) = alU * alU * (-s * 0.22) + 2# * alU * alT * (-s * 0.08) + alT * alT * (s * 0.05)
            Next alI
            alPx(9) = s * 0.125: alPy(9) = s * 0.09
            alPx(10) = s * 0.125: alPy(10) = s * 0.13
            AppendElem elems, cnt, MakeRibbonShape(alPx, alPy, 11, s * 0.065, origin, angRad, fgCol)
            Dim alh2X(0 To 2) As Double, alh2Y(0 To 2) As Double
            alh2X(0) = s * 0.125: alh2Y(0) = s * 0.26
            alh2X(1) = s * 0.040: alh2Y(1) = s * 0.11
            alh2X(2) = s * 0.210: alh2Y(2) = s * 0.11
            AppendElem elems, cnt, MakePolyShape(alh2X, alh2Y, 3, origin, angRad, fgCol, fgCol, True, 0)

        Case "lane_ends"
            ' MUTCD W4-2: left straight line + smooth continuous right tapering ribbon + 3 vertical center dashes
            AppendElem elems, cnt, MakeBarShape(-s * 0.13, -s * 0.21, -s * 0.13, s * 0.21, s * 0.062, origin, angRad, fgCol)
            Dim leX(0 To 3) As Double, leY(0 To 3) As Double
            leX(0) = s * 0.14: leY(0) = -s * 0.21
            leX(1) = s * 0.14: leY(1) = -s * 0.03
            leX(2) = s * 0.05: leY(2) = s * 0.08
            leX(3) = s * 0.05: leY(3) = s * 0.21
            AppendElem elems, cnt, MakeRibbonShape(leX, leY, 4, s * 0.062, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeRectShape(s * 0.005, -s * 0.17, s * 0.032, s * 0.052, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(s * 0.005, -s * 0.09, s * 0.032, s * 0.052, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(s * 0.005, -s * 0.01, s * 0.032, s * 0.052, origin, angRad, fgCol, fgCol, True, 0)

        Case "dual_merge_center"
            ' Official MUTCD 11th Ed. W4-8 (Section 2C.48, Figure 2C-11): Single-Lane Transition
            ' Symmetric left & right lane-edge lines tapering 45 deg inward + 3 vertical center lane dashes
            Dim lx8(0 To 7) As Double, ly8(0 To 7) As Double
            Dim rx8(0 To 7) As Double, ry8(0 To 7) As Double
            ' Left lane edge polygon (exact FHWA MUTCD_W4-8.svg proportions)
            lx8(0) = -s * 0.21: ly8(0) = -s * 0.22
            lx8(1) = -s * 0.13: ly8(1) = -s * 0.22
            lx8(2) = -s * 0.13: ly8(2) = s * 0.02
            lx8(3) = -s * 0.05: ly8(3) = s * 0.10
            lx8(4) = -s * 0.05: ly8(4) = s * 0.26
            lx8(5) = -s * 0.13: ly8(5) = s * 0.26
            lx8(6) = -s * 0.13: ly8(6) = s * 0.13
            lx8(7) = -s * 0.21: ly8(7) = s * 0.05
            AppendElem elems, cnt, MakePolyShape(lx8, ly8, 8, origin, angRad, fgCol, fgCol, True, 0)
            ' Right lane edge polygon (mirror of left)
            Dim k8 As Long
            For k8 = 0 To 7
                rx8(k8) = -lx8(k8): ry8(k8) = ly8(k8)
            Next k8
            AppendElem elems, cnt, MakePolyShape(rx8, ry8, 8, origin, angRad, fgCol, fgCol, True, 0)
            ' 3 centered vertical dashed lane-divider dashes in lower two-lane section
            AppendElem elems, cnt, MakeRectShape(0#, -s * 0.19, s * 0.036, s * 0.06, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(0#, -s * 0.10, s * 0.036, s * 0.06, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(0#, -s * 0.01, s * 0.036, s * 0.06, origin, angRad, fgCol, fgCol, True, 0)

        Case "divided_hwy", "divided_hwy_ends"
            ' Official MUTCD W6-1 (Divided Highway) / W6-2 (Divided Highway Ends):
            ' rounded-nose median island + two opposing S-curved directional arrows
            Dim dhStart As Boolean: dhStart = (sym = "divided_hwy")
            Dim dhRw As Double: dhRw = s * 0.06
            Dim dhYFlat As Double, dhYNc As Double
            Dim dhPierX(0 To 14) As Double, dhPierY(0 To 14) As Double
            Dim dhK As Long, dhAng As Double
            If dhStart Then
                dhYFlat = s * 0.30: dhYNc = s * 0.13
                dhPierX(0) = dhRw: dhPierY(0) = dhYFlat
                dhPierX(1) = -dhRw: dhPierY(1) = dhYFlat
                dhPierX(2) = -dhRw: dhPierY(2) = dhYNc
                For dhK = 1 To 12
                    dhAng = PI_VAL + PI_VAL * (CDbl(dhK) / 12#)
                    dhPierX(2 + dhK) = dhRw * Cos(dhAng)
                    dhPierY(2 + dhK) = dhYNc + dhRw * Sin(dhAng)
                Next dhK
            Else
                dhYFlat = -s * 0.30: dhYNc = -s * 0.13
                dhPierX(0) = -dhRw: dhPierY(0) = dhYFlat
                dhPierX(1) = dhRw: dhPierY(1) = dhYFlat
                dhPierX(2) = dhRw: dhPierY(2) = dhYNc
                For dhK = 1 To 12
                    dhAng = PI_VAL * (CDbl(dhK) / 12#)
                    dhPierX(2 + dhK) = dhRw * Cos(dhAng)
                    dhPierY(2 + dhK) = dhYNc + dhRw * Sin(dhAng)
                Next dhK
            End If
            AppendElem elems, cnt, MakePolygonShape(dhPierX, dhPierY, origin, angRad, fgCol, fgCol, True, 0)

            Dim dhXw As Double: dhXw = s * 0.175
            Dim dhXn As Double: dhXn = s * 0.095
            Dim dhHt As Double: dhHt = s * 0.031
            Dim dhHw As Double: dhHw = s * 0.082
            Dim dhHl As Double: dhHl = s * 0.135
            Dim dhSide As Long
            Dim dhY0 As Double, dhY1 As Double, dhDy As Double, dhYc As Double, dhT As Double, dhXa As Double
            Dim dhCx(0 To 16) As Double, dhCy(0 To 16) As Double
            Dim dhPolyX(0 To 33) As Double, dhPolyY(0 To 33) As Double
            Dim dhDx As Double, dhDyy As Double, dhLen As Double, dhNx As Double, dhNy As Double
            Dim dhAhX(0 To 2) As Double, dhAhY(0 To 2) As Double
            For dhSide = -1 To 1 Step 2
                If dhSide = -1 Then
                    dhY0 = IIf(dhStart, s * 0.25, s * 0.27)
                    dhY1 = IIf(dhStart, -s * 0.17, -s * 0.165)
                Else
                    dhY0 = IIf(dhStart, -s * 0.27, -s * 0.25)
                    dhY1 = IIf(dhStart, s * 0.165, s * 0.17)
                End If
                For dhK = 0 To 16
                    dhDy = dhY0 + (dhY1 - dhY0) * (CDbl(dhK) / 16#)
                    dhYc = IIf(dhStart, dhDy, -dhDy)
                    If dhYc <= -s * 0.08 Then
                        dhXa = dhXn
                    ElseIf dhYc >= s * 0.11 Then
                        dhXa = dhXw
                    Else
                        dhT = (dhYc - (-s * 0.08)) / (s * 0.19)
                        dhXa = dhXn + (dhXw - dhXn) * 0.5 * (1# - Cos(PI_VAL * dhT))
                    End If
                    dhCx(dhK) = dhSide * dhXa
                    dhCy(dhK) = dhDy
                Next dhK
                For dhK = 0 To 16
                    If dhK = 0 Then
                        dhDx = dhCx(1) - dhCx(0): dhDyy = dhCy(1) - dhCy(0)
                    ElseIf dhK = 16 Then
                        dhDx = dhCx(16) - dhCx(15): dhDyy = dhCy(16) - dhCy(15)
                    Else
                        dhDx = dhCx(dhK + 1) - dhCx(dhK - 1): dhDyy = dhCy(dhK + 1) - dhCy(dhK - 1)
                    End If
                    dhLen = Sqr(dhDx * dhDx + dhDyy * dhDyy)
                    If dhLen < 0.000001 Then dhLen = 1#
                    dhNx = -dhDyy / dhLen * dhHt: dhNy = dhDx / dhLen * dhHt
                    dhPolyX(dhK) = dhCx(dhK) + dhNx: dhPolyY(dhK) = dhCy(dhK) + dhNy
                    dhPolyX(33 - dhK) = dhCx(dhK) - dhNx: dhPolyY(33 - dhK) = dhCy(dhK) - dhNy
                Next dhK
                AppendElem elems, cnt, MakePolygonShape(dhPolyX, dhPolyY, origin, angRad, fgCol, fgCol, True, 0)
                If dhSide = -1 Then
                    dhAhX(0) = dhCx(16): dhAhY(0) = dhY1 - dhHl
                    dhAhX(1) = dhCx(16) - dhHw: dhAhY(1) = dhY1 + s * 0.01
                    dhAhX(2) = dhCx(16) + dhHw: dhAhY(2) = dhY1 + s * 0.01
                Else
                    dhAhX(0) = dhCx(16): dhAhY(0) = dhY1 + dhHl
                    dhAhX(1) = dhCx(16) - dhHw: dhAhY(1) = dhY1 - s * 0.01
                    dhAhX(2) = dhCx(16) + dhHw: dhAhY(2) = dhY1 - s * 0.01
                End If
                AppendElem elems, cnt, MakePolygonShape(dhAhX, dhAhY, origin, angRad, fgCol, fgCol, True, 0)
            Next dhSide

        Case "two_way"
            AppendElem elems, cnt, MakeArrowShape(-s * 0.14, 0#, s * 0.15, s * 0.46, "arrow_down", origin, angRad, fgCol)
            AppendElem elems, cnt, MakeArrowShape(s * 0.14, 0#, s * 0.15, s * 0.46, "arrow_up", origin, angRad, fgCol)

        Case "two_way_left_only", "two_way_left_center"
            ' Official MUTCD R3-9a / R3-9b: two interlocking opposing 90-deg curved left-turn arrows
            Dim twYm As Double, twBh As Double, twBw As Double, twT As Double, twR As Double
            If sym = "two_way_left_only" Then
                twYm = h * 0.15: twBh = h * 0.44
            Else
                twYm = -h * 0.015: twBh = h * 0.32
            End If
            twBw = w * 0.72
            twT = twBw * 0.11: If twBh * 0.19 < twT Then twT = twBh * 0.19
            twR = twBw * 0.18: If twBh * 0.28 < twR Then twR = twBh * 0.28
            Dim twHh As Double: twHh = twT * 1.35
            ' Upper arrow: top-left down -> curves right -> right arrowhead
            Dim uX0 As Double: uX0 = -twBw * 0.14
            Dim uY0 As Double: uY0 = twYm + twBh * 0.46
            Dim uYh As Double: uYh = twYm + twBh * 0.14
            Dim uXtip As Double: uXtip = twBw * 0.46
            Dim uXbase As Double: uXbase = uXtip - twBw * 0.18
            AppendElem elems, cnt, MakeBarShape(uX0, uY0, uX0, uYh + twR, twT, origin, angRad, fgCol)
            Dim twPx As Double, twPy As Double, twNx As Double, twNy As Double, twk As Long
            twPx = uX0: twPy = uYh + twR
            For twk = 1 To 8
                Dim twAng As Double: twAng = PI_VAL + (PI_VAL / 2#) * (CDbl(twk) / 8#)
                twNx = uX0 + twR + twR * Cos(twAng)
                twNy = uYh + twR + twR * Sin(twAng)
                AppendElem elems, cnt, MakeBarShape(twPx, twPy, twNx, twNy, twT, origin, angRad, fgCol)
                twPx = twNx: twPy = twNy
            Next twk
            AppendElem elems, cnt, MakeBarShape(uX0 + twR, uYh, uXbase, uYh, twT, origin, angRad, fgCol)
            Dim uHx(0 To 2) As Double, uHy(0 To 2) As Double
            uHx(0) = uXtip: uHy(0) = uYh
            uHx(1) = uXbase - twT * 0.2: uHy(1) = uYh + twHh
            uHx(2) = uXbase - twT * 0.2: uHy(2) = uYh - twHh
            AppendElem elems, cnt, MakePolyShape(uHx, uHy, 3, origin, angRad, fgCol, fgCol, True, 0)
            ' Lower arrow: bottom-right up -> curves left -> left arrowhead
            Dim lX0 As Double: lX0 = twBw * 0.14
            Dim lY0 As Double: lY0 = twYm - twBh * 0.46
            Dim lYh As Double: lYh = twYm - twBh * 0.14
            Dim lXtip As Double: lXtip = -twBw * 0.46
            Dim lXbase As Double: lXbase = lXtip + twBw * 0.18
            AppendElem elems, cnt, MakeBarShape(lX0, lY0, lX0, lYh - twR, twT, origin, angRad, fgCol)
            twPx = lX0: twPy = lYh - twR
            For twk = 1 To 8
                Dim twAng2 As Double: twAng2 = (PI_VAL / 2#) * (CDbl(twk) / 8#)
                twNx = lX0 - twR + twR * Cos(twAng2)
                twNy = lYh - twR + twR * Sin(twAng2)
                AppendElem elems, cnt, MakeBarShape(twPx, twPy, twNx, twNy, twT, origin, angRad, fgCol)
                twPx = twNx: twPy = twNy
            Next twk
            AppendElem elems, cnt, MakeBarShape(lX0 - twR, lYh, lXbase, lYh, twT, origin, angRad, fgCol)
            Dim lHx(0 To 2) As Double, lHy(0 To 2) As Double
            lHx(0) = lXtip: lHy(0) = lYh
            lHx(1) = lXbase + twT * 0.2: lHy(1) = lYh - twHh
            lHx(2) = lXbase + twT * 0.2: lHy(2) = lYh + twHh
            AppendElem elems, cnt, MakePolyShape(lHx, lHy, 3, origin, angRad, fgCol, fgCol, True, 0)

        Case "two_way_3lane", "two_way_3lane_r"
            AppendElem elems, cnt, MakeArrowShape(-s * 0.16, 0#, s * 0.12, s * 0.34, "arrow_down", origin, angRad, fgCol)
            AppendElem elems, cnt, MakeArrowShape(0#, 0#, s * 0.12, s * 0.46, IIf(sym = "two_way_3lane_r", "arrow_up", "arrow_down"), origin, angRad, fgCol)
            AppendElem elems, cnt, MakeArrowShape(s * 0.16, 0#, s * 0.12, s * 0.34, "arrow_up", origin, angRad, fgCol)

        Case "arrow_diag_up", "arrow_diag_down"
            Dim diagDeg As Double: diagDeg = IIf(sym = "arrow_diag_up", 45#, -135#)
            If Len(Trim$(sDef.Legend)) > 0 Then
                AppendElem elems, cnt, MakeDiagArrowShape(0#, -h * 0.19, s * 0.48, s * 0.32, diagDeg, origin, angRad, fgCol)
            Else
                AppendElem elems, cnt, MakeDiagArrowShape(0#, 0#, s * 0.72, s * 0.44, diagDeg, origin, angRad, fgCol)
            End If

        Case "arrow_adv_diag"
            ' Official MUTCD M5-2 / VDOT M4-V4: vertical stem bending 45 deg up-right into a 45 deg arrowhead
            Dim adY0 As Double: adY0 = IIf(Len(Trim$(sDef.Legend)) > 0, -h * 0.36, -s * 0.28)
            Dim adYb As Double: adYb = IIf(Len(Trim$(sDef.Legend)) > 0, -h * 0.19, -s * 0.06)
            Dim adX0 As Double: adX0 = -s * 0.10
            Dim adW As Double: adW = s * 0.095
            AppendElem elems, cnt, MakeBarShape(adX0, adY0, adX0, adYb, adW, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeCircleShape(adX0, adYb, adW * 0.5, 14, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeBarShape(adX0, adYb, adX0 + s * 0.14, adYb + s * 0.14, adW, origin, angRad, fgCol)
            Dim adTipX As Double, adTipY As Double, adBaseX As Double, adBaseY As Double, adHW As Double
            adTipX = adX0 + s * 0.22: adTipY = adYb + s * 0.22
            adBaseX = adX0 + s * 0.11: adBaseY = adYb + s * 0.11
            adHW = s * 0.115 * 0.70710678
            Dim adHx(0 To 2) As Double, adHy(0 To 2) As Double
            adHx(0) = adTipX:         adHy(0) = adTipY
            adHx(1) = adBaseX - adHW: adHy(1) = adBaseY + adHW
            adHx(2) = adBaseX + adHW: adHy(2) = adBaseY - adHW
            AppendElem elems, cnt, MakePolyShape(adHx, adHy, 3, origin, angRad, fgCol, fgCol, True, 0)

        Case "lane_left", "lane_right"
            Dim lrDir As Double: lrDir = IIf(sym = "lane_right", 1#, -1#)
            AppendElem elems, cnt, MakeArrowShape(-lrDir * w * 0.14, 0#, w * 0.28, h * 0.72, "arrow_up", origin, angRad, fgCol)
            AppendElem elems, cnt, MakeArrowShape(lrDir * w * 0.18, h * 0.12, w * 0.34, h * 0.24, IIf(lrDir > 0, "arrow_right", "arrow_left"), origin, angRad, fgCol)

        Case "speed_feedback"
            ' MUTCD 11th Ed. W13-20 Electronic LED Display Box
            AppendElem elems, cnt, MakeRectShape(0#, -h * 0.14, w * 0.68, h * 0.36, origin, angRad, colBlack, colBlack, True, 0)
            AppendElem elems, cnt, MakeTextElem("35", 0#, -h * 0.14, origin, angRad, h * 0.22, colYellow)

        Case "truck_green"
            Dim tgROut As Double, tgRIn As Double, tgK As Long, tgA0 As Double, tgA1 As Double
            tgROut = s * 0.40: tgRIn = s * 0.315
            Dim tgX(0 To 3) As Double, tgY(0 To 3) As Double
            For tgK = 0 To 27
                tgA0 = (2# * PI_VAL * CDbl(tgK)) / 28#
                tgA1 = (2# * PI_VAL * CDbl(tgK + 1)) / 28#
                tgX(0) = tgROut * Cos(tgA0): tgY(0) = tgROut * Sin(tgA0)
                tgX(1) = tgROut * Cos(tgA1): tgY(1) = tgROut * Sin(tgA1)
                tgX(2) = tgRIn * Cos(tgA1):  tgY(2) = tgRIn * Sin(tgA1)
                tgX(3) = tgRIn * Cos(tgA0):  tgY(3) = tgRIn * Sin(tgA0)
                AppendElem elems, cnt, MakePolyShape(tgX, tgY, 4, origin, angRad, colGreen, colGreen, True, 0)
            Next tgK
            AppendElem elems, cnt, MakeRectShape(-s * 0.08, s * 0.02, s * 0.28, s * 0.16, origin, angRad, colBlack, colBlack, True, 0)
            AppendElem elems, cnt, MakeRectShape(s * 0.14, -s * 0.01, s * 0.12, s * 0.12, origin, angRad, colBlack, colBlack, True, 0)
            AppendElem elems, cnt, MakeCircleShape(-s * 0.14, -s * 0.09, s * 0.05, 12, origin, angRad, colBlack, colBlack, True, 0)
            AppendElem elems, cnt, MakeCircleShape(s * 0.12, -s * 0.09, s * 0.05, 12, origin, angRad, colBlack, colBlack, True, 0)

        Case "us_route"
            ' Handled directly as MUTCD M1-4 black plate + white classic U.S. shield cutout in CreateSignCellElement

        Case "wheelchair"
            ' Official MUTCD International Symbol of Accessibility (ISA)
            Dim wcHasLeg As Boolean: wcHasLeg = (Len(Trim$(sDef.Legend)) > 0)
            Dim wcCy As Double: wcCy = IIf(wcHasLeg, -h * 0.19, 0#)
            Dim wcS As Double: wcS = IIf(wcHasLeg, s * 0.62, s)
            Dim wcCol As Long: wcCol = fgCol
            If wcHasLeg Then
                AppendElem elems, cnt, MakeRectShape(0#, wcCy, wcS * 0.92, wcS * 0.92, origin, angRad, colBlue, colBlue, True, 0)
                wcCol = colWhite
            End If
            ' Open C-arc wheel ribbon (122 deg CCW to 338 deg)
            Dim wcWx As Double: wcWx = -wcS * 0.065
            Dim wcWy As Double: wcWy = wcCy - wcS * 0.140
            Dim wcRo As Double: wcRo = wcS * 0.215
            Dim wcRi As Double: wcRi = wcS * 0.155
            Dim wcArcX(0 To 45) As Double, wcArcY(0 To 45) As Double
            Dim wcI As Long, wcAng As Double
            For wcI = 0 To 22
                wcAng = (122# + 216# * CDbl(wcI) / 22#) * PI_VAL / 180#
                wcArcX(wcI) = wcWx + wcRo * Cos(wcAng)
                wcArcY(wcI) = wcWy + wcRo * Sin(wcAng)
                wcArcX(45 - wcI) = wcWx + wcRi * Cos(wcAng)
                wcArcY(45 - wcI) = wcWy + wcRi * Sin(wcAng)
            Next wcI
            AppendElem elems, cnt, MakePolygonShape(wcArcX, wcArcY, origin, angRad, wcCol, wcCol, True, 0)
            ' Solid head + torso, forward arm, seat, lower leg, foot + rounded joints
            Dim wcT As Double: wcT = wcS * 0.068
            AppendElem elems, cnt, MakeCircleShape(-wcS * 0.075, wcCy + wcS * 0.295, wcS * 0.072, 16, origin, angRad, wcCol, wcCol, True, 0)
            AppendElem elems, cnt, MakeBarShape(-wcS * 0.075, wcCy + wcS * 0.195, -wcS * 0.075, wcCy - wcS * 0.055, wcT, origin, angRad, wcCol)
            AppendElem elems, cnt, MakeBarShape(-wcS * 0.075, wcCy + wcS * 0.075, wcS * 0.115, wcCy + wcS * 0.075, wcS * 0.058, origin, angRad, wcCol)
            AppendElem elems, cnt, MakeBarShape(-wcS * 0.075, wcCy - wcS * 0.055, wcS * 0.165, wcCy - wcS * 0.055, wcT, origin, angRad, wcCol)
            AppendElem elems, cnt, MakeBarShape(wcS * 0.165, wcCy - wcS * 0.055, wcS * 0.250, wcCy - wcS * 0.295, wcT, origin, angRad, wcCol)
            AppendElem elems, cnt, MakeBarShape(wcS * 0.250, wcCy - wcS * 0.295, wcS * 0.315, wcCy - wcS * 0.270, wcS * 0.060, origin, angRad, wcCol)
            AppendElem elems, cnt, MakeCircleShape(-wcS * 0.075, wcCy + wcS * 0.195, wcT * 0.5, 10, origin, angRad, wcCol, wcCol, True, 0)
            AppendElem elems, cnt, MakeCircleShape(-wcS * 0.075, wcCy - wcS * 0.055, wcT * 0.5, 10, origin, angRad, wcCol, wcCol, True, 0)
            AppendElem elems, cnt, MakeCircleShape(wcS * 0.115, wcCy + wcS * 0.075, wcS * 0.029, 10, origin, angRad, wcCol, wcCol, True, 0)
            AppendElem elems, cnt, MakeCircleShape(wcS * 0.165, wcCy - wcS * 0.055, wcT * 0.5, 10, origin, angRad, wcCol, wcCol, True, 0)
            AppendElem elems, cnt, MakeCircleShape(wcS * 0.250, wcCy - wcS * 0.295, wcT * 0.48, 10, origin, angRad, wcCol, wcCol, True, 0)
            AppendElem elems, cnt, MakeCircleShape(wcS * 0.315, wcCy - wcS * 0.270, wcS * 0.030, 10, origin, angRad, wcCol, wcCol, True, 0)

        Case "restroom"
            ' Male & Female figures + divider
            AppendElem elems, cnt, MakeBarShape(0#, -s * 0.30, 0#, s * 0.30, s * 0.04, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeCircleShape(-s * 0.18, s * 0.22, s * 0.06, 12, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(-s * 0.18, 0#, s * 0.12, s * 0.26, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeCircleShape(s * 0.18, s * 0.22, s * 0.06, 12, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeRectShape(s * 0.18, -s * 0.02, s * 0.16, s * 0.24, origin, angRad, fgCol, fgCol, True, 0)

        Case "airplane"
            AppendElem elems, cnt, MakeBarShape(-s * 0.30, 0#, s * 0.30, 0#, s * 0.09, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-s * 0.02, -s * 0.30, s * 0.06, s * 0.30, s * 0.10, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-s * 0.24, -s * 0.14, -s * 0.20, s * 0.14, s * 0.07, origin, angRad, fgCol)

        Case "anchor"
            AppendElem elems, cnt, MakeCircleShape(0#, s * 0.24, s * 0.07, 12, origin, angRad, fgCol, fgCol, False, 2)
            AppendElem elems, cnt, MakeBarShape(0#, s * 0.17, 0#, -s * 0.26, s * 0.07, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-s * 0.16, s * 0.10, s * 0.16, s * 0.10, s * 0.06, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(-s * 0.24, -s * 0.10, 0#, -s * 0.26, s * 0.07, origin, angRad, fgCol)
            AppendElem elems, cnt, MakeBarShape(s * 0.24, -s * 0.10, 0#, -s * 0.26, s * 0.07, origin, angRad, fgCol)

        Case "fish"
            Dim fx(0 To 5) As Double, fy(0 To 5) As Double
            fx(0) = s * 0.28:  fy(0) = 0#
            fx(1) = s * 0.04:  fy(1) = s * 0.16
            fx(2) = -s * 0.16: fy(2) = s * 0.04
            fx(3) = -s * 0.30: fy(3) = s * 0.16
            fx(4) = -s * 0.30: fy(4) = -s * 0.16
            fx(5) = -s * 0.16: fy(5) = -s * 0.04
            AppendElem elems, cnt, MakePolyShape(fx, fy, 6, origin, angRad, fgCol, fgCol, True, 0)
            AppendElem elems, cnt, MakeCircleShape(s * 0.14, s * 0.04, s * 0.03, 10, origin, angRad, bgCol, bgCol, True, 0)
    End Select
End Sub

Public Function ResolveOrCreateTedLevel(ByVal levelToken As String) As Level
    On Error GoTo ErrHandler
    If Len(Trim$(levelToken)) = 0 Then Exit Function
    Dim lvls As Levels
    Set lvls = ActiveDesignFile.Levels
    Dim lvl As Level, partialMatch As Level
    For Each lvl In lvls
        If StrComp(lvl.Name, levelToken, vbTextCompare) = 0 Then
            Set ResolveOrCreateTedLevel = lvl
            Exit Function
        End If
        If partialMatch Is Nothing Then
            If InStr(1, lvl.Name, levelToken, vbTextCompare) > 0 Then
                Set partialMatch = lvl
            End If
        End If
    Next lvl
    If Not partialMatch Is Nothing Then
        Set ResolveOrCreateTedLevel = partialMatch
        Exit Function
    End If
    Set lvl = ActiveDesignFile.AddNewLevel(levelToken)
    ActiveDesignFile.Levels.Rewrite
    Set ResolveOrCreateTedLevel = lvl
    Exit Function
ErrHandler:
    Set ResolveOrCreateTedLevel = Nothing
End Function

Public Function AssignSelectedToTedLevel(ByVal levelToken As String, ByRef resolvedName As String) As Long
    On Error GoTo ErrHandler
    Dim tedLvl As Level
    Set tedLvl = ResolveOrCreateTedLevel(levelToken)
    If tedLvl Is Nothing Then
        resolvedName = levelToken
        AssignSelectedToTedLevel = 0
        Exit Function
    End If
    resolvedName = tedLvl.Name
    Set ActiveSettings.Level = tedLvl

    Dim ee As ElementEnumerator
    Set ee = ActiveModelReference.GetSelectedElements
    Dim moved As Long
    moved = 0
    Do While ee.MoveNext
        Dim el As Element
        Set el = ee.Current
        If el.IsCellElement Then
            Dim ce As CellElement
            Set ce = el.AsCellElement
            ce.ResetElementEnumeration
            Do While ce.MoveToNextElement(True)
                Dim subEl As Element
                Set subEl = ce.CopyCurrentElement
                Set subEl.Level = tedLvl
                ce.ReplaceCurrentElement subEl
            Loop
            ce.Rewrite
            moved = moved + 1
        Else
            Set el.Level = tedLvl
            el.Rewrite
            moved = moved + 1
        End If
    Loop
    AssignSelectedToTedLevel = moved
    Exit Function
ErrHandler:
    AssignSelectedToTedLevel = 0
End Function

Public Function GetRegulatoryTextSpec(ByRef sDef As SignDef, ByVal lineCount As Long, _
                                      ByRef lineHeightsIn() As Double, ByRef seriesOut As String) As Boolean
    ' Returns official FHWA Standard Highway Signs (regulatory.pdf) per-line letter heights (inches)
    ' and FHWA series for Regulatory signs, scaling proportionally if a non-listed panel size is active.
    Dim baseCode As String, pPos As Long
    baseCode = Trim$(sDef.Code)
    pPos = InStr(1, baseCode, "(")
    If pPos > 0 Then baseCode = Trim$(Left$(baseCode, pPos - 1))

    Dim wI As Long, hI As Long
    wI = CLng(Round(sDef.WidthIn, 0))
    hI = CLng(Round(sDef.HeightIn, 0))
    If hI <= 0 Then hI = 24

    Dim h1 As Double, h2 As Double, h3 As Double
    Dim refH As Double
    h1 = 0#: h2 = 0#: h3 = 0#: refH = CDbl(hI)
    seriesOut = ""

    Select Case UCase$(baseCode)
        Case "R1-1"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 18: h1 = 6#
                Case 24: h1 = 8#
                Case 30: h1 = 10#
                Case 36: h1 = 12#
                Case 48: h1 = 16#
                Case Else: h1 = 12#: refH = 36#
            End Select
        Case "R1-2"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 18: h1 = 1.5
                Case 24: h1 = 2#
                Case 30: h1 = 2.5
                Case 36: h1 = 3#
                Case 48: h1 = 4#
                Case 60: h1 = 5#
                Case Else: h1 = 3#: refH = 36#
            End Select
        Case "R1-3P"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 6: h1 = 3#
                Case 9: h1 = 5#
                Case 12: h1 = 6#
                Case 15: h1 = 7#
                Case 18: h1 = 9#
                Case Else: h1 = 3#: refH = 6#
            End Select
        Case "R2-1"
            seriesOut = "FHWA Series E"
            Select Case hI
                Case 24: h1 = 3#: h2 = 3#: h3 = 8#
                Case 30: h1 = 4#: h2 = 4#: h3 = 10#
                Case 48: h1 = 6#: h2 = 6#: h3 = 14#
                Case 60: h1 = 8#: h2 = 8#: h3 = 16#
                Case Else: h1 = 4#: h2 = 4#: h3 = 10#: refH = 30#
            End Select
        Case "R2-6P", "R2-6AP"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 18: h1 = 4#
                Case 24: h1 = 6#
                Case 36: h1 = 8#
                Case Else: h1 = 6#: refH = 24#
            End Select
        Case "R2-10", "R2-11"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 30: h1 = 4#
                Case 48: h1 = 6#
                Case 60: h1 = 8#
                Case Else: h1 = 6#: refH = 48#
            End Select
        Case "R2-12"
            seriesOut = "FHWA Series D"
            If hI = 36 Then h1 = 4# Else If hI = 54 Then h1 = 6# Else h1 = 6#: refH = 54#
        Case "R3-5L", "R3-5R"
            seriesOut = "FHWA Series D"
            If hI = 36 Then h1 = 6# Else If hI = 48 Then h1 = 8# Else h1 = 6#: refH = 36#
        Case "R3-7L", "R3-7R"
            seriesOut = "FHWA Series C"
            If hI = 30 Then
                h1 = 4#: h2 = 5#: h3 = 4#
            ElseIf hI = 36 Then
                h1 = 5#: h2 = 6#: h3 = 5#
            Else
                h1 = 4#: h2 = 5#: h3 = 4#: refH = 30#
            End If
        Case "R4-1"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 18: h1 = 2.75
                Case 24: h1 = 4#
                Case 30: h1 = 6#
                Case 48: h1 = 8#
                Case 60: h1 = 10#
                Case Else: h1 = 6#: refH = 30#
            End Select
        Case "R4-2"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 18: h1 = 3#
                Case 24: h1 = 4#
                Case 30: h1 = 6#
                Case 48: h1 = 8#
                Case 60: h1 = 10#
                Case Else: h1 = 6#: refH = 30#
            End Select
        Case "R4-9"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 24: h1 = 4#
                Case 30: h1 = 5#
                Case 48: h1 = 7#
                Case 60: h1 = 10#
                Case Else: h1 = 5#: refH = 30#
            End Select
        Case "R5-1"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 30: h1 = 4#
                Case 36: h1 = 5#
                Case 48: h1 = 6#
                Case Else: h1 = 5#: refH = 36#
            End Select
        Case "R5-1A"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 18: h1 = 5#
                Case 24: h1 = 6#
                Case 30: h1 = 8#
                Case Else: h1 = 6#: refH = 24#
            End Select
        Case "R6-1L", "R6-1R"
            seriesOut = "FHWA Series D"
            If hI = 12 Then h1 = 4# Else If hI = 18 Then h1 = 5# Else h1 = 4#: refH = 12#
        Case "R6-2"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 16: h1 = 3#
                Case 24: h1 = 5#
                Case 30: h1 = 6#
                Case 48: h1 = 10#
                Case 60: h1 = 12#
                Case Else: h1 = 6#: refH = 30#
            End Select
        Case "R7-1"
            seriesOut = "FHWA Series C"
            If hI = 18 Then
                h1 = 3#: h2 = 3#: h3 = 2#
            ElseIf hI = 24 Then
                h1 = 4#: h2 = 4#: h3 = 3#
            Else
                h1 = 3#: h2 = 3#: h3 = 2#: refH = 18#
            End If
        Case "R8-3"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 24: h1 = 4#
                Case 30: h1 = 6#
                Case 36: h1 = 8#
                Case 48: h1 = 10#
                Case Else: h1 = 6#: refH = 30#
            End Select
        Case "R8-4", "R8-7"
            seriesOut = "FHWA Series D"
            If hI = 24 Then h1 = 4# Else If hI = 36 Then h1 = 6# Else h1 = 4#: refH = 24#
        Case "R8-5", "R8-6"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 24: h1 = 3#: h2 = 3#: h3 = 2#
                Case 30: h1 = 5#: h2 = 5#: h3 = 3#
                Case 48: h1 = 7#: h2 = 7#: h3 = 4#
                Case 60: h1 = 9#: h2 = 9#: h3 = 5#
                Case Else: h1 = 5#: h2 = 5#: h3 = 3#: refH = 30#
            End Select
        Case "R8-8"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 30: h1 = 4#
                Case 48: h1 = 6#
                Case 60: h1 = 8#
                Case Else: h1 = 4#: refH = 30#
            End Select
        Case "R8-9"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 18: h1 = 3#
                Case 24: h1 = 4#
                Case 36: h1 = 6#
                Case 48: h1 = 8#
                Case Else: h1 = 4#: refH = 24#
            End Select
        Case "R9-8"
            seriesOut = "FHWA Series D": h1 = 4#: refH = 18#
        Case "R9-9"
            seriesOut = "FHWA Series D"
            If hI = 12 Then h1 = 3# Else If hI = 18 Then h1 = 4# Else h1 = 3#: refH = 12#
        Case "R9-10", "R9-11A"
            seriesOut = "FHWA Series C"
            If hI = 12 Then h1 = 2# Else If hI = 24 Then h1 = 4# Else h1 = 2#: refH = 12#
        Case "R9-11"
            seriesOut = "FHWA Series C"
            If hI = 12 Then h1 = 1.5 Else If hI = 36 Then h1 = 4# Else h1 = 1.5: refH = 12#
        Case "R10-6"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 30: h1 = 4#: h2 = 3#: h3 = 4#
                Case 36: h1 = 5#: h2 = 3#: h3 = 5#
                Case 48: h1 = 6#: h2 = 4#: h3 = 6#
                Case Else: h1 = 5#: h2 = 3#: h3 = 5#: refH = 36#
            End Select
        Case "R10-7"
            seriesOut = "FHWA Series C"
            If hI = 30 Then
                h1 = 6#: h2 = 6#: h3 = 4#
            ElseIf hI = 48 Then
                h1 = 8#: h2 = 8#: h3 = 6#
            Else
                h1 = 6#: h2 = 6#: h3 = 4#: refH = 30#
            End If
        Case "R10-10L", "R10-10R"
            seriesOut = "FHWA Series C"
            If hI = 30 Then h1 = 5# Else If hI = 48 Then h1 = 7# Else h1 = 5#: refH = 30#
        Case "R10-11", "R10-11A"
            seriesOut = "FHWA Series E"
            Select Case hI
                Case 24: h1 = 4#: h2 = 3#: h3 = 3#
                Case 30: h1 = 5#: h2 = 4#: h3 = 4#
                Case 48: h1 = 8#: h2 = 6#: h3 = 6#
                Case Else: h1 = 5#: h2 = 4#: h3 = 4#: refH = 30#
            End Select
        Case "R10-12"
            seriesOut = "FHWA Series C"
            If hI = 30 Then
                h1 = 3#: h2 = 4#: h3 = 3#
            ElseIf hI = 48 Then
                h1 = 4.5: h2 = 6#: h3 = 4.5
            Else
                h1 = 3#: h2 = 4#: h3 = 3#: refH = 30#
            End If
        Case "R10-13"
            seriesOut = "FHWA Series C"
            If hI = 24 Then h1 = 4.75 Else If hI = 36 Then h1 = 6.5 Else h1 = 4.75: refH = 24#
        Case "R10-15L", "R10-15R"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 30: h1 = 2.5: h2 = 3.5: h3 = 3.5
                Case 36: h1 = 3#: h2 = 4#: h3 = 4#
                Case 42: h1 = 3.5: h2 = 4.5: h3 = 4.5
                Case Else: h1 = 2.5: h2 = 3.5: h3 = 3.5: refH = 30#
            End Select
        Case "R10-17A"
            seriesOut = "FHWA Series D"
            If hI = 36 Then h1 = 4# Else If hI = 48 Then h1 = 5# Else h1 = 4#: refH = 36#
        Case "R10-18"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 12: h1 = 2#
                Case 18: h1 = 3#
                Case 30: h1 = 4#
                Case 36: h1 = 6#
                Case Else: h1 = 2#: refH = 12#
            End Select
        Case "R10-19P"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 18: h1 = 3#
                Case 30: h1 = 4#
                Case 36: h1 = 6#
                Case Else: h1 = 3#: refH = 18#
            End Select
        Case "R11-2"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 24: h1 = 6#
                Case 30: h1 = 8#
                Case 36: h1 = 10#
                Case Else: h1 = 8#: refH = 30#
            End Select
        Case "R11-3A", "R11-3B"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 24: h1 = 5#: h2 = 4#: h3 = 3.5
                Case 30: h1 = 6#: h2 = 5#: h3 = 4#
                Case 36: h1 = 7#: h2 = 6#: h3 = 5#
                Case Else: h1 = 6#: h2 = 5#: h3 = 4#: refH = 30#
            End Select
        Case "R11-4"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 24: h1 = 5#: h2 = 4#: h3 = 5#
                Case 30: h1 = 6#: h2 = 5#: h3 = 6#
                Case 36: h1 = 7#: h2 = 6#: h3 = 7#
                Case Else: h1 = 6#: h2 = 5#: h3 = 6#: refH = 30#
            End Select
        Case "R12-1", "R12-2"
            seriesOut = "FHWA Series D"
            If hI = 30 Then
                h1 = 4#: h2 = 4#: h3 = 5#
            ElseIf hI = 48 Then
                h1 = 6#: h2 = 6#: h3 = 8#
            Else
                h1 = 4#: h2 = 4#: h3 = 5#: refH = 30#
            End If
        Case "R12-3"
            seriesOut = "FHWA Series D"
            If hI = 36 Then
                h1 = 6#: h2 = 5#: h3 = 3#
            ElseIf hI = 48 Then
                h1 = 8#: h2 = 6.5: h3 = 4#
            Else
                h1 = 6#: h2 = 5#: h3 = 3#: refH = 36#
            End If
        Case "R12-4"
            seriesOut = "FHWA Series C"
            If hI = 24 Then h1 = 4# Else If hI = 36 Then h1 = 6# Else h1 = 4#: refH = 24#
        Case "R12-5"
            seriesOut = "FHWA Series E"
            Select Case hI
                Case 36: h1 = 4#
                Case 42: h1 = 4.5
                Case 48: h1 = 5#
                Case 60: h1 = 6#
                Case Else: h1 = 4#: refH = 36#
            End Select
        Case "R13-1"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 54: h1 = 6#
                Case 72: h1 = 8#
                Case 90: h1 = 10#
                Case Else: h1 = 6#: refH = 54#
            End Select
        Case "R14-1"
            seriesOut = "FHWA Series D"
            If hI = 18 Then h1 = 5# Else If hI = 24 Then h1 = 7# Else h1 = 5#: refH = 18#
        Case "R14-2", "R14-3"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 24: h1 = 6.5
                Case 30: h1 = 8#
                Case 36: h1 = 9.5
                Case 42: h1 = 11#
                Case Else: h1 = 6.5: refH = 24#
            End Select
        Case "R15-1"
            seriesOut = "FHWA Series D": h1 = 5.5: refH = 48#
        Case "R15-2"
            seriesOut = "FHWA Series D": h1 = 4#: refH = 18#
        Case "R15-3P"
            seriesOut = "FHWA Series D"
            If hI = 12 Then h1 = 4# Else If hI = 18 Then h1 = 6# Else h1 = 4#: refH = 12#
        Case "R15-4A", "R15-4B", "R15-4C"
            seriesOut = "FHWA Series F"
            If hI = 30 Then h1 = 3# Else If hI = 48 Then h1 = 4.5 Else h1 = 3#: refH = 30#
        Case "R15-6A"
            seriesOut = "FHWA Series C"
            If hI = 30 Then h1 = 4# Else If hI = 48 Then h1 = 6# Else h1 = 4#: refH = 30#
        Case "R15-8"
            seriesOut = "FHWA Series F"
            If hI = 18 Then h1 = 4# Else If hI = 24 Then h1 = 5# Else h1 = 4#: refH = 18#
        ' --- FHWA SHS 2012 Supplement (shs_2004_2012_sup.pdf) additions ---
        Case "R10-14B"
            seriesOut = "FHWA Series D"
            If hI = 36 Then
                h1 = 5#: h2 = 3#: h3 = 4#
            ElseIf hI = 48 Then
                h1 = 7#: h2 = 4#: h3 = 6#
            Else
                h1 = 5#: h2 = 3#: h3 = 4#: refH = 36#
            End If
        Case "R16-4"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 24: h1 = 4#
                Case 42: h1 = 6#
                Case 54: h1 = 8#
                Case Else: h1 = 4#: refH = 24#
            End Select
        Case "R16-5", "R16-6"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 30: h1 = 4#
                Case 48: h1 = 6#
                Case 60: h1 = 8#
                Case Else: h1 = 4#: refH = 30#
            End Select
        Case "R16-7", "R16-8", "R16-9", "R16-10", "R16-11"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 18: h1 = 4#
                Case 30: h1 = 6#
                Case 36: h1 = 8#
                Case Else: h1 = 4#: refH = 18#
            End Select
        Case "D1-1"
            seriesOut = "FHWA Series D"
            If hI = 18 Then h1 = 6# Else If hI = 24 Then h1 = 8# Else h1 = 6#: refH = 18#
        Case "D3-1"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 9, 15: h1 = 4#
                Case 24: h1 = 6#
                Case 33: h1 = 8#
                Case 48: h1 = 12#
                Case Else: h1 = 4#: refH = 15#
            End Select
        Case "D5-1"
            seriesOut = "FHWA Series E"
            Select Case hI
                Case 36: h1 = 8#
                Case 48: h1 = 10#: h2 = 8#: h3 = 8#
                Case 60: h1 = 12#: h2 = 10#: h3 = 10#
                Case Else: h1 = 8#: refH = 36#
            End Select
        Case "D9-11B"
            seriesOut = "FHWA Series E"
            If hI = 24 Then h1 = 4# Else If hI = 30 Then h1 = 5# Else h1 = 4#: refH = 24#
        Case "D9-11BP"
            seriesOut = "FHWA Series C"
            If hI = 18 Then h1 = 3# Else If hI = 24 Then h1 = 4# Else h1 = 3#: refH = 18#
        Case "G20-5AP"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 18: h1 = 4#
                Case 24: h1 = 6#
                Case 36: h1 = 8#
                Case Else: h1 = 6#: refH = 24#
            End Select
        Case "M3-1", "M3-2", "M3-3", "M3-4"
            seriesOut = "FHWA Series C"
            If hI = 12 Then h1 = 6# Else If hI = 18 Then h1 = 8# Else h1 = 6#: refH = 12#
        Case "W5-2", "W8-12", "W20-2"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 18: h1 = 3#
                Case 30: h1 = 5#
                Case 36: h1 = 6#
                Case 48: h1 = 8#
                Case Else: h1 = 6#: refH = 36#
            End Select
        Case "W8-3", "W8-4", "W8-15"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 18: h1 = 3#
                Case 24: h1 = 4#
                Case 30: h1 = 5#
                Case 36: h1 = 6#
                Case 48: h1 = 8#
                Case Else: h1 = 5#: refH = 30#
            End Select
        Case "W8-24", "W20-3"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 30: h1 = 4#
                Case 36: h1 = 5#
                Case 48: h1 = 7#
                Case Else: h1 = 5#: refH = 36#
            End Select
        Case "W14-1", "W14-2"
            seriesOut = "FHWA Series D"
            Select Case hI
                Case 24: h1 = 5#
                Case 30: h1 = 6#
                Case 36: h1 = 7#
                Case 48: h1 = 10#
                Case Else: h1 = 6#: refH = 30#
            End Select
        Case "W16-9P"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 12: h1 = 5#
                Case 18: h1 = 7#
                Case 24: h1 = 8#
                Case 36: h1 = 10#
                Case Else: h1 = 5#: refH = 12#
            End Select
        Case "W20-4", "W22-1"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 30: h1 = 4#
                Case 36: h1 = 5#
                Case 48: h1 = 7#
                Case Else: h1 = 5#: refH = 36#
            End Select
        Case "W20-5L", "W20-5R"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 30: h1 = 4#
                Case 36: h1 = 5#
                Case 48: h1 = 6#
                Case Else: h1 = 5#: refH = 36#
            End Select
        Case "W20-5A"
            seriesOut = "FHWA Series C"
            Select Case hI
                Case 30: h1 = 5#: h2 = 3.75: h3 = 3.75
                Case 36: h1 = 6#: h2 = 4.5: h3 = 4.5
                Case 48: h1 = 8#: h2 = 6#: h3 = 6#
                Case Else: h1 = 6#: h2 = 4.5: h3 = 4.5: refH = 36#
            End Select
        Case "W22-3"
            seriesOut = "FHWA Series C"
            If hI = 30 Then h1 = 6# Else If hI = 36 Then h1 = 7# Else h1 = 6#: refH = 30#
        Case Else
            GetRegulatoryTextSpec = False
            Exit Function
    End Select

    If h1 <= 0# Then
        GetRegulatoryTextSpec = False
        Exit Function
    End If

    Dim ratio As Double
    ratio = CDbl(hI) / refH
    h1 = h1 * ratio
    If h2 > 0# Then h2 = h2 * ratio Else h2 = h1
    If h3 > 0# Then h3 = h3 * ratio Else h3 = h2

    Dim n As Long, i As Long
    n = IIf(lineCount < 1, 1, lineCount)
    ReDim lineHeightsIn(0 To n - 1)
    For i = 0 To n - 1
        If i = 0 Then
            lineHeightsIn(i) = h1
        ElseIf i = 1 Then
            lineHeightsIn(i) = h2
        Else
            lineHeightsIn(i) = h3
        End If
    Next i
    GetRegulatoryTextSpec = True
End Function

Public Sub GetShsOutlineSpec(ByRef sDef As SignDef, ByRef marginIn As Double, _
                             ByRef borderIn As Double, ByRef radiusIn As Double)
    ' Official FHWA Standard Highway Signs (regulatory.pdf & shs_2004_2012_sup.pdf)
    ' Margin (edge-to-border), Border stroke width, and Corner Radius in inches.
    Dim wIn As Double, hIn As Double, refIn As Double
    wIn = IIf(sDef.WidthIn > 0#, sDef.WidthIn, 24#)
    hIn = IIf(sDef.HeightIn > 0#, sDef.HeightIn, 24#)
    refIn = IIf(wIn < hIn, wIn, hIn)

    Dim isWhiteBrd As Boolean
    isWhiteBrd = (UCase$(Trim$(sDef.BorderColor)) = "#FFFFFF" Or UCase$(Trim$(sDef.BorderColor)) = "#FFF")

    If LCase$(sDef.Shape) = "octagon" Then
        radiusIn = 0#
        If refIn <= 24# Then
            marginIn = 0.375: borderIn = 0.625
        ElseIf refIn <= 30# Then
            marginIn = 0.5: borderIn = 0.75
        ElseIf refIn <= 36# Then
            marginIn = 0.625: borderIn = 0.875
        Else
            marginIn = 0.75: borderIn = 1.25
        End If
        Exit Sub
    End If

    If isWhiteBrd And LCase$(sDef.Shape) = "rect" Then
        marginIn = 0#
        If hIn <= 18# Then
            borderIn = 0.625: radiusIn = 1.5
        ElseIf hIn <= 24# Then
            borderIn = 0.75: radiusIn = 1.5
        ElseIf hIn <= 36# Then
            borderIn = 1#: radiusIn = 2.25
        ElseIf hIn <= 48# Then
            borderIn = 1.5: radiusIn = 2.5
        Else
            borderIn = 2#: radiusIn = 3#
        End If
        If radiusIn > refIn * 0.22 Then radiusIn = refIn * 0.22
        Exit Sub
    End If

    If refIn <= 24# Then
        marginIn = 0.375: borderIn = 0.625: radiusIn = 1.5
    ElseIf refIn <= 30# Then
        marginIn = 0.5: borderIn = 0.75: radiusIn = 1.875
    ElseIf refIn <= 36# Then
        marginIn = 0.625: borderIn = 0.875: radiusIn = 2.25
    Else
        marginIn = 0.75: borderIn = 1.25: radiusIn = 3#
    End If
    If radiusIn > refIn * 0.22 Then radiusIn = refIn * 0.22
End Sub

Private Sub GetRoundedRectVerts(ByVal hw As Double, ByVal hh As Double, ByVal rad As Double, _
                                ByRef xs() As Double, ByRef ys() As Double, ByRef nPts As Long)
    Dim r As Double: r = rad
    If r > hw * 0.45 Then r = hw * 0.45
    If r > hh * 0.45 Then r = hh * 0.45
    If r <= 0.000001 Then
        nPts = 4
        ReDim xs(0 To 3): ReDim ys(0 To 3)
        xs(0) = -hw: ys(0) = -hh
        xs(1) = hw: ys(1) = -hh
        xs(2) = hw: ys(2) = hh
        xs(3) = -hw: ys(3) = hh
        Exit Sub
    End If
    Const SEGS As Long = 4
    nPts = 4 * (SEGS + 1)
    ReDim xs(0 To nPts - 1): ReDim ys(0 To nPts - 1)
    Dim c As Long, i As Long, k As Long
    Dim cx As Double, cy As Double, a0 As Double, a1 As Double, ang As Double
    k = 0
    For c = 0 To 3
        Select Case c
            Case 0: cx = hw - r: cy = -hh + r: a0 = -PI_VAL / 2#: a1 = 0#
            Case 1: cx = hw - r: cy = hh - r: a0 = 0#: a1 = PI_VAL / 2#
            Case 2: cx = -hw + r: cy = hh - r: a0 = PI_VAL / 2#: a1 = PI_VAL
            Case 3: cx = -hw + r: cy = -hh + r: a0 = PI_VAL: a1 = 1.5 * PI_VAL
        End Select
        For i = 0 To SEGS
            ang = a0 + (a1 - a0) * (CDbl(i) / CDbl(SEGS))
            xs(k) = cx + r * Cos(ang)
            ys(k) = cy + r * Sin(ang)
            k = k + 1
        Next i
    Next c
End Sub

Private Sub GetShsShapeVertices(ByVal shapeName As String, ByVal w As Double, ByVal h As Double, _
                                ByVal insetMu As Double, ByVal radiusMu As Double, _
                                ByRef xs() As Double, ByRef ys() As Double, ByRef nPts As Long)
    Dim hw As Double, hh As Double, rEff As Double
    hw = (w / 2#) - insetMu: If hw < 0.001 Then hw = 0.001
    hh = (h / 2#) - insetMu: If hh < 0.001 Then hh = 0.001
    rEff = radiusMu - insetMu: If rEff < 0# Then rEff = 0#

    Select Case LCase$(shapeName)
        Case "rect", "marker_striped"
            GetRoundedRectVerts hw, hh, rEff, xs, ys, nPts
        Case "diamond"
            Dim hs As Double, c45 As Double, i As Long, rx As Double, ry As Double
            c45 = Sqr(0.5)
            hs = IIf(hw < hh, hw, hh) * c45
            GetRoundedRectVerts hs, hs, rEff, xs, ys, nPts
            For i = 0 To nPts - 1
                rx = xs(i) * c45 - ys(i) * c45
                ry = xs(i) * c45 + ys(i) * c45
                xs(i) = rx: ys(i) = ry
            Next i
        Case "octagon"
            Dim rOct As Double, cOct As Double
            rOct = IIf(hw < hh, hw, hh)
            cOct = rOct * Tan(PI_VAL / 8#)
            nPts = 8
            ReDim xs(0 To 7): ReDim ys(0 To 7)
            xs(0) = -cOct: ys(0) = hh
            xs(1) = cOct: ys(1) = hh
            xs(2) = rOct: ys(2) = cOct
            xs(3) = rOct: ys(3) = -cOct
            xs(4) = cOct: ys(4) = -hh
            xs(5) = -cOct: ys(5) = -hh
            xs(6) = -rOct: ys(6) = -cOct
            xs(7) = -rOct: ys(7) = cOct
        Case "circle"
            Dim rCir As Double, j As Long, aC As Double
            rCir = IIf(hw < hh, hw, hh)
            nPts = 32
            ReDim xs(0 To 31): ReDim ys(0 To 31)
            For j = 0 To 31
                aC = 2# * PI_VAL * CDbl(j) / 32#
                xs(j) = rCir * Cos(aC)
                ys(j) = rCir * Sin(aC)
            Next j
        Case Else
            GetShapeVertices shapeName, w - 2# * insetMu, h - 2# * insetMu, 1#, xs, ys, nPts
    End Select
End Sub

Public Function BuildSignCell(ByRef sDef As SignDef, ByRef origin As Point3d, _
                              Optional ByVal scaleFactor As Double = 1#, _
                              Optional ByVal rotationDeg As Double = 0#, _
                              Optional ByVal customLegend As String = "", _
                              Optional ByVal useClearview As Boolean = False, _
                              Optional ByVal levelToken As String = "") As CellElement
    Dim prevAnnot As Boolean
    prevAnnot = ActiveSettings.AnnotationScaleEnabled
    ActiveSettings.AnnotationScaleEnabled = False

    Dim uPerIn As Double
    uPerIn = GetUorsPerInch()
    If scaleFactor < 0.05 Then scaleFactor = 0.05

    Dim w As Double, h As Double, angRad As Double
    w = sDef.WidthIn * uPerIn * scaleFactor
    h = sDef.HeightIn * uPerIn * scaleFactor
    angRad = rotationDeg * PI_VAL / 180#

    Dim bgCol As Long, fgCol As Long, brdCol As Long, colBlack As Long, colWhite As Long
    bgCol = DgnColorFromHex(sDef.BgColor)
    fgCol = DgnColorFromHex(sDef.FgColor)
    brdCol = DgnColorFromHex(sDef.BorderColor)
    colBlack = DgnColorFromHex("#111111")
    colWhite = DgnColorFromHex("#FFFFFF")

    Dim elems() As Element
    Dim cnt As Long
    cnt = 0

    ' 1. Outer filled plate
    Dim xs() As Double, ys() As Double, nPts As Long
    If LCase$(sDef.Shape) = "shield" And LCase$(Trim$(sDef.Symbol)) = "us_route" Then
        ' Cutout U.S. Route shield: white outer margin (1.00) + thick black inner border band (0.935) + white field (0.855)
        Dim usHw As Double, usHh As Double, usT As Double, usU As Double, usI As Long, usIdx As Long, usK As Long, usLyr As Long
        Dim usSc As Double, rUsX(0 To 28) As Double, rUsY(0 To 28) As Double
        Dim usXs(0 To 55) As Double, usYs(0 To 55) As Double
        For usLyr = 0 To 2
            If usLyr = 0 Then
                usSc = 1#
            ElseIf usLyr = 1 Then
                usSc = 0.935
            Else
                usSc = 0.855
            End If
            usHw = w * 0.5 * usSc: usHh = h * 0.5 * usSc
            rUsX(0) = 0#: rUsY(0) = 1# * usHh: usIdx = 1
            For usI = 1 To 6
                usT = CDbl(usI) / 6#: usU = 1# - usT
                rUsX(usIdx) = (2# * usU * usT * 0.3# + usT * usT * 0.59) * usHw
                rUsY(usIdx) = (usU * usU * 1# + 2# * usU * usT * 0.78 + usT * usT * 1#) * usHh
                usIdx = usIdx + 1
            Next usI
            For usI = 1 To 3
                usT = CDbl(usI) / 3#: usU = 1# - usT
                rUsX(usIdx) = (usU * usU * 0.59 + 2# * usU * usT * 0.795 + usT * usT * 1#) * usHw
                rUsY(usIdx) = (usU * usU * 1# + 2# * usU * usT * 0.79 + usT * usT * 0.58) * usHh
                usIdx = usIdx + 1
            Next usI
            For usI = 1 To 7
                usT = CDbl(usI) / 7#: usU = 1# - usT
                rUsX(usIdx) = (usU * usU * 1# + 2# * usU * usT * 0.72 + usT * usT * 0.93) * usHw
                rUsY(usIdx) = (usU * usU * 0.58 + 2# * usU * usT * 0.3# + usT * usT * (-0.02)) * usHh
                usIdx = usIdx + 1
            Next usI
            For usI = 1 To 8
                usT = CDbl(usI) / 8#: usU = 1# - usT
                rUsX(usIdx) = (usU * usU * usU * 0.93 + 3# * usU * usU * usT * 1.03 + 3# * usU * usT * usT * 0.9# + usT * usT * usT * 0.44) * usHw
                rUsY(usIdx) = (usU * usU * usU * (-0.02) + 3# * usU * usU * usT * (-0.3#) + 3# * usU * usT * usT * (-0.78) + usT * usT * usT * (-0.84)) * usHh
                usIdx = usIdx + 1
            Next usI
            For usI = 1 To 4
                usT = CDbl(usI) / 4#: usU = 1# - usT
                rUsX(usIdx) = (usU * usU * 0.44 + 2# * usU * usT * 0.16) * usHw
                rUsY(usIdx) = (usU * usU * (-0.84) + 2# * usU * usT * (-0.86) + usT * usT * (-1#)) * usHh
                usIdx = usIdx + 1
            Next usI
            For usK = 0 To 28
                usXs(usK) = rUsX(usK): usYs(usK) = rUsY(usK)
            Next usK
            usIdx = 29
            For usK = 27 To 1 Step -1
                usXs(usIdx) = -rUsX(usK): usYs(usIdx) = rUsY(usK)
                usIdx = usIdx + 1
            Next usK
            If usLyr = 0 Then
                AppendElem elems, cnt, MakePolyShape(usXs, usYs, 56, origin, angRad, colBlack, colWhite, True, 1)
            ElseIf usLyr = 1 Then
                AppendElem elems, cnt, MakePolyShape(usXs, usYs, 56, origin, angRad, colBlack, colBlack, True, 0)
            Else
                AppendElem elems, cnt, MakePolyShape(usXs, usYs, 56, origin, angRad, colWhite, colWhite, True, 0)
            End If
        Next usLyr
    Else
        Dim shL As String: shL = LCase$(sDef.Shape)
        If shL = "rect" Or shL = "diamond" Or shL = "octagon" Or shL = "circle" Then
            ' Exact FHWA SHS outer plate + exact-width border band (marginIn, borderIn, radiusIn)
            Dim shsM As Double, shsB As Double, shsR As Double
            GetShsOutlineSpec sDef, shsM, shsB, shsR
            Dim muPerIn As Double: muPerIn = uPerIn * scaleFactor
            GetShsShapeVertices shL, w, h, 0#, shsR * muPerIn, xs, ys, nPts
            AppendElem elems, cnt, MakePolyShape(xs, ys, nPts, origin, angRad, brdCol, bgCol, True, 1)
            GetShsShapeVertices shL, w, h, shsM * muPerIn, shsR * muPerIn, xs, ys, nPts
            AppendElem elems, cnt, MakePolyShape(xs, ys, nPts, origin, angRad, brdCol, brdCol, True, 0)
            GetShsShapeVertices shL, w, h, (shsM + shsB) * muPerIn, shsR * muPerIn, xs, ys, nPts
            AppendElem elems, cnt, MakePolyShape(xs, ys, nPts, origin, angRad, bgCol, bgCol, True, 0)
        ElseIf shL = "yield" Then
            ' Exact FHWA regulatory.pdf Page 2 YIELD: outer white margin (B), thick red band (C),
            ' inner white triangle centered on the equilateral triangle incenter (y ≈ +0.293*hh).
            Dim hwY As Double, hhY As Double, cyIn As Double
            hwY = w * 0.5: hhY = h * 0.5: cyIn = hhY * 0.293
            Dim bx(0 To 2) As Double, by(0 To 2) As Double
            bx(0) = -hwY: by(0) = hhY * 0.90
            bx(1) = hwY:  by(1) = hhY * 0.90
            bx(2) = 0#:   by(2) = -hhY * 0.92
            AppendElem elems, cnt, MakePolyShape(bx, by, 3, origin, angRad, brdCol, bgCol, True, 1)
            Dim tx(0 To 2) As Double, ty(0 To 2) As Double, ti As Long
            For ti = 0 To 2
                tx(ti) = bx(ti) * 0.93: ty(ti) = cyIn + (by(ti) - cyIn) * 0.93
            Next ti
            AppendElem elems, cnt, MakePolyShape(tx, ty, 3, origin, angRad, brdCol, brdCol, True, 0)
            For ti = 0 To 2
                tx(ti) = bx(ti) * 0.56: ty(ti) = cyIn + (by(ti) - cyIn) * 0.56
            Next ti
            AppendElem elems, cnt, MakePolyShape(tx, ty, 3, origin, angRad, bgCol, bgCol, True, 0)
        Else
            GetShapeVertices sDef.Shape, w, h, 1#, xs, ys, nPts
            AppendElem elems, cnt, MakePolyShape(xs, ys, nPts, origin, angRad, brdCol, bgCol, True, 2)

            ' 2. Inner MUTCD border (M1-1 gets exact-clipped red crown)
            If shL = "shield" And (LCase$(sDef.Symbol) = "interstate" Or InStr(1, sDef.Code, "M1-1", vbTextCompare) > 0) Then
        Dim colRedCrown As Long
        colRedCrown = DgnColorFromHex("#C8102E")
        Dim hwIn As Double, hhIn As Double, divY As Double, tLo As Double, tHi As Double, tMid As Double, uMid As Double, yMid As Double
        hwIn = (w * 0.5) * 0.92: hhIn = (h * 0.5) * 0.92
        divY = 0.44 * hhIn
        tLo = 0#: tHi = 0.55
        Dim bIter As Long
        For bIter = 1 To 24
            tMid = 0.5 * (tLo + tHi): uMid = 1# - tMid
            yMid = (uMid * uMid * uMid * 0.96 + 3# * uMid * uMid * tMid * 0.32 + 3# * uMid * tMid * tMid * (-0.56) + tMid * tMid * tMid * (-0.98)) * hhIn
            If yMid > divY Then tLo = tMid Else tHi = tMid
        Next bIter
        Dim tDiv As Double, uDiv As Double, divX As Double
        tDiv = 0.5 * (tLo + tHi): uDiv = 1# - tDiv
        divX = (uDiv * uDiv * uDiv * 0.8# + 3# * uDiv * uDiv * tDiv * 1.06 + 3# * uDiv * tDiv * tDiv * 0.9#) * hwIn

        Dim cxs(0 To 22) As Double, cys(0 To 22) As Double, ci As Long, cIdx As Long, ct As Double, cu As Double
        cIdx = 0
        For ci = 0 To 6
            ct = CDbl(ci) / 6#: cu = 1# - ct
            cxs(cIdx) = (cu * cu * (-0.8#) + 2# * cu * ct * (-0.4#)) * hwIn
            cys(cIdx) = (cu * cu * 0.96 + 2# * cu * ct * 0.8# + ct * ct * 1#) * hhIn
            cIdx = cIdx + 1
        Next ci
        For ci = 1 To 6
            ct = CDbl(ci) / 6#: cu = 1# - ct
            cxs(cIdx) = (2# * cu * ct * 0.4# + ct * ct * 0.8#) * hwIn
            cys(cIdx) = (cu * cu * 1# + 2# * cu * ct * 0.8# + ct * ct * 0.96) * hhIn
            cIdx = cIdx + 1
        Next ci
        For ci = 1 To 5
            ct = tDiv * (CDbl(ci) / 5#): cu = 1# - ct
            cxs(cIdx) = (cu * cu * cu * 0.8# + 3# * cu * cu * ct * 1.06 + 3# * cu * ct * ct * 0.9#) * hwIn
            cys(cIdx) = (cu * cu * cu * 0.96 + 3# * cu * cu * ct * 0.32 + 3# * cu * ct * ct * (-0.56) + ct * ct * ct * (-0.98)) * hhIn
            cIdx = cIdx + 1
        Next ci
        For ci = 5 To 1 Step -1
            ct = tDiv * (CDbl(ci) / 5#): cu = 1# - ct
            cxs(cIdx) = -((cu * cu * cu * 0.8# + 3# * cu * cu * ct * 1.06 + 3# * cu * ct * ct * 0.9#) * hwIn)
            cys(cIdx) = (cu * cu * cu * 0.96 + 3# * cu * cu * ct * 0.32 + 3# * cu * ct * ct * (-0.56) + ct * ct * ct * (-0.98)) * hhIn
            cIdx = cIdx + 1
        Next ci
        AppendElem elems, cnt, MakePolyShape(cxs, cys, cIdx, origin, angRad, colRedCrown, colRedCrown, True, 0)
        AppendElem elems, cnt, MakeBarShape(-divX, divY, divX, divY, h * 0.022, origin, angRad, colWhite)
        GetShapeVertices "shield", w, h, 0.92, xs, ys, nPts
        AppendElem elems, cnt, MakePolyShape(xs, ys, nPts, origin, angRad, colWhite, bgCol, False, 2)
            ElseIf LCase$(sDef.Shape) = "marker_striped" Then
                ' MUTCD 2C.70 Type 3 Object Markers (OM3-L, OM3-C, OM3-R): no inner border;
                ' exact 45-deg alternating 3" black/yellow stripes clipped to the 12x36 panel.
            Else
                GetShapeVertices sDef.Shape, w, h, 0.90, xs, ys, nPts
                AppendElem elems, cnt, MakePolyShape(xs, ys, nPts, origin, angRad, brdCol, bgCol, False, 2)
            End If
        End If
    End If

    If LCase$(sDef.Shape) = "marker_striped" Then
        AddStripedMarkerElements elems, cnt, sDef.Code, w, h, origin, angRad, colBlack
        ' Crisp outer black border over clipped stripes
        GetShapeVertices "rect", w, h, 1#, xs, ys, nPts
        AppendElem elems, cnt, MakePolyShape(xs, ys, nPts, origin, angRad, colBlack, bgCol, False, 2)
    End If

    ' 3. Vector Symbol
    AddSymbolElements elems, cnt, sDef, w, h, origin, angRad, fgCol, bgCol

    ' 4. Legend Text (FHWA Standard Alphabets Series B-F / ClearviewHwy 5-W IA-5)
    Dim serName As String, sWinFace As String, sWidthR As Double, sGdiWt As Long, sMixed As Boolean
    serName = GetFhwaFontSeries(sDef, useClearview)
    GetFhwaFontRenderSpec serName, sWinFace, sWidthR, sGdiWt, sMixed

    Dim leg As String
    leg = IIf(Len(Trim$(customLegend)) > 0, customLegend, sDef.Legend)
    If Len(Trim$(leg)) > 0 Then leg = FormatLegendForFhwa(leg, sDef, useClearview)
    Dim sym As String
    sym = LCase$(Trim$(sDef.Symbol))
    Dim sMin As Double
    sMin = IIf(w < h, w, h)

    If LCase$(sDef.Shape) = "crossbuck" Then
        Dim cbH As Double, cbOff As Double
        cbH = sMin * 0.11: cbOff = sMin * 0.21
        AppendElem elems, cnt, MakeTextElem("RAIL", -cbOff, cbOff, origin, angRad, cbH, fgCol, -PI_VAL / 4#, serName)
        AppendElem elems, cnt, MakeTextElem("ROAD", cbOff, -cbOff, origin, angRad, cbH, fgCol, -PI_VAL / 4#, serName)
        AppendElem elems, cnt, MakeTextElem("CROSSING", 0#, 0#, origin, angRad, cbH, fgCol, PI_VAL / 4#, serName)
    ElseIf Len(Trim$(leg)) > 0 Then
        If sym = "do_not_enter" Then
            Dim dneH As Double, dneArr() As Double, dneSer As String
            dneH = sMin * 0.115
            If GetRegulatoryTextSpec(sDef, 2, dneArr, dneSer) And sDef.HeightIn > 0# Then
                serName = dneSer
                dneH = dneArr(0) * (h / sDef.HeightIn)
                If dneH > sMin * 0.118 Then dneH = sMin * 0.118
            End If
            AppendElem elems, cnt, MakeTextElem("DO NOT", 0#, sMin * 0.205, origin, angRad, dneH, colWhite, 0#, serName)
            AppendElem elems, cnt, MakeTextElem("ENTER", 0#, -sMin * 0.205, origin, angRad, dneH, colWhite, 0#, serName)
        ElseIf sym = "rr" Then
            AppendElem elems, cnt, MakeTextElem("R", -sMin * 0.26, 0#, origin, angRad, sMin * 0.22, fgCol, 0#, serName)
            AppendElem elems, cnt, MakeTextElem("R", sMin * 0.26, 0#, origin, angRad, sMin * 0.22, fgCol, 0#, serName)
        ElseIf LCase$(sDef.Shape) = "shield" And (sym = "interstate" Or InStr(1, sDef.Code, "M1-1", vbTextCompare) > 0) Then
            Dim shLns() As String, shNum As String, shNumH As Double
            shLns = Split(leg, vbLf)
            shNum = IIf(UBound(shLns) >= 1, shLns(UBound(shLns)), leg)
            shNumH = IIf(Len(Trim$(shNum)) >= 3, sMin * 0.29, sMin * 0.35)
            AppendElem elems, cnt, MakeTextElem("INTERSTATE", 0#, h * 0.315, origin, angRad, sMin * 0.088, colWhite, 0#, "FHWA Series C")
            AppendElem elems, cnt, MakeTextElem(shNum, 0#, -h * 0.11, origin, angRad, shNumH, colWhite, 0#, serName)
        ElseIf LCase$(sDef.Shape) = "shield" And sym = "us_route" Then
            Dim usLns() As String, usNum As String, usNumH As Double
            usLns = Split(leg, vbLf)
            usNum = IIf(UBound(usLns) >= 1, usLns(UBound(usLns)), leg)
            usNumH = IIf(Len(Trim$(usNum)) >= 3, sMin * 0.31, sMin * 0.37)
            AppendElem elems, cnt, MakeTextElem("US", 0#, h * 0.25, origin, angRad, sMin * 0.16, colBlack, 0#, "FHWA Series D")
            AppendElem elems, cnt, MakeTextElem(usNum, 0#, -h * 0.11, origin, angRad, usNumH, colBlack, 0#, serName)
        ElseIf sym = "one_way_left" Or sym = "one_way_right" Then
            Dim owX As Double, owH As Double, owArr() As Double, owSer As String
            owX = IIf(sym = "one_way_left", w * 0.12, -w * 0.12)
            owH = h * 0.30
            If GetRegulatoryTextSpec(sDef, 1, owArr, owSer) And sDef.HeightIn > 0# Then
                serName = owSer
                owH = owArr(0) * (h / sDef.HeightIn)
                If owH > h * 0.42 Then owH = h * 0.42
            End If
            AppendElem elems, cnt, MakeTextElem(Replace$(leg, vbLf, " "), owX, 0#, origin, angRad, owH, colBlack, 0#, serName)
        Else
            Dim lns() As String, nL As Long, idx As Long
            lns = Split(leg, vbLf)
            nL = UBound(lns) - LBound(lns) + 1
            Dim shsHIn() As Double, shsSer As String
            If Len(sym) = 0 And sDef.HeightIn > 0# And GetRegulatoryTextSpec(sDef, nL, shsHIn, shsSer) Then
                serName = shsSer
                GetFhwaFontRenderSpec serName, sWinFace, sWidthR, sGdiWt, sMixed
                Dim unitPerIn As Double: unitPerIn = h / sDef.HeightIn
                Dim shsAvailW As Double, shsAvailH As Double
                If LCase$(sDef.Shape) = "yield" Or LCase$(sDef.Shape) = "circle" Or LCase$(sDef.Shape) = "diamond" Then
                    shsAvailW = w * 0.72
                Else
                    shsAvailW = w * 0.86
                End If
                shsAvailH = h * IIf(LCase$(sDef.Shape) = "yield", 0.62, 0.84)
                Dim isCustomLeg As Boolean
                isCustomLeg = (Len(Trim$(customLegend)) > 0 And StrComp(Trim$(customLegend), Trim$(sDef.Legend), vbTextCompare) <> 0)
                Dim lhMu() As Double
                ReDim lhMu(0 To nL - 1)
                Dim minLh As Double: minLh = 1E+30
                For idx = 0 To nL - 1
                    Dim rawMu As Double, estW As Double
                    rawMu = shsHIn(idx) * unitPerIn
                    If isCustomLeg Then
                        estW = CDbl(IIf(Len(lns(idx)) < 1, 1, Len(lns(idx)))) * rawMu * sWidthR * 0.82
                        If estW > shsAvailW And estW > 0# Then rawMu = rawMu * (shsAvailW / estW)
                    End If
                    lhMu(idx) = rawMu
                    If rawMu < minLh Then minLh = rawMu
                Next idx
                Dim gapMu As Double: gapMu = minLh * 0.38
                Dim sumLhMu As Double: sumLhMu = 0#
                For idx = 0 To nL - 1
                    sumLhMu = sumLhMu + lhMu(idx)
                Next idx
                Dim totMu As Double: totMu = sumLhMu
                If nL > 1 Then totMu = totMu + gapMu * CDbl(nL - 1)
                If totMu > shsAvailH And totMu > 0# Then
                    If isCustomLeg Then
                        Dim kV As Double: kV = shsAvailH / totMu
                        For idx = 0 To nL - 1
                            lhMu(idx) = lhMu(idx) * kV
                        Next idx
                        gapMu = gapMu * kV
                        totMu = shsAvailH
                    ElseIf nL > 1 Then
                        gapMu = (shsAvailH - sumLhMu) / CDbl(nL - 1)
                        If gapMu < 0# Then gapMu = 0#
                        totMu = sumLhMu + gapMu * CDbl(nL - 1)
                    End If
                End If
                Dim shsMIn As Double, shsBIn As Double, shsRIn As Double
                GetShsOutlineSpec sDef, shsMIn, shsBIn, shsRIn
                Dim clearW As Double
                clearW = w - 2# * (shsMIn + shsBIn) * unitPerIn
                If clearW < w * 0.4 Then clearW = w * 0.4
                Dim shsYCur As Double, lineY As Double, lineMaxW As Double
                shsYCur = IIf(LCase$(sDef.Shape) = "yield", h * 0.22, 0#) + totMu / 2#
                For idx = 0 To nL - 1
                    lineY = shsYCur - lhMu(idx) / 2#
                    If LCase$(sDef.Shape) = "diamond" Then
                        Dim fracY As Double
                        fracY = (Abs(lineY) + lhMu(idx) * 0.45) / (h * 0.5)
                        If fracY > 0.72 Then fracY = 0.72
                        Dim spanFrac As Double: spanFrac = 1# - fracY
                        If spanFrac < 0.24 Then spanFrac = 0.24
                        lineMaxW = clearW * spanFrac * 0.92
                    ElseIf LCase$(sDef.Shape) = "yield" Then
                        lineMaxW = w * 0.42
                    ElseIf LCase$(sDef.Shape) = "circle" Then
                        Dim rC As Double, yC As Double
                        rC = clearW * 0.5
                        yC = Abs(lineY) + lhMu(idx) * 0.35
                        If yC > rC * 0.92 Then yC = rC * 0.92
                        lineMaxW = 2# * Sqr(rC * rC - yC * yC) * 0.92
                    ElseIf LCase$(sDef.Shape) = "octagon" Then
                        lineMaxW = clearW * 0.88
                    Else
                        lineMaxW = clearW * 0.88
                    End If
                    AppendElem elems, cnt, MakeTextElem(lns(idx), 0#, lineY, origin, angRad, lhMu(idx), fgCol, 0#, serName, lineMaxW)
                    shsYCur = shsYCur - (lhMu(idx) + gapMu)
                Next idx
            Else
                Dim maxChars As Long
                maxChars = 1
                For idx = 0 To nL - 1
                    If Len(lns(idx)) > maxChars Then maxChars = Len(lns(idx))
                Next idx
                Dim zoneH As Double, yCenter As Double, xOff As Double, widthFrac As Double
                xOff = 0#
                widthFrac = IIf(LCase$(sDef.Shape) = "diamond", 0.56, 0.78)
                If LCase$(sDef.Shape) = "yield" Then
                    zoneH = h * 0.24: yCenter = h * 0.14: widthFrac = 0.44
                ElseIf LCase$(sDef.Shape) = "pennant" Then
                    zoneH = h * 0.46: yCenter = 0#: xOff = -w * 0.14: widthFrac = 0.46
                ElseIf sym = "hm_green" Or sym = "hm_no" Or sym = "no_parking" Then
                    ' Fit HM / P cleanly inside the inner diameter (0.63*s) of the filled ring
                    zoneH = sMin * 0.35: yCenter = 0#: widthFrac = 0.44
                ElseIf sym = "two_way_left_center" And nL >= 3 Then
                    Dim twcMIn As Double, twcBIn As Double, twcRIn As Double
                    GetShsOutlineSpec sDef, twcMIn, twcBIn, twcRIn
                    Dim twcMaxW As Double: twcMaxW = (w - 2# * (twcMIn + twcBIn) * unitPerIn) * 0.88
                    AppendElem elems, cnt, MakeTextElem(lns(0), 0#, h * 0.355, origin, angRad, h * 0.105, fgCol, 0#, serName, twcMaxW)
                    AppendElem elems, cnt, MakeTextElem(lns(1), 0#, h * 0.225, origin, angRad, h * 0.105, fgCol, 0#, serName, twcMaxW)
                    AppendElem elems, cnt, MakeTextElem(lns(2), 0#, -h * 0.315, origin, angRad, h * 0.115, fgCol, 0#, serName, twcMaxW)
                    GoTo DoneSignText
                ElseIf Len(sym) > 0 And sym <> "interstate" And sym <> "us_route" And sym <> "low_clearance" Then
                    If sym = "keep_right" Or sym = "keep_left" Or sym = "no_parking_top" Or sym = "two_way_left_only" Or sym = "ev_charging" Or sym = "no_phone" Or sym = "bike" Or sym = "bike_lane_control" Then
                        zoneH = h * IIf(LCase$(sDef.Shape) = "diamond", 0.26, 0.34)
                        yCenter = -h * IIf(LCase$(sDef.Shape) = "diamond", 0.18, 0.26)
                    ElseIf sym = "speed_feedback" Then
                        zoneH = h * 0.28: yCenter = h * 0.26
                    ElseIf sym = "ped_push_walk" Or sym = "ped_push_cross" Then
                        zoneH = h * 0.34: yCenter = h * 0.24: widthFrac = 0.66
                    Else
                        zoneH = h * 0.42: yCenter = h * 0.20
                    End If
                Else
                    zoneH = h * IIf(LCase$(sDef.Shape) = "diamond", 0.54, 0.72)
                    yCenter = 0#
                End If
                Dim th As Double, thW As Double
                th = (zoneH / CDbl(nL)) * 0.72
                thW = (w * widthFrac) / (CDbl(maxChars) * sWidthR)
                If thW < th Then th = thW
                ' On diamonds, enforce true inscribed horizontal width for every line y_i
                If LCase$(sDef.Shape) = "diamond" Then
                    Dim iter As Long
                    For iter = 1 To 6
                        Dim dStep As Double, dStart As Double, dOk As Boolean
                        dStep = th * 1.24
                        dStart = yCenter + ((CDbl(nL) - 1#) * dStep) / 2#
                        dOk = True
                        For idx = 0 To nL - 1
                            Dim lyLine As Double, maxWLine As Double, needWLine As Double
                            lyLine = dStart - idx * dStep
                            maxWLine = w * (0.78 - 2# * ((Abs(lyLine) + th * 0.45) / h))
                            needWLine = CDbl(Len(lns(idx))) * th * sWidthR
                            If maxWLine <= 0# Or needWLine > maxWLine Then
                                th = th * 0.85
                                dOk = False
                                Exit For
                            End If
                        Next idx
                        If dOk Then Exit For
                    Next iter
                End If
                If th < sMin * 0.045 Then th = sMin * 0.045
                Dim stepY As Double, startY As Double
                stepY = th * 1.24
                startY = yCenter + ((CDbl(nL) - 1#) * stepY) / 2#
                Dim fbMIn As Double, fbBIn As Double, fbRIn As Double
                GetShsOutlineSpec sDef, fbMIn, fbBIn, fbRIn
                Dim fbClearW As Double
                fbClearW = w - 2# * (fbMIn + fbBIn) * unitPerIn
                If fbClearW < w * 0.4 Then fbClearW = w * 0.4
                For idx = 0 To nL - 1
                    Dim fbLineY As Double, fbMaxW As Double
                    fbLineY = startY - idx * stepY
                    If LCase$(sDef.Shape) = "diamond" Then
                        Dim fbFracY As Double: fbFracY = (Abs(fbLineY) + th * 0.45) / (h * 0.5)
                        If fbFracY > 0.72 Then fbFracY = 0.72
                        Dim fbSpan As Double: fbSpan = 1# - fbFracY
                        If fbSpan < 0.24 Then fbSpan = 0.24
                        fbMaxW = fbClearW * fbSpan * 0.92
                    ElseIf LCase$(sDef.Shape) = "yield" Then
                        fbMaxW = w * 0.42
                    ElseIf LCase$(sDef.Shape) = "pennant" Then
                        fbMaxW = w * 0.48
                    ElseIf sym = "hm_green" Or sym = "hm_no" Or sym = "no_parking" Then
                        fbMaxW = sMin * 0.46
                    Else
                        fbMaxW = fbClearW * 0.88
                    End If
                    AppendElem elems, cnt, MakeTextElem(lns(idx), xOff, fbLineY, origin, angRad, th, fgCol, 0#, serName, fbMaxW)
                Next idx
            End If
        End If
    End If
DoneSignText:

    ' Draw prohibition diagonal slash OVER the text for R14-3 (hm_no) and R8-3 (no_parking)
    If sym = "hm_no" Or sym = "no_parking" Then
        Dim ovRd As Double: ovRd = sMin * 0.255
        AppendElem elems, cnt, MakeBarShape(-ovRd, ovRd, ovRd, -ovRd, sMin * 0.082, origin, angRad, DgnColorFromHex("#BF2033"))
    End If

    If Len(Trim$(levelToken)) > 0 Then
        Dim tedLvl As Level
        Set tedLvl = ResolveOrCreateTedLevel(levelToken)
        If Not tedLvl Is Nothing Then
            Dim li As Long
            For li = 0 To cnt - 1
                If Not elems(li) Is Nothing Then
                    Set elems(li).Level = tedLvl
                End If
            Next li
        End If
    End If

    Dim safeCode As String
    safeCode = Replace$(Replace$(sDef.Code, " ", "_"), "/", "_")
    Set BuildSignCell = CreateCellElement1("SIGN_" & safeCode, elems, origin, False)
    ActiveSettings.AnnotationScaleEnabled = prevAnnot
End Function

Public Function EnsureSignItemType() As ItemType
    ' Create or upgrade the SignLibrary -> TrafficSign ItemType definition in the active DGN
    ' Matches sign_library.py _ensure_item_type_library() 1:1 (22 properties)
    On Error GoTo ErrHandler
    Dim libs As ItemTypeLibraries
    Set libs = ActiveDesignFile.ItemTypeLibraries

    Dim lib As ItemTypeLibrary
    Dim dirty As Boolean
    dirty = False

    On Error Resume Next
    Set lib = libs.FindByName(ITEM_LIB_NAME)
    Err.Clear
    On Error GoTo ErrHandler
    If lib Is Nothing Then
        Set lib = libs.CreateLib(ITEM_LIB_NAME, False)
        dirty = True
    End If
    If lib Is Nothing Then Exit Function

    Dim it As ItemType
    On Error Resume Next
    Set it = lib.GetItemTypeByName(ITEM_TYPE_NAME)
    Err.Clear
    On Error GoTo ErrHandler
    If it Is Nothing Then
        Set it = lib.AddItemType(ITEM_TYPE_NAME, False)
        dirty = True
    End If
    If it Is Nothing Then Exit Function

    Dim propSpecs As Variant
    propSpecs = Array( _
        Array("Code", ItemPropertyTypeString), _
        Array("Description", ItemPropertyTypeString), _
        Array("Standard", ItemPropertyTypeString), _
        Array("Edition", ItemPropertyTypeString), _
        Array("Category", ItemPropertyTypeString), _
        Array("Size", ItemPropertyTypeString), _
        Array("WidthIn", ItemPropertyTypeDouble), _
        Array("HeightIn", ItemPropertyTypeDouble), _
        Array("Shape", ItemPropertyTypeString), _
        Array("LegendText", ItemPropertyTypeString), _
        Array("FontSeries", ItemPropertyTypeString), _
        Array("Section", ItemPropertyTypeString), _
        Array("CustomName", ItemPropertyTypeString), _
        Array("ShowInManifest", ItemPropertyTypeBoolean), _
        Array("ShowInLegend", ItemPropertyTypeBoolean), _
        Array("Scale", ItemPropertyTypeDouble), _
        Array("SheetScale", ItemPropertyTypeString), _
        Array("RotationDeg", ItemPropertyTypeDouble), _
        Array("SheetingType", ItemPropertyTypeString), _
        Array("MountType", ItemPropertyTypeString), _
        Array("SignStatus", ItemPropertyTypeString), _
        Array("Notes", ItemPropertyTypeString) _
    )

    Dim i As Long, pName As String, pType As ItemTypePropertyType
    Dim existingProp As ItemTypeProperty, newProp As ItemTypeProperty
    For i = LBound(propSpecs) To UBound(propSpecs)
        pName = CStr(propSpecs(i)(0))
        pType = CLng(propSpecs(i)(1))
        Set existingProp = Nothing
        On Error Resume Next
        Set existingProp = it.GetPropertyByName(pName)
        Err.Clear
        On Error GoTo ErrHandler
        If existingProp Is Nothing Then
            Set newProp = it.AddProperty(pName, pType, False)
            If Not newProp Is Nothing Then dirty = True
        End If
    Next i

    If dirty Then
        lib.Write
    End If

    Set EnsureSignItemType = it
    Exit Function
ErrHandler:
    Set EnsureSignItemType = Nothing
End Function

Public Function AttachSignItemTypeData(ByVal hostElem As Element, ByRef sDef As SignDef, _
                                       ByVal customLegend As String, ByVal customName As String, _
                                       ByVal showInManifest As Boolean, ByVal showInLegend As Boolean, _
                                       ByVal sheeting As String, ByVal mountType As String, _
                                       ByVal signStatus As String, ByVal scaleFactor As Double, _
                                       ByVal sheetScale As String, ByVal rotDeg As Double, _
                                       ByVal notes As String, Optional ByVal useClearview As Boolean = False, _
                                       Optional ByVal codeOverride As String = "", _
                                       Optional ByVal descOverride As String = "") As Boolean
    ' Attach SignLibrary -> TrafficSign ItemType properties to a placed DGN sign cell
    On Error GoTo ErrHandler
    If hostElem Is Nothing Then Exit Function

    Dim it As ItemType
    Set it = EnsureSignItemType()
    If it Is Nothing Then Exit Function

    Dim propHdl As ItemTypePropertyHandler
    On Error Resume Next
    Set propHdl = it.AttachItem(hostElem)
    Err.Clear
    If propHdl Is Nothing Then
        Set propHdl = it.FindItem(hostElem)
        Err.Clear
    End If
    On Error GoTo ErrHandler
    If propHdl Is Nothing Then Exit Function

    Dim effCode As String, effDesc As String, effEdition As String
    Dim effLegend As String, effCustomName As String, effSheetScale As String
    Dim fontLabel As String

    effCode = Trim$(codeOverride)
    If Len(effCode) = 0 Then effCode = sDef.Code
    effDesc = Trim$(descOverride)
    If Len(effDesc) = 0 Then effDesc = sDef.Name
    effEdition = Trim$(sDef.Edition)
    If Len(effEdition) = 0 Then
        If InStr(1, sDef.Standard, "VDOT", vbTextCompare) > 0 Then
            effEdition = "VDOT VWAPM 2026"
        Else
            effEdition = "MUTCD 11th Ed."
        End If
    End If

    fontLabel = GetFhwaFontSeries(sDef, useClearview)
    effLegend = Trim$(customLegend)
    If Len(effLegend) = 0 Then effLegend = Trim$(sDef.Legend)
    If Len(effLegend) = 0 Then effLegend = effCode
    effLegend = Replace$(FormatLegendForFhwa(effLegend, sDef, useClearview), vbLf, " / ")
    effLegend = Replace$(effLegend, vbCr, "")

    effCustomName = Trim$(customName)
    If Len(effCustomName) = 0 Then effCustomName = effCode
    effSheetScale = Trim$(sheetScale)
    If Len(effSheetScale) = 0 Then effSheetScale = "1:1 (Full Size)"

    On Error Resume Next
    propHdl.SetPropertyValue "Code", effCode
    propHdl.SetPropertyValue "Description", effDesc
    propHdl.SetPropertyValue "Standard", sDef.Standard
    propHdl.SetPropertyValue "Edition", effEdition
    propHdl.SetPropertyValue "Category", sDef.Category
    propHdl.SetPropertyValue "Size", CStr(sDef.WidthIn) & ChrW$(&H22) & " x " & CStr(sDef.HeightIn) & ChrW$(&H22)
    propHdl.SetPropertyValue "WidthIn", CDbl(sDef.WidthIn)
    propHdl.SetPropertyValue "HeightIn", CDbl(sDef.HeightIn)
    propHdl.SetPropertyValue "Shape", sDef.Shape
    propHdl.SetPropertyValue "LegendText", effLegend
    propHdl.SetPropertyValue "FontSeries", fontLabel
    propHdl.SetPropertyValue "Section", sDef.Section
    propHdl.SetPropertyValue "CustomName", effCustomName
    propHdl.SetPropertyValue "ShowInManifest", CBool(showInManifest)
    propHdl.SetPropertyValue "ShowInLegend", CBool(showInLegend)
    propHdl.SetPropertyValue "Scale", CDbl(scaleFactor)
    propHdl.SetPropertyValue "SheetScale", effSheetScale
    propHdl.SetPropertyValue "RotationDeg", CDbl(rotDeg)
    propHdl.SetPropertyValue "SheetingType", sheeting
    propHdl.SetPropertyValue "MountType", mountType
    propHdl.SetPropertyValue "SignStatus", signStatus
    propHdl.SetPropertyValue "Notes", notes
    On Error GoTo 0

    AttachSignItemTypeData = True
    Exit Function
ErrHandler:
    AttachSignItemTypeData = False
End Function

Public Sub EnsureSignTagSet()
    Dim ts As TagSet
    On Error Resume Next
    Set ts = ActiveDesignFile.TagSets(SIGN_TAGSET_NAME)
    On Error GoTo 0
    If Not ts Is Nothing Then Exit Sub

    Set ts = ActiveDesignFile.TagSets.Add(SIGN_TAGSET_NAME)
    Dim names As Variant, i As Long
    names = Array("Code", "Description", "Standard", "Category", "Size", _
                  "CustomName", "ShowInManifest", "SheetingType", "MountType", _
                  "SignStatus", "Scale", "RotationDeg", "Notes")
    For i = LBound(names) To UBound(names)
        Dim td As TagDefinition
        Set td = ts.TagDefinitions.Add(CStr(names(i)), msdTagTypeCharacter)
        td.IsHidden = True
    Next i
End Sub

Public Sub AttachSignTagData(ByVal hostElem As Element, ByRef sDef As SignDef, _
                             ByVal customName As String, ByVal showInManifest As Boolean, _
                             ByVal sheeting As String, ByVal mountType As String, _
                             ByVal signStatus As String, ByVal scaleFactor As Double, _
                             ByVal rotDeg As Double, ByVal notes As String)
    On Error Resume Next
    EnsureSignTagSet
    Dim ts As TagSet
    Set ts = ActiveDesignFile.TagSets(SIGN_TAGSET_NAME)
    If ts Is Nothing Then Exit Sub

    Dim pt As Point3d
    pt = hostElem.Range.Low
    Dim rm As Matrix3d
    rm = Matrix3dIdentity

    Dim pairs As Variant
    pairs = Array( _
        Array("Code", sDef.Code), _
        Array("Description", sDef.Name), _
        Array("Standard", sDef.Standard), _
        Array("Category", sDef.Category), _
        Array("Size", CStr(sDef.WidthIn) & " x " & CStr(sDef.HeightIn)), _
        Array("CustomName", IIf(Len(Trim$(customName)) > 0, customName, sDef.Code)), _
        Array("ShowInManifest", IIf(showInManifest, "True", "False")), _
        Array("SheetingType", sheeting), _
        Array("MountType", mountType), _
        Array("SignStatus", signStatus), _
        Array("Scale", Format$(scaleFactor, "0.00")), _
        Array("RotationDeg", Format$(rotDeg, "0.0")), _
        Array("Notes", notes) _
    )
    Dim i As Long, tagEl As TagElement
    For i = LBound(pairs) To UBound(pairs)
        Set tagEl = hostElem.AddTag(ts.TagDefinitions(CStr(pairs(i)(0))))
        If Not tagEl Is Nothing Then
            tagEl.Value = CStr(pairs(i)(1))
            tagEl.IsHidden = True
            tagEl.Rewrite
        End If
    Next i
    On Error GoTo 0
End Sub

Private Sub ClipPolyToRect2D(ByRef inX() As Double, ByRef inY() As Double, ByVal inN As Long, _
                             ByVal minX As Double, ByVal maxX As Double, _
                             ByVal minY As Double, ByVal maxY As Double, _
                             ByRef outX() As Double, ByRef outY() As Double, ByRef outN As Long)
    ' Sutherland-Hodgman clip of a 2D polygon against [minX, maxX] x [minY, maxY]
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
    If outN > 0 Then
        ReDim outX(0 To outN - 1): ReDim outY(0 To outN - 1)
        For i = 0 To outN - 1
            outX(i) = curX(i): outY(i) = curY(i)
        Next i
    End If
End Sub

Private Sub AddStripedMarkerElements(ByRef elems() As Element, ByRef cnt As Long, _
                                     ByVal code As String, ByVal w As Double, ByVal h As Double, _
                                     ByRef origin As Point3d, ByVal angRad As Double, _
                                     ByVal colBlack As Long)
    ' MUTCD 2C.70 Type 3 Object Markers (12x36): alternating 3" 45-deg black/yellow stripes
    ' OM3-L: \ (downward to right), OM3-R: / (downward to left), OM3-C: ^ (chevron downward to both sides)
    Dim hw As Double, hh As Double, bandY As Double, periodY As Double
    hw = w * 0.5: hh = h * 0.5
    bandY = w * 0.35355339   ' 3" * sqrt(2) for 12"-wide panel
    periodY = 2# * bandY
    Dim kMax As Long
    kMax = CLng((h + w) / periodY) + 2

    Dim isCenter As Boolean, isRight As Boolean
    isCenter = (InStr(1, code, "OM3-C", vbTextCompare) > 0)
    isRight = (InStr(1, code, "OM3-R", vbTextCompare) > 0)

    Dim k As Long, y0 As Double, y1 As Double
    Dim px(0 To 3) As Double, py(0 To 3) As Double
    Dim cx() As Double, cy() As Double, cn As Long

    For k = -kMax To kMax
        y0 = CDbl(k) * periodY
        y1 = y0 + bandY
        If isCenter Then
            ' Left half [-hw, 0]: / sloping down-left (y - x in [y0, y1])
            px(0) = -hw: py(0) = y0 - hw
            px(1) = 0#:  py(1) = y0
            px(2) = 0#:  py(2) = y1
            px(3) = -hw: py(3) = y1 - hw
            ClipPolyToRect2D px, py, 4, -hw, 0#, -hh, hh, cx, cy, cn
            If cn >= 3 Then AppendElem elems, cnt, MakePolyShape(cx, cy, cn, origin, angRad, colBlack, colBlack, True, 0)
            ' Right half [0, +hw]: \ sloping down-right (y + x in [y0, y1])
            px(0) = 0#: py(0) = y0
            px(1) = hw: py(1) = y0 - hw
            px(2) = hw: py(2) = y1 - hw
            px(3) = 0#: py(3) = y1
            ClipPolyToRect2D px, py, 4, 0#, hw, -hh, hh, cx, cy, cn
            If cn >= 3 Then AppendElem elems, cnt, MakePolyShape(cx, cy, cn, origin, angRad, colBlack, colBlack, True, 0)
        ElseIf isRight Then
            ' OM3-R: / sloping downward to left (left lower, right higher in +Y up)
            px(0) = -hw: py(0) = y0 - hw
            px(1) = hw:  py(1) = y0 + hw
            px(2) = hw:  py(2) = y1 + hw
            px(3) = -hw: py(3) = y1 - hw
            ClipPolyToRect2D px, py, 4, -hw, hw, -hh, hh, cx, cy, cn
            If cn >= 3 Then AppendElem elems, cnt, MakePolyShape(cx, cy, cn, origin, angRad, colBlack, colBlack, True, 0)
        Else
            ' OM3-L: \ sloping downward to right (left higher, right lower in +Y up)
            px(0) = -hw: py(0) = y0 + hw
            px(1) = hw:  py(1) = y0 - hw
            px(2) = hw:  py(2) = y1 - hw
            px(3) = -hw: py(3) = y1 + hw
            ClipPolyToRect2D px, py, 4, -hw, hw, -hh, hh, cx, cy, cn
            If cn >= 3 Then AppendElem elems, cnt, MakePolyShape(cx, cy, cn, origin, angRad, colBlack, colBlack, True, 0)
        End If
    Next k
End Sub
