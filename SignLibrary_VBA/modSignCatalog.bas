Attribute VB_Name = "modSignCatalog"
Option Explicit

' =============================================================================
' MUTCD 11th Edition + VDOT VWAPM (2026) Traffic Sign Catalog (454 Signs)
' Auto-generated from sign_library.py - Created by Robert Ratliff
' =============================================================================

Public Type SignDef
    Code As String
    Name As String
    Standard As String
    Edition As String
    Category As String
    Shape As String
    BgColor As String
    FgColor As String
    BorderColor As String
    AccentColor As String
    Legend As String
    WidthIn As Double
    HeightIn As Double
    Symbol As String
    Section As String
    Keywords As String
End Type

Public gCatalog() As SignDef
Public gCatalogCount As Long
Public gCatalogLoaded As Boolean

Public Function HexToRGBLong(ByVal hexCol As String) As Long
    Dim h As String
    h = Replace$(Trim$(hexCol), "#", "")
    If Len(h) <> 6 Then
        HexToRGBLong = RGB(255, 255, 255)
        Exit Function
    End If
    HexToRGBLong = RGB(CLng("&H" & Mid$(h, 1, 2)), CLng("&H" & Mid$(h, 3, 2)), CLng("&H" & Mid$(h, 5, 2)))
End Function

' =============================================================================
' FHWA Standard Highway Signs (SHS) Alphabets (Series B-F) & Clearview IA-5
' =============================================================================

Public Function IsPositiveContrastGuide(ByRef sDef As SignDef) As Boolean
    ' ClearviewHwy (IA-5) is ONLY allowed on positive-contrast Guide signs:
    ' white legends on green, blue, or brown backgrounds.
    ' Strictly PROHIBITED on Route Shields (M1-* / shield) and all negative-contrast
    ' signs (Regulatory, Warning, School, TTC/Work Zone, Incident Management).
    Dim codeU As String, shpL As String, symL As String, fgU As String, bgU As String
    codeU = UCase$(Trim$(sDef.Code))
    shpL = LCase$(Trim$(sDef.Shape))
    symL = LCase$(Trim$(sDef.Symbol))
    fgU = UCase$(Replace$(Trim$(sDef.FgColor), "#", ""))
    bgU = UCase$(Replace$(Trim$(sDef.BgColor), "#", ""))

    ' 1. Route shields MUST ALWAYS use FHWA Series C or D (never Clearview)
    If shpL = "shield" Or Left$(codeU, 2) = "M1" Or symL = "interstate" Or symL = "us_route" Then
        IsPositiveContrastGuide = False
        Exit Function
    End If

    ' 2. Legend must be white (positive contrast)
    If fgU <> "FFFFFF" And fgU <> "FFF" Then
        IsPositiveContrastGuide = False
        Exit Function
    End If

    ' 3. Background must be MUTCD Green, Blue, or Brown (check RGB hue)
    If Len(bgU) <> 6 Then
        IsPositiveContrastGuide = False
        Exit Function
    End If
    Dim r As Long, g As Long, b As Long
    r = CLng("&H" & Mid$(bgU, 1, 2))
    g = CLng("&H" & Mid$(bgU, 3, 2))
    b = CLng("&H" & Mid$(bgU, 5, 2))

    Dim isGreen As Boolean, isBlue As Boolean, isBrown As Boolean
    isGreen = (g >= 70 And g > r + 25 And r < 60)
    isBlue = (b >= 90 And b > r + 40 And r < 60)
    isBrown = (r >= 80 And r <= 145 And g >= 40 And g <= 95 And b <= 55 And r > g + 15)

    IsPositiveContrastGuide = (isGreen Or isBlue Or isBrown)
End Function

Public Function GetFhwaFontSeries(ByRef sDef As SignDef, Optional ByVal useClearview As Boolean = False) As String
    If useClearview And IsPositiveContrastGuide(sDef) Then
        GetFhwaFontSeries = "ClearviewHwy 5-W"
        Exit Function
    End If

    Dim codeU As String, catL As String, shpL As String, legLen As Long
    codeU = UCase$(Trim$(sDef.Code))
    catL = LCase$(Trim$(sDef.Category))
    shpL = LCase$(Trim$(sDef.Shape))
    legLen = Len(Trim$(sDef.Legend))

    ' Series F: Extra Wide (STOP, large YIELD)
    If codeU = "R1-1" Or codeU = "R1-2" Then
        GetFhwaFontSeries = "FHWA Series F"
        Exit Function
    End If

    ' Series B: Narrowest active series (R7/R8 Parking incl. EV parking, narrow plaques)
    If Left$(codeU, 3) = "R7-" Or Left$(codeU, 3) = "R8-" Or _
       Left$(codeU, 4) = "W16-" Or Left$(codeU, 3) = "S4-" Or _
       Right$(codeU, 1) = "P" And legLen >= 14 Then
        GetFhwaFontSeries = "FHWA Series B"
        Exit Function
    End If

    ' Series E(M): Freeway / Expressway Guide signs (mixed-case destinations, 20% stroke)
    If (Left$(codeU, 1) = "E" And IsNumeric(Mid$(codeU, 2, 1))) Or _
       Left$(codeU, 3) = "D1-" Or Left$(codeU, 3) = "D2-" Or _
       Left$(codeU, 3) = "D6-" Or Left$(codeU, 3) = "D8-" Or _
       Left$(codeU, 3) = "D9-" Or Left$(codeU, 4) = "D10-" Or _
       Left$(codeU, 4) = "D12-" Or _
       (IsPositiveContrastGuide(sDef) And Left$(codeU, 3) <> "D3-" And Left$(codeU, 4) <> "D11-" And Left$(codeU, 2) <> "M1") Then
        GetFhwaFontSeries = "FHWA Series E(M)"
        Exit Function
    End If

    ' Series C: Street Name signs (D3-1), Bike Route signs, 3-digit Route Shields, long-legend signs
    If Left$(codeU, 3) = "D3-" Or Left$(codeU, 4) = "D11-" Or _
       Left$(codeU, 4) = "M1-8" Or Left$(codeU, 4) = "M1-9" Then
        GetFhwaFontSeries = "FHWA Series C"
        Exit Function
    End If
    If shpL = "shield" Or Left$(codeU, 2) = "M1" Then
        ' Route shields: 1- or 2-digit numerals = Series D; 3-digit = Series C
        If Len(Replace$(sDef.Legend, "INTERSTATE" & vbLf, "")) >= 3 Then
            GetFhwaFontSeries = "FHWA Series C"
        Else
            GetFhwaFontSeries = "FHWA Series D"
        End If
        Exit Function
    End If

    ' Series E: High-speed Speed Limit (R2-1..R2-5) & Advisory Speed numerals (W13-1P)
    If Left$(codeU, 3) = "R2-" Or Left$(codeU, 4) = "W13-" Then
        GetFhwaFontSeries = "FHWA Series E"
        Exit Function
    End If

    ' Series C for Regulatory/Warning with long legends on narrow panels
    If legLen >= 26 Then
        GetFhwaFontSeries = "FHWA Series C"
        Exit Function
    End If

    ' Series D: General-purpose Regulatory, Warning, TTC, School, Conventional Guide
    GetFhwaFontSeries = "FHWA Series D"
End Function

Public Function GetFhwaFontMeta(ByRef sDef As SignDef, Optional ByVal useClearview As Boolean = False) As String
    Dim ser As String
    ser = GetFhwaFontSeries(sDef, useClearview)
    If useClearview And Not IsPositiveContrastGuide(sDef) Then
        GetFhwaFontMeta = "Font: " & ser & " (Clearview PROHIBITED per IA-5)"
        Exit Function
    End If
    Select Case ser
        Case "ClearviewHwy 5-W"
            GetFhwaFontMeta = "Font: ClearviewHwy 5-W (IA-5 Guide, mixed-case, 84% loop)"
        Case "FHWA Series F"
            GetFhwaFontMeta = "Font: FHWA Series F (All caps, extra-wide stroke)"
        Case "FHWA Series E(M)"
            GetFhwaFontMeta = "Font: FHWA Series E(M) (20% stroke, mixed-case, 75% loop)"
        Case "FHWA Series E"
            GetFhwaFontMeta = "Font: FHWA Series E (Wide, high-speed / speed numerals)"
        Case "FHWA Series C"
            GetFhwaFontMeta = "Font: FHWA Series C (Narrow-medium, street/bike/long legend)"
        Case "FHWA Series B"
            GetFhwaFontMeta = "Font: FHWA Series B (Narrowest, parking R7/R8 & plaques)"
        Case Else
            GetFhwaFontMeta = "Font: FHWA Series D (Medium, general purpose, ALL CAPS)"
    End Select
End Function

Public Sub GetFhwaFontRenderSpec(ByVal seriesName As String, ByRef winFace As String, _
                                 ByRef widthRatio As Double, ByRef gdiWeight As Long, _
                                 ByRef isMixedCase As Boolean)
    Select Case seriesName
        Case "ClearviewHwy 5-W"
            winFace = "Bahnschrift SemiBold"
            widthRatio = 0.86
            gdiWeight = 600
            isMixedCase = True
        Case "FHWA Series F"
            winFace = "Arial Black"
            widthRatio = 0.98
            gdiWeight = 900
            isMixedCase = False
        Case "FHWA Series E(M)"
            winFace = "Arial"
            widthRatio = 0.90
            gdiWeight = 800
            isMixedCase = True
        Case "FHWA Series E"
            winFace = "Arial"
            widthRatio = 0.86
            gdiWeight = 700
            isMixedCase = False
        Case "FHWA Series C"
            winFace = "Arial Narrow"
            widthRatio = 0.66
            gdiWeight = 700
            isMixedCase = False
        Case "FHWA Series B"
            winFace = "Arial Narrow"
            widthRatio = 0.56
            gdiWeight = 700
            isMixedCase = False
        Case Else ' FHWA Series D
            winFace = "Arial"
            widthRatio = 0.76
            gdiWeight = 700
            isMixedCase = False
    End Select
End Sub

Public Function FormatLegendForFhwa(ByVal rawLegend As String, ByRef sDef As SignDef, _
                                    Optional ByVal useClearview As Boolean = False) As String
    Dim ser As String
    ser = GetFhwaFontSeries(sDef, useClearview)
    Dim codeU As String
    codeU = UCase$(Trim$(sDef.Code))
    Dim useMixed As Boolean
    useMixed = (ser = "ClearviewHwy 5-W" Or ser = "FHWA Series E(M)" Or Left$(codeU, 3) = "D3-")
    If Not useMixed Then
        FormatLegendForFhwa = UCase$(rawLegend)
        Exit Function
    End If

    ' Mixed-case rule for Guide & Street Name signs: initial cap + lowercase (preserve acronyms)
    Dim lines() As String, lIdx As Long
    lines = Split(rawLegend, vbLf)
    For lIdx = LBound(lines) To UBound(lines)
        Dim words() As String, wIdx As Long
        words = Split(lines(lIdx), " ")
        For wIdx = LBound(words) To UBound(words)
            Dim w As String, wU As String
            w = words(wIdx)
            wU = UCase$(w)
            If Len(w) > 1 Then
                If wU = "VA" Or wU = "US" Or wU = "MPH" Or wU = "EV" Or wU = "RV" Or _
                   wU = "HOV" Or wU = "HOT" Or wU = "DOT" Or wU = "VDOT" Or _
                   Left$(wU, 2) = "I-" Or Left$(wU, 3) = "US-" Or Left$(wU, 3) = "SR-" Then
                    words(wIdx) = wU
                ElseIf w = wU Then
                    ' Convert ALL-CAPS word to Title Case (initial capital + lowercase)
                    words(wIdx) = UCase$(Left$(w, 1)) & LCase$(Mid$(w, 2))
                End If
            End If
        Next wIdx
        lines(lIdx) = Join(words, " ")
    Next lIdx
    FormatLegendForFhwa = Join(lines, vbLf)
End Function

Private Sub AddSign(ByVal code As String, ByVal sName As String, ByVal std As String, _
                    ByVal ed As String, ByVal cat As String, ByVal shp As String, _
                    ByVal bg As String, ByVal fg As String, ByVal brd As String, _
                    ByVal acc As String, ByVal leg As String, ByVal wIn As Double, _
                    ByVal hIn As Double, ByVal sym As String, ByVal sec As String, ByVal kw As String)
    gCatalogCount = gCatalogCount + 1
    If gCatalogCount > UBound(gCatalog) Then ReDim Preserve gCatalog(1 To gCatalogCount + 32)
    With gCatalog(gCatalogCount)
        .Code = code
        .Name = sName
        .Standard = std
        .Edition = ed
        .Category = cat
        .Shape = shp
        .BgColor = bg
        .FgColor = fg
        .BorderColor = brd
        .AccentColor = acc
        .Legend = leg
        .WidthIn = wIn
        .HeightIn = hIn
        .Symbol = sym
        .Section = sec
        .Keywords = kw
    End With
End Sub

Public Sub EnsureCatalogLoaded()
    If gCatalogLoaded Then Exit Sub
    ReDim gCatalog(1 To 700)
    gCatalogCount = 0
    InitCatalogPart1
    InitCatalogPart2
    InitCatalogPart3
    InitCatalogPart4
    InitCatalogPart5
    InitCatalogPart6
    InitCatalogPart7
    InitCatalogPart8
    gCatalogLoaded = True
End Sub

Private Sub InitCatalogPart1()
    AddSign "R1-1", "Stop", "MUTCD", "", "Regulatory", "octagon", "#C8102E", "#FFFFFF", "#FFFFFF", "", "STOP", 36, 36, "", "2B.05 / 6G.02", "intersection halt"
    AddSign "R1-2", "Yield", "MUTCD", "", "Regulatory", "yield", "#FFFFFF", "#C8102E", "#C8102E", "", "YIELD", 36, 36, "", "2B.08 / 6G.02", "triangle give way"
    AddSign "R1-3P", "All Way (Plaque)", "MUTCD", "", "Regulatory", "rect", "#C8102E", "#FFFFFF", "#FFFFFF", "", "ALL WAY", 18, 6, "", "2B.05", "4-way stop plaque"
    AddSign "R1-7", "Wait on Stop", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "WAIT" & vbLf & "ON" & vbLf & "STOP", 24, 30, "", "6L.03", "afad flagger"
    AddSign "R1-8", "Go on Slow", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "GO" & vbLf & "ON" & vbLf & "SLOW", 24, 30, "", "6L.03", "afad flagger"
    AddSign "R2-1 (25)", "Speed Limit 25", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SPEED" & vbLf & "LIMIT" & vbLf & "25", 24, 30, "", "2B.13 / 6G.08", "mph"
    AddSign "R2-1 (35)", "Speed Limit 35", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SPEED" & vbLf & "LIMIT" & vbLf & "35", 24, 30, "", "2B.13 / 6G.08", "mph"
    AddSign "R2-1 (45)", "Speed Limit 45", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SPEED" & vbLf & "LIMIT" & vbLf & "45", 36, 48, "", "2B.13 / 6G.08", "mph"
    AddSign "R2-1 (55)", "Speed Limit 55", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SPEED" & vbLf & "LIMIT" & vbLf & "55", 36, 48, "", "2B.13 / 6G.08", "mph"
    AddSign "R2-1 (65)", "Speed Limit 65", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SPEED" & vbLf & "LIMIT" & vbLf & "65", 48, 60, "", "2B.13 / 6G.08", "mph"
    AddSign "R2-6P", "Fines Higher (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "FINES" & vbLf & "HIGHER", 36, 24, "", "6G.08", ""
    AddSign "R2-6aP", "Fines Double (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "FINES" & vbLf & "DOUBLE", 36, 24, "", "6G.08", ""
    AddSign "R2-10", "Begin Higher Fines Zone", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BEGIN" & vbLf & "HIGHER" & vbLf & "FINES" & vbLf & "ZONE", 36, 48, "", "6G.08", ""
    AddSign "R2-11", "End Higher Fines Zone", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "END" & vbLf & "HIGHER" & vbLf & "FINES" & vbLf & "ZONE", 36, 48, "", "6G.08", ""
    AddSign "R2-12", "End Work Zone Speed Limit", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "END" & vbLf & "WORK ZONE" & vbLf & "SPEED LIMIT", 36, 54, "", "6G.08", ""
    AddSign "R3-1", "No Right Turn", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "", 36, 36, "no_right", "2B.18", "prohibition"
    AddSign "R3-2", "No Left Turn", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "", 36, 36, "no_left", "2B.18", "prohibition"
    AddSign "R3-4", "No U-Turn", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "", 36, 36, "no_u", "2B.18", "prohibition"
    AddSign "R3-5L", "Left Turn Only", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "ONLY", 30, 36, "arrow_left", "2B.19", "mandatory lane"
    AddSign "R3-5R", "Right Turn Only", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "ONLY", 30, 36, "arrow_right", "2B.19", "mandatory lane"
    AddSign "R3-7L", "Left Lane Must Turn Left", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT LANE" & vbLf & "MUST" & vbLf & "TURN LEFT", 30, 30, "", "2B.20", ""
    AddSign "R3-7R", "Right Lane Must Turn Right", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RIGHT LANE" & vbLf & "MUST" & vbLf & "TURN RIGHT", 30, 30, "", "2B.20", ""
    AddSign "R4-1", "Do Not Pass", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DO NOT" & vbLf & "PASS", 36, 48, "", "2B.28 / 6G.07", ""
    AddSign "R4-2", "Pass With Care", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PASS" & vbLf & "WITH" & vbLf & "CARE", 36, 48, "", "2B.29 / 6G.02", ""
    AddSign "R4-7", "Keep Right (Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "KEEP" & vbLf & "RIGHT", 36, 48, "keep_right", "2B.32", ""
    AddSign "R4-9", "Stay In Lane", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "STAY IN" & vbLf & "LANE", 36, 48, "", "6G.07", ""
    AddSign "R5-1", "Do Not Enter", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "DO NOT" & vbLf & "ENTER", 36, 36, "do_not_enter", "2B.37", ""
    AddSign "R5-1a", "Wrong Way", "MUTCD", "", "Regulatory", "rect", "#C8102E", "#FFFFFF", "#FFFFFF", "", "WRONG" & vbLf & "WAY", 36, 24, "", "2B.38", ""
    AddSign "R5-2", "No Trucks", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "", 24, 24, "no_trucks", "2B.39", "commercial vehicle"
    AddSign "R6-1L", "One Way (Left)", "MUTCD", "", "Regulatory", "rect", "#111111", "#FFFFFF", "#FFFFFF", "", "ONE WAY", 36, 12, "one_way_left", "2B.40", ""
    AddSign "R6-1R", "One Way (Right)", "MUTCD", "", "Regulatory", "rect", "#111111", "#FFFFFF", "#FFFFFF", "", "ONE WAY", 36, 12, "one_way_right", "2B.40", ""
    AddSign "R6-2", "One Way (Vertical)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "ONE" & vbLf & "WAY", 36, 48, "arrow_up", "2B.40", ""
    AddSign "R7-1", "No Parking Any Time", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING" & vbLf & "ANY TIME", 12, 18, "", "2B.46", ""
    AddSign "R8-3", "No Parking (Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "P", 36, 36, "no_parking", "2B.46 / 6G.02", ""
    AddSign "R8-8", "Do Not Stop on Tracks", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DO NOT" & vbLf & "STOP" & vbLf & "ON TRACKS", 36, 48, "", "8B.09 / TTC-56", "railroad"
    AddSign "R9-8", "Pedestrian Crosswalk", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PEDESTRIAN" & vbLf & "CROSSWALK", 36, 18, "", "6G.09", "ped"
    AddSign "R9-9", "Sidewalk Closed", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SIDEWALK" & vbLf & "CLOSED", 24, 12, "", "6G.10", "pedestrian"
    AddSign "R9-10", "Sidewalk Closed Use Other Side", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SIDEWALK CLOSED" & vbLf & "USE OTHER SIDE", 24, 12, "", "6G.10", "pedestrian"
    AddSign "R9-11", "Sidewalk Closed Ahead Cross Here", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SIDEWALK CLOSED" & vbLf & "AHEAD" & vbLf & "CROSS HERE", 24, 12, "", "6G.10", "pedestrian"
    AddSign "R9-11a", "Sidewalk Closed Cross Here", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SIDEWALK CLOSED" & vbLf & "CROSS HERE", 24, 12, "", "6G.10", "pedestrian"
    AddSign "R9-12", "Bike Lane Closed", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BIKE LANE" & vbLf & "CLOSED", 24, 12, "", "6P.01", "bicycle"
    AddSign "R8-4", "Emergency Parking Only", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "EMERGENCY" & vbLf & "PARKING" & vbLf & "ONLY", 30, 24, "", "2B.46", ""
    AddSign "R8-5", "No Stopping on Pavement", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "STOPPING" & vbLf & "ON" & vbLf & "PAVEMENT", 24, 30, "", "2B.46", ""
    AddSign "R8-6", "No Stopping Except on Shoulder", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "STOPPING" & vbLf & "EXCEPT ON" & vbLf & "SHOULDER", 24, 30, "", "2B.46", ""
    AddSign "R8-7", "Emergency Stopping Only", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "EMERGENCY" & vbLf & "STOPPING" & vbLf & "ONLY", 30, 24, "", "2B.46", ""
    AddSign "R8-9", "Tracks Out of Service", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TRACKS" & vbLf & "OUT OF" & vbLf & "SERVICE", 24, 24, "", "8B.10", "railroad"
    AddSign "R10-6", "Stop Here on Red", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "STOP" & vbLf & "HERE" & vbLf & "ON RED", 24, 36, "", "6L.04", "signal"
    AddSign "R10-7", "Do Not Block Intersection", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DO NOT" & vbLf & "BLOCK" & vbLf & "INTERSECTION", 24, 30, "", "2B.53", ""
    AddSign "R10-10L", "Left Turn Signal", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT" & vbLf & "TURN" & vbLf & "SIGNAL", 24, 30, "", "2B.53", "signal"
    AddSign "R10-10R", "Right Turn Signal", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RIGHT" & vbLf & "TURN" & vbLf & "SIGNAL", 24, 30, "", "2B.53", "signal"
    AddSign "R10-11", "No Turn on Red (Ball)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO" & vbLf & "TURN" & vbLf & "ON RED", 24, 30, "", "2B.54", "signal"
    AddSign "R10-11a", "No Turn on Red", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO" & vbLf & "TURN" & vbLf & "ON RED", 24, 30, "", "2B.54", "signal"
    AddSign "R10-12", "Left Turn Yield on Green", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT TURN" & vbLf & "YIELD" & vbLf & "ON GREEN", 24, 30, "", "2B.53", "signal"
    AddSign "R10-13", "Emergency Signal", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "EMERGENCY" & vbLf & "SIGNAL", 36, 24, "", "2B.53", ""
    AddSign "R10-15L", "Turning Vehicles Yield to Pedestrians (L)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TURNING" & vbLf & "VEHICLES" & vbLf & "YIELD TO PEDS", 30, 36, "", "2B.53", "pedestrian"
    AddSign "R10-15R", "Turning Vehicles Yield to Pedestrians (R)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TURNING" & vbLf & "VEHICLES" & vbLf & "YIELD TO PEDS", 30, 36, "", "2B.53", "pedestrian"
    AddSign "R10-17a", "Right on Red Arrow After Stop", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RIGHT" & vbLf & "ON RED" & vbLf & "ARROW" & vbLf & "AFTER" & vbLf & "STOP", 30, 36, "", "2B.54", ""
    AddSign "R10-18", "Traffic Laws Photo Enforced", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TRAFFIC LAWS" & vbLf & "PHOTO ENFORCED", 36, 24, "", "2B.55", ""
    AddSign "R10-19P", "Photo Enforced (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PHOTO" & vbLf & "ENFORCED", 24, 12, "", "2B.55", ""
    AddSign "R11-2", "Road Closed", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "ROAD" & vbLf & "CLOSED", 48, 30, "", "2B.58 / 6G.04", ""
    AddSign "R11-3a", "Road Closed Local Traffic Only", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "ROAD CLOSED" & vbLf & "XX MILES AHEAD" & vbLf & "LOCAL TRAFFIC ONLY", 60, 30, "", "6G.05", ""
    AddSign "R11-3b", "Bridge Out Local Traffic Only", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BRIDGE OUT" & vbLf & "XX MILES AHEAD" & vbLf & "LOCAL TRAFFIC ONLY", 60, 30, "", "2B.58", ""
    AddSign "R11-4", "Road Closed to Thru Traffic", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "ROAD CLOSED" & vbLf & "TO" & vbLf & "THRU TRAFFIC", 60, 30, "", "2B.58", ""
    AddSign "R12-1", "Weight Limit", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "WEIGHT" & vbLf & "LIMIT" & vbLf & "10 TONS", 24, 30, "", "2B.59 / 6G.06", ""
    AddSign "R12-2", "Axle Weight Limit", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "AXLE" & vbLf & "WEIGHT" & vbLf & "LIMIT" & vbLf & "5 TONS", 24, 30, "", "2B.59", ""
    AddSign "R12-3", "No Trucks Over Weight", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO" & vbLf & "TRUCKS" & vbLf & "OVER 7000 LBS" & vbLf & "EMPTY WT", 24, 36, "", "2B.59", ""
    AddSign "R12-4", "Weight Limit Per Axle / Gross", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "WEIGHT LIMIT" & vbLf & "2 TONS PER AXLE" & vbLf & "10 TONS GROSS", 36, 24, "", "2B.59", ""
    AddSign "R12-5", "Weight Limit (Truck Silhouettes)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "WEIGHT" & vbLf & "LIMIT" & vbLf & "8T / 12T / 16T", 24, 36, "", "2B.59", "trucks"
    AddSign "R13-1", "Weigh Station", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TRUCKS" & vbLf & "OVER 10 TONS" & vbLf & "MUST ENTER" & vbLf & "WEIGH STATION" & vbLf & "NEXT RIGHT", 72, 54, "", "2B.60", ""
    AddSign "R14-1", "Truck Route", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TRUCK" & vbLf & "ROUTE", 24, 18, "", "2B.61", ""
    AddSign "R14-2", "Hazardous Material Route", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HM", 24, 24, "hm_green", "2B.62", "hazmat"
    AddSign "R14-3", "Hazardous Material Prohibited", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "HM", 24, 24, "hm_no", "2B.62", "hazmat"
    AddSign "R14-4", "National Network Route", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "", 24, 24, "truck_green", "2B.63", "truck"
    AddSign "R14-5", "National Network Prohibited", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "", 24, 24, "no_trucks", "2B.63", "truck"
    AddSign "R15-1", "Railroad Crossing (Crossbuck)", "MUTCD", "", "Regulatory", "crossbuck", "#FFFFFF", "#111111", "#111111", "", "RAILROAD" & vbLf & "CROSSING", 48, 48, "", "8B.03", "grade crossing"
    AddSign "R15-2", "Number of Tracks (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "2" & vbLf & "TRACKS", 27, 18, "", "8B.03", "railroad crossbuck"
    AddSign "R15-3P", "Exempt (Railroad Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "EXEMPT", 24, 12, "", "8B.07", "railroad"
    AddSign "R15-4a", "Right Lane Only (Light Rail)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RIGHT" & vbLf & "LANE" & vbLf & "ONLY", 24, 30, "", "8B.11", "railroad"
    AddSign "R15-4b", "Left Lane Only (Light Rail)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT" & vbLf & "LANE" & vbLf & "ONLY", 24, 30, "", "8B.11", "railroad"
    AddSign "R15-4c", "Center Lane Only (Light Rail)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "CENTER" & vbLf & "LANE" & vbLf & "ONLY", 24, 30, "", "8B.11", "railroad"
End Sub

Private Sub InitCatalogPart2()
    AddSign "R15-6a", "Do Not Pass Stopped Train", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DO NOT" & vbLf & "PASS" & vbLf & "STOPPED" & vbLf & "TRAIN", 24, 30, "", "8B.12", "railroad"
    AddSign "R15-8", "Look (Railroad)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LOOK", 36, 18, "double_arrow_horiz", "8B.16", "railroad"
    AddSign "R16-4", "Fender Bender Move Vehicles", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "FENDER BENDER" & vbLf & "MOVE VEHICLES" & vbLf & "FROM TRAVEL LANES", 54, 24, "", "2B.65", "crash"
    AddSign "R16-5", "Lights On When Using Wipers", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LIGHTS" & vbLf & "ON WHEN" & vbLf & "USING" & vbLf & "WIPERS", 24, 30, "", "2B.64", "headlights"
    AddSign "R16-6", "Lights On When Raining", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LIGHTS" & vbLf & "ON" & vbLf & "WHEN" & vbLf & "RAINING", 24, 30, "", "2B.64", "headlights"
    AddSign "R16-7", "Turn On Headlights Next 15 Miles", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TURN ON HEADLIGHTS" & vbLf & "NEXT 15 MILES", 60, 18, "", "2B.64", ""
    AddSign "R16-8", "Turn On Headlights", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TURN ON" & vbLf & "HEADLIGHTS", 42, 18, "", "2B.64", ""
    AddSign "R16-9", "Check Headlights", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "CHECK" & vbLf & "HEADLIGHTS", 42, 18, "", "2B.64", ""
    AddSign "R16-10", "Begin Daytime Headlight Section", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BEGIN DAYTIME" & vbLf & "HEADLIGHT SECTION", 60, 18, "", "2B.64", ""
    AddSign "R16-11", "End Daytime Headlight Section", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "END DAYTIME" & vbLf & "HEADLIGHT SECTION", 60, 18, "", "2B.64", ""
    AddSign "R3-7bP", "Except Bicycles (Plaque)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "EXCEPT" & vbLf & "BICYCLES", 24, 12, "", "9B.05", "11th edition bicycle bike turn lane plaque"
    AddSign "R3-8xa", "Advance Intersection Lane Control w/ Bike Lane", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BIKE" & vbLf & "LANE", 36, 30, "bike_lane_control", "9B.05", "11th edition bicycle lane control"
    AddSign "R4-19", "Bicycle Passing Clearance (3 FT)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PASS" & vbLf & "3 FT MIN", 30, 36, "bike_passing", "9B.15", "11th edition bicycle passing clearance"
    AddSign "R9-20", "Bicycles Allowed Use of Full Lane", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "MAY USE" & vbLf & "FULL LANE", 30, 30, "bike", "9B.14", "11th edition r4-11 redesignated bicycle full lane"
    AddSign "R9-21", "Bicycle Use Shoulder Only", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BICYCLES" & vbLf & "USE" & vbLf & "SHOULDER" & vbLf & "ONLY", 30, 36, "", "9B.16", "11th edition bicycle shoulder"
    AddSign "R10-12b", "Left Turn Yield to Bicycles", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT TURN" & vbLf & "YIELD TO" & vbLf & "BICYCLES", 30, 36, "bike", "9B.22", "11th edition bicycle signal yield"
    AddSign "R10-14", "Emergency Vehicle Hybrid Beacon (Stop Here on Flashing Red)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "EMERGENCY" & vbLf & "SIGNAL" & vbLf & "STOP HERE ON" & vbLf & "FLASHING RED", 36, 48, "", "4N.02", "11th edition hybrid beacon emergency"
    AddSign "R10-14a", "Emergency Vehicle Hybrid Beacon (Stop on Flashing Red)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "EMERGENCY" & vbLf & "SIGNAL" & vbLf & "STOP ON" & vbLf & "FLASHING RED", 36, 36, "", "4N.02", "11th edition hybrid beacon emergency"
    AddSign "R10-14b", "Stop Here on Flashing Red (Emergency Beacon)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "STOP HERE" & vbLf & "ON FLASHING" & vbLf & "RED", 24, 36, "", "4N.02", "11th edition hybrid beacon emergency"
    AddSign "R10-23a", "Crosswalk Stop on Steady Red / Yield on Flashing Red", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "CROSSWALK" & vbLf & "STOP ON RED" & vbLf & "YIELD ON FLASHING" & vbLf & "RED AFTER STOP", 24, 36, "", "4J.02", "11th edition hawk pedestrian hybrid beacon"
    AddSign "R3-33a", "Right (Left) Lane Must Exit", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RIGHT LANE" & vbLf & "MUST EXIT", 48, 36, "", "2B.31", "11th edition lane drop exit"
    AddSign "R3-44b", "Priced Managed Lane Operation (Overhead)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "EXPRESS LANE" & vbLf & "TOLL ONLY" & vbLf & "OR HOV 3+", 96, 60, "", "2G.17", "11th edition priced managed lane toll hov"
    AddSign "R3-51", "Part-Time Travel on Shoulder Operation", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PART-TIME" & vbLf & "TRAVEL ON" & vbLf & "SHOULDER" & vbLf & "6-9 AM", 48, 60, "", "2G.24", "11th edition part-time shoulder use ptsu"
    AddSign "R3-51aP", "No Trucks (Part-Time Shoulder Plaque)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO TRUCKS", 48, 18, "", "2G.24", "11th edition part-time shoulder plaque"
    AddSign "R3-51bP", "No Trucks or Buses (Part-Time Shoulder Plaque)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO TRUCKS" & vbLf & "OR BUSES", 48, 24, "", "2G.24", "11th edition part-time shoulder plaque"
    AddSign "R3-51cP", "Emergency Stopping Only Other Times (Plaque)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "EMERGENCY" & vbLf & "STOPPING ONLY" & vbLf & "OTHER TIMES", 48, 24, "", "2G.24", "11th edition part-time shoulder plaque"
    AddSign "R3-51d", "Part-Time Travel on Shoulder Variable Operation", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PART-TIME" & vbLf & "TRAVEL ON" & vbLf & "SHOULDER" & vbLf & "WHEN FLASHING", 48, 60, "", "2G.24", "11th edition part-time shoulder variable"
    AddSign "R3-51e", "Part-Time Travel on Shoulder on Green Arrow", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PART-TIME" & vbLf & "TRAVEL ON" & vbLf & "SHOULDER" & vbLf & "ON GREEN ARROW", 48, 60, "", "2G.24", "11th edition part-time shoulder green arrow"
    AddSign "R3-52", "Part-Time Travel on Shoulder Ends", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PART-TIME" & vbLf & "TRAVEL ON" & vbLf & "SHOULDER" & vbLf & "ENDS", 48, 48, "", "2G.24", "11th edition part-time shoulder ends"
    AddSign "R3-52a", "Part-Time Travel on Shoulder Ends (Advance)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PART-TIME" & vbLf & "TRAVEL ON" & vbLf & "SHOULDER ENDS" & vbLf & "1/2 MILE", 60, 48, "", "2G.24", "11th edition part-time shoulder ends"
    AddSign "R4-20", "All Traffic", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "ALL" & vbLf & "TRAFFIC", 24, 30, "arrow_right", "2B.40", "11th edition movement regulation"
    AddSign "R4-21", "Right (Left) Turn Only", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RIGHT TURN" & vbLf & "ONLY", 24, 30, "arrow_right", "2B.40", "11th edition movement regulation"
    AddSign "R5-2b", "No Thru Trucks", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO THRU" & vbLf & "TRUCKS", 24, 30, "", "2B.47", "11th edition exclusion commercial"
    AddSign "R5-12", "No Thru Traffic", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO THRU" & vbLf & "TRAFFIC", 24, 30, "", "2B.47", "11th edition exclusion cut-through"
    AddSign "R7-111", "Electric Vehicle Parking Only", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#006B54", "#006B54", "", "EV PARKING" & vbLf & "ONLY", 12, 18, "ev_charging", "2B.54", "11th edition ev electric vehicle parking charging"
    AddSign "R7-111a", "Electric Vehicle Charging Only", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#006B54", "#006B54", "", "EV CHARGING" & vbLf & "ONLY", 12, 18, "ev_charging", "2B.54", "11th edition ev electric vehicle charging"
    AddSign "R7-111b", "EV Parking While Charging Only (Time Limit)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#006B54", "#006B54", "", "2 HR EV" & vbLf & "CHARGING" & vbLf & "ONLY", 12, 18, "ev_charging", "2B.54", "11th edition ev electric vehicle time limit"
    AddSign "R7-112P", "While Charging Only (EV Plaque)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#006B54", "#006B54", "", "WHILE" & vbLf & "CHARGING" & vbLf & "ONLY", 12, 9, "", "2B.54", "11th edition ev electric vehicle plaque"
    AddSign "R16-15", "No Hand-Held Phone Use By Driver", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "NO HAND-HELD" & vbLf & "PHONE USE" & vbLf & "BY DRIVER", 30, 36, "no_phone", "2B.72", "11th edition distracted driving cell phone hands-free"
    AddSign "R16-15a", "No Hand-Held Phone Use (Symbol)", "MUTCD", "11th Ed. New", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "HANDS-FREE" & vbLf & "LAW", 30, 36, "no_phone", "2B.72", "11th edition distracted driving cell phone"
    AddSign "W1-1L", "Left Turn", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "turn_left", "2C.07", "horizontal alignment"
    AddSign "W1-1R", "Right Turn", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "turn_right", "2C.07", "horizontal alignment"
    AddSign "W1-2L", "Left Curve", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "curve_left", "2C.07", "horizontal alignment"
    AddSign "W1-2R", "Right Curve", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "curve_right", "2C.07", "horizontal alignment"
    AddSign "W1-4L", "Reverse Curve (Left)", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "reverse_curve_left", "2C.07", ""
    AddSign "W1-4R", "Reverse Curve (Right)", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "reverse_curve_right", "2C.07", ""
    AddSign "W1-6", "One-Direction Large Arrow", "MUTCD", "", "Warning", "rect", "#FFCD00", "#111111", "#111111", "", "", 48, 24, "arrow_right", "2C.12", ""
    AddSign "W1-7", "Two-Direction Large Arrow", "MUTCD", "", "Warning", "rect", "#FFCD00", "#111111", "#111111", "", "", 48, 24, "double_arrow_horiz", "2C.12", ""
    AddSign "W1-8", "Chevron Alignment", "MUTCD", "", "Warning", "rect", "#FFCD00", "#111111", "#111111", "", "", 18, 24, "chevron", "2C.09", ""
    AddSign "W2-1", "Cross Road", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "cross_road", "2C.46", "intersection"
    AddSign "W2-2", "Side Road", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "side_road", "2C.46", "intersection"
    AddSign "W2-4", "T-Intersection", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "t_intersection", "2C.46", ""
    AddSign "W2-5", "Y-Intersection", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "y_intersection", "2C.46", ""
    AddSign "W2-6", "Circular Intersection", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "roundabout", "2C.46", "roundabout"
    AddSign "W3-1", "Stop Ahead", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "#C8102E", "", 36, 36, "stop_ahead", "2C.36", ""
    AddSign "W3-2", "Yield Ahead", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "#C8102E", "", 36, 36, "yield_ahead", "2C.36", ""
    AddSign "W3-3", "Signal Ahead", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "signal", "2C.36", "traffic light"
    AddSign "W3-4", "Be Prepared to Stop", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "BE" & vbLf & "PREPARED" & vbLf & "TO STOP", 36, 36, "", "2C.36", ""
    AddSign "W3-5", "Reduced Speed Limit Ahead", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "REDUCED" & vbLf & "SPEED" & vbLf & "AHEAD", 36, 36, "", "2C.38", ""
    AddSign "W4-1", "Merging Traffic", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "merge_right", "2C.40", ""
    AddSign "W4-2", "Lane Ends", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "lane_ends", "2C.42", ""
    AddSign "W4-3", "Added Lane", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "added_lane", "2C.41", ""
    AddSign "W5-1", "Road Narrows", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "ROAD" & vbLf & "NARROWS", 36, 36, "", "2C.19", ""
    AddSign "W5-2", "Narrow Bridge", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "NARROW" & vbLf & "BRIDGE", 36, 36, "", "2C.20", ""
    AddSign "W5-3", "One Lane Bridge", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "ONE LANE" & vbLf & "BRIDGE", 36, 36, "", "2C.21", ""
    AddSign "W6-1", "Divided Highway", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "divided_hwy", "2C.23", ""
    AddSign "W6-2", "Divided Highway Ends", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "divided_hwy_ends", "2C.24", ""
    AddSign "W6-3", "Two-Way Traffic", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "two_way", "2C.44", ""
    AddSign "W7-1", "Hill (Grade)", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "truck", "2C.16", ""
    AddSign "W8-1", "Bump", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "BUMP", 36, 36, "", "2C.28", ""
    AddSign "W8-2", "Dip", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "DIP", 36, 36, "", "2C.29", ""
    AddSign "W8-3", "Pavement Ends", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "PAVEMENT" & vbLf & "ENDS", 36, 36, "", "2C.30", ""
    AddSign "W8-5", "Slippery When Wet", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "SLIPPERY" & vbLf & "WHEN WET", 36, 36, "", "2C.32", ""
    AddSign "W8-8", "Rough Road", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "ROUGH" & vbLf & "ROAD", 36, 36, "", "2C.32", ""
    AddSign "W10-1", "Grade Crossing Advance", "MUTCD", "", "Warning", "circle", "#FFCD00", "#111111", "#111111", "", "R R", 36, 36, "rr", "8B.06", ""
    AddSign "W11-1", "Bicycle Warning", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "bike", "2C.49", ""
    AddSign "W11-2", "Pedestrian Crossing", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "ped", "2C.50", ""
    AddSign "W11-3", "Deer Crossing", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "deer", "2C.50", ""
    AddSign "W11-10", "Truck Crossing", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "truck", "2C.49", "trucks heavy vehicles"
    AddSign "W12-1", "Double Arrow", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "double_arrow", "2C.25", ""
End Sub

Private Sub InitCatalogPart3()
    AddSign "W12-2", "Low Clearance", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "13'-6""", 36, 36, "low_clearance", "2C.27", ""
    AddSign "W13-1P", "Advisory Speed (Plaque)", "MUTCD", "", "Warning", "rect", "#FFCD00", "#111111", "#111111", "", "35" & vbLf & "MPH", 24, 24, "", "2C.08", ""
    AddSign "W14-1", "Dead End", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "DEAD" & vbLf & "END", 30, 30, "", "2C.26", ""
    AddSign "W14-2", "No Outlet", "MUTCD", "", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "NO" & vbLf & "OUTLET", 30, 30, "", "2C.26", ""
    AddSign "W14-3", "No Passing Zone (Pennant)", "MUTCD", "", "Warning", "pennant", "#FFCD00", "#111111", "#111111", "", "NO PASSING" & vbLf & "ZONE", 48, 36, "", "2C.45", ""
    AddSign "W2-3a", "Oblique Side Road (Acute)", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "side_road_acute", "2C.46", "11th edition intersection acute oblique"
    AddSign "W2-10", "Traffic Entering When Flashing", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "TRAFFIC" & vbLf & "ENTERING" & vbLf & "WHEN FLASHING", 36, 36, "", "2C.47", "11th edition active intersection warning flashing"
    AddSign "W2-11", "Traffic Approaching When Flashing", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "TRAFFIC" & vbLf & "APPROACHING" & vbLf & "WHEN FLASHING", 36, 36, "", "2C.47", "11th edition active intersection warning flashing"
    AddSign "W4-8", "Single-Lane Transition (Lanes Merge)", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "dual_merge_center", "2C.48", "11th edition single lane transition dual lanes merge center"
    AddSign "W9-4", "Dual Lanes Merge to Center (Advance)", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "LANES" & vbLf & "MERGE TO" & vbLf & "CENTER", 36, 36, "", "2C.45", "11th edition dual lanes merge center advance"
    AddSign "W5-2a", "Narrow Underpass", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "NARROW" & vbLf & "UNDERPASS", 36, 36, "", "2C.24", "11th edition underpass clearance narrow"
    AddSign "W5-3a", "One Lane Underpass", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "ONE LANE" & vbLf & "UNDERPASS", 36, 36, "", "2C.25", "11th edition underpass single lane"
    AddSign "W6-5", "Two-Way Traffic on Three-Lane Roadway (2L/1R)", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "two_way_3lane", "2C.51", "11th edition three lane two-way"
    AddSign "W6-5a", "Two-Way Traffic on Three-Lane Roadway (1L/2R)", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "", 36, 36, "two_way_3lane_r", "2C.51", "11th edition three lane two-way"
    AddSign "W9-5", "Bicycle Lane Merge / Transition", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "BIKE LANE" & vbLf & "MERGE", 36, 36, "bike", "9C.07", "11th edition bicycle bike lane merge transition"
    AddSign "W9-5a", "Bicycle Lane Ends / Transition", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "BIKE LANE" & vbLf & "ENDS", 36, 36, "bike", "9C.07", "11th edition bicycle bike lane ends transition"
    AddSign "W13-20", "Vehicle Speed Feedback Sign", "MUTCD", "11th Ed. New", "Warning", "rect", "#FFCD00", "#111111", "#111111", "", "YOUR SPEED" & vbLf & "35", 30, 36, "speed_feedback", "2C.13", "11th edition radar speed feedback electronic"
    AddSign "W13-20aP (MUTCD)", "Vehicle Speed Feedback (Plaque)", "MUTCD", "11th Ed. New", "Warning", "rect", "#FFFFFF", "#111111", "#111111", "", "YOUR SPEED" & vbLf & "35 MPH", 24, 24, "speed_feedback", "2B.21", "11th edition radar speed feedback plaque"
    AddSign "W18-1", "No Traffic Signs", "MUTCD", "11th Ed. New", "Warning", "diamond", "#FFCD00", "#111111", "#111111", "", "NO" & vbLf & "TRAFFIC" & vbLf & "SIGNS", 30, 30, "", "2C.66", "11th edition low volume rural road"
    AddSign "W20-1", "Road Work Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "ROAD" & vbLf & "WORK" & vbLf & "AHEAD", 48, 48, "", "6H.03", "construction advance"
    AddSign "W20-2", "Detour Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "DETOUR" & vbLf & "AHEAD", 36, 36, "", "6H.04", "detour advance"
    AddSign "W20-3", "Road Closed Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "ROAD" & vbLf & "CLOSED" & vbLf & "AHEAD", 36, 36, "", "6H.05", "closure advance"
    AddSign "W20-4", "One Lane Road Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "ONE LANE" & vbLf & "ROAD" & vbLf & "AHEAD", 36, 36, "", "6H.06", "closure advance"
    AddSign "W20-5L", "Left Lane Closed Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "LEFT LANE" & vbLf & "CLOSED" & vbLf & "AHEAD", 36, 36, "", "6H.07", "closure"
    AddSign "W20-5R", "Right Lane Closed Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "RIGHT LANE" & vbLf & "CLOSED" & vbLf & "AHEAD", 36, 36, "", "6H.07", "closure"
    AddSign "W20-5a", "Right Two Lanes Closed", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "RIGHT TWO" & vbLf & "LANES" & vbLf & "CLOSED", 36, 36, "", "6H.07", "closure"
    AddSign "W20-7", "Flagger (Symbol)", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "", 36, 36, "flagger", "6H.15", "flagman advance"
    AddSign "W21-1", "Workers (Symbol)", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "", 48, 48, "workers", "6H.18", "men working"
    AddSign "W21-2", "Fresh Oil / Tar", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "FRESH" & vbLf & "TAR", 48, 48, "", "6H.19", ""
    AddSign "W21-3", "Road Machinery Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "ROAD" & vbLf & "MACHINERY" & vbLf & "AHEAD", 48, 48, "", "6H.20", ""
    AddSign "W21-5", "Shoulder Work", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "SHOULDER" & vbLf & "WORK", 48, 48, "", "6H.22", ""
    AddSign "W21-5a", "Right Shoulder Closed", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "RIGHT" & vbLf & "SHOULDER" & vbLf & "CLOSED", 48, 48, "", "6H.22", ""
    AddSign "W21-5b", "Right Shoulder Closed Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "RIGHT" & vbLf & "SHOULDER" & vbLf & "CLOSED AHEAD", 48, 48, "", "6H.22", ""
    AddSign "W21-7", "Utility Work Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "UTILITY" & vbLf & "WORK" & vbLf & "AHEAD", 48, 48, "", "6H.24", ""
    AddSign "W22-1", "Blasting Zone Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "BLASTING" & vbLf & "ZONE" & vbLf & "AHEAD", 36, 36, "", "6H.25", ""
    AddSign "W22-3", "End Blasting Zone", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "END" & vbLf & "BLASTING" & vbLf & "ZONE", 36, 30, "", "6H.25", ""
    AddSign "W23-2", "New Traffic Pattern Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "NEW" & vbLf & "TRAFFIC" & vbLf & "PATTERN" & vbLf & "AHEAD", 48, 48, "", "6H.14", ""
    AddSign "W24-1", "Double Reverse Curve", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "", 48, 48, "reverse_curve_right", "6H.31", ""
    AddSign "W11-10 (TTC)", "Trucks (Work Zone)", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "", 48, 48, "truck", "6H.21", "trucks orange"
    AddSign "W8-4 (TTC)", "Soft Shoulder", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "SOFT" & vbLf & "SHOULDER", 48, 48, "", "6H.26", ""
    AddSign "W8-9 (TTC)", "Low Shoulder", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "LOW" & vbLf & "SHOULDER", 48, 48, "", "6H.26", ""
    AddSign "W8-11 (TTC)", "Uneven Lanes", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "UNEVEN" & vbLf & "LANES", 48, 48, "", "6H.27", ""
    AddSign "W8-12 (TTC)", "No Center Line", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "NO" & vbLf & "CENTER" & vbLf & "LINE", 48, 48, "", "6H.29", ""
    AddSign "W8-15 (TTC)", "Grooved Pavement", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "GROOVED" & vbLf & "PAVEMENT", 48, 48, "", "6H.01", ""
    AddSign "W8-17 (TTC)", "Shoulder Drop-Off", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "SHOULDER" & vbLf & "DROP-OFF", 48, 48, "", "6H.26", ""
    AddSign "W8-24 (TTC)", "Steel Plate Ahead", "MUTCD", "", "Temporary Traffic Control", "diamond", "#FF6A13", "#111111", "#111111", "", "STEEL" & vbLf & "PLATE" & vbLf & "AHEAD", 48, 48, "", "6H.28", ""
    AddSign "G20-1", "Road Work Next XX Miles", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "ROAD WORK" & vbLf & "NEXT 5 MILES", 36, 18, "", "6H.35", ""
    AddSign "G20-2", "End Road Work", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "END" & vbLf & "ROAD WORK", 48, 24, "", "6H.36", ""
    AddSign "G20-4", "Pilot Car Follow Me", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "PILOT CAR" & vbLf & "FOLLOW ME", 36, 18, "", "6H.37", ""
    AddSign "G20-5aP", "Work Zone (Plaque)", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "WORK" & vbLf & "ZONE", 36, 24, "", "6G.08", ""
    AddSign "E5-2", "Exit Open", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "EXIT" & vbLf & "OPEN", 48, 36, "", "6H.12", ""
    AddSign "E5-2a", "Exit Closed", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "EXIT" & vbLf & "CLOSED", 48, 36, "", "6H.12", ""
    AddSign "E5-3", "Exit Only", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "EXIT" & vbLf & "ONLY", 48, 36, "", "6H.13", ""
    AddSign "M4-8P", "Detour (Plaque)", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "DETOUR", 24, 12, "", "6I.02", ""
    AddSign "M4-8a", "End Detour", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "END" & vbLf & "DETOUR", 24, 18, "", "6I.02", ""
    AddSign "M4-9L", "Detour (Left Arrow)", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "DETOUR", 36, 30, "arrow_left", "6I.02", ""
    AddSign "M4-9R", "Detour (Right Arrow)", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "DETOUR", 36, 30, "arrow_right", "6I.02", ""
    AddSign "M4-10L", "Detour Arrow (Left)", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "DETOUR", 48, 18, "arrow_left", "6I.02", ""
    AddSign "M4-10R", "Detour Arrow (Right)", "MUTCD", "", "Temporary Traffic Control", "rect", "#FF6A13", "#111111", "#111111", "", "DETOUR", 48, 18, "arrow_right", "6I.02", ""
    AddSign "S1-1", "School Crossing", "MUTCD", "", "School Area", "pentagon", "#C4D600", "#111111", "#111111", "", "", 36, 36, "school_ped", "7B.08", "children"
    AddSign "S3-1", "School Bus Stop Ahead", "MUTCD", "", "School Area", "diamond", "#C4D600", "#111111", "#111111", "", "SCHOOL BUS" & vbLf & "STOP AHEAD", 36, 36, "", "7B.13", ""
    AddSign "S4-3P", "School (Plaque)", "MUTCD", "", "School Area", "rect", "#C4D600", "#111111", "#111111", "", "SCHOOL", 24, 8, "", "7B.09", ""
    AddSign "S4-5", "Reduced School Speed Ahead", "MUTCD", "", "School Area", "diamond", "#C4D600", "#111111", "#111111", "", "SCHOOL" & vbLf & "SPEED LIMIT" & vbLf & "AHEAD", 36, 36, "", "7B.16", ""
    AddSign "S5-1", "School Speed Limit 25", "MUTCD", "", "School Area", "rect", "#C4D600", "#111111", "#111111", "", "SCHOOL" & vbLf & "SPEED" & vbLf & "LIMIT 25", 24, 48, "", "7B.15", ""
    AddSign "S5-2", "End School Zone", "MUTCD", "", "School Area", "rect", "#FFFFFF", "#111111", "#111111", "", "END" & vbLf & "SCHOOL" & vbLf & "ZONE", 24, 30, "", "7B.15", ""
    AddSign "W16-7P", "Diagonal Down Arrow (Plaque)", "MUTCD", "", "School Area", "rect", "#C4D600", "#111111", "#111111", "", "", 24, 12, "arrow_diag_down", "7B.12", ""
    AddSign "W16-9P", "Ahead (Plaque)", "MUTCD", "", "School Area", "rect", "#C4D600", "#111111", "#111111", "", "AHEAD", 24, 12, "", "7B.11", ""
    AddSign "D1-1", "Destination Sign", "MUTCD", "", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "RICHMOND  12", 72, 18, "arrow_right", "2D.37", ""
    AddSign "D3-1", "Street Name", "MUTCD", "", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "MAIN ST", 36, 9, "", "2D.43", ""
    AddSign "D5-1", "Rest Area 1 Mile", "MUTCD", "", "Guide & Services", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "REST AREA" & vbLf & "1 MILE", 78, 36, "", "2I.05", ""
    AddSign "D8-1", "Weigh Station 1 Mile", "MUTCD", "", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "WEIGH" & vbLf & "STATION" & vbLf & "1 MILE", 78, 60, "", "2D.49", ""
    AddSign "D10-1", "Milepost (Reference Location)", "MUTCD", "", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "MILE" & vbLf & "42", 10, 18, "", "2H.05", ""
    AddSign "M1-1", "Interstate Route Shield", "MUTCD", "", "Guide & Services", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "95", 24, 24, "interstate", "2D.11", ""
    AddSign "M1-4", "U.S. Route Shield", "MUTCD", "", "Guide & Services", "shield", "#FFFFFF", "#111111", "#111111", "", "1", 24, 24, "us_route", "2D.11", ""
    AddSign "M1-5", "State Route Shield", "MUTCD", "", "Guide & Services", "rect", "#FFFFFF", "#111111", "#111111", "", "VA 28", 24, 24, "", "2D.11", ""
    AddSign "M2-1", "Junction (Plaque)", "MUTCD", "", "Guide & Services", "rect", "#FFFFFF", "#111111", "#111111", "", "JCT", 21, 15, "", "2D.13", ""
    AddSign "M3-1", "North (Cardinal)", "MUTCD", "", "Guide & Services", "rect", "#FFFFFF", "#111111", "#111111", "", "NORTH", 24, 12, "", "2D.15", ""
    AddSign "M3-2", "East (Cardinal)", "MUTCD", "", "Guide & Services", "rect", "#FFFFFF", "#111111", "#111111", "", "EAST", 24, 12, "", "2D.15", ""
    AddSign "M3-3", "South (Cardinal)", "MUTCD", "", "Guide & Services", "rect", "#FFFFFF", "#111111", "#111111", "", "SOUTH", 24, 12, "", "2D.15", ""
    AddSign "M3-4", "West (Cardinal)", "MUTCD", "", "Guide & Services", "rect", "#FFFFFF", "#111111", "#111111", "", "WEST", 24, 12, "", "2D.15", ""
End Sub

Private Sub InitCatalogPart4()
    AddSign "I-2", "Hospital", "MUTCD", "", "Guide & Services", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "H", 24, 24, "", "2I.02", "medical emergency"
    AddSign "I-5", "Airport", "MUTCD", "", "Guide & Services", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "AIRPORT", 24, 24, "", "2I.02", ""
    AddSign "D9-2", "Hospital Service", "MUTCD", "", "Guide & Services", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "H", 24, 24, "", "2I.02", ""
    AddSign "D9-7", "Gas Service", "MUTCD", "", "Guide & Services", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "GAS", 24, 24, "", "2I.02", ""
    AddSign "D9-8", "Food Service", "MUTCD", "", "Guide & Services", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "FOOD", 24, 24, "", "2I.02", ""
    AddSign "D9-9", "Lodging Service", "MUTCD", "", "Guide & Services", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "LODGING", 24, 24, "", "2I.02", ""
    AddSign "D11-1c", "Alternative Bike Route Guide", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "BIKE" & vbLf & "ROUTE", 24, 18, "bike", "9D.02", "11th edition bicycle wayfinding"
    AddSign "D11-1bP", "BIKE ROUTE (Plaque)", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "BIKE ROUTE", 24, 6, "", "9D.02", "11th edition bicycle wayfinding plaque"
    AddSign "D11-10a", "Shared-Use Path Destination (1 Dest.)", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "DOWNTOWN  2", 36, 18, "bike", "9D.11", "11th edition shared-use path bicycle trail"
    AddSign "D11-10b", "Shared-Use Path Destination (2 Dest.)", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "PARK  1" & vbLf & "TRAILHEAD  3", 36, 24, "bike", "9D.11", "11th edition shared-use path bicycle trail"
    AddSign "D11-10c", "Shared-Use Path Destination (Ped & Bike)", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "RIVERWALK  1/2", 36, 18, "bike", "9D.11", "11th edition shared-use path ped bike"
    AddSign "D11-10d", "Shared-Use Path Destination (Multi-Mode)", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "GREENWAY  4", 36, 24, "bike", "9D.11", "11th edition shared-use path mode symbols"
    AddSign "D11-10e", "Shared-Use Path Destination (Directional)", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "CITY CENTER  2", 36, 18, "arrow_right", "9D.11", "11th edition shared-use path directional"
    AddSign "D11-10f", "Shared-Use Path Destination (Multi-Line)", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "NORTH TRAIL  3" & vbLf & "WEST PARK  1", 36, 24, "arrow_left", "9D.11", "11th edition shared-use path directional"
    AddSign "D11-20", "Shared-Use Path Mode & Destination Guide", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "SHARED-USE" & vbLf & "PATH  2 MI", 36, 24, "bike", "9D.11", "11th edition shared-use path mode guide"
    AddSign "D9-11b", "Electric Vehicle Charging (General Service)", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "EV", 24, 24, "ev_charging", "2I.02", "11th edition ev electric vehicle charging service"
    AddSign "D9-11bP", "EV Charging Directional (Plaque)", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "EV CHARGING", 24, 18, "arrow_right", "2I.02", "11th edition ev electric vehicle charging plaque"
    AddSign "I-2 (Future)", "Future Interstate Corridor", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "FUTURE" & vbLf & "I-XX" & vbLf & "CORRIDOR", 48, 36, "", "2H.07", "11th edition future interstate corridor"
    AddSign "I2-5", "Highway Construction Project Information", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "HIGHWAY" & vbLf & "PROJECT" & vbLf & "INFO", 60, 36, "", "2H.08", "11th edition project information construction"
    AddSign "D4-1a", "Parking Area Advance", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "PARKING" & vbLf & "AHEAD", 30, 24, "", "2D.47", "11th edition public parking area advance"
    AddSign "D4-1b", "Parking Area Entrance Direction", "MUTCD", "11th Ed. New", "Guide & Services", "rect", "#006B54", "#FFFFFF", "#FFFFFF", "", "PARKING", 30, 24, "arrow_right", "2D.47", "11th edition public parking entrance"
    AddSign "RS-002", "Airport (Recreational)", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "airplane", "2M.04", "flight aviation"
    AddSign "RS-005", "Bus Stop", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "BUS", 24, 24, "", "2M.04", "transit"
    AddSign "RS-006", "Gas Station", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "GAS", 24, 24, "", "2M.04", "fuel"
    AddSign "RS-007", "Lodging", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "LODGING", 24, 24, "", "2M.04", "hotel motel"
    AddSign "RS-008", "Telephone", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "PHONE", 24, 24, "", "2M.04", ""
    AddSign "RS-009", "Food / Restaurant", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "FOOD", 24, 24, "", "2M.04", "dining"
    AddSign "RS-010", "Camping (General)", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "tent", "2M.04", "tent camp"
    AddSign "RS-011", "Deer Viewing Area", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "deer", "2M.04", "wildlife"
    AddSign "RS-012", "Bear Viewing Area", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "BEAR" & vbLf & "VIEWING", 24, 24, "", "2M.04", "wildlife"
    AddSign "RS-013", "Amphitheater", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "AMPHI-" & vbLf & "THEATER", 24, 24, "", "2M.04", ""
    AddSign "RS-015", "Ranger Station", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "RANGER" & vbLf & "STATION", 24, 24, "", "2M.04", ""
    AddSign "RS-017", "Pets / Dog Area", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "PETS", 24, 24, "", "2M.04", "dog"
    AddSign "RS-020", "First Aid", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "first_aid", "2M.04", "medical cross"
    AddSign "RS-021", "Restrooms", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "restroom", "2M.04", "toilet bathroom"
    AddSign "RS-022", "Men's Restroom", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "MEN", 24, 24, "", "2M.04", "restroom"
    AddSign "RS-023", "Women's Restroom", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "WOMEN", 24, 24, "", "2M.04", "restroom"
    AddSign "RS-024", "Hospital / Medical", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "first_aid", "2M.04", "medical"
    AddSign "RS-026", "Drinking Water", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "WATER", 24, 24, "", "2M.04", ""
    AddSign "RS-027", "Lighthouse", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "LIGHT-" & vbLf & "HOUSE", 24, 24, "", "2M.04", ""
    AddSign "RS-031", "Trash / Litter Container", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "TRASH", 24, 24, "", "2M.04", "litter"
    AddSign "RS-034", "Parking Area", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "P", 24, 24, "", "2M.04", "parking"
    AddSign "RS-035", "Picnic Shelter", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "picnic", "2M.04", ""
    AddSign "RS-036", "Accessible Restrooms", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "wheelchair", "2M.04", "ada handicapped"
    AddSign "RS-037", "Sanitary Station (RV Dump)", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "RV" & vbLf & "DUMP", 24, 24, "", "2M.04", ""
    AddSign "RS-039", "Campfire", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "CAMP-" & vbLf & "FIRE", 24, 24, "", "2M.04", ""
    AddSign "RS-040", "Trailer Camping", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "TRAILER" & vbLf & "CAMPING", 24, 24, "", "2M.04", "rv"
    AddSign "RS-041", "Tent Camping", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "tent", "2M.04", "camping"
    AddSign "RS-042", "Camping Area", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "tent", "2M.04", ""
    AddSign "RS-044", "Picnic Area", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "picnic", "2M.04", "table"
    AddSign "RS-045", "Trail / Hiking", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "TRAIL", 24, 24, "", "2M.04", "hiking"
    AddSign "RS-046", "Downhill Skiing", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "SKIING", 24, 24, "", "2M.04", "winter"
    AddSign "RS-047", "Cross-Country Skiing", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "XC" & vbLf & "SKIING", 24, 24, "", "2M.04", "winter"
    AddSign "RS-055", "Boat Launch / Ramp", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "anchor", "2M.04", "marina boating"
    AddSign "RS-056", "Sailboating", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "SAILING", 24, 24, "", "2M.04", "boat"
    AddSign "RS-058", "Swimming", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "SWIM", 24, 24, "", "2M.04", "beach"
    AddSign "RS-060", "Marina", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "anchor", "2M.04", "boat"
    AddSign "RS-062", "Fishing", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "fish", "2M.04", ""
    AddSign "RS-064", "Horseback Riding", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "HORSE" & vbLf & "TRAIL", 24, 24, "", "2M.04", "equestrian"
    AddSign "RS-068", "Hiking Trail", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "HIKING" & vbLf & "TRAIL", 24, 24, "", "2M.04", ""
    AddSign "RS-076", "Scenic Overlook", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "OVERLOOK", 24, 24, "", "2M.04", "view"
    AddSign "RS-080", "Winter Recreation", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "WINTER" & vbLf & "REC", 24, 24, "", "2M.04", "snow"
    AddSign "RS-081", "Snowmobiling", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "SNOW-" & vbLf & "MOBILE", 24, 24, "", "2M.04", ""
    AddSign "RS-095", "Bicycle Trail", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "bike", "2M.04", "bike cycling"
    AddSign "RS-101", "Winding Trail / Scenic Route", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "SCENIC" & vbLf & "ROUTE", 24, 24, "", "2M.04", ""
    AddSign "RS-114", "Restrooms (Text)", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "RESTROOMS", 24, 24, "", "2M.04", ""
    AddSign "RS-115", "Playground", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "PLAY-" & vbLf & "GROUND", 24, 24, "", "2M.04", ""
    AddSign "RS-123", "Accessible / Handicapped", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "", 24, 24, "wheelchair", "2M.04", "ada"
    AddSign "RS-141", "Wildlife Viewing", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "WILDLIFE" & vbLf & "VIEWING", 24, 24, "", "2M.04", ""
    AddSign "RS-200", "Recycling", "MUTCD", "", "Recreational", "rect", "#603913", "#FFFFFF", "#FFFFFF", "", "RECYCLE", 24, 24, "", "2M.04", ""
    AddSign "OM1-1", "Object Marker Type 1 (Yellow Reflectors)", "MUTCD", "", "Markers & Emergency", "diamond", "#FFCD00", "#111111", "#111111", "", "", 18, 18, "om_dots_yellow", "2C.63", ""
    AddSign "OM1-2", "Object Marker Type 1 (Black w/ Yellow Reflectors)", "MUTCD", "", "Markers & Emergency", "diamond", "#111111", "#FFCD00", "#FFCD00", "", "", 18, 18, "om_dots_yellow", "2C.63", ""
    AddSign "OM1-3", "Object Marker Type 1 (All Yellow)", "MUTCD", "", "Markers & Emergency", "diamond", "#FFCD00", "#111111", "#111111", "", "", 18, 18, "", "2C.63", ""
    AddSign "OM2-1V", "Object Marker Type 2 (3 Yellow Reflectors Vertical)", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#FFCD00", "#111111", "", "", 6, 12, "om_dots_v", "2C.63", ""
    AddSign "OM2-2V", "Object Marker Type 2 (All Yellow Vertical)", "MUTCD", "", "Markers & Emergency", "rect", "#FFCD00", "#111111", "#111111", "", "", 6, 12, "", "2C.63", ""
    AddSign "OM3-L", "Object Marker Type 3 (Striped Left)", "MUTCD", "", "Markers & Emergency", "marker_striped", "#FFCD00", "#111111", "#111111", "", "", 12, 36, "", "2C.63", ""
    AddSign "OM3-C", "Object Marker Type 3 (Striped Center)", "MUTCD", "", "Markers & Emergency", "marker_striped", "#FFCD00", "#111111", "#111111", "", "", 12, 36, "", "2C.63", ""
    AddSign "OM3-R", "Object Marker Type 3 (Striped Right)", "MUTCD", "", "Markers & Emergency", "marker_striped", "#FFCD00", "#111111", "#111111", "", "", 12, 36, "", "2C.63", ""
    AddSign "OM4-1", "End-of-Roadway Marker (Red w/ Red Reflectors)", "MUTCD", "", "Markers & Emergency", "diamond", "#C8102E", "#FFFFFF", "#FFFFFF", "", "", 18, 18, "om_dots_red", "2C.63", ""
    AddSign "OM4-2", "End-of-Roadway Marker (Black w/ Red Reflectors)", "MUTCD", "", "Markers & Emergency", "diamond", "#111111", "#C8102E", "#C8102E", "", "", 18, 18, "om_dots_red", "2C.63", ""
End Sub

Private Sub InitCatalogPart5()
    AddSign "OM4-3", "End-of-Roadway Marker (All Red)", "MUTCD", "", "Markers & Emergency", "diamond", "#C8102E", "#FFFFFF", "#FFFFFF", "", "", 18, 18, "", "2C.63", ""
    AddSign "EM-1", "Hurricane Evacuation Route", "MUTCD", "", "Markers & Emergency", "circle", "#003DA5", "#FFFFFF", "#FFFFFF", "", "EVACUATION" & vbLf & "ROUTE", 24, 24, "", "2N.03", "hurricane"
    AddSign "EM-1a", "Tsunami Evacuation Route", "MUTCD", "", "Markers & Emergency", "circle", "#003DA5", "#FFFFFF", "#FFFFFF", "", "TSUNAMI" & vbLf & "EVACUATION" & vbLf & "ROUTE", 24, 24, "", "2N.03", ""
    AddSign "EM-2", "Area Closed", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "AREA" & vbLf & "CLOSED", 30, 24, "", "2N.04", ""
    AddSign "EM-3", "Traffic Control Point", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "TRAFFIC" & vbLf & "CONTROL" & vbLf & "POINT", 30, 24, "", "2N.05", ""
    AddSign "EM-4", "Maintain Top Safe Speed", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "MAINTAIN" & vbLf & "TOP" & vbLf & "SAFE" & vbLf & "SPEED", 24, 30, "", "2N.06", ""
    AddSign "EM-5", "Road Use Permit Required", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "ROAD USE" & vbLf & "PERMIT" & vbLf & "REQUIRED" & vbLf & "FOR THRU" & vbLf & "TRAFFIC", 24, 30, "", "2N.07", ""
    AddSign "EM-6a", "Medical Center (Emergency)", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "MEDICAL" & vbLf & "CENTER", 30, 24, "arrow_right", "2N.08", ""
    AddSign "EM-6b", "Welfare Center (Emergency)", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "WELFARE" & vbLf & "CENTER", 30, 24, "arrow_right", "2N.08", ""
    AddSign "EM-6c", "Registration Center (Emergency)", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "REGISTRATION" & vbLf & "CENTER", 30, 24, "arrow_right", "2N.08", ""
    AddSign "EM-6d", "Decontamination Center", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "DECONTAMINATION" & vbLf & "CENTER", 30, 24, "arrow_right", "2N.08", ""
    AddSign "EM-7a", "Emergency Shelter", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "EMERGENCY" & vbLf & "SHELTER", 30, 24, "arrow_left", "2N.09", ""
    AddSign "EM-7b", "Hurricane Shelter", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "HURRICANE" & vbLf & "SHELTER", 30, 24, "arrow_left", "2N.09", ""
    AddSign "EM-7c", "Fallout Shelter", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "FALLOUT" & vbLf & "SHELTER", 30, 24, "arrow_left", "2N.09", ""
    AddSign "EM-7d", "Chemical Shelter", "MUTCD", "", "Markers & Emergency", "rect", "#FFFFFF", "#111111", "#111111", "", "CHEMICAL" & vbLf & "SHELTER", 30, 24, "arrow_left", "2N.09", ""
    AddSign "PM-THRU", "Pavement Thru Arrow", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 40, 114, "arrow_up", "3B.20", "pavement marking stencil road straight lane arrow"
    AddSign "PM-LEFT", "Pavement Left-Turn Arrow", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 76, 96, "turn_left", "3B.20", "pavement marking stencil road turn lane arrow"
    AddSign "PM-RIGHT", "Pavement Right-Turn Arrow", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 76, 96, "turn_right", "3B.20", "pavement marking stencil road turn lane arrow"
    AddSign "PM-THRU-L", "Pavement Thru / Left Arrow", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 92, 152, "lane_left", "3B.20", "pavement marking stencil road combo arrow"
    AddSign "PM-THRU-R", "Pavement Thru / Right Arrow", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 92, 152, "lane_right", "3B.20", "pavement marking stencil road combo arrow"
    AddSign "PM-LR", "Pavement Left / Right Arrow", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 112, 96, "double_arrow_horiz", "3B.20", "pavement marking stencil road combo arrow"
    AddSign "PM-WRONG", "Pavement Wrong-Way Arrow", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 60, 282, "arrow_down", "3B.20", "pavement marking stencil road wrong way"
    AddSign "PM-DROP-L", "Pavement Lane-Drop Left Arrow", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 76, 120, "curve_left", "3B.20", "pavement marking stencil road lane drop"
    AddSign "PM-DROP-R", "Pavement Lane-Drop Right Arrow", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 76, 120, "curve_right", "3B.20", "pavement marking stencil road lane drop"
    AddSign "PM-BIKE-SYM", "Pavement Bike Lane Symbol", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 48, 72, "bike", "9C.04", "pavement marking stencil road bicycle"
    AddSign "PM-BIKE", "Pavement Word: BIKE", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "BIKE", 48, 72, "", "9C.04", "pavement marking stencil road bicycle"
    AddSign "PM-LANE", "Pavement Word: LANE", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "LANE", 48, 72, "", "3B.20", "pavement marking stencil road "
    AddSign "PM-ONLY", "Pavement Word: ONLY", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "ONLY", 48, 96, "", "3B.20", "pavement marking stencil road "
    AddSign "PM-SCHOOL", "Pavement Word: SCHOOL", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "SCHOOL", 72, 96, "", "7C.03", "pavement marking stencil road "
    AddSign "PM-STOP", "Pavement Word: STOP", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "STOP", 60, 96, "", "3B.20", "pavement marking stencil road "
    AddSign "PM-RXR", "Pavement Railroad Crossing (R X R)", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "R R", 72, 144, "rr", "8B.27", "pavement marking stencil road railroad"
    AddSign "PM-ADA", "Pavement Accessibility Parking", "MUTCD", "", "Pavement Markings", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "", 48, 48, "wheelchair", "3B.20", "pavement marking stencil road handicapped"
    AddSign "PM-YIELD", "Pavement Yield Line Triangles", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 72, 36, "pm_yield", "3B.16", "pavement marking stencil road shark teeth"
    AddSign "PM-HUMP", "Pavement Speed Hump Marking", "MUTCD", "", "Pavement Markings", "rect", "#2B303A", "#FFFFFF", "#4B5563", "", "", 72, 72, "pm_hump", "3B.25", "pavement marking stencil road chevron"
    AddSign "R1-V1", "Proceed When Way Is Clear", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PROCEED WHEN" & vbLf & "WAY IS CLEAR", 48, 18, "", "VWAPM 6G.11aV", "virginia vdot vwapm one lane two way"
    AddSign "R2-V1", "Work Zone $500 Max Fine For Speeding", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#FF6A13", "WORK ZONE" & vbLf & "$500 MAX FINE" & vbLf & "FOR SPEEDING", 48, 30, "", "VWAPM 6G.07a", "virginia vdot vwapm speeding fine"
    AddSign "R3-20L", "Begin Left Turn Lane w/ Arrow", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BEGIN" & vbLf & "LEFT TURN" & vbLf & "LANE", 24, 36, "arrow_left", "VWAPM 6G.10aV", "virginia vdot vwapm "
    AddSign "R3-20R", "Begin Right Turn Lane w/ Arrow", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BEGIN" & vbLf & "RIGHT TURN" & vbLf & "LANE", 24, 36, "arrow_right", "VWAPM 6G.10aV", "virginia vdot vwapm "
    AddSign "R4-9a", "Stay In Lane To Merge Point", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "STAY IN LANE" & vbLf & "TO MERGE" & vbLf & "POINT", 36, 48, "", "VWAPM 6G.07", "virginia vdot vwapm late merge zipper"
    AddSign "R4-V6", "Lane Closed Do Not Pass (Vehicle-Mounted)", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LANE CLOSED" & vbLf & "DO NOT PASS", 84, 36, "", "VWAPM 6H.10", "virginia vdot vwapm shadow vehicle truck mounted"
    AddSign "R5-V1", "Restricted Width Route", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RESTRICTED" & vbLf & "WIDTH ROUTE" & vbLf & "XX FT - XX IN", 66, 36, "", "VWAPM 6G.06aV", "virginia vdot vwapm "
    AddSign "R11-V1", "Ramp Closed", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RAMP" & vbLf & "CLOSED", 48, 30, "", "VWAPM 6G.05", "virginia vdot vwapm "
    AddSign "R11-V2", "Closed - Local Traffic Only", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "CLOSED" & vbLf & "LOCAL TRAFFIC" & vbLf & "ONLY", 60, 30, "", "VWAPM 6G.05", "virginia vdot vwapm "
    AddSign "R12-V1", "Weight Limit (Symbol)", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "WEIGHT" & vbLf & "LIMIT", 36, 42, "truck", "VWAPM 6G.06", "virginia vdot vwapm "
    AddSign "R22-2", "Turn Off 2-Way Radio & Cell Phone", "VDOT VWAPM", "", "VDOT Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TURN OFF" & vbLf & "2-WAY RADIO" & vbLf & "AND CELL PHONE", 42, 36, "", "VWAPM 6G.11", "virginia vdot vwapm blasting"
    AddSign "W1-V1L", "One-Direction Large Arrow (Left)", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "", 96, 48, "arrow_left", "VWAPM 6H.08aV", "virginia vdot vwapm "
    AddSign "W1-V1R", "One-Direction Large Arrow (Right)", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "", 96, 48, "arrow_right", "VWAPM 6H.08aV", "virginia vdot vwapm "
    AddSign "W5-VP1", "Lane Width (Plaque)", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "XX FT" & vbLf & "LANE WIDTH", 48, 18, "", "VWAPM 6H.10", "virginia vdot vwapm "
    AddSign "W8-V4", "Unmarked Pavement Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "UNMARKED" & vbLf & "PAVEMENT" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.29", "virginia vdot vwapm "
    AddSign "W8-V5", "Shoulder Drop Off", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "SHOULDER" & vbLf & "DROP OFF", 48, 48, "", "VWAPM 6H.26", "virginia vdot vwapm "
    AddSign "W9-2a", "Merge Here Take Turns", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "MERGE HERE" & vbLf & "TAKE TURNS", 36, 48, "", "VWAPM 6N.19", "virginia vdot vwapm zipper"
    AddSign "W9-3", "Interior Lane Shift Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "INTERIOR" & vbLf & "LANE SHIFT" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.07", "virginia vdot vwapm "
    AddSign "W9-3c", "Center Lane Closed Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "CENTER LANE" & vbLf & "CLOSED" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.07", "virginia vdot vwapm "
    AddSign "W11-V2", "Construction Entrance", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "CONSTRUCTION" & vbLf & "ENTRANCE", 48, 48, "", "VWAPM 6H.21", "virginia vdot vwapm "
    AddSign "W11-V3", "Watch for Turning Vehicles", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "WATCH FOR" & vbLf & "TURNING" & vbLf & "VEHICLES", 48, 48, "", "VWAPM 6H.21", "virginia vdot vwapm "
    AddSign "W11-V4", "Trucks Entering Highway", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "TRUCKS" & vbLf & "ENTERING" & vbLf & "HIGHWAY", 48, 48, "", "VWAPM 6H.21", "virginia vdot vwapm "
    AddSign "W13-20aP", "Vehicle Speed Feedback (Plaque)", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "YOUR SPEED" & vbLf & "XX MPH", 30, 24, "", "VWAPM 6H.02bV", "virginia vdot vwapm "
    AddSign "W16-VP2", "Every 1/2 Mile (Plaque)", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "EVERY 1/2 MILE", 60, 18, "", "VWAPM 6H.22aV", "virginia vdot vwapm "
    AddSign "W16-VP3", "XX FEET (Plaque)", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "500 FEET", 60, 18, "", "VWAPM 6H.15", "virginia vdot vwapm "
    AddSign "W16-VP4L", "Next Exit Left (Plaque)", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "NEXT EXIT LEFT", 60, 18, "", "VWAPM 6H.22aV", "virginia vdot vwapm "
    AddSign "W16-VP4R", "Next Exit Right (Plaque)", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "NEXT EXIT RIGHT", 60, 18, "", "VWAPM 6H.22aV", "virginia vdot vwapm "
    AddSign "W16-VP5", "Exit Number (Plaque)", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "EXIT XX", 60, 18, "", "VWAPM 6H.22aV", "virginia vdot vwapm "
    AddSign "W20-8(V)", "Slow (Stop/Slow Paddle)", "VDOT VWAPM", "", "VDOT Warning / TTC", "octagon", "#FF6A13", "#111111", "#111111", "", "SLOW", 24, 24, "", "VWAPM 6D.02", "virginia vdot vwapm flagger afad"
    AddSign "W20-V1", "Road Work Ahead - Shoulder Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "ROAD WORK AHEAD" & vbLf & "SHOULDER CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm vehicle mounted shadow"
    AddSign "W20-V2C", "Road Work Ahead - Center Lane Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "ROAD WORK AHEAD" & vbLf & "CENTER LANE CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm vehicle mounted"
    AddSign "W20-V2aL", "Road Work Ahead - Left Lane Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "ROAD WORK AHEAD" & vbLf & "LEFT LANE CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm vehicle mounted"
    AddSign "W20-V2aR", "Road Work Ahead - Right Lane Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "ROAD WORK AHEAD" & vbLf & "RIGHT LANE CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm vehicle mounted"
    AddSign "W20-V3L", "Mowing Ahead - Left Shoulder Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "MOWING AHEAD" & vbLf & "LEFT SHOULDER CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V3R", "Mowing Ahead - Right Shoulder Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "MOWING AHEAD" & vbLf & "RIGHT SHOULDER CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V4L", "Mowing Ahead - Left Lane Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "MOWING AHEAD" & vbLf & "LEFT LANE CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V4R", "Mowing Ahead - Right Lane Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "MOWING AHEAD" & vbLf & "RIGHT LANE CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V5L", "Line Painting Ahead - Left Lane Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "LINE PAINTING AHEAD" & vbLf & "LEFT LANE CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V5R", "Line Painting Ahead - Right Lane Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "LINE PAINTING AHEAD" & vbLf & "RIGHT LANE CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V6R", "Spraying Ahead - Right Shoulder Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "SPRAYING AHEAD" & vbLf & "RIGHT SHOULDER CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V7R", "Spraying Ahead - Right Lane Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "SPRAYING AHEAD" & vbLf & "RIGHT LANE CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V8R", "Pre-Storm Treatment - Right Lane Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "PRE-STORM TREATMENT" & vbLf & "RIGHT LANE CLOSED", 84, 36, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V9", "Pre-Storm Treatment", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "PRE-STORM" & vbLf & "TREATMENT", 48, 18, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V10", "Keep Back 100 FT", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "KEEP BACK" & vbLf & "100 FT", 18, 18, "", "VWAPM 6H.11", "virginia vdot vwapm "
    AddSign "W20-V11", "Road Closed High Water", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "ROAD CLOSED" & vbLf & "HIGH WATER", 48, 48, "", "VWAPM 6H.05", "virginia vdot vwapm "
    AddSign "W20-V12", "Ramp Closed Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "RAMP" & vbLf & "CLOSED" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.05", "virginia vdot vwapm "
End Sub

Private Sub InitCatalogPart6()
    AddSign "W20-V13L", "Left Turn Lane Closed Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "LEFT TURN" & vbLf & "LANE CLOSED" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.07", "virginia vdot vwapm "
    AddSign "W20-V13R", "Right Turn Lane Closed Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "RIGHT TURN" & vbLf & "LANE CLOSED" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.07", "virginia vdot vwapm "
    AddSign "W20-V15", "Median Crossover Closed Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "MEDIAN" & vbLf & "CROSSOVER" & vbLf & "CLOSED AHEAD", 48, 48, "", "VWAPM 6H.07", "virginia vdot vwapm "
    AddSign "W20-V16", "Median Crossover Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "MEDIAN" & vbLf & "CROSSOVER" & vbLf & "CLOSED", 48, 48, "", "VWAPM 6H.07", "virginia vdot vwapm "
    AddSign "W20-V25", "Emergency Scene Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#E066A6", "#111111", "#111111", "", "EMERGENCY" & vbLf & "SCENE" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6O.01", "virginia vdot vwapm incident management pink"
    AddSign "W20-V26", "Rumble Strips Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "RUMBLE" & vbLf & "STRIPS" & vbLf & "AHEAD", 48, 48, "", "VWAPM TTC-23A", "virginia vdot vwapm "
    AddSign "W20-V27", "Emergency Work Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "EMERGENCY" & vbLf & "WORK" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.03", "virginia vdot vwapm "
    AddSign "W20-V28", "Rumble Strips with Arrow", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "RUMBLE" & vbLf & "STRIPS", 48, 48, "arrow_right", "VWAPM TTC-16", "virginia vdot vwapm "
    AddSign "W20-V29", "Wet Paint Ahead - Stay Off Lines", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "WET PAINT AHEAD" & vbLf & "STAY OFF LINES", 84, 36, "", "VWAPM TTC-11", "virginia vdot vwapm "
    AddSign "W21-V1", "Watch for Slow Moving Vehicles", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "WATCH FOR" & vbLf & "SLOW MOVING" & vbLf & "VEHICLES", 48, 48, "", "VWAPM 6H.22", "virginia vdot vwapm "
    AddSign "W21-V2", "Road Work Next 2 Miles", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "ROAD WORK" & vbLf & "NEXT" & vbLf & "2 MILES", 48, 48, "", "VWAPM 6H.03", "virginia vdot vwapm "
    AddSign "W21-V3", "Mowing Next 2 Miles", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "MOWING" & vbLf & "NEXT" & vbLf & "2 MILES", 48, 48, "", "VWAPM 6H.03aV", "virginia vdot vwapm "
    AddSign "W21-V4", "Line Painting Next 5 Miles", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "LINE PAINTING" & vbLf & "NEXT" & vbLf & "5 MILES", 48, 48, "", "VWAPM 6H.03aV", "virginia vdot vwapm "
    AddSign "W21-V5", "Spraying Next 5 Miles", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "SPRAYING" & vbLf & "NEXT" & vbLf & "5 MILES", 48, 48, "", "VWAPM 6H.03aV", "virginia vdot vwapm "
    AddSign "W21-V6", "Cleanup Crew Working", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "CLEANUP" & vbLf & "CREW" & vbLf & "WORKING", 48, 48, "", "VWAPM Table 6H-1", "virginia vdot vwapm "
    AddSign "W21-V7", "Litter Pick Up", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "LITTER" & vbLf & "PICK UP", 48, 48, "", "VWAPM 6H.01", "virginia vdot vwapm "
    AddSign "W21-V8", "Survey Crew Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "SURVEY" & vbLf & "CREW" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.23", "virginia vdot vwapm "
    AddSign "W21-V9L", "All Traffic Merge Left", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "ALL TRAFFIC" & vbLf & "MERGE" & vbLf & "LEFT", 48, 48, "", "VWAPM TTC-45", "virginia vdot vwapm "
    AddSign "W21-V9R", "All Traffic Merge Right", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "ALL TRAFFIC" & vbLf & "MERGE" & vbLf & "RIGHT", 48, 48, "", "VWAPM TTC-45", "virginia vdot vwapm "
    AddSign "W21-V10", "Slow", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "SLOW", 48, 48, "", "VWAPM 6H.15", "virginia vdot vwapm "
    AddSign "W21-V11", "Both Shoulders Closed", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "BOTH" & vbLf & "SHOULDERS" & vbLf & "CLOSED", 48, 48, "", "VWAPM 6H.22", "virginia vdot vwapm "
    AddSign "W21-V12", "Both Shoulders Closed Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "BOTH" & vbLf & "SHOULDERS" & vbLf & "CLOSED AHEAD", 48, 48, "", "VWAPM 6H.22", "virginia vdot vwapm "
    AddSign "W21-V13", "Pull-Off Area", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "PULL-OFF" & vbLf & "AREA", 48, 48, "", "VWAPM 6H.22aV", "virginia vdot vwapm "
    AddSign "W21-V14L", "Left Pull-Off Area", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "LEFT" & vbLf & "PULL-OFF" & vbLf & "AREA", 48, 48, "", "VWAPM 6H.22aV", "virginia vdot vwapm "
    AddSign "W21-V14R", "Right Pull-Off Area", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "RIGHT" & vbLf & "PULL-OFF" & vbLf & "AREA", 48, 48, "", "VWAPM 6H.22aV", "virginia vdot vwapm "
    AddSign "W21-V15", "No Pull-Off Area", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "NO" & vbLf & "PULL-OFF" & vbLf & "AREA", 48, 48, "", "VWAPM 6H.22aV", "virginia vdot vwapm "
    AddSign "W21-V16", "Ramp Work Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "RAMP" & vbLf & "WORK" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.09", "virginia vdot vwapm "
    AddSign "W21-V17", "Signal Work Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "SIGNAL" & vbLf & "WORK" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.09aV", "virginia vdot vwapm "
    AddSign "W21-V18", "Line Painting Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "LINE" & vbLf & "PAINTING" & vbLf & "AHEAD", 48, 48, "", "VWAPM Table 6H-1", "virginia vdot vwapm "
    AddSign "W21-V19", "Road Patching Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "ROAD" & vbLf & "PATCHING" & vbLf & "AHEAD", 48, 48, "", "VWAPM TTC-65", "virginia vdot vwapm "
    AddSign "W21-V20", "Road Patching Next X Miles", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "ROAD PATCHING" & vbLf & "NEXT X MILES", 48, 48, "", "VWAPM TTC-65", "virginia vdot vwapm "
    AddSign "W21-V25", "Bridge Inspection Ahead", "VDOT VWAPM", "", "VDOT Warning / TTC", "diamond", "#FF6A13", "#111111", "#111111", "", "BRIDGE" & vbLf & "INSPECTION" & vbLf & "AHEAD", 48, 48, "", "VWAPM 6H.23", "virginia vdot vwapm "
    AddSign "G20-V1a", "Work Vehicle Frequent Turns", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "WORK VEHICLE" & vbLf & "FREQUENT TURNS", 48, 18, "", "VWAPM 6H.37aV", "virginia vdot vwapm "
    AddSign "G20-V2", "End Mowing", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "END" & vbLf & "MOWING", 48, 24, "", "VWAPM 6H.36", "virginia vdot vwapm "
    AddSign "G20-V3", "End Survey", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "END" & vbLf & "SURVEY", 48, 24, "", "VWAPM 6H.36", "virginia vdot vwapm "
    AddSign "G20-V4", "Caution Frequent Stops", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "CAUTION" & vbLf & "FREQUENT STOPS", 48, 24, "", "VWAPM 6H.37bV", "virginia vdot vwapm "
    AddSign "G20-VP1", "XX Miles Ahead (Plaque)", "VDOT VWAPM", "", "VDOT Warning / TTC", "rect", "#FF6A13", "#111111", "#111111", "", "XX MILES AHEAD", 66, 18, "", "VWAPM 6G.06", "virginia vdot vwapm "
    AddSign "E5-V1", "Exit (TTC)", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "EXIT", 48, 48, "arrow_diag_up", "VWAPM 6H.12", "virginia vdot vwapm "
    AddSign "E5-V2", "Pull-Off Area Entrance", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "PULL-OFF" & vbLf & "AREA", 48, 48, "arrow_right", "VWAPM 6H.22aV", "virginia vdot vwapm "
    AddSign "E5-V3", "Turn Lane Open", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "TURN LANE" & vbLf & "OPEN", 48, 36, "", "VWAPM 6H.12", "virginia vdot vwapm "
    AddSign "E5-V4", "Turn Lane Closed", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "TURN LANE" & vbLf & "CLOSED", 48, 36, "", "VWAPM 6H.12", "virginia vdot vwapm "
    AddSign "E5-V5", "Turn Lane with Arrow", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "TURN" & vbLf & "LANE", 48, 48, "arrow_right", "VWAPM 6H.13", "virginia vdot vwapm "
    AddSign "M4-V1", "Detour - Up Arrow", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "DETOUR", 30, 24, "arrow_up", "VWAPM 6I.02", "virginia vdot vwapm "
    AddSign "M4-V2", "Detour - 45 Deg Arrow", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "DETOUR", 30, 24, "arrow_diag_up", "VWAPM 6I.02", "virginia vdot vwapm "
    AddSign "M4-V3", "Detour - Advance Turn 90 Deg", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "DETOUR", 30, 24, "turn_right", "VWAPM 6I.02", "virginia vdot vwapm "
    AddSign "M4-V4", "Detour - Advance Turn Diagonal", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "DETOUR", 30, 24, "arrow_adv_diag", "VWAPM 6I.02", "virginia vdot vwapm "
    AddSign "M4-V6a", "TTC Business Entrance (1 Line)", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "BUSINESS ENTRANCE", 48, 24, "arrow_right", "VWAPM 6I.02aV", "virginia vdot vwapm "
    AddSign "M4-V6b", "TTC Business Entrance (2 Lines)", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#003DA5", "#FFFFFF", "#FFFFFF", "", "BUSINESS" & vbLf & "ENTRANCE", 48, 30, "arrow_right", "VWAPM 6I.02aV", "virginia vdot vwapm "
    AddSign "M4-V7b", "Bike Detour", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "BIKE" & vbLf & "DETOUR", 48, 36, "", "VWAPM 6I.02", "virginia vdot vwapm "
    AddSign "M4-V9c", "Bike Diversion w/ Arrow", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "BIKE", 48, 36, "arrow_right", "VWAPM 6I.02", "virginia vdot vwapm "
    AddSign "M4-VP1a", "Street Name Plaque (1 Line)", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "MAIN ST", 36, 15, "", "VWAPM 6I.02", "virginia vdot vwapm "
    AddSign "M4-VP1b", "Street Name Plaque (2 Lines)", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "BROAD" & vbLf & "STREET", 36, 24, "", "VWAPM 6I.02", "virginia vdot vwapm "
    AddSign "M5-1(V)", "Advance Turn Arrow (Plaque)", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "", 21, 15, "turn_right", "VWAPM 6I.02", "virginia vdot vwapm "
    AddSign "M6-1(V)", "Direction Arrow (Plaque)", "VDOT VWAPM", "", "VDOT Guide & Detour", "rect", "#FF6A13", "#111111", "#111111", "", "", 21, 15, "arrow_right", "VWAPM 6I.02", "virginia vdot vwapm "

    ' --- Virginia Highways: Primary (Mainline) Interstates (6) ---
    AddSign "I-64", "Interstate 64 (WV Line to Bowers Hill / Chesapeake)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "64", 24, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate mainline east west covington charlottesville richmond hampton roads chesapeake m1-1"
    AddSign "I-66", "Interstate 66 (I-81 Middletown to Washington D.C.)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "66", 24, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate mainline east west northern virginia arlington strasburg middletown m1-1"
    AddSign "I-77", "Interstate 77 (NC Line to WV Line / Bland County)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "77", 24, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate mainline north south southwest carroll bland wytheville big walker tunnel m1-1"
    AddSign "I-81", "Interstate 81 (Bristol TN Line to Frederick WV Line)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "81", 24, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate mainline north south shenandoah valley bristol roanoke staunton harrisonburg winchester m1-1"
    AddSign "I-85", "Interstate 85 (NC Line near Bracey to Petersburg)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "85", 24, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate mainline north south southside bracey petersburg richmond m1-1"
    AddSign "I-95", "Interstate 95 (NC Line Emporia to Woodrow Wilson Bridge)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "95", 24, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate mainline north south emporia petersburg richmond fredericksburg alexandria northern virginia m1-1"

    ' --- Virginia Highways: Auxiliary (3-Digit Loop & Spur) Interstates (10) ---
    AddSign "I-195", "Interstate 195 (Downtown Expressway to Bryan Park, Richmond)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "195", 30, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate auxiliary spur richmond downtown expressway bryan park m1-1"
    AddSign "I-264", "Interstate 264 (Bowers Hill to Virginia Beach Oceanfront)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "264", 30, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate auxiliary hampton roads chesapeake portsmouth norfolk virginia beach m1-1"
    AddSign "I-295", "Interstate 295 (Richmond-Petersburg Eastern Bypass)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "295", 30, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate auxiliary bypass loop richmond petersburg short pump m1-1"
    AddSign "I-381", "Interstate 381 (Commonwealth Ave Spur, Bristol)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "381", 30, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate auxiliary spur bristol commonwealth ave m1-1"
    AddSign "I-395", "Interstate 395 (Shirley Highway, Springfield to D.C.)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "395", 30, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate auxiliary spur shirley highway northern virginia springfield alexandria arlington m1-1"
    AddSign "I-464", "Interstate 464 (Chesapeake to Downtown Norfolk Connector)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "464", 30, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate auxiliary connector hampton roads chesapeake norfolk portsmouth m1-1"
    AddSign "I-495", "Interstate 495 (Capital Beltway, Northern Virginia)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "495", 30, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate auxiliary loop capital beltway northern virginia mclean alexandria springfield m1-1"
    AddSign "I-564", "Interstate 564 (Naval Station Norfolk Spur)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "564", 30, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate auxiliary spur hampton roads naval station norfolk m1-1"
    AddSign "I-581", "Interstate 581 (Downtown Roanoke Spur)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "581", 30, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate auxiliary spur roanoke us 220 elm ave m1-1"
    AddSign "I-664", "Interstate 664 (Hampton Roads Beltway / Monitor-Merrimac)", "VDOT VWAPM", "", "Virginia Interstate", "shield", "#003DA5", "#FFFFFF", "#FFFFFF", "#C8102E", "664", 30, 24, "interstate", "MUTCD 2D.11 / VDOT", "virginia highway interstate auxiliary loop hampton roads beltway chesapeake hampton monitor merrimac m1-1"

    ' --- US Routes in Virginia: Primary (1- & 2-Digit) U.S. Routes (17) ---
    AddSign "US 1", "U.S. Route 1 (NC Line Palmer Springs to D.C. 14th St Bridge)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "1", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary north south south hill petersburg richmond fredericksburg alexandria arlington m1-4"
    AddSign "US 11", "U.S. Route 11 (Bristol to WV Line / Shenandoah Valley)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "11", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary north south bristol roanoke lexington staunton winchester shenandoah valley m1-4"
    AddSign "US 11E", "U.S. Route 11E (Bristol TN Line / Commonwealth Ave)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "11E", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary east split bristol commonwealth ave m1-4"
    AddSign "US 11W", "U.S. Route 11W (Bristol TN Line / Euclid Ave)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "11W", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary west split bristol euclid ave m1-4"
    AddSign "US 13", "U.S. Route 13 (NC Line Suffolk to MD Line Eastern Shore)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "13", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary north south suffolk hampton roads chesapeake bay bridge tunnel eastern shore m1-4"
    AddSign "US 15", "U.S. Route 15 (NC Line Clarksville to MD Point of Rocks)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "15", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary north south piedmont clarksville farmville culpeper warrenton leesburg m1-4"
    AddSign "US 17", "U.S. Route 17 (NC Line Chesapeake to Winchester)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "17", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary north south chesapeake hampton roads gloucester tappahannock fredericksburg warrenton winchester m1-4"
    AddSign "US 19", "U.S. Route 19 (Bristol TN Line to Bluefield WV Line)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "19", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary north south southwest bristol abingdon lebanon tazewell bluefield m1-4"
    AddSign "US 21", "U.S. Route 21 (NC Line Grayson County to Wytheville)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "21", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary north south blue ridge grayson independence speedwell wytheville m1-4"
    AddSign "US 23", "U.S. Route 23 (Weber City TN Line to Pound Gap KY Line)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "23", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary north south southwest weber city gate city duffield norton wise pound m1-4"
    AddSign "US 29", "U.S. Route 29 (NC Line Danville to D.C. Key Bridge)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "29", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary north south piedmont danville lynchburg charlottesville culpeper warrenton northern virginia rosslyn m1-4"
    AddSign "US 33", "U.S. Route 33 (WV Line Shenandoah Mtn to Richmond)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "33", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary east west harrisonburg swift run gap skyline drive stanardsville louisa richmond m1-4"
    AddSign "US 48", "U.S. Route 48 (Corridor H: WV Line to I-81 Strasburg)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "48", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary east west corridor h strasburg shenandoah valley m1-4"
    AddSign "US 50", "U.S. Route 50 (WV Line Gore to D.C. Roosevelt Bridge)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "50", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary east west gore winchester middleburg fairfax falls church arlington m1-4"
    AddSign "US 52", "U.S. Route 52 (NC Line Cana to WV East River Mtn)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "52", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary north south cana hillsville wytheville bland bluefield m1-4"
    AddSign "US 58", "U.S. Route 58 (Cumberland Gap to Virginia Beach)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "58", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary east west longest highway cumberland gap bristol galax martinsville danville south hill emporia suffolk norfolk virginia beach m1-4"
    AddSign "US 60", "U.S. Route 60 (WV Line Callaghan to Virginia Beach)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "60", 24, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia primary east west covington lexington amherst richmond williamsburg newport news norfolk rudee inlet m1-4"

    ' --- US Routes in Virginia: Auxiliary (3-Digit) U.S. Routes (13) ---
    AddSign "US 211", "U.S. Route 211 (New Market to Warrenton / Luray)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "211", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary new market massanutten thornton gap shenandoah luray sperryville warrenton m1-4"
    AddSign "US 219", "U.S. Route 219 (Rich Creek to WV Line / Giles County)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "219", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary rich creek giles county new river peterstown m1-4"
    AddSign "US 220", "U.S. Route 220 (NC Line Ridgeway to WV Line Monterey)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "220", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary ridgeway martinsville roanoke clifton forge warm springs monterey highland m1-4"
    AddSign "US 221", "U.S. Route 221 (NC Line Independence to Lynchburg)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "221", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary independence hillsville floyd roanoke bedford lynchburg m1-4"
    AddSign "US 250", "U.S. Route 250 (WV Line Monterey Mtn to Richmond)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "250", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary monterey staunton waynesboro rockfish gap charlottesville richmond m1-4"
    AddSign "US 258", "U.S. Route 258 (NC Line Franklin to Fort Monroe Hampton)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "258", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary franklin smithfield james river bridge newport news hampton fort monroe m1-4"
    AddSign "US 301", "U.S. Route 301 (NC Line Emporia to MD Nice Bridge)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "301", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary emporia petersburg richmond bowling green dahlgren m1-4"
    AddSign "US 340", "U.S. Route 340 (Greenville to WV Line / Page Valley)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "340", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary greenville waynesboro luray front royal berryville page valley harpers ferry m1-4"
    AddSign "US 360", "U.S. Route 360 (Danville to Reedville / Northern Neck)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "360", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary danville south boston burkeville richmond mechanicsville tappahannock reedville northern neck m1-4"
    AddSign "US 421", "U.S. Route 421 (Bristol TN Line to Pennington Gap KY)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "421", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary southwest bristol gate city weber city duffield pennington gap st charles m1-4"
    AddSign "US 460", "U.S. Route 460 (KY/WV Line to Norfolk)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "460", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary breaks park bluefield glen lyn blacksburg roanoke lynchburg farmville petersburg suffolk norfolk m1-4"
    AddSign "US 501", "U.S. Route 501 (NC Line South Boston to Buena Vista)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "501", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary south boston brookneal lynchburg glasgow james river buena vista m1-4"
    AddSign "US 522", "U.S. Route 522 (Powhatan to WV Line Cross Junction)", "VDOT VWAPM", "", "US Routes in Virginia", "shield", "#FFFFFF", "#111111", "#111111", "", "522", 30, 24, "us_route", "MUTCD 2D.11 / VDOT", "us route virginia auxiliary powhatan goochland culpeper front royal winchester cross junction m1-4"
End Sub

Public Function FindSignIndexByCode(ByVal code As String) As Long
    Dim i As Long
    Dim target As String, targetSp As String
    EnsureCatalogLoaded
    target = UCase$(Trim$(code))
    targetSp = Replace$(target, "_", " ")
    For i = 1 To gCatalogCount
        Dim cU As String
        cU = UCase$(gCatalog(i).Code)
        If cU = target Or cU = targetSp Or Replace$(cU, " ", "_") = target Then
            FindSignIndexByCode = i
            Exit Function
        End If
    Next i
    FindSignIndexByCode = 0
End Function

Public Function GetCategoriesList() As Variant
    GetCategoriesList = Array("All", "Regulatory", "Warning", "Temporary Traffic Control", "School Area", "Guide & Services", "Recreational", "Markers & Emergency", "Pavement Markings", "VDOT Regulatory", "VDOT Warning / TTC", "VDOT Guide & Detour", "Virginia Interstate", "US Routes in Virginia")
End Function

Public Sub GetMutcdSignSizes(ByRef s As SignDef, _
                             ByRef convW As Double, ByRef convH As Double, _
                             ByRef minW As Double, ByRef minH As Double, _
                             ByRef overW As Double, ByRef overH As Double, _
                             Optional ByRef tableRef As String = "")
    ' MUTCD 11th Edition Sign Size Reference (Conventional Road / Minimum / Oversized)
    ' Tables 2B-1, 2C-1, 2D-1, 2H-1, 2I-1, 2M-1, 2N-1, 6G-1, 7B-1, 8B-1, 9B-1, Ch. 3B
    convW = s.WidthIn
    convH = s.HeightIn
    minW = convW: minH = convH
    overW = convW: overH = convH
    tableRef = "MUTCD"

    ' --- FHWA SHS 2012 Supplement exact sizes (shs_2004_2012_sup.pdf) ---

    Select Case UCase$(Trim$(s.Code))

        Case "D5-1": convW = 78: convH = 36: minW = 78: minH = 36: overW = 132: overH = 60: tableRef = "SHS 2012 Sup": Exit Sub

        Case "D9-11BP": convW = 24: convH = 18: minW = 24: minH = 18: overW = 30: overH = 24: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R2-6P": convW = 36: convH = 24: minW = 24: minH = 18: overW = 48: overH = 36: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R2-6AP": convW = 36: convH = 24: minW = 24: minH = 18: overW = 48: overH = 36: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R2-10": convW = 36: convH = 48: minW = 24: minH = 30: overW = 48: overH = 60: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R2-11": convW = 36: convH = 48: minW = 24: minH = 30: overW = 48: overH = 60: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R2-12": convW = 36: convH = 54: minW = 24: minH = 36: overW = 36: overH = 54: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R10-14B": convW = 24: convH = 36: minW = 24: minH = 36: overW = 36: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R10-18": convW = 36: convH = 24: minW = 36: minH = 24: overW = 54: overH = 36: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R10-19P": convW = 24: convH = 12: minW = 24: minH = 12: overW = 48: overH = 24: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R13-1": convW = 72: convH = 54: minW = 72: minH = 54: overW = 120: overH = 90: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R16-4": convW = 54: convH = 24: minW = 54: minH = 24: overW = 120: overH = 54: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R16-7": convW = 60: convH = 18: minW = 60: minH = 18: overW = 132: overH = 36: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R16-8": convW = 42: convH = 18: minW = 42: minH = 18: overW = 78: overH = 36: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R16-9": convW = 42: convH = 18: minW = 42: minH = 18: overW = 78: overH = 36: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R16-10": convW = 60: convH = 18: minW = 60: minH = 18: overW = 120: overH = 36: tableRef = "SHS 2012 Sup": Exit Sub

        Case "R16-11": convW = 60: convH = 18: minW = 60: minH = 18: overW = 120: overH = 36: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W8-4": convW = 30: convH = 30: minW = 24: minH = 24: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W8-12": convW = 36: convH = 36: minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W8-15": convW = 30: convH = 30: minW = 24: minH = 24: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W8-17": convW = 30: convH = 30: minW = 24: minH = 24: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W8-24": convW = 36: convH = 36: minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W16-9P": convW = 24: convH = 12: minW = 24: minH = 12: overW = 48: overH = 36: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W20-2": convW = 36: convH = 36: minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W20-3": convW = 36: convH = 36: minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W20-4": convW = 36: convH = 36: minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W20-5A": convW = 36: convH = 36: minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W20-5L": convW = 36: convH = 36: minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W20-5R": convW = 36: convH = 36: minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W20-7": convW = 36: convH = 36: minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W22-1": convW = 36: convH = 36: minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "SHS 2012 Sup": Exit Sub

        Case "W22-3": convW = 36: convH = 30: minW = 36: minH = 30: overW = 42: overH = 36: tableRef = "SHS 2012 Sup": Exit Sub

    End Select



    Select Case UCase$(Trim$(s.Code))
        ' --- Table 2B-1: Regulatory Signs and Plaques ---
        Case "R1-1":      minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R1-2":      minW = 30: minH = 30: overW = 60: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R1-3P":     minW = 18: minH = 6:  overW = 30: overH = 12: tableRef = "SHS Page 1-5": Exit Sub
        Case "R1-7", "R1-8": minW = 24: minH = 30: overW = 36: overH = 48: tableRef = "Table 6G-1": Exit Sub
        Case "R2-1 (25)", "R2-1 (35)": minW = 18: minH = 24: overW = 48: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R2-1 (45)", "R2-1 (55)": minW = 24: minH = 30: overW = 48: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R2-1 (65)": minW = 36: minH = 48: overW = 48: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R2-6P":     minW = 24: minH = 24: overW = 48: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R2-6AP":    minW = 24: minH = 18: overW = 60: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R2-10", "R2-11": minW = 24: minH = 30: overW = 48: overH = 64: tableRef = "Table 2B-1": Exit Sub
        Case "R2-12":     minW = 24: minH = 30: overW = 48: overH = 60: tableRef = "Table 6G-1": Exit Sub
        Case "R3-1", "R3-2", "R3-4": minW = 24: minH = 24: overW = 48: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R3-5L", "R3-5R": minW = 30: minH = 36: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R3-7L", "R3-7R": minW = 30: minH = 30: overW = 36: overH = 36: tableRef = "Table 2B-1": Exit Sub
        Case "R3-7BP":    minW = 18: minH = 9:  overW = 30: overH = 15: tableRef = "Table 2B-1": Exit Sub
        Case "R3-8XA":    minW = 30: minH = 24: overW = 48: overH = 36: tableRef = "Table 2B-1": Exit Sub
        Case "R3-33A":    minW = 36: minH = 30: overW = 60: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R3-44B":    minW = 78: minH = 48: overW = 120: overH = 72: tableRef = "Table 2B-1": Exit Sub
        Case "R3-51", "R3-51D", "R3-51E": minW = 36: minH = 48: overW = 60: overH = 72: tableRef = "Table 2B-1": Exit Sub
        Case "R3-51AP":   minW = 36: minH = 12: overW = 60: overH = 18: tableRef = "Table 2B-1": Exit Sub
        Case "R3-51BP", "R3-51CP": minW = 36: minH = 18: overW = 60: overH = 24: tableRef = "Table 2B-1": Exit Sub
        Case "R3-52":     minW = 36: minH = 36: overW = 60: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R3-52A":    minW = 48: minH = 36: overW = 72: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R4-1", "R4-2", "R4-7", "R4-9": minW = 24: minH = 30: overW = 48: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R4-19":     minW = 24: minH = 30: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R4-20", "R4-21": minW = 18: minH = 24: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R5-1":      minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R5-1A":     minW = 30: minH = 18: overW = 42: overH = 30: tableRef = "Table 2B-1": Exit Sub
        Case "R5-2":      minW = 24: minH = 24: overW = 48: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R5-2B", "R5-12": minW = 24: minH = 30: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R6-1L", "R6-1R": minW = 36: minH = 12: overW = 54: overH = 18: tableRef = "Table 2B-1": Exit Sub
        Case "R6-2":      minW = 24: minH = 30: overW = 48: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R7-1", "R7-111", "R7-111A", "R7-111B": minW = 12: minH = 18: overW = 18: overH = 24: tableRef = "Table 2B-1": Exit Sub
        Case "R7-112P":   minW = 12: minH = 9:  overW = 18: overH = 12: tableRef = "Table 2B-1": Exit Sub
        Case "R8-3":      minW = 18: minH = 24: overW = 48: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R8-4", "R8-7": minW = 30: minH = 24: overW = 48: overH = 36: tableRef = "Table 2B-1": Exit Sub
        Case "R8-5", "R8-6": minW = 18: minH = 24: overW = 48: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R8-8":      minW = 24: minH = 30: overW = 48: overH = 60: tableRef = "Table 8B-1": Exit Sub
        Case "R8-9":      minW = 18: minH = 18: overW = 48: overH = 48: tableRef = "Table 8B-1": Exit Sub
        Case "R9-8":      minW = 36: minH = 18: overW = 36: overH = 18: tableRef = "Table 6G-1": Exit Sub
        Case "R9-9":      minW = 24: minH = 12: overW = 30: overH = 18: tableRef = "Table 6G-1": Exit Sub
        Case "R9-10", "R9-11A": minW = 24: minH = 12: overW = 48: overH = 24: tableRef = "Table 6G-1": Exit Sub
        Case "R9-12":     minW = 24: minH = 12: overW = 36: overH = 18: tableRef = "Table 6G-1": Exit Sub
        Case "R9-11":     minW = 24: minH = 12: overW = 48: overH = 36: tableRef = "Table 6G-1": Exit Sub
        Case "R9-20":     minW = 24: minH = 24: overW = 36: overH = 36: tableRef = "Table 9B-1": Exit Sub
        Case "R9-21":     minW = 24: minH = 30: overW = 36: overH = 48: tableRef = "Table 9B-1": Exit Sub
        Case "R10-11":    minW = 18: minH = 24: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R10-6", "R10-7", "R10-10L", "R10-10R", "R10-11A", "R10-12", "R10-12B", "R10-14B", "R10-23A":
            minW = 24: minH = 30: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R10-13":    minW = 36: minH = 24: overW = 48: overH = 36: tableRef = "Table 2B-1": Exit Sub
        Case "R10-14":    minW = 24: minH = 36: overW = 48: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R10-14A":   minW = 24: minH = 24: overW = 48: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R10-15L", "R10-15R": minW = 24: minH = 30: overW = 36: overH = 42: tableRef = "Table 2B-1": Exit Sub
        Case "R10-17A":   minW = 30: minH = 36: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R10-18":    minW = 24: minH = 12: overW = 72: overH = 36: tableRef = "Table 2B-1": Exit Sub
        Case "R10-19P":   minW = 24: minH = 18: overW = 48: overH = 36: tableRef = "Table 2B-1": Exit Sub
        Case "R11-2":     minW = 36: minH = 24: overW = 60: overH = 36: tableRef = "Table 2B-1": Exit Sub
        Case "R11-3A", "R11-3B", "R11-4": minW = 48: minH = 24: overW = 72: overH = 36: tableRef = "Table 2B-1": Exit Sub
        Case "R12-1":     minW = 24: minH = 30: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R12-2":     minW = 24: minH = 30: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R12-3":     minW = 24: minH = 36: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R12-5":     minW = 24: minH = 36: overW = 48: overH = 60: tableRef = "Table 2B-1": Exit Sub
        Case "R12-4":     minW = 36: minH = 24: overW = 48: overH = 36: tableRef = "Table 2B-1": Exit Sub
        Case "R13-1":     minW = 72: minH = 48: overW = 120: overH = 84: tableRef = "Table 2B-1": Exit Sub
        Case "R14-1":     minW = 24: minH = 18: overW = 36: overH = 24: tableRef = "Table 2B-1": Exit Sub
        Case "R14-2", "R14-3", "R14-4", "R14-5": minW = 24: minH = 24: overW = 42: overH = 42: tableRef = "Table 2B-1": Exit Sub
        Case "R15-1":     minW = 48: minH = 48: overW = 48: overH = 48: tableRef = "Table 8B-1": Exit Sub
        Case "R15-2":     minW = 27: minH = 18: overW = 27: overH = 18: tableRef = "Table 8B-1": Exit Sub
        Case "R15-3P":    minW = 24: minH = 12: overW = 36: overH = 18: tableRef = "Table 8B-1": Exit Sub
        Case "R15-4A", "R15-4B", "R15-4C", "R15-6A": minW = 24: minH = 30: overW = 36: overH = 48: tableRef = "Table 8B-1": Exit Sub
        Case "R15-8":     minW = 36: minH = 18: overW = 48: overH = 24: tableRef = "Table 8B-1": Exit Sub
        Case "R16-4":     minW = 24: minH = 18: overW = 48: overH = 36: tableRef = "Table 2B-1": Exit Sub
        Case "R16-5", "R16-6": minW = 24: minH = 30: overW = 36: overH = 48: tableRef = "Table 2B-1": Exit Sub
        Case "R16-7", "R16-8", "R16-9", "R16-10", "R16-11": minW = 36: minH = 18: overW = 60: overH = 30: tableRef = "Table 2B-1": Exit Sub
        Case "R16-15", "R16-15A": minW = 24: minH = 30: overW = 48: overH = 60: tableRef = "Table 2B-1": Exit Sub
        ' --- Table 2C-1 / 6G-1 Rectangular Warning & TTC ---
        Case "W1-6", "W1-7": minW = 36: minH = 18: overW = 60: overH = 30: tableRef = "Table 2C-1": Exit Sub
        Case "W1-8":      minW = 12: minH = 18: overW = 36: overH = 48: tableRef = "Table 2C-1": Exit Sub
        Case "W13-1P":    minW = 18: minH = 18: overW = 30: overH = 30: tableRef = "Table 2C-1": Exit Sub
        Case "W13-20AP (MUTCD)": minW = 18: minH = 18: overW = 36: overH = 36: tableRef = "Table 2C-1": Exit Sub
        Case "G20-1", "G20-4": minW = 36: minH = 18: overW = 48: overH = 24: tableRef = "Table 6G-1": Exit Sub
        Case "G20-5AP":   minW = 24: minH = 18: overW = 48: overH = 36: tableRef = "Table 6G-1": Exit Sub
        Case "M4-8P":     minW = 24: minH = 12: overW = 30: overH = 15: tableRef = "Table 6G-1": Exit Sub
        Case "M4-8A":     minW = 24: minH = 18: overW = 36: overH = 24: tableRef = "Table 6G-1": Exit Sub
        Case "M4-9L", "M4-9R": minW = 30: minH = 24: overW = 48: overH = 36: tableRef = "Table 6G-1": Exit Sub
        Case "M4-10L", "M4-10R": minW = 36: minH = 12: overW = 60: overH = 24: tableRef = "Table 6G-1": Exit Sub
        ' --- Table 7B-1: School Area ---
        Case "S1-1", "S3-1", "S4-5": minW = 30: minH = 30: overW = 48: overH = 48: tableRef = "Table 7B-1": Exit Sub
        Case "S4-3P":     minW = 24: minH = 8:  overW = 36: overH = 12: tableRef = "Table 7B-1": Exit Sub
        Case "S5-1":      minW = 24: minH = 48: overW = 36: overH = 72: tableRef = "Table 7B-1": Exit Sub
        Case "S5-2":      minW = 24: minH = 30: overW = 36: overH = 48: tableRef = "Table 7B-1": Exit Sub
        Case "W16-7P", "W16-9P": minW = 24: minH = 12: overW = 36: overH = 18: tableRef = "Table 7B-1": Exit Sub
        ' --- Table 2D-1 / 2I-1 / 9B-1: Guide & Services ---
        Case "D1-1":      minW = 48: minH = 12: overW = 96: overH = 24: tableRef = "Table 2D-1": Exit Sub
        Case "D3-1":      minW = 24: minH = 6:  overW = 48: overH = 12: tableRef = "Table 2D-1": Exit Sub
        Case "D4-1A", "D4-1B": minW = 24: minH = 18: overW = 36: overH = 30: tableRef = "Table 2D-1": Exit Sub
        Case "D5-1":      minW = 36: minH = 24: overW = 60: overH = 48: tableRef = "Table 2I-1": Exit Sub
        Case "D8-1":      minW = 60: minH = 48: overW = 96: overH = 72: tableRef = "Table 2D-1": Exit Sub
        Case "D9-2", "D9-7", "D9-8", "D9-9", "D9-11B", "I-2", "I-5": minW = 24: minH = 24: overW = 30: overH = 30: tableRef = "Table 2I-1": Exit Sub
        Case "D9-11BP":   minW = 24: minH = 12: overW = 30: overH = 15: tableRef = "Table 2I-1": Exit Sub
        Case "D10-1":     minW = 10: minH = 18: overW = 12: overH = 24: tableRef = "Table 2H-1": Exit Sub
        Case "D11-1C":    minW = 18: minH = 12: overW = 36: overH = 24: tableRef = "Table 9B-1": Exit Sub
        Case "D11-1BP":   minW = 18: minH = 6:  overW = 36: overH = 9:  tableRef = "Table 9B-1": Exit Sub
        Case "D11-10A", "D11-10C", "D11-10E": minW = 24: minH = 12: overW = 48: overH = 24: tableRef = "Table 9B-1": Exit Sub
        Case "D11-10B", "D11-10D", "D11-10F", "D11-20": minW = 24: minH = 18: overW = 48: overH = 30: tableRef = "Table 9B-1": Exit Sub
        Case "M1-1", "M1-4", "M1-5": minW = 24: minH = 24: overW = 36: overH = 36: tableRef = "Table 2D-1": Exit Sub
        Case "M2-1":      minW = 21: minH = 15: overW = 30: overH = 21: tableRef = "Table 2D-1": Exit Sub
        Case "M3-1", "M3-2", "M3-3", "M3-4": minW = 24: minH = 12: overW = 36: overH = 18: tableRef = "Table 2D-1": Exit Sub
        Case "I-2 (FUTURE)": minW = 36: minH = 24: overW = 72: overH = 48: tableRef = "Table 2D-1": Exit Sub
        Case "I2-5":      minW = 48: minH = 24: overW = 96: overH = 48: tableRef = "Table 2H-1": Exit Sub
        ' --- Object Markers & Emergency ---
        Case "OM1-1", "OM1-2", "OM1-3", "OM4-1", "OM4-2", "OM4-3": minW = 18: minH = 18: overW = 24: overH = 24: tableRef = "Sec. 2C.63": Exit Sub
        Case "OM2-1V", "OM2-2V": minW = 6: minH = 12: overW = 9: overH = 18: tableRef = "Sec. 2C.63": Exit Sub
        Case "OM3-L", "OM3-C", "OM3-R": minW = 12: minH = 36: overW = 18: overH = 48: tableRef = "Sec. 2C.63": Exit Sub
        Case "EM-1", "EM-1A": minW = 18: minH = 18: overW = 36: overH = 36: tableRef = "Table 2N-1": Exit Sub
        Case "EM-2", "EM-3", "EM-6A", "EM-6B", "EM-6C", "EM-6D", "EM-7A", "EM-7B", "EM-7C", "EM-7D":
            minW = 24: minH = 18: overW = 36: overH = 30: tableRef = "Table 2N-1": Exit Sub
        Case "EM-4", "EM-5": minW = 18: minH = 24: overW = 30: overH = 36: tableRef = "Table 2N-1": Exit Sub
    End Select

    ' Category-level MUTCD 11th Ed. rules
    Select Case s.Category
        Case "Recreational"
            minW = 18: minH = 18: overW = 30: overH = 30: tableRef = "Table 2M-1": Exit Sub
        Case "Virginia Interstate", "US Routes in Virginia"
            If convW >= 30# Then
                minW = 30: minH = 24: overW = 45: overH = 36
            Else
                minW = 24: minH = 24: overW = 36: overH = 36
            End If
            tableRef = "Table 2D-1": Exit Sub
        Case "Pavement Markings"
            minW = Round((convW * 0.75) / 2#) * 2#: If minW < 12# Then minW = 12#
            minH = Round((convH * 0.75) / 2#) * 2#: If minH < 12# Then minH = 12#
            overW = Round((convW * 1.25) / 2#) * 2#
            overH = Round((convH * 1.25) / 2#) * 2#
            tableRef = "Ch. 3B": Exit Sub
        Case "Warning"
            tableRef = "Table 2C-1"
            If convW = 36# And convH = 36# Then
                minW = 30: minH = 30: overW = 48: overH = 48: Exit Sub
            End If
        Case "Temporary Traffic Control"
            tableRef = "Table 6G-1"
            If convW = 48# And convH = 48# Then
                minW = 36: minH = 36: overW = 60: overH = 60: Exit Sub
            End If
        Case Else
            tableRef = "VDOT VWAPM / MUTCD"
    End Select

    ' Aspect-ratio-safe MUTCD 6-inch step fallback
    minW = CLng((convW * 0.75) \ 6) * 6: If minW < 12# Then minW = convW
    minH = CLng((convH * 0.75) \ 6) * 6: If minH < 12# Then minH = convH
    If minW > convW Then minW = convW
    If minH > convH Then minH = convH
    overW = CLng(((convW * 4#) / 3# + 5.9) \ 6) * 6: If overW < convW Then overW = convW
    overH = CLng(((convH * 4#) / 3# + 5.9) \ 6) * 6: If overH < convH Then overH = convH
End Sub

Public Function GetStandardsList() As Variant
    GetStandardsList = Array("All Standards", "MUTCD", "MUTCD 11th Ed. (New)", "VDOT VWAPM")
End Function

' Official FHWA MUTCD Vector Silhouettes (normalized [-0.5, +0.5], +Y up)
Private Sub InitCatalogPart7()
    AddSign "R1-2a", "To Oncoming Traffic (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TO" & vbLf & "ONCOMING" & vbLf & "TRAFFIC", 24, 18, "", "2B.08", "yield plaque"
    AddSign "R1-3", "4-Way (Plaque)", "MUTCD", "", "Regulatory", "rect", "#C8102E", "#FFFFFF", "#FFFFFF", "", "4-WAY", 18, 6, "", "2B.05", "stop plaque"
    AddSign "R1-5L", "Yield Here to Pedestrians (Left)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "YIELD" & vbLf & "HERE TO" & vbLf & "PEDESTRIANS", 18, 18, "", "2B.11", "crosswalk ped"
    AddSign "R1-5R", "Yield Here to Pedestrians (Right)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "YIELD" & vbLf & "HERE TO" & vbLf & "PEDESTRIANS", 18, 18, "", "2B.11", "crosswalk ped"
    AddSign "R1-5aL", "Yield Here to Pedestrians (Left, Vertical)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "YIELD" & vbLf & "HERE TO" & vbLf & "PEDESTRIANS", 18, 24, "", "2B.11", "crosswalk ped"
    AddSign "R1-5aR", "Yield Here to Pedestrians (Right, Vertical)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "YIELD" & vbLf & "HERE TO" & vbLf & "PEDESTRIANS", 18, 24, "", "2B.11", "crosswalk ped"
    AddSign "R1-6", "In-Street Pedestrian Crossing (Yield)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "STATE LAW" & vbLf & "YIELD TO" & vbLf & "PEDESTRIANS" & vbLf & "WITHIN" & vbLf & "CROSSWALK", 12, 36, "", "2B.12", "in-street ped crosswalk"
    AddSign "R1-6a", "In-Street Pedestrian Crossing (Stop)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "STATE LAW" & vbLf & "STOP FOR" & vbLf & "PEDESTRIANS" & vbLf & "WITHIN" & vbLf & "CROSSWALK", 12, 36, "", "2B.12", "in-street ped crosswalk"
    AddSign "R2-2", "Truck Speed Limit", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TRUCKS" & vbLf & "40", 24, 24, "", "2B.14", "speed mph"
    AddSign "R2-3", "Night Speed Limit", "MUTCD", "", "Regulatory", "rect", "#111111", "#FFFFFF", "#FFFFFF", "", "NIGHT" & vbLf & "45", 24, 24, "", "2B.15", "speed mph night"
    AddSign "R2-4", "Minimum Speed Limit", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "MINIMUM" & vbLf & "SPEED" & vbLf & "40", 24, 30, "", "2B.16", "speed mph"
    AddSign "R2-4a", "Combined Speed Limit", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SPEED" & vbLf & "LIMIT" & vbLf & "55" & vbLf & "MINIMUM" & vbLf & "40", 24, 48, "", "2B.16", "speed mph minimum"
    AddSign "R3-1a", "No Right Turn Across Tracks (Blank-Out)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO RIGHT" & vbLf & "TURN" & vbLf & "ACROSS" & vbLf & "TRACKS", 24, 30, "", "8B.08", "railroad light rail"
    AddSign "R3-2a", "No Left Turn Across Tracks (Blank-Out)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO LEFT" & vbLf & "TURN" & vbLf & "ACROSS" & vbLf & "TRACKS", 24, 30, "", "8B.08", "railroad light rail"
    AddSign "R3-3", "No Turns", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO" & vbLf & "TURNS", 24, 24, "", "2B.18", "prohibition"
    AddSign "R3-6L", "Optional Movement Lane (Left/Thru)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT" & vbLf & "OR THRU", 30, 36, "arrow_left", "2B.21", "lane control"
    AddSign "R3-6R", "Optional Movement Lane (Right/Thru)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RIGHT" & vbLf & "OR THRU", 30, 36, "arrow_right", "2B.21", "lane control"
    AddSign "R3-5a", "Straight Through Only", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "ONLY", 30, 36, "arrow_up", "2B.19", "mandatory lane"
    AddSign "R3-5b", "Left Lane (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT LANE", 30, 12, "", "2B.19", "lane plaque"
    AddSign "R3-5c", "HOV 2+ (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV 2+", 30, 12, "", "2B.19", "lane plaque"
    AddSign "R3-5d", "Taxi Lane (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TAXI LANE", 30, 12, "", "2B.19", "lane plaque"
    AddSign "R3-5e", "Center Lane (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "CENTER LANE", 30, 12, "", "2B.19", "lane plaque"
    AddSign "R3-5f", "Right Lane (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RIGHT LANE", 30, 12, "", "2B.19", "lane plaque"
    AddSign "R3-5g", "Bus Lane (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BUS LANE", 30, 12, "", "2B.19", "lane plaque"
    AddSign "R3-8", "Advance Intersection Lane Control (2-Lane)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT ONLY" & vbLf & "THRU", 30, 30, "", "2B.22", "lane control"
    AddSign "R3-8a", "Advance Intersection Lane Control (3-Lane)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT ONLY" & vbLf & "LEFT/THRU" & vbLf & "THRU ONLY", 48, 30, "", "2B.22", "lane control"
    AddSign "R3-8b", "Advance Intersection Lane Control (3-Lane All Only)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT ONLY" & vbLf & "THRU ONLY" & vbLf & "RIGHT ONLY", 48, 30, "", "2B.22", "lane control"
    AddSign "R3-9a", "Two-Way Left Turn Only (Overhead)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "ONLY", 30, 36, "two_way", "2B.24", "center turn lane"
    AddSign "R3-9b", "Two-Way Left Turn Only (Post-Mounted)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "CENTER" & vbLf & "LANE" & vbLf & "ONLY", 24, 36, "two_way", "2B.24", "center turn lane"
    AddSign "R3-9d", "Reversible Lane Control (Time)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "CENTER LANE" & vbLf & "7-9 AM" & vbLf & "4-6 PM", 36, 48, "", "2B.26", "reversible lane"
    AddSign "R3-9f", "Do Not Use Center Lane", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DO NOT" & vbLf & "USE" & vbLf & "CENTER" & vbLf & "LANE", 36, 48, "", "2B.26", "reversible lane"
    AddSign "R3-9g", "End Reverse Lane", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "END" & vbLf & "REVERSE" & vbLf & "LANE" & vbLf & "400 FEET", 48, 36, "", "2B.26", "reversible lane"
    AddSign "R3-9h", "Begin Reverse Lane", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BEGIN" & vbLf & "REVERSE" & vbLf & "LANE" & vbLf & "400 FEET", 48, 36, "", "2B.26", "reversible lane"
    AddSign "R3-9i", "End Reverse Lane (Overhead)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "END" & vbLf & "REVERSE" & vbLf & "LANE" & vbLf & "ONLY", 36, 48, "", "2B.26", "reversible lane"
    AddSign "R3-10", "Preferential Lane Ahead (HOV 2+)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV 2+" & vbLf & "ONLY" & vbLf & "AHEAD", 30, 42, "", "2G.03", "hov preferential"
    AddSign "R3-10a", "Preferential Lane Ahead (Bus)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BUS" & vbLf & "LANE" & vbLf & "AHEAD", 30, 42, "", "2G.03", "bus preferential"
    AddSign "R3-10b", "Preferential Lane Ahead (HOV 2+ Time)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV 2+" & vbLf & "ONLY" & vbLf & "6AM-9AM" & vbLf & "MON-FRI", 30, 42, "", "2G.03", "hov preferential"
    AddSign "R3-11", "Preferential Lane (HOV 2+ Only)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV 2+" & vbLf & "ONLY" & vbLf & "24 HOURS", 30, 42, "", "2G.03", "hov preferential"
    AddSign "R3-11a", "Preferential Lane (Bus Only)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BUSES" & vbLf & "ONLY", 30, 42, "", "2G.03", "bus preferential"
    AddSign "R3-11b", "Preferential Lane (HOV 2+ Left Lane)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT LANE" & vbLf & "HOV 2+" & vbLf & "ONLY", 30, 42, "", "2G.03", "hov preferential"
    AddSign "R3-11c", "Preferential Lane (HOV 2+ Right Lane)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RIGHT LANE" & vbLf & "HOV 2+" & vbLf & "ONLY", 30, 42, "", "2G.03", "hov preferential"
    AddSign "R3-12", "Preferential Lane Ends (HOV 2+)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV 2+" & vbLf & "LANE" & vbLf & "ENDS", 30, 42, "", "2G.07", "hov ends"
    AddSign "R3-12a", "Preferential Lane Ends (HOV 1/2 Mile)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV" & vbLf & "LANE" & vbLf & "ENDS" & vbLf & "1/2 MILE", 30, 42, "", "2G.07", "hov ends"
    AddSign "R3-12b", "Preferential Lane Ends (HOV)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV" & vbLf & "LANE" & vbLf & "ENDS", 30, 42, "", "2G.07", "hov ends"
    AddSign "R3-13", "Preferential Lane Ahead (Overhead HOV 2+)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV 2+" & vbLf & "ONLY" & vbLf & "AHEAD", 66, 36, "", "2G.04", "hov overhead"
    AddSign "R3-13a", "Preferential Lane Ahead (Overhead HOV 2+ Time)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV 2+" & vbLf & "ONLY" & vbLf & "6AM-9AM MON-FRI", 66, 36, "", "2G.04", "hov overhead"
    AddSign "R3-14", "Preferential Lane Operation (Overhead HOV 2+)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV 2+" & vbLf & "ONLY" & vbLf & "6AM-9AM" & vbLf & "MON-FRI", 72, 60, "", "2G.05", "hov overhead"
    AddSign "R3-14a", "Preferential Lane Operation (Overhead Buses)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BUSES AND" & vbLf & "HOV 2+" & vbLf & "ONLY", 72, 60, "", "2G.05", "hov overhead"
    AddSign "R3-14b", "Preferential Lane Operation (Overhead Schedule)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV 2+" & vbLf & "6AM-9AM" & vbLf & "MON-FRI", 72, 60, "", "2G.05", "hov overhead"
    AddSign "R3-15", "Preferential Lane Ends (Overhead HOV)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV" & vbLf & "LANE" & vbLf & "ENDS", 66, 36, "", "2G.07", "hov overhead"
    AddSign "R3-15a", "Preferential Lane Ends (Overhead HOV 1/2 Mile)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "HOV" & vbLf & "LANE" & vbLf & "ENDS 1/2 MILE", 66, 36, "", "2G.07", "hov overhead"
    AddSign "R3-17", "Bike Lane", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BIKE LANE", 30, 24, "bike", "9B.04", "bicycle lane"
    AddSign "R3-17a", "Bike Lane Ahead (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "AHEAD", 30, 12, "", "9B.04", "bicycle plaque"
    AddSign "R3-17b", "Bike Lane Ends (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "ENDS", 30, 12, "", "9B.04", "bicycle plaque"
    AddSign "R3-18", "No U-Turn or Left Turn", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "NO U-TURN" & vbLf & "NO LEFT" & vbLf & "TURN", 24, 24, "no_u", "2B.18", "prohibition"
    AddSign "R4-3", "Slower Traffic Keep Right", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SLOWER" & vbLf & "TRAFFIC" & vbLf & "KEEP" & vbLf & "RIGHT", 24, 30, "", "2B.30", "passing lane"
    AddSign "R4-4", "Begin Right Turn Lane Yield to Bikes", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BEGIN" & vbLf & "RIGHT TURN LANE" & vbLf & "YIELD TO BIKES", 36, 30, "", "9B.05", "bicycle turn lane"
    AddSign "R4-5", "Trucks Use Right Lane", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TRUCKS" & vbLf & "USE" & vbLf & "RIGHT" & vbLf & "LANE", 24, 30, "", "2B.31", "truck lane"
    AddSign "R4-6", "Truck Lane (Distance)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TRUCK" & vbLf & "LANE" & vbLf & "500 FEET", 24, 30, "", "2B.31", "truck lane"
    AddSign "R4-7a", "Keep Right (Horizontal Arrow)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "KEEP" & vbLf & "RIGHT", 18, 24, "arrow_right", "2B.32", "median"
    AddSign "R4-7b", "Keep Right (30-Deg Arrow)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "KEEP" & vbLf & "RIGHT", 18, 24, "arrow_right", "2B.32", "median"
    AddSign "R4-8", "Keep Left (Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "KEEP" & vbLf & "LEFT", 24, 30, "keep_left", "2B.32", "median"
    AddSign "R4-10", "Runaway Vehicles Only", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RUNAWAY" & vbLf & "VEHICLES" & vbLf & "ONLY", 48, 48, "", "2B.34", "truck escape ramp"
    AddSign "R5-1b", "Bicycle Wrong Way", "MUTCD", "", "Regulatory", "rect", "#C8102E", "#FFFFFF", "#FFFFFF", "", "WRONG" & vbLf & "WAY", 12, 18, "", "9B.07", "bicycle wrong way"
    AddSign "R5-2a", "No Trucks (Word)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO" & vbLf & "TRUCKS", 24, 24, "", "2B.39", "commercial vehicle"
    AddSign "R5-3", "No Motor Vehicles", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO MOTOR" & vbLf & "VEHICLES", 24, 24, "", "2B.39", "exclusion"
    AddSign "R5-4", "Commercial Vehicles Excluded", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "COMMERCIAL" & vbLf & "VEHICLES" & vbLf & "EXCLUDED", 24, 30, "", "2B.39", "truck exclusion"
    AddSign "R5-5", "Vehicles With Lugs Prohibited", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "VEHICLES" & vbLf & "WITH LUGS" & vbLf & "PROHIBITED", 24, 30, "", "2B.39", "exclusion"
    AddSign "R5-6", "No Bicycles", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "", 24, 24, "no_bike", "9B.08", "bicycle prohibited"
    AddSign "R5-7", "Non-Motorized Traffic Prohibited", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NON-MOTORIZED" & vbLf & "TRAFFIC" & vbLf & "PROHIBITED", 30, 24, "", "2B.39", "freeway exclusion"
End Sub

Private Sub InitCatalogPart8()
    AddSign "R5-8", "Motor-Driven Cycles Prohibited", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "MOTOR-DRIVEN" & vbLf & "CYCLES" & vbLf & "PROHIBITED", 30, 24, "", "2B.39", "freeway exclusion"
    AddSign "R5-10a", "Pedestrians Bicycles Motor-Driven Cycles Prohibited", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PEDESTRIANS" & vbLf & "BICYCLES" & vbLf & "MOTOR-DRIVEN" & vbLf & "CYCLES" & vbLf & "PROHIBITED", 30, 36, "", "2B.39", "freeway exclusion"
    AddSign "R5-10c", "Pedestrians Prohibited", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PEDESTRIANS" & vbLf & "PROHIBITED", 24, 12, "", "2B.39", "freeway exclusion"
    AddSign "R6-3", "Divided Highway Crossing (4-Leg)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DIVIDED" & vbLf & "HIGHWAY", 24, 18, "", "2B.42", "median crossing"
    AddSign "R6-3a", "Divided Highway Crossing (T-Intersection)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DIVIDED" & vbLf & "HIGHWAY", 24, 18, "", "2B.42", "median crossing"
    AddSign "R7-2", "No Parking (Time)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING" & vbLf & "8:30 AM" & vbLf & "TO 5:30 PM", 12, 18, "", "2B.46", "parking"
    AddSign "R7-2a", "No Parking (Time, Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING" & vbLf & "8:30 AM" & vbLf & "TO 5:30 PM", 12, 18, "", "2B.46", "parking"
    AddSign "R7-3", "No Parking Except Sundays & Holidays", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING" & vbLf & "EXCEPT" & vbLf & "SUNDAYS AND" & vbLf & "HOLIDAYS", 12, 18, "", "2B.46", "parking"
    AddSign "R7-4", "No Standing Any Time", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "STANDING" & vbLf & "ANY TIME", 12, 18, "", "2B.46", "parking standing"
    AddSign "R7-5", "One Hour Parking", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#006747", "#006747", "", "ONE HOUR" & vbLf & "PARKING" & vbLf & "9 AM - 7 PM", 12, 18, "", "2B.46", "parking time limit"
    AddSign "R7-6", "No Parking Loading Zone", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING" & vbLf & "LOADING" & vbLf & "ZONE", 12, 18, "", "2B.46", "parking loading"
    AddSign "R7-7", "No Parking Bus Stop", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING" & vbLf & "BUS STOP", 12, 18, "", "2B.46", "parking bus"
    AddSign "R7-8", "Reserved Parking (Accessible)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#006747", "#006747", "", "RESERVED" & vbLf & "PARKING", 12, 18, "wheelchair", "2B.46", "handicap ada accessible"
    AddSign "R7-8a", "Van Accessible (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#006747", "#006747", "", "VAN" & vbLf & "ACCESSIBLE", 12, 6, "", "2B.46", "handicap ada plaque"
    AddSign "R7-8b", "Van Accessible (Arrow Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#006747", "#006747", "", "VAN" & vbLf & "ACCESSIBLE", 12, 6, "", "2B.46", "handicap ada plaque"
    AddSign "R7-9", "No Parking Bike Lane", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING" & vbLf & "BIKE LANE", 12, 18, "", "9B.10", "bicycle parking"
    AddSign "R7-9a", "No Parking Bike Lane (Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "BIKE LANE", 12, 18, "no_parking", "9B.10", "bicycle parking"
    AddSign "R7-107", "No Parking Bus Stop (Logo)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING" & vbLf & "BUS STOP", 12, 18, "", "2B.46", "parking transit"
    AddSign "R7-107a", "No Parking Bus Stop (Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "BUS STOP", 12, 30, "", "2B.46", "parking transit"
    AddSign "R7-108", "2 Hour Parking (Time)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#006747", "#006747", "", "2 HR" & vbLf & "PARKING" & vbLf & "8:30 AM" & vbLf & "TO 5:30 PM", 12, 18, "", "2B.46", "parking time limit"
    AddSign "R7-200", "No Parking / Time Limit Combination", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO PARKING" & vbLf & "ANY TIME /" & vbLf & "1 HR PARKING", 24, 18, "", "2B.46", "parking combo"
    AddSign "R7-201", "Tow-Away Zone (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "TOW-AWAY" & vbLf & "ZONE", 12, 6, "", "2B.46", "parking tow plaque"
    AddSign "R7-201a", "Tow-Away Zone (Symbol Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "TOW-AWAY" & vbLf & "ZONE", 12, 6, "", "2B.46", "parking tow plaque"
    AddSign "R7-202", "This Side of Sign (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "THIS SIDE" & vbLf & "OF SIGN", 12, 6, "", "2B.46", "parking plaque"
    AddSign "R7-203", "Emergency Snow Route", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "EMERGENCY" & vbLf & "SNOW ROUTE" & vbLf & "NO PARKING" & vbLf & "IF OVER 2 IN.", 18, 24, "", "2B.46", "snow parking"
    AddSign "R8-1", "No Parking on Pavement", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING" & vbLf & "ON" & vbLf & "PAVEMENT", 24, 30, "", "2B.46", "parking rural"
    AddSign "R8-2", "No Parking Except on Shoulder", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING" & vbLf & "EXCEPT ON" & vbLf & "SHOULDER", 24, 30, "", "2B.46", "parking rural"
    AddSign "R8-3a", "No Parking (Word)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "NO" & vbLf & "PARKING", 24, 30, "", "2B.46", "parking"
    AddSign "R8-3b", "No Parking Time/Day Plaque", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "EXCEPT" & vbLf & "SUNDAYS &" & vbLf & "HOLIDAYS", 24, 18, "", "2B.46", "parking plaque"
    AddSign "R8-3c", "On Pavement (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "ON" & vbLf & "PAVEMENT", 24, 18, "", "2B.46", "parking plaque"
    AddSign "R8-3d", "On Bridge (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#C8102E", "#C8102E", "", "ON" & vbLf & "BRIDGE", 24, 18, "", "2B.46", "parking plaque"
    AddSign "R8-10", "Stop Here When Flashing", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "STOP" & vbLf & "HERE" & vbLf & "WHEN" & vbLf & "FLASHING", 24, 36, "", "8B.11", "railroad signal"
    AddSign "R9-1", "Walk on Left Facing Traffic", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "WALK" & vbLf & "ON LEFT" & vbLf & "FACING" & vbLf & "TRAFFIC", 18, 24, "", "2B.51", "pedestrian"
    AddSign "R9-2", "Cross Only at Crosswalks", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "CROSS" & vbLf & "ONLY AT" & vbLf & "CROSS" & vbLf & "WALKS", 12, 18, "", "2B.51", "pedestrian"
    AddSign "R9-3", "No Pedestrian Crossing (Word)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO" & vbLf & "PEDESTRIAN" & vbLf & "CROSSING", 18, 18, "", "2B.51", "pedestrian"
    AddSign "R9-3a", "No Pedestrian Crossing (Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "", 18, 18, "no_ped", "2B.51", "pedestrian prohibited"
    AddSign "R9-3b", "Use Crosswalk (Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "USE" & vbLf & "CROSSWALK", 18, 12, "", "2B.51", "pedestrian plaque"
    AddSign "R9-3c", "Ride With Traffic", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "RIDE WITH" & vbLf & "TRAFFIC", 12, 18, "bike", "9B.06", "bicycle"
    AddSign "R9-4", "No Hitchhiking (Word)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO" & vbLf & "HITCH" & vbLf & "HIKING", 18, 24, "", "2B.51", "pedestrian"
    AddSign "R9-4a", "No Hitchhiking (Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "NO HITCH" & vbLf & "HIKING", 18, 18, "", "2B.51", "pedestrian"
    AddSign "R9-5", "Use Ped Signal (Bicycle)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "USE PED" & vbLf & "SIGNAL", 12, 18, "bike", "9B.11", "bicycle signal"
    AddSign "R9-6", "Bicyclists Yield to Pedestrians", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "YIELD" & vbLf & "TO PEDS", 12, 18, "bike", "9B.12", "bicycle ped"
    AddSign "R9-7", "Shared-Use Path Restriction (Keep Left/Right)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "KEEP" & vbLf & "LEFT / RIGHT", 12, 18, "", "9B.12", "bicycle ped path"
    AddSign "R10-1", "Cross on Green Light Only", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "CROSS" & vbLf & "ON GREEN" & vbLf & "LIGHT" & vbLf & "ONLY", 12, 18, "", "2B.52", "pedestrian signal"
    AddSign "R10-2a", "Cross Only on Walk Signal", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "CROSS" & vbLf & "ONLY ON" & vbLf & "WALK" & vbLf & "SIGNAL", 9, 12, "", "2B.52", "pedestrian signal"
    AddSign "R10-3", "Push Button for Green Light", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PUSH" & vbLf & "BUTTON" & vbLf & "FOR" & vbLf & "GREEN" & vbLf & "LIGHT", 9, 12, "", "2B.52", "pedestrian signal"
    AddSign "R10-3a", "Push Button for Walk Signal", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PUSH" & vbLf & "BUTTON" & vbLf & "FOR" & vbLf & "WALK" & vbLf & "SIGNAL", 9, 12, "", "2B.52", "pedestrian signal"
    AddSign "R10-4", "Push Button for Green Light (Wait)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TO CROSS" & vbLf & "STREET" & vbLf & "PUSH BUTTON" & vbLf & "WAIT FOR" & vbLf & "GREEN LIGHT", 9, 12, "", "2B.52", "pedestrian signal"
    AddSign "R10-4a", "Push Button for Walk Signal (Wait)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "TO CROSS" & vbLf & "STREET" & vbLf & "PUSH BUTTON" & vbLf & "WAIT FOR" & vbLf & "WALK SIGNAL", 9, 12, "", "2B.52", "pedestrian signal"
    AddSign "R10-3b", "Push Button to Cross (Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PUSH BUTTON" & vbLf & "TO CROSS" & vbLf & "START / DON'T START", 9, 12, "", "2B.52", "pedestrian signal"
    AddSign "R10-3c", "Push Button to Cross (Word/Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PUSH BUTTON" & vbLf & "FOR WALK" & vbLf & "START / DON'T START", 9, 15, "", "2B.52", "pedestrian signal"
    AddSign "R10-3d", "Push Button to Cross (Flashing/Steady)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PUSH BUTTON" & vbLf & "FLASHING: FINISH" & vbLf & "STEADY: DON'T CROSS", 9, 15, "", "2B.52", "pedestrian signal"
    AddSign "R10-3e", "Push Button to Cross (Countdown)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PUSH BUTTON" & vbLf & "TIME REMAINING" & vbLf & "TO FINISH CROSSING", 9, 15, "", "2B.52", "pedestrian signal"
    AddSign "R10-4b", "Push Button for Walk (Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "PUSH" & vbLf & "BUTTON" & vbLf & "FOR WALK", 9, 12, "", "2B.52", "pedestrian signal"
    AddSign "R10-5", "Left on Green Arrow Only", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT ON" & vbLf & "GREEN" & vbLf & "ARROW" & vbLf & "ONLY", 24, 30, "", "2B.53", "signal left turn"
    AddSign "R10-6a", "Stop Here on Red (Diagonal Arrow)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "STOP" & vbLf & "HERE ON" & vbLf & "RED", 24, 30, "", "2B.53", "signal"
    AddSign "R10-8", "Use Lane With Green Arrow", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "USE LANE" & vbLf & "WITH GREEN" & vbLf & "ARROW", 36, 42, "", "2B.53", "signal lane"
    AddSign "R10-11b", "No Turn on Red (Square)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "NO TURN" & vbLf & "ON RED", 36, 36, "", "2B.54", "signal"
    AddSign "R10-16", "U-Turn Yield to Right Turn", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "U-TURN" & vbLf & "YIELD TO" & vbLf & "RIGHT" & vbLf & "TURN", 30, 36, "", "2B.53", "signal u-turn"
    AddSign "R10-20a", "No Turn on Red Time (3-Line Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "MON - FRI" & vbLf & "7-9 AM" & vbLf & "4-7 PM", 24, 24, "", "2B.54", "signal time plaque"
    AddSign "R10-20a (2-Line)", "No Turn on Red Time (2-Line Plaque)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "SUNDAY" & vbLf & "7-11 AM", 24, 18, "", "2B.54", "signal time plaque"
    AddSign "R10-21", "Left Turn Yield on Green (Protected)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "LEFT TURN" & vbLf & "YIELD" & vbLf & "ON GREEN", 24, 30, "", "2B.53", "signal"
    AddSign "R10-22", "Bicycle Signal Actuation", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "WAIT ON" & vbLf & "GREEN" & vbLf & "TO REQUEST" & vbLf & "SIGNAL", 12, 18, "bike", "9B.13", "bicycle signal"
    AddSign "R11-1", "Keep Off Median", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "KEEP OFF" & vbLf & "MEDIAN", 24, 30, "", "2B.57", "median"
    AddSign "R15-5", "Light Rail Do Not Pass", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DO NOT" & vbLf & "PASS" & vbLf & "TRAIN", 24, 30, "", "8B.24", "light rail transit"
    AddSign "R15-5a", "Do Not Pass Stopped Train", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DO NOT" & vbLf & "PASS" & vbLf & "STOPPED" & vbLf & "TRAIN", 24, 30, "", "8B.24", "light rail transit"
    AddSign "R15-6", "Do Not Drive on Tracks (Symbol)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "#C8102E", "DO NOT" & vbLf & "DRIVE ON" & vbLf & "TRACKS", 24, 24, "", "8B.25", "light rail transit"
    AddSign "R15-7", "Light Rail Divided Highway Crossing (T)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DIVIDED" & vbLf & "HIGHWAY" & vbLf & "LRT", 24, 24, "", "8B.26", "light rail crossing"
    AddSign "R15-7a", "Light Rail Divided Highway Crossing (T-Right)", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "DIVIDED" & vbLf & "HIGHWAY" & vbLf & "LRT", 24, 24, "", "8B.26", "light rail crossing"
    AddSign "R16-1", "Buckle Up Seat Belt", "MUTCD", "", "Regulatory", "rect", "#FFFFFF", "#111111", "#111111", "", "BUCKLE UP" & vbLf & "STATE LAW", 18, 24, "", "2B.66", "seatbelt"
End Sub

Public Function GetFhwaSilhouetteData(ByVal symName As String) As String
    Select Case LCase$(symName)
        Case "deer"
        GetFhwaSilhouetteData = ""
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "S:-0.1591,-0.0535;-0.1742,-0.0355;-0.1867,-0.0221;-0.1871,-0.0012;-0.1897,0.0162;-0.1996,0.0358;-0.1965,0.0492;-0.1828,0.0540;-0.1670,0.0497;-0.1449,0.0430;-0.1"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "325,0.0517;-0.1256,0.0734;-0.1128,0.0951;-0.1099,0.1105;-0.1112,0.1331;-0.1104,0.1490;-0.1125,0.1613;-0.1226,0.1657;-0.1330,0.1685;-0.1425,0.1737;-0.1482,0.1819"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ";-0.1401,0.1907;-0.1288,0.1950;-0.1167,0.1983;-0.0950,0.2032;-0.0772,0.2047;-0.0654,0.2084;-0.0569,0.2180;-0.0654,0.2265;-0.0798,0.2251;-0.0984,0.2271;-0.1091,0"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ".2374;-0.1075,0.2411;-0.0988,0.2335;-0.0827,0.2316;-0.0849,0.2468;-0.0811,0.2444;-0.0663,0.2346;-0.0545,0.2433;-0.0603,0.2703;-0.0599,0.2766;-0.0509,0.2603;-0.0"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "425,0.2471;-0.0316,0.2595;-0.0321,0.2828;-0.0323,0.2891;-0.0232,0.2717;-0.0315,0.2467;-0.0473,0.2204;-0.0468,0.2087;-0.0368,0.2104;-0.0354,0.2020;-0.0434,0.1921"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ";-0.0499,0.1799;-0.0494,0.1618;-0.0522,0.1444;-0.0500,0.1156;-0.0393,0.0831;-0.0107,0.0505;0.0152,0.0356;0.0354,0.0231;0.0473,0.0184;0.0711,0.0144;0.0954,0.0043"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ";0.1176,-0.0054;0.1278,0.0010;0.1378,0.0173;0.1401,0.0352;0.1488,0.0235;0.1532,0.0109;0.1508,0.0007;0.1420,-0.0080;0.1301,-0.0154;0.1159,-0.0189;0.1195,-0.0347;"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "0.1185,-0.0504;0.1124,-0.0848;0.1228,-0.1175;0.1382,-0.1348;0.1486,-0.1503;0.1483,-0.1672;0.1489,-0.2028;0.1561,-0.2172;0.1649,-0.2287;0.1654,-0.2402;0.1575,-0."
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "2417;0.1479,-0.2329;0.1353,-0.2199;0.1287,-0.1915;0.1164,-0.1496;0.0654,-0.1093;0.0425,-0.0871;0.0323,-0.0686;-0.0043,-0.0467;-0.0774,-0.0303;-0.1236,-0.0108;-0"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ".1428,-0.0002;-0.1619,0.0153;-0.1716,0.0108;-0.1702,-0.0085;-0.1671,-0.0233;-0.1591,-0.0302;-0.1581,-0.0440"
        Case "flagger"
        GetFhwaSilhouetteData = ""
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "S:-0.1491,0.1342;0.1326,0.1342;0.2370,0.1133;0.2539,0.1624;0.2817,0.1568;0.2595,0.0665;0.1333,0.0758;0.1573,-0.2973;0.1299,-0.2970;0.0774,-0.0826;0.0419,-0.2969"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ";0.0157,-0.2969;0.0129,0.0750;-0.1491,0.1064;-0.1491,0.1342|S:-0.2817,0.1342;-0.1600,0.1342;-0.1600,-0.0173;-0.2817,-0.0173;-0.2817,0.1342|S:0.0655,0.2692;0.088"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "6,0.2645;0.1075,0.2518;0.1203,0.2329;0.1249,0.2098;0.1203,0.1867;0.1075,0.1678;0.0886,0.1550;0.0655,0.1504;0.0424,0.1550;0.0235,0.1678;0.0107,0.1867;0.0060,0.20"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "98;0.0107,0.2329;0.0235,0.2518;0.0424,0.2645;0.0655,0.2692"
        Case "workers"
        GetFhwaSilhouetteData = ""
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "S:-0.1842,-0.2468;-0.2255,-0.2468;-0.2168,0.0313;-0.2072,0.0551;-0.2566,0.1033;-0.2260,0.1341;-0.1955,0.1649;-0.1650,0.1957;-0.1345,0.2266;-0.1188,0.2154;-0.102"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "6,0.2090;-0.0861,0.2068;-0.0692,0.2082;-0.0398,-0.0634;-0.0087,-0.0897;0.0224,-0.1159;0.0536,-0.1422;0.0847,-0.1684;0.0702,-0.1272;0.0717,-0.0917;0.0887,-0.0697"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ";0.1209,-0.0686;0.2565,-0.1095;0.1185,-0.2472;-0.0275,-0.2472;0.0266,-0.1418;-0.1110,-0.0264;-0.0867,-0.0956;-0.0911,-0.2468;-0.1241,-0.2468;-0.1297,-0.1191;-0."
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "1643,-0.0566;-0.1842,-0.2468|S:-0.0853,0.3363;-0.0630,0.3318;-0.0448,0.3195;-0.0324,0.3012;-0.0279,0.2789;-0.0324,0.2565;-0.0448,0.2382;-0.0630,0.2259;-0.0853,0"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ".2214;-0.1077,0.2259;-0.1260,0.2382;-0.1383,0.2565;-0.1428,0.2789;-0.1383,0.3012;-0.1260,0.3195;-0.1077,0.3318;-0.0853,0.3363|H:-0.0955,0.0702;-0.0768,-0.0328;-"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "0.1138,0.0010;-0.0955,0.0702|H:-0.2061,0.1068;-0.1735,0.1379;-0.1909,0.0945;-0.2061,0.1068"
        Case "pedestrian"
        GetFhwaSilhouetteData = ""
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "S:-0.1889,0.0357;-0.0909,0.1010;-0.0848,0.1257;-0.0729,0.1627;-0.0548,0.1998;-0.0300,0.2248;0.0131,0.2232;0.0716,0.1956;0.1232,0.1632;0.1457,0.1473;0.1457,-0.00"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "06;0.1159,0.0046;0.1042,0.1226;0.0958,0.1243;0.0873,0.1260;0.0789,0.1277;0.0705,0.1294;0.0859,0.0825;0.0947,0.0382;0.0963,-0.0017;0.0899,-0.0356;0.1496,-0.2794;"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "0.1094,-0.3079;0.0225,-0.0823;-0.0177,-0.1251;-0.0735,-0.2950;-0.1266,-0.2755;-0.0786,-0.0965;-0.0229,0.0033;-0.0443,0.0770;-0.0670,0.0474;-0.1733,0.0124;-0.188"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "9,0.0357|S:-0.0475,0.3302;-0.0294,0.3265;-0.0145,0.3165;-0.0045,0.3017;-0.0008,0.2835;-0.0045,0.2654;-0.0145,0.2505;-0.0294,0.2405;-0.0475,0.2368;-0.0657,0.2405"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ";-0.0805,0.2505;-0.0905,0.2654;-0.0942,0.2835;-0.0905,0.3017;-0.0805,0.3165;-0.0657,0.3265;-0.0475,0.3302"
        Case "school"
        GetFhwaSilhouetteData = ""
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "S:0.1069,0.2000;0.1005,0.1953;0.0934,0.1917;0.0857,0.1893;0.0778,0.1882;0.0692,0.1884;0.0646,0.1778;0.0385,0.1538;0.0063,0.0448;-0.0410,0.0253;-0.0677,0.0844;-0"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ".1087,0.1076;-0.1161,0.1037;-0.1239,0.1015;-0.1330,0.1011;-0.1407,0.1019;-0.1743,0.0722;-0.2028,-0.0191;-0.2573,-0.0708;-0.2417,-0.0858;-0.1771,-0.0431;-0.1687,"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "-0.0090;-0.1583,-0.0406;-0.2000,-0.1691;-0.1854,-0.1736;-0.2288,-0.3375;-0.2056,-0.3458;-0.1437,-0.1820;-0.1187,-0.1837;-0.0503,-0.3427;-0.0260,-0.3354;-0.0753,"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "-0.1809;-0.0679,-0.1792;-0.0604,-0.1774;-0.0540,-0.1757;-0.0476,-0.1736;-0.0726,-0.0969;-0.0104,-0.0820;-0.0233,-0.0191;-0.0382,-0.0191;-0.0281,-0.0035;0.0236,0"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ".0149;0.0375,0.0392;0.0580,-0.0462;0.0181,-0.1719;0.0069,-0.3632;0.0507,-0.3670;0.0663,-0.2080;0.0931,-0.1486;0.1135,-0.2302;0.1892,-0.3715;0.2292,-0.3521;0.158"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "0,-0.2052;0.1653,-0.0785;0.2410,-0.0563;0.2208,0.0177;0.2014,0.0149;0.2076,0.0549;0.1458,0.1722;0.1125,0.1871;0.1069,0.2000|S:0.1162,0.2444;0.1147,0.2321;0.1105"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ",0.2210;0.1038,0.2112;0.0944,0.2030;0.0811,0.1966;0.0668,0.1946;0.0524,0.1968;0.0391,0.2032;0.0300,0.2113;0.0231,0.2211;0.0188,0.2323;0.0173,0.2444;0.0195,0.258"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "9;0.0257,0.2719;0.0353,0.2826;0.0477,0.2903;0.0596,0.2937;0.0717,0.2940;0.0835,0.2914;0.0945,0.2858;0.1037,0.2777;0.1106,0.2678;0.1149,0.2565;0.1163,0.2444|S:-0"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & ".0863,0.1547;-0.0887,0.1408;-0.0946,0.1286;-0.1038,0.1185;-0.1158,0.1112;-0.1318,0.1076;-0.1476,0.1098;-0.1618,0.1171;-0.1731,0.1291;-0.1794,0.1439;-0.1803,0.15"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "97;-0.1761,0.1750;-0.1669,0.1882;-0.1538,0.1974;-0.1385,0.2015;-0.1226,0.2006;-0.1078,0.1943;-0.0990,0.1868;-0.0921,0.1772;-0.0877,0.1663;-0.0863,0.1547|H:0.141"
        GetFhwaSilhouetteData = GetFhwaSilhouetteData & "3,0.0882;0.1747,0.0371;0.1663,0.0059;0.1552,0.0031;0.1413,0.0882|H:-0.0760,0.0142;-0.0677,-0.0035;-0.0753,-0.0257;-0.0854,-0.0274;-0.0760,0.0142"
        Case Else
            GetFhwaSilhouetteData = ""
    End Select
End Function
