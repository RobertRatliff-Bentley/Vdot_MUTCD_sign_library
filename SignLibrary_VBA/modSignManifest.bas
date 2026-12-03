Attribute VB_Name = "modSignManifest"
Option Explicit

' =============================================================================
' MicroStation VBA Sign Manifest Scanner & Cursor-Placed DGN Table Builder
' Includes stale-CustomName guard, Total Sign Count, and inline Sign Graphics
' Created by Robert Ratliff
' =============================================================================

Public Type ManifestRow
    Code As String
    DisplayCode As String
    Description As String
    SizeText As String
    Qty As Long
End Type

Public Function ScanActiveModelManifest(ByRef rows() As ManifestRow, ByRef rowCount As Long, _
                                        ByRef totalSigns As Long) As Long
    EnsureCatalogLoaded
    rowCount = 0
    totalSigns = 0
    Erase rows

    Dim sc As New ElementScanCriteria
    sc.ExcludeAllTypes
    sc.IncludeType msdElementTypeCellHeader

    Dim signItemType As ItemType
    On Error Resume Next
    Dim itemLib As ItemTypeLibrary
    Set itemLib = ActiveDesignFile.ItemTypeLibraries.FindByName(ITEM_LIB_NAME)
    If Not itemLib Is Nothing Then
        Set signItemType = itemLib.GetItemTypeByName(ITEM_TYPE_NAME)
    End If
    On Error GoTo 0

    Dim ee As ElementEnumerator
    Set ee = ActiveModelReference.Scan(sc)

    Do While ee.MoveNext
        Dim cell As CellElement
        Set cell = ee.Current.AsCellElement
        If UCase$(cell.Name) = "SIGN_MANIFEST_TABLE" Then GoTo NextCell

        Dim code As String, custName As String, descTxt As String, sizeTxt As String
        Dim showFlag As Boolean, gotFromItem As Boolean
        code = "": custName = "": descTxt = "": sizeTxt = "": showFlag = True: gotFromItem = False

        If Not signItemType Is Nothing Then
            Dim propHdl As ItemTypePropertyHandler
            Set propHdl = Nothing
            On Error Resume Next
            Set propHdl = signItemType.FindItem(cell)
            If Not propHdl Is Nothing Then
                code = Trim$(CStr(propHdl.GetPropertyValue("Code")))
                custName = Trim$(CStr(propHdl.GetPropertyValue("CustomName")))
                descTxt = Trim$(CStr(propHdl.GetPropertyValue("Description")))
                sizeTxt = Trim$(CStr(propHdl.GetPropertyValue("Size")))
                If Len(sizeTxt) = 0 Then
                    Dim vW As Variant, vH As Variant
                    vW = propHdl.GetPropertyValue("WidthIn")
                    vH = propHdl.GetPropertyValue("HeightIn")
                    If IsNumeric(vW) And IsNumeric(vH) Then
                        If CDbl(vW) > 0# And CDbl(vH) > 0# Then
                            sizeTxt = CStr(CLng(CDbl(vW))) & ChrW$(&H22) & " x " & CStr(CLng(CDbl(vH))) & ChrW$(&H22)
                        End If
                    End If
                End If
                Dim vShow As Variant
                vShow = propHdl.GetPropertyValue("ShowInManifest")
                If Not IsEmpty(vShow) And Not IsNull(vShow) Then
                    showFlag = CBool(vShow)
                End If
                gotFromItem = (Len(code) > 0)
            End If
            On Error GoTo 0
        End If

        If Not gotFromItem Then
            If cell.HasAnyTags Then
                Dim tags() As TagElement, ti As Long
                tags = cell.GetTags
                For ti = LBound(tags) To UBound(tags)
                    If UCase$(tags(ti).TagSetName) = UCase$(SIGN_TAGSET_NAME) Then
                        Select Case tags(ti).TagDefinitionName
                            Case "Code": code = Trim$(CStr(tags(ti).Value))
                            Case "CustomName": custName = Trim$(CStr(tags(ti).Value))
                            Case "Description": descTxt = Trim$(CStr(tags(ti).Value))
                            Case "Size": sizeTxt = Trim$(CStr(tags(ti).Value))
                            Case "ShowInManifest"
                                showFlag = (LCase$(Trim$(CStr(tags(ti).Value))) <> "false")
                        End Select
                    End If
                Next ti
            ElseIf Left$(UCase$(cell.Name), 5) = "SIGN_" Then
                code = Mid$(cell.Name, 6)
            End If
        End If

        If Len(code) > 0 And showFlag Then
            ' Stale-CustomName guard: if CustomName matches a DIFFERENT catalog sign, display true Code
            Dim dispCode As String
            dispCode = code
            If Len(custName) > 0 And UCase$(custName) <> UCase$(code) Then
                If FindSignIndexByCode(custName) = 0 Then
                    dispCode = custName
                End If
            End If

            Dim catIdx As Long
            catIdx = FindSignIndexByCode(code)
            If catIdx > 0 Then
                If Len(descTxt) = 0 Then descTxt = gCatalog(catIdx).Name
                If Len(sizeTxt) = 0 Then sizeTxt = CStr(CLng(gCatalog(catIdx).WidthIn)) & ChrW$(&H22) & " x " & CStr(CLng(gCatalog(catIdx).HeightIn)) & ChrW$(&H22)
            End If

            ' Aggregate by (DisplayCode, SizeText) so different sizes of the same sign show as separate rows
            Dim foundIdx As Long, r As Long
            foundIdx = 0
            For r = 1 To rowCount
                If UCase$(rows(r).DisplayCode) = UCase$(dispCode) And _
                   UCase$(Trim$(rows(r).SizeText)) = UCase$(Trim$(sizeTxt)) Then
                    foundIdx = r
                    Exit For
                End If
            Next r

            If foundIdx = 0 Then
                rowCount = rowCount + 1
                ReDim Preserve rows(1 To rowCount)
                rows(rowCount).Code = code
                rows(rowCount).DisplayCode = dispCode
                rows(rowCount).Description = descTxt
                rows(rowCount).SizeText = sizeTxt
                rows(rowCount).Qty = 1
            Else
                rows(foundIdx).Qty = rows(foundIdx).Qty + 1
            End If
            totalSigns = totalSigns + 1
        End If
NextCell:
    Loop

    ' Sort manifest rows by DisplayCode, then SizeText so different sizes of a sign group together
    If rowCount > 1 Then
        Dim si As Long, sj As Long
        Dim tmpRow As ManifestRow
        For si = 1 To rowCount - 1
            For sj = si + 1 To rowCount
                If (UCase$(rows(sj).DisplayCode) < UCase$(rows(si).DisplayCode)) Or _
                   (UCase$(rows(sj).DisplayCode) = UCase$(rows(si).DisplayCode) And _
                    UCase$(rows(sj).SizeText) < UCase$(rows(si).SizeText)) Then
                    tmpRow = rows(si)
                    rows(si) = rows(sj)
                    rows(sj) = tmpRow
                End If
            Next sj
        Next si
    End If

    ScanActiveModelManifest = totalSigns
End Function

Public Function ClearManifestFromModel() As Long
    ' Marks all placed SignLibrary cells as ShowInManifest = False so the manifest clears cleanly
    Dim cleared As Long
    cleared = 0
    Dim sc As New ElementScanCriteria
    sc.ExcludeAllTypes
    sc.IncludeType msdElementTypeCellHeader

    Dim signItemType As ItemType
    On Error Resume Next
    Dim itemLib As ItemTypeLibrary
    Set itemLib = ActiveDesignFile.ItemTypeLibraries.FindByName(ITEM_LIB_NAME)
    If Not itemLib Is Nothing Then
        Set signItemType = itemLib.GetItemTypeByName(ITEM_TYPE_NAME)
    End If
    On Error GoTo 0

    Dim ee As ElementEnumerator
    Set ee = ActiveModelReference.Scan(sc)
    Do While ee.MoveNext
        Dim cell As CellElement
        Set cell = ee.Current.AsCellElement
        Dim didClear As Boolean
        didClear = False

        If Not signItemType Is Nothing Then
            Dim propHdl As ItemTypePropertyHandler
            Set propHdl = Nothing
            On Error Resume Next
            Set propHdl = signItemType.FindItem(cell)
            If Not propHdl Is Nothing Then
                If CBool(propHdl.GetPropertyValue("ShowInManifest")) Then
                    propHdl.SetPropertyValue "ShowInManifest", False
                    cleared = cleared + 1
                    didClear = True
                End If
            End If
            On Error GoTo 0
        End If

        If (Not didClear) And cell.HasAnyTags Then
            Dim tags() As TagElement, ti As Long
            tags = cell.GetTags
            For ti = LBound(tags) To UBound(tags)
                If UCase$(tags(ti).TagSetName) = UCase$(SIGN_TAGSET_NAME) And _
                   tags(ti).TagDefinitionName = "ShowInManifest" Then
                    If LCase$(Trim$(CStr(tags(ti).Value))) <> "false" Then
                        tags(ti).Value = "False"
                        tags(ti).Rewrite
                        cleared = cleared + 1
                    End If
                End If
            Next ti
        End If
    Loop
    ClearManifestFromModel = cleared
End Function

Public Function BuildManifestTableCell(ByRef origin As Point3d, Optional ByVal tableScale As Double = 1#) As CellElement
    Dim rows() As ManifestRow
    Dim rowCount As Long, totalSigns As Long
    ScanActiveModelManifest rows, rowCount, totalSigns
    If rowCount = 0 Then Exit Function

    Dim prevAnnot As Boolean
    prevAnnot = ActiveSettings.AnnotationScaleEnabled
    ActiveSettings.AnnotationScaleEnabled = False

    Dim u As Double
    u = GetUorsPerInch() * 12# * IIf(tableScale < 0.1, 1#, tableScale) ' 1 table unit = 1 ft * scale

    Dim cSignW As Double, cCodeW As Double, cDescW As Double, cSizeW As Double, cQtyW As Double
    cSignW = 6# * u
    cCodeW = 9# * u
    cDescW = 30# * u
    cSizeW = 10# * u
    cQtyW = 6# * u
    Dim totW As Double
    totW = cSignW + cCodeW + cDescW + cSizeW + cQtyW

    Dim hdrH As Double, colH As Double, rowH As Double, ftrH As Double
    hdrH = 4# * u: colH = 3# * u: rowH = 5.2 * u: ftrH = 3.5 * u

    Dim colHdrBg As Long, colSubBg As Long, colRowOdd As Long, colRowAlt As Long, colWhite As Long, colBorder As Long
    colHdrBg = DgnColorFromHex("#0F2A4A")
    colSubBg = DgnColorFromHex("#1E3A5F")
    colRowOdd = DgnColorFromHex("#0F172A")
    colRowAlt = DgnColorFromHex("#1E293B")
    colWhite = DgnColorFromHex("#FFFFFF")
    colBorder = DgnColorFromHex("#94A3B8")

    Dim elems() As Element, cnt As Long
    cnt = 0

    Dim yTop As Double
    yTop = 0#

    ' Title Banner
    AddTableBox elems, cnt, origin, 0#, yTop - hdrH, totW, hdrH, colBorder, colHdrBg, True, 2
    AddTableText elems, cnt, origin, totW / 2#, yTop - hdrH / 2#, "VDOT / MUTCD TRAFFIC SIGN MANIFEST", 1.50 * u, colWhite, True, False

    ' Column Headers
    Dim yCol As Double
    yCol = yTop - hdrH
    AddTableBox elems, cnt, origin, 0#, yCol - colH, totW, colH, colBorder, colSubBg, True, 2
    AddTableText elems, cnt, origin, cSignW / 2#, yCol - colH / 2#, "SIGN", 1.00 * u, colWhite, True, False
    AddTableText elems, cnt, origin, cSignW + cCodeW / 2#, yCol - colH / 2#, "CODE", 1.00 * u, colWhite, True, False
    AddTableText elems, cnt, origin, cSignW + cCodeW + cDescW / 2#, yCol - colH / 2#, "DESCRIPTION", 1.00 * u, colWhite, True, False
    AddTableText elems, cnt, origin, cSignW + cCodeW + cDescW + cSizeW / 2#, yCol - colH / 2#, "SIZE (IN)", 1.00 * u, colWhite, True, False
    AddTableText elems, cnt, origin, totW - cQtyW / 2#, yCol - colH / 2#, "QTY", 1.00 * u, colWhite, True, False

    ' Data Rows with inline Sign Preview Graphic!
    Dim r As Long, yRow As Double
    yRow = yCol - colH
    For r = 1 To rowCount
        Dim yMid As Double
        yMid = yRow - rowH / 2#
        AddTableBox elems, cnt, origin, 0#, yRow - rowH, totW, rowH, colBorder, IIf(r Mod 2 = 0, colRowAlt, colRowOdd), True, 1

        ' Inline scaled sign preview in SIGN column
        Dim catIdx As Long
        catIdx = FindSignIndexByCode(rows(r).Code)
        If catIdx > 0 Then
            Dim maxDim As Double, thumbScale As Double
            maxDim = IIf(gCatalog(catIdx).WidthIn > gCatalog(catIdx).HeightIn, gCatalog(catIdx).WidthIn, gCatalog(catIdx).HeightIn)
            If maxDim < 12# Then maxDim = 12#
            thumbScale = (rowH * 0.72) / (maxDim * GetUorsPerInch())
            Dim thumbPt As Point3d
            thumbPt.X = origin.X + cSignW / 2#
            thumbPt.Y = origin.Y + yMid
            thumbPt.Z = origin.Z
            Dim miniSign As CellElement
            Set miniSign = BuildSignCell(gCatalog(catIdx), thumbPt, thumbScale, 0#, "")
            If Not miniSign Is Nothing Then
                cnt = cnt + 1
                ReDim Preserve elems(0 To cnt - 1)
                Set elems(cnt - 1) = miniSign
            End If
        End If

        Dim descShort As String
        descShort = rows(r).Description
        If Len(descShort) > 38 Then descShort = Left$(descShort, 37) & "..."

        AddTableText elems, cnt, origin, cSignW + cCodeW / 2#, yMid, rows(r).DisplayCode, 0.95 * u, colWhite, True, False
        AddTableText elems, cnt, origin, cSignW + cCodeW + 1.0 * u, yMid, descShort, 0.90 * u, colWhite, False, True
        AddTableText elems, cnt, origin, cSignW + cCodeW + cDescW + cSizeW / 2#, yMid, rows(r).SizeText, 0.90 * u, colWhite, False, False
        AddTableText elems, cnt, origin, totW - cQtyW / 2#, yMid, CStr(rows(r).Qty), 1.05 * u, colWhite, True, False

        yRow = yRow - rowH
    Next r

    ' Footer Total Row
    AddTableBox elems, cnt, origin, 0#, yRow - ftrH, totW, ftrH, colBorder, colSubBg, True, 2
    AddTableText elems, cnt, origin, (totW - cQtyW) / 2#, yRow - ftrH / 2#, _
                 "TOTAL SIGNS (" & CStr(rowCount) & " TYPES)", 1.05 * u, colWhite, True, False
    AddTableText elems, cnt, origin, totW - cQtyW / 2#, yRow - ftrH / 2#, CStr(totalSigns), 1.15 * u, colWhite, True, False

    ' Vertical column divider lines
    Dim yBodyBot As Double, yFtrBot As Double
    yBodyBot = yRow
    yFtrBot = yRow - ftrH
    AddTableLine elems, cnt, origin, cSignW, yCol, cSignW, yBodyBot, colBorder, 1
    AddTableLine elems, cnt, origin, cSignW + cCodeW, yCol, cSignW + cCodeW, yBodyBot, colBorder, 1
    AddTableLine elems, cnt, origin, cSignW + cCodeW + cDescW, yCol, cSignW + cCodeW + cDescW, yBodyBot, colBorder, 1
    AddTableLine elems, cnt, origin, totW - cQtyW, yCol, totW - cQtyW, yFtrBot, colBorder, 1

    Set BuildManifestTableCell = CreateCellElement1("SIGN_MANIFEST_TABLE", elems, origin, False)
    ActiveSettings.AnnotationScaleEnabled = prevAnnot
End Function

Private Sub AddTableBox(ByRef elems() As Element, ByRef cnt As Long, ByRef origin As Point3d, _
                        ByVal x0 As Double, ByVal y0 As Double, ByVal bw As Double, ByVal bh As Double, _
                        ByVal strokeCol As Long, ByVal fillCol As Long, ByVal doFill As Boolean, _
                        Optional ByVal lineW As Long = 1)
    Dim pts(0 To 3) As Point3d
    pts(0).X = origin.X + x0:      pts(0).Y = origin.Y + y0:      pts(0).Z = origin.Z
    pts(1).X = origin.X + x0 + bw: pts(1).Y = origin.Y + y0:      pts(1).Z = origin.Z
    pts(2).X = origin.X + x0 + bw: pts(2).Y = origin.Y + y0 + bh: pts(2).Z = origin.Z
    pts(3).X = origin.X + x0:      pts(3).Y = origin.Y + y0 + bh: pts(3).Z = origin.Z
    Dim shp As ShapeElement
    Set shp = CreateShapeElement1(Nothing, pts, IIf(doFill, msdFillModeFilled, msdFillModeNotFilled))
    shp.Color = strokeCol
    shp.LineWeight = lineW
    If doFill Then shp.FillColor = fillCol
    cnt = cnt + 1
    ReDim Preserve elems(0 To cnt - 1)
    Set elems(cnt - 1) = shp
End Sub

Private Sub AddTableLine(ByRef elems() As Element, ByRef cnt As Long, ByRef origin As Point3d, _
                         ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double, _
                         ByVal strokeCol As Long, Optional ByVal lineW As Long = 1)
    Dim p0 As Point3d, p1 As Point3d
    p0.X = origin.X + x0: p0.Y = origin.Y + y0: p0.Z = origin.Z
    p1.X = origin.X + x1: p1.Y = origin.Y + y1: p1.Z = origin.Z
    Dim ln As LineElement
    Set ln = CreateLineElement2(Nothing, p0, p1)
    ln.Color = strokeCol
    ln.LineWeight = lineW
    cnt = cnt + 1
    ReDim Preserve elems(0 To cnt - 1)
    Set elems(cnt - 1) = ln
End Sub

Private Sub AddTableText(ByRef elems() As Element, ByRef cnt As Long, ByRef origin As Point3d, _
                         ByVal lx As Double, ByVal ly As Double, ByVal txt As String, _
                         ByVal txtH As Double, ByVal colIdx As Long, _
                         Optional ByVal isBold As Boolean = False, _
                         Optional ByVal isLeftAlign As Boolean = False)
    If Len(Trim$(txt)) = 0 Then Exit Sub
    Dim pt As Point3d
    pt.X = origin.X + lx: pt.Y = origin.Y + ly: pt.Z = origin.Z
    Dim te As TextElement
    Set te = CreateTextElement1(Nothing, txt, pt, Matrix3dIdentity)

    ' MicroStation VBA returns a copy from te.TextStyle; must mutate copy and assign back!
    Dim ts As TextStyle
    Set ts = te.TextStyle
    ts.Height = txtH
    ts.Width = txtH * 0.74
    If isLeftAlign Then
        ts.Justification = msdTextJustificationLeftCenter
        ts.NodeJustification = msdTextJustificationLeftCenter
    Else
        ts.Justification = msdTextJustificationCenterCenter
        ts.NodeJustification = msdTextJustificationCenterCenter
    End If
    ts.IsBold = isBold
    On Error Resume Next
    Dim fnt As Font
    Set fnt = ActiveDesignFile.Fonts("Arial")
    If Not fnt Is Nothing Then Set ts.Font = fnt
    On Error GoTo 0
    te.TextStyle = ts
    te.Origin = pt
    te.Color = colIdx
    cnt = cnt + 1
    ReDim Preserve elems(0 To cnt - 1)
    Set elems(cnt - 1) = te
End Sub
