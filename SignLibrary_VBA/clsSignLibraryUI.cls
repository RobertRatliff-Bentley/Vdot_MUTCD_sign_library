VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsSignLibraryUI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Modern Light-Mode VDOT / MUTCD 11th Ed. Traffic Sign Library UI Controller
' Matches sign_library.py: Responsive Visual Sign Card Grid + Properties/Manifest Tabs
' 100% Native MicroStation VBA (Zero Python)
' Created by Robert Ratliff - Build 2026-12-14
' =============================================================================

Private Declare PtrSafe Function FindWindowW Lib "user32" (ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
Private Declare PtrSafe Function DrawMenuBar Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long

Private Const GWL_STYLE As Long = -16
Private Const WS_THICKFRAME As Long = &H40000
Private Const WS_MINIMIZEBOX As Long = &H20000
Private Const WS_MAXIMIZEBOX As Long = &H10000
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_FRAMECHANGED As Long = &H20

Private Const CARD_W As Single = 112
Private Const CARD_H As Single = 178
Private Const CARD_GAP_X As Single = 6
Private Const CARD_GAP_Y As Single = 8
Private Const RIGHT_PANEL_W As Single = 296
Private Const MIN_FORM_W As Single = 580
Private Const MIN_FORM_H As Single = 480
Private Const MAX_GRID_SLOTS As Long = 32

Private mGridCols As Long
Private mGridRows As Long
Private mGridSlots As Long
Private mAllocatedSlots As Long
Private mResizeEnabled As Boolean
Private mInResize As Boolean

Private mForm As Object
Private mFilteredIndices() As Long
Private mFilteredCount As Long
Private mSelectedSignIdx As Long
Private mTopRow As Long
Private mInitializing As Boolean
Private mActiveTab As String

' Top-level layout frames
Private fraHeader As MSForms.Frame
Private fraFilter As MSForms.Frame
Private fraRightOuter As MSForms.Frame

' Card grid slots (dynamically grown when window is enlarged)
Private fraGrid As MSForms.Frame
Private mCardSlots() As clsCardSlot
Private mSlotCatalogIdx() As Long

' Top filter controls
Private WithEvents txtSearch As MSForms.TextBox
Private WithEvents btnClearSearch As MSForms.CommandButton
Private WithEvents cboStandard As MSForms.ComboBox
Private WithEvents cboCategory As MSForms.ComboBox
Private WithEvents scrGrid As MSForms.ScrollBar

' Right tab controls
Private WithEvents btnTabProps As MSForms.CommandButton
Private WithEvents btnTabManifest As MSForms.CommandButton
Private lblTabLineProps As MSForms.Label
Private lblTabLineManifest As MSForms.Label
Private fraTabProps As MSForms.Frame
Private fraTabManifest As MSForms.Frame

' Properties tab controls
Private imgPreview As MSForms.Image
Private lblPreviewTitle As MSForms.Label
Private lblPreviewSub As MSForms.Label
Private lblPreviewSizes As MSForms.Label
Private lblPreviewFont As MSForms.Label
Private lblPreviewRef As MSForms.Label
Private txtPropCode As MSForms.TextBox
Private txtPropDesc As MSForms.TextBox
Private WithEvents txtCustomLegend As MSForms.TextBox
Private mLegendPlaceholderActive As Boolean
Private WithEvents chkShowInManifest As MSForms.CheckBox
Private chkShowInLegend As MSForms.CheckBox
Private WithEvents cboEntryMode As MSForms.ComboBox
Private txtCustomName As MSForms.TextBox
Private WithEvents cboMasterUnits As MSForms.ComboBox
Private WithEvents cboSheetScale As MSForms.ComboBox
Private WithEvents txtScale As MSForms.TextBox
Private WithEvents spnScale As MSForms.SpinButton
Private WithEvents txtRotation As MSForms.TextBox
Private WithEvents spnRot As MSForms.SpinButton
Private WithEvents btnScale1 As MSForms.CommandButton
Private WithEvents btnScale25 As MSForms.CommandButton
Private WithEvents btnScale50 As MSForms.CommandButton
Private WithEvents btnScale100 As MSForms.CommandButton
Private lblModelDims As MSForms.Label
Private WithEvents chkClearview As MSForms.CheckBox
Private WithEvents btnRot0 As MSForms.CommandButton
Private WithEvents btnRot90 As MSForms.CommandButton
Private WithEvents btnRot180 As MSForms.CommandButton
Private WithEvents btnRot270 As MSForms.CommandButton
Private WithEvents btnTedProposed As MSForms.CommandButton
Private WithEvents btnTedExisting As MSForms.CommandButton
Private WithEvents btnTedApply As MSForms.CommandButton
Private WithEvents btnSizeConv As MSForms.CommandButton
Private WithEvents btnSizeMin As MSForms.CommandButton
Private WithEvents btnSizeOver As MSForms.CommandButton
Private WithEvents btnPlaceSign As MSForms.CommandButton
Private mTedLevelToken As String
Private mTedSignStatus As String
Private mMutcdSizeClass As String

Private Const LEGEND_PLACEHOLDER As String = "Optional text override (use \n for lines)"

' Manifest tab controls
Private lstManifest As MSForms.ListBox
Private lblManifestTotal As MSForms.Label
Private WithEvents btnRefreshManifest As MSForms.CommandButton
Private WithEvents btnClearManifest As MSForms.CommandButton
Private WithEvents btnPlaceTable As MSForms.CommandButton

' Status & count labels
Private lblCount As MSForms.Label
Private lblStatusBar As MSForms.Label

' Light-mode modern palette (BGR Longs for VBA)
Private Const BG_APP As Long = &HF9F5F1        ' #F1F5F9
Private Const BG_WHITE As Long = &HFFFFFF      ' #FFFFFF
Private Const BG_BORDER As Long = &HF0E8E2     ' #E2E8F0
Private Const BG_HEADER As Long = &H3B291E     ' #1E293B (VDOT Navy Header)
Private Const FG_DARK As Long = &H2A170F       ' #0F172A
Private Const FG_MUTED As Long = &H8B7464      ' #64748B
Private Const FG_SUBTLE As Long = &H695547     ' #475569
Private Const ACCENT_INDIGO As Long = &HE5464F ' #4F46E5
Private Const ACCENT_GOLD As Long = &H15CCFA   ' #FACC15
Private Const ACCENT_GREEN As Long = &H4AA316  ' #16A34A
Private Const ACCENT_RED As Long = &H2626DC    ' #DC2626

Public Sub Cleanup()
    On Error Resume Next
    mInitializing = True
    mInResize = True

    Dim slot As Long
    If mAllocatedSlots > 0 Then
        For slot = 1 To mAllocatedSlots
            If Not mCardSlots(slot) Is Nothing Then
                If Not mCardSlots(slot).CardImg Is Nothing Then
                    Set mCardSlots(slot).CardImg.Picture = Nothing
                    Set mCardSlots(slot).CardImg = Nothing
                End If
                Set mCardSlots(slot).OwnerUI = Nothing
                Set mCardSlots(slot) = Nothing
            End If
        Next slot
        mAllocatedSlots = 0
    End If

    If Not imgPreview Is Nothing Then Set imgPreview.Picture = Nothing
    Set imgPreview = Nothing

    ' Disconnect all WithEvents COM sinks cleanly before form teardown
    Set txtSearch = Nothing
    Set btnClearSearch = Nothing
    Set cboStandard = Nothing
    Set cboCategory = Nothing
    Set scrGrid = Nothing
    Set btnTabProps = Nothing
    Set btnTabManifest = Nothing
    Set txtCustomLegend = Nothing
    Set chkShowInManifest = Nothing
    Set chkShowInLegend = Nothing
    Set cboEntryMode = Nothing
    Set txtCustomName = Nothing
    Set cboMasterUnits = Nothing
    Set cboSheetScale = Nothing
    Set txtScale = Nothing
    Set spnScale = Nothing
    Set txtRotation = Nothing
    Set spnRot = Nothing
    Set btnScale1 = Nothing
    Set btnScale25 = Nothing
    Set btnScale50 = Nothing
    Set btnScale100 = Nothing
    Set chkClearview = Nothing
    Set btnRot0 = Nothing
    Set btnRot90 = Nothing
    Set btnRot180 = Nothing
    Set btnRot270 = Nothing
    Set btnTedProposed = Nothing
    Set btnTedExisting = Nothing
    Set btnTedApply = Nothing
    Set btnSizeConv = Nothing
    Set btnSizeMin = Nothing
    Set btnSizeOver = Nothing
    Set btnPlaceSign = Nothing
    Set btnRefreshManifest = Nothing
    Set btnClearManifest = Nothing
    Set btnPlaceTable = Nothing

    ' Release non-event control & frame references
    Set fraHeader = Nothing
    Set fraFilter = Nothing
    Set fraGrid = Nothing
    Set fraRightOuter = Nothing
    Set fraTabProps = Nothing
    Set fraTabManifest = Nothing
    Set lstManifest = Nothing
    Set lblCount = Nothing
    Set lblStatusBar = Nothing
    Set mForm = Nothing
    On Error GoTo 0
End Sub

Public Sub AttachToForm(ByVal frm As Object)
    mInitializing = True
    Set mForm = frm
    mActiveTab = "Props"
    EnsureCatalogLoaded
    BuildLayout
    PopulateFilters
    mInitializing = False
    ApplyFilter
    RefreshManifest
    SwitchTab "Props"
End Sub

Private Function AddLbl(ByVal parent As Object, ByVal ctrlName As String, ByVal cap As String, _
                        ByVal L As Single, ByVal T As Single, ByVal W As Single, ByVal H As Single, _
                        Optional ByVal fg As Long = FG_DARK, Optional ByVal fSize As Single = 8.5, _
                        Optional ByVal isBold As Boolean = False, _
                        Optional ByVal align As Long = fmTextAlignLeft) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = parent.Controls.Add("Forms.Label.1", ctrlName, True)
    With lbl
        .Caption = cap
        .Left = L: .Top = T: .Width = W: .Height = H
        .ForeColor = fg
        .BackStyle = fmBackStyleTransparent
        .Font.Name = "Segoe UI"
        .Font.Size = fSize
        .Font.Bold = isBold
        .TextAlign = align
    End With
    Set AddLbl = lbl
End Function

Private Function AddTxt(ByVal parent As Object, ByVal ctrlName As String, ByVal val As String, _
                        ByVal L As Single, ByVal T As Single, ByVal W As Single, ByVal H As Single, _
                        Optional ByVal isReadOnly As Boolean = False) As MSForms.TextBox
    Dim tb As MSForms.TextBox
    Set tb = parent.Controls.Add("Forms.TextBox.1", ctrlName, True)
    With tb
        .Text = val
        .Left = L: .Top = T: .Width = W: .Height = H
        .BackColor = BG_WHITE
        .ForeColor = FG_DARK
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = &HDCE2E8
        .Font.Name = "Segoe UI"
        .Font.Size = 8.5
        .Locked = isReadOnly
    End With
    Set AddTxt = tb
End Function

Private Function AddCbo(ByVal parent As Object, ByVal ctrlName As String, _
                        ByVal L As Single, ByVal T As Single, ByVal W As Single, ByVal H As Single) As MSForms.ComboBox
    Dim cb As MSForms.ComboBox
    Set cb = parent.Controls.Add("Forms.ComboBox.1", ctrlName, True)
    With cb
        .Left = L: .Top = T: .Width = W: .Height = H
        .BackColor = BG_WHITE
        .ForeColor = FG_DARK
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = &HDCE2E8
        .Style = fmStyleDropDownList
        .Font.Name = "Segoe UI"
        .Font.Size = 8.5
    End With
    Set AddCbo = cb
End Function

Private Function AddBtn(ByVal parent As Object, ByVal ctrlName As String, ByVal cap As String, _
                        ByVal L As Single, ByVal T As Single, ByVal W As Single, ByVal H As Single, _
                        ByVal bg As Long, Optional ByVal fg As Long = BG_WHITE, _
                        Optional ByVal fSize As Single = 9) As MSForms.CommandButton
    Dim b As MSForms.CommandButton
    Set b = parent.Controls.Add("Forms.CommandButton.1", ctrlName, True)
    With b
        .Caption = cap
        .Left = L: .Top = T: .Width = W: .Height = H
        .BackColor = bg
        .ForeColor = fg
        .Font.Name = "Segoe UI"
        .Font.Size = fSize
        .Font.Bold = True
    End With
    Set AddBtn = b
End Function

Private Sub BuildLayout()
    With mForm
        .Caption = "VDOT / MUTCD 11th Ed. Traffic Sign Library (MicroStation VBA)"
        .Width = 810
        .Height = 768
        .BackColor = BG_APP
    End With

    ' --- Compact VDOT Navy Top Header ---
    Set fraHeader = mForm.Controls.Add("Forms.Frame.1", "fraHeader", True)
    With fraHeader
        .Left = 0: .Top = 0: .Width = 806: .Height = 36
        .BackColor = BG_HEADER
        .Caption = ""
        .BorderStyle = fmBorderStyleNone
    End With
    AddLbl fraHeader, "lblVdot", "VDOT", 12, 7, 50, 22, ACCENT_GOLD, 13, True
    AddLbl fraHeader, "lblTitle", "MUTCD 11th Ed. & VDOT VWAPM (2026) Traffic Sign Library", 64, 5, 420, 16, BG_WHITE, 10, True
    AddLbl fraHeader, "lblSub", "Created by Robert Ratliff  |  Build 2026-12-14  |  500 Official Signs  |  Native MicroStation VBA", 64, 20, 500, 12, &HD8C8B8, 7.5

    ' --- Filter Toolbar Row ---
    Set fraFilter = mForm.Controls.Add("Forms.Frame.1", "fraFilter", True)
    With fraFilter
        .Left = 0: .Top = 36: .Width = 806: .Height = 32
        .BackColor = BG_WHITE
        .Caption = ""
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = BG_BORDER
    End With
    AddLbl fraFilter, "lblSrch", "Search:", 10, 8, 40, 16, FG_MUTED, 8.5, True
    Set txtSearch = AddTxt(fraFilter, "txtSearch", "", 52, 6, 151, 19)
    Set btnClearSearch = AddBtn(fraFilter, "btnClearSearch", "X", 203, 6, 19, 19, BG_APP, FG_MUTED, 8)
    btnClearSearch.ControlTipText = "Clear search"
    btnClearSearch.TakeFocusOnClick = False
    AddLbl fraFilter, "lblStd", "Standard:", 232, 8, 52, 16, FG_MUTED, 8.5, True
    Set cboStandard = AddCbo(fraFilter, "cboStandard", 286, 6, 122, 19)
    AddLbl fraFilter, "lblCat", "Category:", 418, 8, 52, 16, FG_MUTED, 8.5, True
    Set cboCategory = AddCbo(fraFilter, "cboCategory", 472, 6, 140, 19)
    Set lblCount = AddLbl(fraFilter, "lblCount", "Showing 500 of 500 signs", 624, 8, 170, 16, FG_MUTED, 8.5, False, fmTextAlignRight)

    ' --- LEFT PANE: Responsive Visual Sign Card Grid + ScrollBar ---
    Set fraGrid = mForm.Controls.Add("Forms.Frame.1", "fraGrid", True)
    With fraGrid
        .Left = 8: .Top = 74: .Width = 486: .Height = 556
        .BackColor = BG_APP
        .Caption = ""
        .BorderStyle = fmBorderStyleNone
    End With

    mGridCols = 4
    mGridRows = 3
    mGridSlots = mGridCols * mGridRows
    mAllocatedSlots = 0
    ' Pre-allocate full slot pool once during Initialize (never call Controls.Add during WM_SIZE)
    EnsureCardSlots MAX_GRID_SLOTS
    LayoutCardSlots

    Set scrGrid = fraGrid.Controls.Add("Forms.ScrollBar.1", "scrGrid", True)
    With scrGrid
        .Left = 468: .Top = 0: .Width = 16: .Height = 550
        .Orientation = fmOrientationVertical
        .Min = 0: .Max = 0: .Value = 0
        .SmallChange = 1: .LargeChange = mGridRows
    End With

    ' --- RIGHT PANE: Properties / Manifest Tabbed Panel ---
    Set fraRightOuter = mForm.Controls.Add("Forms.Frame.1", "fraRightOuter", True)
    With fraRightOuter
        .Left = 500: .Top = 74: .Width = 296: .Height = 648
        .BackColor = BG_APP
        .Caption = ""
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = BG_BORDER
    End With

    ' Tab Header Bar
    Set btnTabProps = AddBtn(fraRightOuter, "btnTabProps", "Properties", 0, 0, 147, 26, BG_WHITE, FG_DARK, 9)
    Set btnTabManifest = AddBtn(fraRightOuter, "btnTabManifest", "Manifest", 147, 0, 147, 26, BG_APP, FG_MUTED, 9)

    Set lblTabLineProps = fraRightOuter.Controls.Add("Forms.Label.1", "lblTabLineProps", True)
    With lblTabLineProps
        .Left = 0: .Top = 26: .Width = 147: .Height = 2
        .BackColor = ACCENT_INDIGO: .BackStyle = fmBackStyleOpaque: .Caption = ""
    End With
    Set lblTabLineManifest = fraRightOuter.Controls.Add("Forms.Label.1", "lblTabLineManifest", True)
    With lblTabLineManifest
        .Left = 147: .Top = 26: .Width = 147: .Height = 2
        .BackColor = BG_BORDER: .BackStyle = fmBackStyleOpaque: .Caption = ""
    End With

    ' === TAB 1: PROPERTIES ===
    Set fraTabProps = fraRightOuter.Controls.Add("Forms.Frame.1", "fraTabProps", True)
    With fraTabProps
        .Left = 2: .Top = 29: .Width = 290: .Height = 616
        .BackColor = BG_APP
        .Caption = ""
        .BorderStyle = fmBorderStyleNone
    End With

    ' White Preview Card at top of Properties tab
    Dim fraPreviewCard As MSForms.Frame
    Set fraPreviewCard = fraTabProps.Controls.Add("Forms.Frame.1", "fraPreviewCard", True)
    With fraPreviewCard
        .Left = 6: .Top = 4: .Width = 278: .Height = 142
        .BackColor = BG_WHITE
        .Caption = ""
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = BG_BORDER
    End With

    Set imgPreview = fraPreviewCard.Controls.Add("Forms.Image.1", "imgPreview", True)
    With imgPreview
        .Left = 69: .Top = 4: .Width = 140: .Height = 72
        .BackColor = BG_WHITE
        .BorderStyle = fmBorderStyleNone
        .PictureSizeMode = fmPictureSizeModeZoom
        .PictureAlignment = fmPictureAlignmentCenter
    End With
    Set lblPreviewTitle = AddLbl(fraPreviewCard, "lblPreviewTitle", "R1-1 " & ChrW(8212) & " Stop", 6, 78, 266, 13, FG_DARK, 8.5, True, fmTextAlignCenter)
    Set lblPreviewSub = AddLbl(fraPreviewCard, "lblPreviewSub", "MUTCD " & ChrW(8226) & " Regulatory", 6, 91, 266, 11, FG_MUTED, 7.5, False, fmTextAlignCenter)
    Set lblPreviewSizes = AddLbl(fraPreviewCard, "lblPreviewSizes", "Conv: 36"" x 36"" | Fwy: 48"" x 48"" | Min: 30"" x 30""", 4, 102, 270, 11, FG_MUTED, 7, False, fmTextAlignCenter)
    Set lblPreviewFont = AddLbl(fraPreviewCard, "lblPreviewFont", "Font: FHWA Series F (All caps, extra-wide stroke)", 4, 113, 270, 11, FG_MUTED, 7, False, fmTextAlignCenter)
    Set lblPreviewRef = AddLbl(fraPreviewCard, "lblPreviewRef", "Ref: 2B.05 / 6G.02", 6, 124, 266, 11, FG_MUTED, 7, False, fmTextAlignCenter)

    ' SIGN PROPERTIES section
    AddLbl fraTabProps, "lblSecProps", "SIGN PROPERTIES", 8, 150, 200, 11, FG_SUBTLE, 7.5, True
    AddLbl fraTabProps, "lblCode", "Code", 8, 165, 76, 16, FG_DARK, 8.5
    Set txtPropCode = AddTxt(fraTabProps, "txtPropCode", "R1-1", 86, 163, 198, 18, True)
    AddLbl fraTabProps, "lblDesc", "Description", 8, 186, 76, 16, FG_DARK, 8.5
    Set txtPropDesc = AddTxt(fraTabProps, "txtPropDesc", "Stop", 86, 184, 198, 18, True)
    AddLbl fraTabProps, "lblLeg", "Custom Legend", 8, 207, 78, 16, FG_DARK, 8.5
    Set txtCustomLegend = AddTxt(fraTabProps, "txtCustomLegend", LEGEND_PLACEHOLDER, 86, 205, 198, 18)
    txtCustomLegend.ForeColor = FG_MUTED
    mLegendPlaceholderActive = True

    ' MANIFEST & LEGEND section
    AddLbl fraTabProps, "lblSecMan", "MANIFEST & LEGEND", 8, 227, 200, 11, FG_SUBTLE, 7.5, True
    Set chkShowInManifest = fraTabProps.Controls.Add("Forms.CheckBox.1", "chkShowInManifest", True)
    With chkShowInManifest
        .Caption = "Show in manifest": .Value = True
        .Left = 8: .Top = 240: .Width = 200: .Height = 15
        .BackStyle = fmBackStyleTransparent: .ForeColor = FG_DARK
        .Font.Name = "Segoe UI": .Font.Size = 8.5
    End With
    Set chkShowInLegend = fraTabProps.Controls.Add("Forms.CheckBox.1", "chkShowInLegend", True)
    With chkShowInLegend
        .Caption = "Show in legend": .Value = False
        .Left = 8: .Top = 256: .Width = 200: .Height = 15
        .BackStyle = fmBackStyleTransparent: .ForeColor = FG_DARK
        .Font.Name = "Segoe UI": .Font.Size = 8.5
    End With
    AddLbl fraTabProps, "lblEntry", "Entry name", 8, 275, 76, 16, FG_DARK, 8.5
    Set cboEntryMode = AddCbo(fraTabProps, "cboEntryMode", 86, 273, 198, 18)
    AddLbl fraTabProps, "lblCustName", "Custom name", 8, 296, 76, 16, FG_DARK, 8.5
    Set txtCustomName = AddTxt(fraTabProps, "txtCustomName", "R1-1", 86, 294, 198, 18)

    ' MICROSTATION PLACEMENT section
    AddLbl fraTabProps, "lblSecPlace", "MICROSTATION PLACEMENT", 8, 316, 220, 11, FG_SUBTLE, 7.5, True
    AddLbl fraTabProps, "lblMU", "Master Units", 8, 330, 96, 15, FG_DARK, 8.5
    Set cboMasterUnits = AddCbo(fraTabProps, "cboMasterUnits", 114, 328, 170, 18)

    AddLbl fraTabProps, "lblSS", "VDOT Sheet Scale", 8, 351, 98, 15, FG_DARK, 8.5
    Set cboSheetScale = AddCbo(fraTabProps, "cboSheetScale", 114, 349, 170, 18)

    AddLbl fraTabProps, "lblSF", "Scale Factor", 8, 372, 96, 15, FG_DARK, 8.5
    Set txtScale = AddTxt(fraTabProps, "txtScale", "1.00", 114, 370, 154, 18)
    Set spnScale = fraTabProps.Controls.Add("Forms.SpinButton.1", "spnScale", True)
    With spnScale
        .Left = 268: .Top = 370: .Width = 16: .Height = 18
        .Min = 1: .Max = 5000: .Value = 100
    End With

    AddLbl fraTabProps, "lblRot", "Rotation (" & ChrW(176) & ")", 8, 393, 96, 15, FG_DARK, 8.5
    Set txtRotation = AddTxt(fraTabProps, "txtRotation", "0.00", 114, 391, 154, 18)
    Set spnRot = fraTabProps.Controls.Add("Forms.SpinButton.1", "spnRot", True)
    With spnRot
        .Left = 268: .Top = 391: .Width = 16: .Height = 18
        .Min = 0: .Max = 359: .Value = 0
    End With

    ' VDOT SHEET SIZES (Quick Scale Preset Buttons Row)
    AddLbl fraTabProps, "lblSecVdotSheet", "VDOT SHEET SIZES", 8, 413, 220, 11, FG_SUBTLE, 7.5, True
    Set btnScale1 = AddBtn(fraTabProps, "btnScale1", "1:1", 8, 426, 65, 20, BG_WHITE, FG_DARK, 8.5)
    Set btnScale25 = AddBtn(fraTabProps, "btnScale25", "1""=25'", 78, 426, 65, 20, BG_WHITE, FG_DARK, 8.5)
    Set btnScale50 = AddBtn(fraTabProps, "btnScale50", "1""=50'", 148, 426, 65, 20, BG_WHITE, FG_DARK, 8.5)
    Set btnScale100 = AddBtn(fraTabProps, "btnScale100", "1""=100'", 218, 426, 66, 20, BG_WHITE, FG_DARK, 8.5)

    ' Live Model Dimension Readout
    Set lblModelDims = AddLbl(fraTabProps, "lblModelDims", "Model: 3.00' x 3.00' (Scale 1.00x)", 8, 449, 276, 12, FG_MUTED, 7.5)

    ' ClearviewHwy 5-W Checkbox
    Set chkClearview = fraTabProps.Controls.Add("Forms.CheckBox.1", "chkClearview", True)
    With chkClearview
        .Caption = "Use ClearviewHwy 5-W (IA-5 Guide Signs Only)": .Value = False
        .Left = 8: .Top = 462: .Width = 276: .Height = 15
        .BackStyle = fmBackStyleTransparent: .ForeColor = FG_DARK
        .Font.Name = "Segoe UI": .Font.Size = 8
    End With

    ' Quick Rotation Preset Buttons Row
    Set btnRot0 = AddBtn(fraTabProps, "btnRot0", "0" & ChrW(176), 8, 480, 65, 20, BG_WHITE, FG_DARK, 8.5)
    Set btnRot90 = AddBtn(fraTabProps, "btnRot90", "90" & ChrW(176), 78, 480, 65, 20, BG_WHITE, FG_DARK, 8.5)
    Set btnRot180 = AddBtn(fraTabProps, "btnRot180", "180" & ChrW(176), 148, 480, 65, 20, BG_WHITE, FG_DARK, 8.5)
    Set btnRot270 = AddBtn(fraTabProps, "btnRot270", "270" & ChrW(176), 218, 480, 66, 20, BG_WHITE, FG_DARK, 8.5)

    ' TRAFFIC ENGINEERING SIGNING LEVELS (TED)
    mTedLevelToken = TED_LEVEL_PROPOSED
    mTedSignStatus = "Proposed"
    AddLbl fraTabProps, "lblSecTed", "TED SIGNING LEVELS", 8, 504, 220, 11, FG_SUBTLE, 7.5, True
    Set btnTedProposed = AddBtn(fraTabProps, "btnTedProposed", "Proposed (TRAF_GN_DES_SI)", 8, 517, 136, 19, ACCENT_INDIGO, BG_WHITE, 7.5)
    Set btnTedExisting = AddBtn(fraTabProps, "btnTedExisting", "Existing (TRAF_EX_DES_SI)", 148, 517, 136, 19, BG_WHITE, FG_DARK, 7.5)
    Set btnTedApply = AddBtn(fraTabProps, "btnTedApply", "Put Selected on TED Level (TRAF_GN_DES_SI)", 8, 539, 276, 19, BG_WHITE, FG_DARK, 7.5)

    ' MUTCD SIGN SIZE (Conventional Road / Minimum / Oversized)
    mMutcdSizeClass = "Conventional Road"
    AddLbl fraTabProps, "lblSecMutcdSize", "MUTCD SIGN SIZE", 8, 562, 220, 11, FG_SUBTLE, 7.5, True
    Set btnSizeConv = AddBtn(fraTabProps, "btnSizeConv", "Conv. 36x36", 8, 575, 90, 21, ACCENT_INDIGO, BG_WHITE, 7.5)
    Set btnSizeMin = AddBtn(fraTabProps, "btnSizeMin", "Min 30x30", 101, 575, 90, 21, BG_WHITE, FG_DARK, 7.5)
    Set btnSizeOver = AddBtn(fraTabProps, "btnSizeOver", "Over 48x48", 194, 575, 90, 21, BG_WHITE, FG_DARK, 7.5)

    ' Primary Action Button
    Set btnPlaceSign = AddBtn(fraTabProps, "btnPlaceSign", "Place Sign in DGN (Click in View)", 8, 600, 276, 26, ACCENT_INDIGO, BG_WHITE, 9)

    ' === TAB 2: MANIFEST ===
    Set fraTabManifest = fraRightOuter.Controls.Add("Forms.Frame.1", "fraTabManifest", True)
    With fraTabManifest
        .Left = 2: .Top = 29: .Width = 290: .Height = 616
        .BackColor = BG_APP
        .Caption = ""
        .BorderStyle = fmBorderStyleNone
        .Visible = False
    End With
    AddLbl fraTabManifest, "lblManHdr", "SIGN MANIFEST (Active Model)", 8, 8, 274, 16, FG_DARK, 9.5, True
    Set lblManifestTotal = AddLbl(fraTabManifest, "lblManifestTotal", "Total Signs: 0 (0 types)", 8, 26, 274, 14, FG_MUTED, 8.5)
    Set lstManifest = fraTabManifest.Controls.Add("Forms.ListBox.1", "lstManifest", True)
    With lstManifest
        .Left = 8: .Top = 46: .Width = 274: .Height = 490
        .BackColor = BG_WHITE
        .ForeColor = FG_DARK
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = BG_BORDER
        .Font.Name = "Consolas"
        .Font.Size = 8.5
    End With
    Set btnRefreshManifest = AddBtn(fraTabManifest, "btnRefreshManifest", "Refresh", 8, 544, 133, 28, &HE2E8F0, FG_DARK, 9)
    Set btnClearManifest = AddBtn(fraTabManifest, "btnClearManifest", "Clear", 149, 544, 133, 28, ACCENT_RED, BG_WHITE, 9)
    Set btnPlaceTable = AddBtn(fraTabManifest, "btnPlaceTable", "Place Manifest Table (Cursor)", 8, 580, 274, 30, ACCENT_GREEN, BG_WHITE, 9)

    ' --- Bottom Status Bar ---
    Set lblStatusBar = AddLbl(mForm, "lblStatusBar", "Selected: R1-1 - Stop (MUTCD, 36"" x 36"")", 10, 726, 786, 16, FG_SUBTLE, 8.5)
End Sub

Private Sub SwitchTab(ByVal tabName As String)
    mActiveTab = tabName
    If tabName = "Props" Then
        fraTabProps.Visible = True
        fraTabManifest.Visible = False
        btnTabProps.BackColor = BG_WHITE: btnTabProps.ForeColor = FG_DARK
        btnTabManifest.BackColor = BG_APP: btnTabManifest.ForeColor = FG_MUTED
        lblTabLineProps.BackColor = ACCENT_INDIGO
        lblTabLineManifest.BackColor = BG_BORDER
    Else
        fraTabProps.Visible = False
        fraTabManifest.Visible = True
        btnTabProps.BackColor = BG_APP: btnTabProps.ForeColor = FG_MUTED
        btnTabManifest.BackColor = BG_WHITE: btnTabManifest.ForeColor = FG_DARK
        lblTabLineProps.BackColor = BG_BORDER
        lblTabLineManifest.BackColor = ACCENT_INDIGO
        RefreshManifest
    End If
End Sub

Private Sub PopulateFilters()
    Dim stds As Variant, cats As Variant, i As Long
    stds = GetStandardsList()
    For i = LBound(stds) To UBound(stds)
        cboStandard.AddItem CStr(stds(i))
    Next i
    cboStandard.ListIndex = 0

    cats = GetCategoriesList()
    For i = LBound(cats) To UBound(cats)
        cboCategory.AddItem CStr(cats(i))
    Next i
    cboCategory.ListIndex = 0

    cboMasterUnits.AddItem "feet"
    cboMasterUnits.AddItem "inches"
    cboMasterUnits.AddItem "meters"
    cboMasterUnits.AddItem "millimeters"
    ' Auto-detect active DGN Master Units
    Dim muIdx As Long
    muIdx = 0
    On Error Resume Next
    Dim uLab As String
    uLab = LCase$(ActiveModelReference.MasterUnit.Label)
    If InStr(uLab, "mm") > 0 Then
        muIdx = 3
    ElseIf InStr(uLab, "m") > 0 And InStr(uLab, "mi") = 0 Then
        muIdx = 2
    ElseIf InStr(uLab, "in") > 0 Or InStr(uLab, """") > 0 Then
        muIdx = 1
    Else
        muIdx = 0
    End If
    On Error GoTo 0
    cboMasterUnits.ListIndex = muIdx

    Dim ss As Variant
    ss = Array("1:1 (Full Size)", "1""=20' (240x)", "1""=25' (300x)", "1""=50' (600x)", "1""=100' (1200x)")
    For i = LBound(ss) To UBound(ss)
        cboSheetScale.AddItem CStr(ss(i))
    Next i
    cboSheetScale.ListIndex = 0

    cboEntryMode.AddItem "Auto"
    cboEntryMode.AddItem "Custom"
    cboEntryMode.ListIndex = 0
End Sub

Private Sub ApplyFilter()
    Dim q As String, stdF As String, catF As String
    q = LCase$(Trim$(txtSearch.Text))
    stdF = cboStandard.Text
    catF = cboCategory.Text

    mFilteredCount = 0
    ReDim mFilteredIndices(1 To gCatalogCount)

    Dim i As Long
    For i = 1 To gCatalogCount
        Dim ok As Boolean
        ok = True
        If stdF = "MUTCD 11th Ed. (New)" Then
            If InStr(1, gCatalog(i).Edition, "11th", vbTextCompare) = 0 Then ok = False
        ElseIf stdF <> "All Standards" And stdF <> "" Then
            If gCatalog(i).Standard <> stdF Then ok = False
        End If
        If ok And catF <> "All" And catF <> "All Signs" And catF <> "" Then
            If gCatalog(i).Category <> catF Then ok = False
        End If
        If ok And Len(q) > 0 Then
            Dim hay As String
            hay = LCase$(gCatalog(i).Code & " " & gCatalog(i).Name & " " & gCatalog(i).Legend & " " & gCatalog(i).Keywords & " " & gCatalog(i).Category)
            If InStr(1, hay, q, vbTextCompare) = 0 Then ok = False
        End If
        If ok Then
            mFilteredCount = mFilteredCount + 1
            mFilteredIndices(mFilteredCount) = i
        End If
    Next i

    lblCount.Caption = "Showing " & CStr(mFilteredCount) & " of " & CStr(gCatalogCount) & " signs"

    ' Configure virtualized grid scrollbar
    UpdateGridScrollBar True

    If mFilteredCount > 0 Then
        mSelectedSignIdx = mFilteredIndices(1)
        SelectSignByCatalogIndex mSelectedSignIdx, False
    Else
        mSelectedSignIdx = 0
    End If

    RenderVisibleGridCards
End Sub

Private Sub UpdateGridScrollBar(ByVal resetToTop As Boolean)
    Dim totalRows As Long, maxTop As Long
    If mGridCols < 1 Then mGridCols = 1
    If mGridRows < 1 Then mGridRows = 1
    totalRows = (mFilteredCount + mGridCols - 1) \ mGridCols
    maxTop = totalRows - mGridRows
    If maxTop < 0 Then maxTop = 0

    Dim prevInit As Boolean
    prevInit = mInitializing
    mInitializing = True
    scrGrid.Min = 0
    scrGrid.Max = maxTop
    scrGrid.LargeChange = mGridRows
    If resetToTop Then
        mTopRow = 0
    ElseIf mTopRow > maxTop Then
        mTopRow = maxTop
    End If
    scrGrid.Value = mTopRow
    scrGrid.Enabled = (maxTop > 0)
    mInitializing = prevInit
End Sub

Private Sub EnsureCardSlots(ByVal needed As Long)
    If needed <= mAllocatedSlots Then Exit Sub
    Dim oldAlloc As Long, slot As Long
    oldAlloc = mAllocatedSlots
    If oldAlloc = 0 Then
        ReDim mCardSlots(1 To needed)
        ReDim mSlotCatalogIdx(1 To needed)
    Else
        ReDim Preserve mCardSlots(1 To needed)
        ReDim Preserve mSlotCatalogIdx(1 To needed)
    End If
    For slot = oldAlloc + 1 To needed
        Dim imgC As MSForms.Image
        Set imgC = fraGrid.Controls.Add("Forms.Image.1", "imgCard" & CStr(slot), True)
        With imgC
            .Left = 0: .Top = 0
            .Width = CARD_W: .Height = CARD_H
            .BackColor = BG_APP
            .BorderStyle = fmBorderStyleNone
            .PictureSizeMode = fmPictureSizeModeZoom
            .PictureAlignment = fmPictureAlignmentCenter
            .Visible = False
        End With
        Set mCardSlots(slot) = New clsCardSlot
        Set mCardSlots(slot).CardImg = imgC
        mCardSlots(slot).SlotIndex = slot
        Set mCardSlots(slot).OwnerUI = Me
        mSlotCatalogIdx(slot) = 0
    Next slot
    mAllocatedSlots = needed
End Sub

Private Sub LayoutCardSlots()
    Dim r As Long, c As Long, slot As Long
    slot = 0
    For r = 0 To mGridRows - 1
        For c = 0 To mGridCols - 1
            slot = slot + 1
            With mCardSlots(slot).CardImg
                .Left = c * (CARD_W + CARD_GAP_X)
                .Top = r * (CARD_H + CARD_GAP_Y)
                .Width = CARD_W
                .Height = CARD_H
            End With
        Next c
    Next r
    For slot = mGridSlots + 1 To mAllocatedSlots
        mCardSlots(slot).CardImg.Visible = False
        mSlotCatalogIdx(slot) = 0
    Next slot
End Sub

Public Sub EnableFormResizing()
    If mResizeEnabled Or mForm Is Nothing Then Exit Sub
    On Error Resume Next
    Dim hWnd As LongPtr
    hWnd = FindWindowW(StrPtr("ThunderDFrame"), StrPtr(mForm.Caption))
    If hWnd = 0 Then Exit Sub

    Dim style As LongPtr
    style = GetWindowLongPtrW(hWnd, GWL_STYLE)
    style = style Or WS_THICKFRAME Or WS_MINIMIZEBOX Or WS_MAXIMIZEBOX
    SetWindowLongPtrW hWnd, GWL_STYLE, style
    SetWindowPos hWnd, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_FRAMECHANGED
    DrawMenuBar hWnd
    mResizeEnabled = True
    OnResize
    On Error GoTo 0
End Sub

Public Sub OnResize()
    If mInitializing Or mInResize Or mForm Is Nothing Then Exit Sub
    If fraHeader Is Nothing Or fraGrid Is Nothing Or fraRightOuter Is Nothing Then Exit Sub

    Dim inW As Single, inH As Single
    inW = mForm.InsideWidth
    inH = mForm.InsideHeight
    ' Ignore minimized state
    If inW < 50 Or inH < 50 Then Exit Sub

    mInResize = True
    On Error GoTo ResizeExit

    ' Clamp layout math without mutating mForm.Width/Height inside WM_SIZE
    If inW < MIN_FORM_W Then inW = MIN_FORM_W
    If inH < MIN_FORM_H Then inH = MIN_FORM_H

    ' Top Header & Filter Toolbar stretch full width
    fraHeader.Width = inW
    fraFilter.Width = inW
    Dim countLeft As Single
    countLeft = inW - lblCount.Width - 10
    If countLeft < 618 Then countLeft = 618
    lblCount.Left = countLeft

    ' Bottom Status Bar
    lblStatusBar.Top = inH - 20
    lblStatusBar.Width = inW - 20

    ' Right Tabbed Panel docked to right edge
    Dim contentH As Single
    contentH = inH - 74 - 26
    If contentH < 360 Then contentH = 360

    fraRightOuter.Left = inW - RIGHT_PANEL_W - 8
    fraRightOuter.Height = contentH

    Dim tabBodyH As Single
    tabBodyH = contentH - 32
    If tabBodyH < 320 Then tabBodyH = 320

    fraTabProps.Height = tabBodyH
    If tabBodyH < 634 Then
        If fraTabProps.ScrollBars <> fmScrollBarsVertical Then
            fraTabProps.ScrollBars = fmScrollBarsVertical
        End If
        fraTabProps.ScrollHeight = 634
    Else
        If fraTabProps.ScrollBars <> fmScrollBarsNone Then
            fraTabProps.ScrollTop = 0
            fraTabProps.ScrollBars = fmScrollBarsNone
        End If
        fraTabProps.ScrollHeight = tabBodyH
    End If

    fraTabManifest.Height = tabBodyH
    btnPlaceTable.Top = tabBodyH - 36
    btnRefreshManifest.Top = btnPlaceTable.Top - 36
    btnClearManifest.Top = btnPlaceTable.Top - 36
    Dim listH As Single
    listH = btnRefreshManifest.Top - 54
    If listH < 100 Then listH = 100
    lstManifest.Height = listH

    ' Left Sign Card Grid fills remaining area
    Dim gridW As Single
    gridW = fraRightOuter.Left - 14
    If gridW < 140 Then gridW = 140

    fraGrid.Width = gridW
    fraGrid.Height = contentH

    scrGrid.Left = gridW - 18
    scrGrid.Top = 0
    scrGrid.Height = contentH - 4

    ' Recalculate dynamic card columns & rows within pre-allocated slot pool
    Dim availW As Single, availH As Single
    Dim newCols As Long, newRows As Long
    availW = gridW - 22
    availH = contentH
    newCols = Int((availW + CARD_GAP_X) / (CARD_W + CARD_GAP_X))
    newRows = Int((availH + CARD_GAP_Y) / (CARD_H + CARD_GAP_Y))
    If newCols < 1 Then newCols = 1
    If newCols > 8 Then newCols = 8
    If newRows < 1 Then newRows = 1
    If newRows > 6 Then newRows = 6
    Do While (newCols * newRows) > mAllocatedSlots And newRows > 1
        newRows = newRows - 1
    Loop
    Do While (newCols * newRows) > mAllocatedSlots And newCols > 1
        newCols = newCols - 1
    Loop

    If newCols <> mGridCols Or newRows <> mGridRows Then
        mGridCols = newCols
        mGridRows = newRows
        mGridSlots = mGridCols * mGridRows
        LayoutCardSlots
        UpdateGridScrollBar False
        RenderVisibleGridCards False
    End If

ResizeExit:
    mInResize = False
End Sub

Private Sub RenderVisibleGridCards(Optional ByVal allowDoEvents As Boolean = True)
    Dim slot As Long
    Dim filtPos As Long
    Dim catIdx As Long
    Dim isSel As Boolean
    Dim newPic As StdPicture

    ' Pass 1: Clear old pictures first so MSForms always registers a Picture change
    ' and never leaves stale bitmaps behind after a ComboBox dropdown closes.
    For slot = 1 To mGridSlots
        On Error Resume Next
        Set mCardSlots(slot).CardImg.Picture = Nothing
        On Error GoTo 0
    Next slot

    ' Pass 2: Render and assign fresh card pictures for the current page.
    For slot = 1 To mGridSlots
        filtPos = (mTopRow * mGridCols) + slot
        If filtPos >= 1 And filtPos <= mFilteredCount Then
            catIdx = mFilteredIndices(filtPos)
            mSlotCatalogIdx(slot) = catIdx
            isSel = (catIdx = mSelectedSignIdx)
            mCardSlots(slot).CardImg.Visible = True
            On Error Resume Next
            Set newPic = RenderSignCardPicture(gCatalog(catIdx), isSel, 180, 228)
            Set mCardSlots(slot).CardImg.Picture = newPic
            Set newPic = Nothing
            On Error GoTo 0
        Else
            mSlotCatalogIdx(slot) = 0
            mCardSlots(slot).CardImg.Visible = False
        End If
    Next slot

    On Error Resume Next
    If Not fraGrid Is Nothing Then fraGrid.Repaint
    If Not mForm Is Nothing Then mForm.Repaint
    If allowDoEvents Then DoEvents
    On Error GoTo 0
End Sub

Public Sub OnCardSlotClick(ByVal slotIdx As Long)
    If slotIdx < 1 Or slotIdx > mGridSlots Then Exit Sub
    Dim catIdx As Long
    catIdx = mSlotCatalogIdx(slotIdx)
    If catIdx >= 1 And catIdx <= gCatalogCount Then
        SelectSignByCatalogIndex catIdx, True
    End If
End Sub

Public Sub OnCardSlotDblClick(ByVal slotIdx As Long)
    OnCardSlotClick slotIdx
    btnPlaceSign_Click
End Sub

Private Function GetEffectiveCustomLegend() As String
    If mLegendPlaceholderActive Then
        GetEffectiveCustomLegend = ""
    Else
        Dim t As String
        t = Trim$(txtCustomLegend.Text)
        If t = LEGEND_PLACEHOLDER Then
            GetEffectiveCustomLegend = ""
        Else
            GetEffectiveCustomLegend = Replace$(t, "\n", vbLf)
        End If
    End If
End Function

Private Function GetEffectiveSignDef(ByVal catIdx As Long) As SignDef
    Dim s As SignDef
    s = gCatalog(catIdx)
    Dim cw As Double, ch As Double, mnW As Double, mnH As Double, ovW As Double, ovH As Double
    Dim tRef As String
    GetMutcdSignSizes s, cw, ch, mnW, mnH, ovW, ovH, tRef
    Select Case mMutcdSizeClass
        Case "Minimum"
            s.WidthIn = mnW: s.HeightIn = mnH
        Case "Oversized"
            s.WidthIn = ovW: s.HeightIn = ovH
        Case Else
            s.WidthIn = cw: s.HeightIn = ch
    End Select
    GetEffectiveSignDef = s
End Function

Private Function GetSizesSummary(ByRef s As SignDef) As String
    Dim cw As Double, ch As Double, mnW As Double, mnH As Double, ovW As Double, ovH As Double
    Dim tRef As String
    GetMutcdSignSizes s, cw, ch, mnW, mnH, ovW, ovH, tRef
    GetSizesSummary = "Conv: " & CStr(CLng(cw)) & """x" & CStr(CLng(ch)) & """ | Min: " & _
                      CStr(CLng(mnW)) & """x" & CStr(CLng(mnH)) & """ | Over: " & _
                      CStr(CLng(ovW)) & """x" & CStr(CLng(ovH)) & """"
End Function

Private Sub RefreshMutcdSizeButtons()
    If mSelectedSignIdx < 1 Or mSelectedSignIdx > gCatalogCount Then Exit Sub
    Dim s As SignDef
    s = gCatalog(mSelectedSignIdx)
    Dim cw As Double, ch As Double, mnW As Double, mnH As Double, ovW As Double, ovH As Double
    Dim tRef As String
    GetMutcdSignSizes s, cw, ch, mnW, mnH, ovW, ovH, tRef
    btnSizeConv.Caption = "Conv. " & CStr(CLng(cw)) & "x" & CStr(CLng(ch))
    btnSizeMin.Caption = "Min " & CStr(CLng(mnW)) & "x" & CStr(CLng(mnH))
    btnSizeOver.Caption = "Over " & CStr(CLng(ovW)) & "x" & CStr(CLng(ovH))

    btnSizeConv.BackColor = IIf(mMutcdSizeClass = "Conventional Road", ACCENT_INDIGO, BG_WHITE)
    btnSizeConv.ForeColor = IIf(mMutcdSizeClass = "Conventional Road", BG_WHITE, FG_DARK)
    btnSizeMin.BackColor = IIf(mMutcdSizeClass = "Minimum", ACCENT_INDIGO, BG_WHITE)
    btnSizeMin.ForeColor = IIf(mMutcdSizeClass = "Minimum", BG_WHITE, FG_DARK)
    btnSizeOver.BackColor = IIf(mMutcdSizeClass = "Oversized", ACCENT_INDIGO, BG_WHITE)
    btnSizeOver.ForeColor = IIf(mMutcdSizeClass = "Oversized", BG_WHITE, FG_DARK)
End Sub

Private Sub SelectMutcdSize(ByVal sizeClass As String)
    mMutcdSizeClass = sizeClass
    RefreshMutcdSizeButtons
    UpdateModelDimsLabel
    If mSelectedSignIdx >= 1 And mSelectedSignIdx <= gCatalogCount Then
        Dim eff As SignDef
        eff = GetEffectiveSignDef(mSelectedSignIdx)
        Dim cw As Double, ch As Double, mnW As Double, mnH As Double, ovW As Double, ovH As Double
        Dim tRef As String
        GetMutcdSignSizes gCatalog(mSelectedSignIdx), cw, ch, mnW, mnH, ovW, ovH, tRef
        lblStatusBar.Caption = "MUTCD Size: " & sizeClass & " - " & CStr(CLng(eff.WidthIn)) & """ x " & CStr(CLng(eff.HeightIn)) & """ (" & eff.Code & ", MUTCD " & tRef & ")"
    End If
End Sub

Private Sub btnSizeConv_Click()
    SelectMutcdSize "Conventional Road"
End Sub

Private Sub btnSizeMin_Click()
    SelectMutcdSize "Minimum"
End Sub

Private Sub btnSizeOver_Click()
    SelectMutcdSize "Oversized"
End Sub

Private Function GetFontDescription(ByRef s As SignDef) As String
    GetFontDescription = GetFhwaFontMeta(s, CBool(chkClearview.Value))
End Function

Private Sub UpdateModelDimsLabel()
    If mSelectedSignIdx < 1 Or mSelectedSignIdx > gCatalogCount Then Exit Sub
    Dim s As SignDef
    s = GetEffectiveSignDef(mSelectedSignIdx)
    Dim sc As Double
    sc = Val(txtScale.Text)
    If sc <= 0# Then sc = 1#

    Dim u As String
    u = LCase$(cboMasterUnits.Text)
    Dim mw As Double, mh As Double, uSuffix As String
    Select Case u
        Case "inches"
            mw = s.WidthIn * sc: mh = s.HeightIn * sc: uSuffix = """"
        Case "meters"
            mw = (s.WidthIn * 0.0254) * sc: mh = (s.HeightIn * 0.0254) * sc: uSuffix = " m"
        Case "millimeters"
            mw = (s.WidthIn * 25.4) * sc: mh = (s.HeightIn * 25.4) * sc: uSuffix = " mm"
        Case Else
            mw = (s.WidthIn / 12#) * sc: mh = (s.HeightIn / 12#) * sc: uSuffix = "'"
    End Select
    lblModelDims.Caption = "Model: " & Format$(mw, "0.00") & uSuffix & " " & ChrW(215) & " " & _
                           Format$(mh, "0.00") & uSuffix & " (Scale " & Format$(sc, "0.00") & ChrW(215) & ")"
End Sub

Private Sub SelectSignByCatalogIndex(ByVal catIdx As Long, Optional ByVal redrawGrid As Boolean = True)
    If catIdx < 1 Or catIdx > gCatalogCount Then Exit Sub
    mSelectedSignIdx = catIdx
    Dim s As SignDef
    s = gCatalog(catIdx)

    mInitializing = True
    txtPropCode.Text = s.Code
    txtPropDesc.Text = s.Name
    If cboEntryMode.ListCount > 0 Then cboEntryMode.ListIndex = 0
    txtCustomName.Text = s.Code
    txtCustomLegend.Text = LEGEND_PLACEHOLDER
    txtCustomLegend.ForeColor = FG_MUTED
    mLegendPlaceholderActive = True
    mInitializing = False

    UpdateLivePreview
    RefreshMutcdSizeButtons
    lblPreviewTitle.Caption = s.Code & " " & ChrW(8212) & " " & s.Name
    lblPreviewSub.Caption = s.Standard & " " & ChrW(8226) & " " & s.Category
    lblPreviewSizes.Caption = GetSizesSummary(s)
    lblPreviewFont.Caption = GetFontDescription(s)
    lblPreviewRef.Caption = "Ref: " & s.Section
    UpdateModelDimsLabel
    Dim effS As SignDef
    effS = GetEffectiveSignDef(catIdx)
    lblStatusBar.Caption = "Selected: " & s.Code & " - " & s.Name & " (" & mMutcdSizeClass & ", " & CStr(CLng(effS.WidthIn)) & """ x " & CStr(CLng(effS.HeightIn)) & """)"

    If redrawGrid Then RenderVisibleGridCards
End Sub

Private Sub UpdateLivePreview()
    If mSelectedSignIdx < 1 Or mSelectedSignIdx > gCatalogCount Then Exit Sub
    On Error Resume Next
    Set imgPreview.Picture = Nothing
    Set imgPreview.Picture = RenderSignPreviewPicture(gCatalog(mSelectedSignIdx), GetEffectiveCustomLegend(), 220, 120, &HFFFFFF, CBool(chkClearview.Value))
    On Error GoTo 0
End Sub

Public Sub RefreshManifest()
    Dim rows() As ManifestRow
    Dim rowCount As Long, totalSigns As Long
    ScanActiveModelManifest rows, rowCount, totalSigns

    lstManifest.Clear
    Dim r As Long
    For r = 1 To rowCount
        lstManifest.AddItem Left$(rows(r).DisplayCode & Space$(9), 9) & " " & Left$(rows(r).SizeText & Space$(9), 9) & " x" & Left$(CStr(rows(r).Qty) & Space$(2), 2) & " " & Left$(rows(r).Description, 14)
    Next r
    lblManifestTotal.Caption = "Total Signs: " & CStr(totalSigns) & " (" & CStr(rowCount) & " types)"
End Sub

' --- Event Handlers ---
Private Sub btnTabProps_Click()
    SwitchTab "Props"
End Sub

Private Sub btnTabManifest_Click()
    SwitchTab "Manifest"
End Sub

Private Sub txtSearch_Change()
    If Not btnClearSearch Is Nothing Then
        If Len(txtSearch.Text) > 0 Then
            btnClearSearch.ForeColor = FG_DARK
        Else
            btnClearSearch.ForeColor = FG_MUTED
        End If
    End If
    If mInitializing Then Exit Sub
    ApplyFilter
End Sub

Private Sub btnClearSearch_Click()
    If Len(txtSearch.Text) > 0 Then
        txtSearch.Text = ""
    End If
    txtSearch.SetFocus
End Sub

Private Sub cboStandard_Change()
    If mInitializing Then Exit Sub
    ApplyFilter
End Sub

Private Sub cboCategory_Change()
    If mInitializing Then Exit Sub
    ApplyFilter
End Sub

Private Sub scrGrid_Change()
    If mInitializing Then Exit Sub
    mTopRow = scrGrid.Value
    RenderVisibleGridCards
End Sub

Private Sub scrGrid_Scroll()
    If mInitializing Then Exit Sub
    mTopRow = scrGrid.Value
    RenderVisibleGridCards
End Sub

Private Sub txtCustomLegend_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mLegendPlaceholderActive Then
        mInitializing = True
        txtCustomLegend.Text = ""
        txtCustomLegend.ForeColor = FG_DARK
        mLegendPlaceholderActive = False
        mInitializing = False
    End If
End Sub

Private Sub txtCustomLegend_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If mLegendPlaceholderActive Then
        mInitializing = True
        txtCustomLegend.Text = ""
        txtCustomLegend.ForeColor = FG_DARK
        mLegendPlaceholderActive = False
        mInitializing = False
    End If
End Sub

Private Sub txtCustomLegend_Change()
    If mInitializing Then Exit Sub
    If mLegendPlaceholderActive Then Exit Sub
    UpdateLivePreview
End Sub

Private Sub cboMasterUnits_Change()
    If mInitializing Then Exit Sub
    UpdateModelDimsLabel
End Sub

Private Sub SetScaleValue(ByVal sc As Double, Optional ByVal sheetIdx As Long = -1)
    If sc < 0.01 Then sc = 0.01
    mInitializing = True
    txtScale.Text = Format$(sc, "0.00")
    Dim spVal As Long
    spVal = CLng(sc * 100#)
    If spVal < spnScale.Min Then spVal = spnScale.Min
    If spVal > spnScale.Max Then spVal = spnScale.Max
    spnScale.Value = spVal
    If sheetIdx >= 0 And sheetIdx < cboSheetScale.ListCount Then
        cboSheetScale.ListIndex = sheetIdx
    End If
    mInitializing = False
    UpdateModelDimsLabel
End Sub

Private Sub SetRotationValue(ByVal deg As Double)
    Do While deg < 0#: deg = deg + 360#: Loop
    Do While deg >= 360#: deg = deg - 360#: Loop
    mInitializing = True
    txtRotation.Text = Format$(deg, "0.00")
    spnRot.Value = CLng(deg) Mod 360
    mInitializing = False
End Sub

Private Sub cboSheetScale_Change()
    If mInitializing Then Exit Sub
    Select Case cboSheetScale.ListIndex
        Case 0: SetScaleValue 1#
        Case 1: SetScaleValue 2#
        Case 2: SetScaleValue 2.5
        Case 3: SetScaleValue 5#
        Case 4: SetScaleValue 10#
    End Select
End Sub

Private Sub txtScale_Change()
    If mInitializing Then Exit Sub
    UpdateModelDimsLabel
End Sub

Private Sub spnScale_SpinUp()
    If mInitializing Then Exit Sub
    SetScaleValue Val(txtScale.Text) + 0.25
End Sub

Private Sub spnScale_SpinDown()
    If mInitializing Then Exit Sub
    Dim v As Double
    v = Val(txtScale.Text) - 0.25
    If v < 0.25 Then v = 0.25
    SetScaleValue v
End Sub

Private Sub spnRot_SpinUp()
    If mInitializing Then Exit Sub
    SetRotationValue Val(txtRotation.Text) + 15#
End Sub

Private Sub spnRot_SpinDown()
    If mInitializing Then Exit Sub
    SetRotationValue Val(txtRotation.Text) - 15#
End Sub

Private Sub btnScale1_Click()
    SetScaleValue 1#, 0
End Sub

Private Sub btnScale25_Click()
    SetScaleValue 2.5, 2
End Sub

Private Sub btnScale50_Click()
    SetScaleValue 5#, 3
End Sub

Private Sub btnScale100_Click()
    SetScaleValue 10#, 4
End Sub

Private Sub btnRot0_Click()
    SetRotationValue 0#
End Sub

Private Sub btnRot90_Click()
    SetRotationValue 90#
End Sub

Private Sub btnRot180_Click()
    SetRotationValue 180#
End Sub

Private Sub btnRot270_Click()
    SetRotationValue 270#
End Sub

Private Sub chkClearview_Click()
    If mInitializing Then Exit Sub
    If mSelectedSignIdx >= 1 And mSelectedSignIdx <= gCatalogCount Then
        lblPreviewFont.Caption = GetFontDescription(gCatalog(mSelectedSignIdx))
        UpdateLivePreview
    End If
End Sub

Private Sub SelectTedLevel(ByVal levelToken As String, ByVal statusLabel As String)
    mTedLevelToken = levelToken
    mTedSignStatus = statusLabel
    If levelToken = TED_LEVEL_PROPOSED Then
        btnTedProposed.BackColor = ACCENT_INDIGO: btnTedProposed.ForeColor = BG_WHITE
        btnTedExisting.BackColor = BG_WHITE: btnTedExisting.ForeColor = FG_DARK
    Else
        btnTedExisting.BackColor = ACCENT_INDIGO: btnTedExisting.ForeColor = BG_WHITE
        btnTedProposed.BackColor = BG_WHITE: btnTedProposed.ForeColor = FG_DARK
    End If
    btnTedApply.Caption = "Put Selected on TED Level (" & levelToken & ")"
    Dim lvl As Level
    Set lvl = ResolveOrCreateTedLevel(levelToken)
    If Not lvl Is Nothing Then
        Set ActiveSettings.Level = lvl
        lblStatusBar.Caption = "TED Level set to " & statusLabel & ": " & lvl.Name
    Else
        lblStatusBar.Caption = "TED Level set to " & statusLabel & ": " & levelToken
    End If
End Sub

Private Sub btnTedProposed_Click()
    SelectTedLevel TED_LEVEL_PROPOSED, "Proposed"
End Sub

Private Sub btnTedExisting_Click()
    SelectTedLevel TED_LEVEL_EXISTING, "Existing"
End Sub

Private Sub btnTedApply_Click()
    Dim resName As String
    Dim cnt As Long
    cnt = AssignSelectedToTedLevel(mTedLevelToken, resName)
    If cnt > 0 Then
        lblStatusBar.Caption = "Moved " & CStr(cnt) & " selected element(s) to TED " & mTedSignStatus & " level: " & resName
    Else
        lblStatusBar.Caption = "Active TED " & mTedSignStatus & " level set to " & resName & " (select elements first to move them)."
    End If
End Sub

Private Sub btnPlaceSign_Click()
    If mSelectedSignIdx < 1 Or mSelectedSignIdx > gCatalogCount Then Exit Sub
    Dim sc As Double, rot As Double
    sc = Val(txtScale.Text): If sc <= 0# Then sc = 1#
    rot = Val(txtRotation.Text)

    Dim sDef As SignDef
    sDef = GetEffectiveSignDef(mSelectedSignIdx)
    Dim effLegend As String
    effLegend = GetEffectiveCustomLegend()
    If Len(effLegend) > 0 Then
        sDef.Legend = effLegend
    End If

    Dim cName As String
    If cboEntryMode.Text = "Custom" Then
        cName = Trim$(txtCustomName.Text)
    Else
        cName = ""
    End If

    Dim useCv As Boolean
    useCv = CBool(chkClearview.Value)
    Dim sheetScText As String
    sheetScText = Trim$(cboSheetScale.Text)
    If Len(sheetScText) = 0 Then sheetScText = "1:1 (Full Size)"

    Dim tool As clsPlaceSignTool
    Set tool = New clsPlaceSignTool
    tool.Configure sDef, sc, rot, effLegend, cName, CBool(chkShowInManifest.Value), _
                   "Type XI Retroreflective", "Ground Post", mTedSignStatus, "", Me, useCv, _
                   CBool(chkShowInLegend.Value), sheetScText, _
                   Trim$(txtPropCode.Text), Trim$(txtPropDesc.Text), mTedLevelToken
    CommandState.StartPrimitive tool
    lblStatusBar.Caption = "Click in MicroStation view to place " & sDef.Code & " on " & mTedLevelToken & " (Right-click to finish)."
End Sub

Private Sub btnRefreshManifest_Click()
    RefreshManifest
    lblStatusBar.Caption = "Manifest refreshed from active DGN model."
End Sub

Private Sub btnClearManifest_Click()
    Dim n As Long
    n = ClearManifestFromModel()
    RefreshManifest
    lblStatusBar.Caption = "Cleared " & CStr(n) & " sign(s) from active manifest."
End Sub

Private Sub btnPlaceTable_Click()
    Dim rows() As ManifestRow, rc As Long, tot As Long
    ScanActiveModelManifest rows, rc, tot
    If rc = 0 Then
        lblStatusBar.Caption = "No signs found in active model. Place a sign first."
        MsgBox "No traffic signs were found in the active model." & vbCrLf & _
               "Place at least one sign (with 'Show in Manifest' checked) before placing the Manifest Table.", _
               vbInformation, "Sign Manifest"
        Exit Sub
    End If
    Dim sc As Double
    sc = Val(txtScale.Text): If sc <= 0# Then sc = 1#
    Dim tool As clsPlaceManifestTool
    Set tool = New clsPlaceManifestTool
    tool.Configure sc
    CommandState.StartPrimitive tool
    lblStatusBar.Caption = "Click in MicroStation view to place Sign Manifest Table (" & CStr(tot) & " sign(s))."
End Sub