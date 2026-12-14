VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPlaceSignTool"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Interactive MicroStation Cursor Placement Tool for Traffic Signs
' Mirrors SignPlacementTool (DgnPrimitiveTool) in sign_library.py
' =============================================================================

Implements IPrimitiveCommandEvents

Private mSign As SignDef
Private mScale As Double
Private mRotDeg As Double
Private mCustomLegend As String
Private mCustomName As String
Private mShowInManifest As Boolean
Private mShowInLegend As Boolean
Private mSheetScale As String
Private mSheeting As String
Private mMountType As String
Private mSignStatus As String
Private mNotes As String
Private mUseClearview As Boolean
Private mCodeOverride As String
Private mDescOverride As String
Private mTedLevelToken As String
Private mOnPlacedHost As clsSignLibraryUI
Private mPreviewCell As CellElement
Private mPreviewOrigin As Point3d

Public Sub Configure(ByRef sDef As SignDef, ByVal scaleFactor As Double, ByVal rotDeg As Double, _
                     ByVal customLegend As String, ByVal customName As String, _
                     ByVal showInManifest As Boolean, ByVal sheeting As String, _
                     ByVal mountType As String, ByVal signStatus As String, _
                     ByVal notes As String, ByVal uiHost As clsSignLibraryUI, _
                     Optional ByVal useClearview As Boolean = False, _
                     Optional ByVal showInLegend As Boolean = False, _
                     Optional ByVal sheetScale As String = "1:1 (Full Size)", _
                     Optional ByVal codeOverride As String = "", _
                     Optional ByVal descOverride As String = "", _
                     Optional ByVal tedLevelToken As String = "TRAF_GN_DES_SI")
    mSign = sDef
    mScale = scaleFactor
    mRotDeg = rotDeg
    mCustomLegend = customLegend
    mCustomName = customName
    mShowInManifest = showInManifest
    mShowInLegend = showInLegend
    mSheetScale = sheetScale
    mSheeting = sheeting
    mMountType = mountType
    mSignStatus = signStatus
    mNotes = notes
    mUseClearview = useClearview
    mCodeOverride = codeOverride
    mDescOverride = descOverride
    mTedLevelToken = tedLevelToken
    Set mOnPlacedHost = uiHost
End Sub

Private Sub EnsureViewsFillEnabled()
    On Error Resume Next
    Dim vi As Long
    For vi = 1 To 8
        If ActiveDesignFile.Views(vi).IsOpen Then
            If Not ActiveDesignFile.Views(vi).DisplaysFill Then
                ActiveDesignFile.Views(vi).DisplaysFill = True
                ActiveDesignFile.Views(vi).Redraw
            End If
        End If
    Next vi
End Sub

Private Sub IPrimitiveCommandEvents_Start()
    EnsureViewsFillEnabled
    ShowCommand "Place Sign: " & mSign.Code & " - " & mSign.Name
    ShowPrompt "Left-click to place sign (Right-click to finish)"
    mPreviewOrigin = Point3dZero
    Set mPreviewCell = BuildSignCell(mSign, mPreviewOrigin, mScale, mRotDeg, mCustomLegend, mUseClearview, mTedLevelToken)
    CommandState.StartDynamics
End Sub

Private Sub IPrimitiveCommandEvents_Dynamics(Point As Point3d, ByVal View As View, ByVal DrawMode As MsdDrawingMode)
    On Error Resume Next
    If Not mPreviewCell Is Nothing Then
        Dim delta As Point3d
        delta = Point3dSubtract(Point, mPreviewOrigin)
        If delta.X <> 0# Or delta.Y <> 0# Or delta.Z <> 0# Then
            mPreviewCell.Move delta
            mPreviewOrigin = Point
        End If
        mPreviewCell.Redraw DrawMode
    End If
End Sub

Private Sub IPrimitiveCommandEvents_DataPoint(Point As Point3d, ByVal View As View)
    On Error GoTo ErrHandler
    Dim cell As CellElement
    Set cell = BuildSignCell(mSign, Point, mScale, mRotDeg, mCustomLegend, mUseClearview, mTedLevelToken)
    If Not cell Is Nothing Then
        ActiveModelReference.AddElement cell
        cell.Redraw msdDrawingModeNormal
        AttachSignItemTypeData cell, mSign, mCustomLegend, mCustomName, mShowInManifest, _
                               mShowInLegend, mSheeting, mMountType, mSignStatus, _
                               mScale, mSheetScale, mRotDeg, mNotes, mUseClearview, _
                               mCodeOverride, mDescOverride
        ShowStatus "Placed " & mSign.Code & " (" & mSign.Name & ") with SignLibrary/TrafficSign ItemType"
        If Not mOnPlacedHost Is Nothing Then
            mOnPlacedHost.RefreshManifest
        End If
    End If
    Exit Sub
ErrHandler:
    ShowError "Sign placement failed: " & Err.Description
End Sub

Private Sub IPrimitiveCommandEvents_Reset()
    CommandState.StartDefaultCommand
End Sub

Private Sub IPrimitiveCommandEvents_Cleanup()
    Set mPreviewCell = Nothing
    ShowPrompt ""
End Sub

Private Sub IPrimitiveCommandEvents_Keyin(ByVal Keyin As String)
End Sub
