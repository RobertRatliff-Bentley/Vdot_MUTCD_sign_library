VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPlaceManifestTool"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Interactive MicroStation Cursor Placement Tool for Sign Manifest Table
' Mirrors ManifestTablePlacementTool in sign_library.py
' =============================================================================

Implements IPrimitiveCommandEvents

Private mTableScale As Double
Private mPreviewTable As CellElement
Private mPreviewOrigin As Point3d

Public Sub Configure(ByVal tableScale As Double)
    mTableScale = IIf(tableScale < 0.1, 1#, tableScale)
End Sub

Private Sub IPrimitiveCommandEvents_Start()
    ShowCommand "Place Sign Manifest Table"
    ShowPrompt "Left-click anywhere to place Sign Manifest Table (Right-click to cancel)"
    mPreviewOrigin = Point3dZero
    Set mPreviewTable = BuildManifestTableCell(mPreviewOrigin, mTableScale)
    CommandState.StartDynamics
End Sub

Private Sub IPrimitiveCommandEvents_Dynamics(Point As Point3d, ByVal View As View, ByVal DrawMode As MsdDrawingMode)
    On Error Resume Next
    If Not mPreviewTable Is Nothing Then
        Dim delta As Point3d
        delta = Point3dSubtract(Point, mPreviewOrigin)
        If delta.X <> 0# Or delta.Y <> 0# Or delta.Z <> 0# Then
            mPreviewTable.Move delta
            mPreviewOrigin = Point
        End If
        mPreviewTable.Redraw DrawMode
    End If
End Sub

Private Sub IPrimitiveCommandEvents_DataPoint(Point As Point3d, ByVal View As View)
    On Error GoTo ErrHandler
    If mPreviewTable Is Nothing Then
        Set mPreviewTable = BuildManifestTableCell(Point, mTableScale)
        mPreviewOrigin = Point
    Else
        Dim delta As Point3d
        delta = Point3dSubtract(Point, mPreviewOrigin)
        If delta.X <> 0# Or delta.Y <> 0# Or delta.Z <> 0# Then
            mPreviewTable.Move delta
            mPreviewOrigin = Point
        End If
    End If
    If mPreviewTable Is Nothing Then
        ShowError "No signs found in active model to build Manifest Table."
    Else
        ActiveModelReference.AddElement mPreviewTable
        mPreviewTable.Redraw msdDrawingModeNormal
        Set mPreviewTable = Nothing
        ShowStatus "Placed Sign Manifest Table."
    End If
    CommandState.StartDefaultCommand
    Exit Sub
ErrHandler:
    Set mPreviewTable = Nothing
    ShowError "Failed to place Manifest Table: " & Err.Description
    CommandState.StartDefaultCommand
End Sub

Private Sub IPrimitiveCommandEvents_Reset()
    CommandState.StartDefaultCommand
End Sub

Private Sub IPrimitiveCommandEvents_Cleanup()
    Set mPreviewTable = Nothing
    ShowPrompt ""
End Sub

Private Sub IPrimitiveCommandEvents_Keyin(ByVal Keyin As String)
End Sub
