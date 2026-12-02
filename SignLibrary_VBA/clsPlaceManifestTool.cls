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

Public Sub Configure(ByVal tableScale As Double)
    mTableScale = IIf(tableScale < 0.1, 1#, tableScale)
End Sub

Private Sub IPrimitiveCommandEvents_Start()
    ShowCommand "Place Sign Manifest Table"
    ShowPrompt "Left-click anywhere to place Sign Manifest Table (Right-click to cancel)"
    CommandState.StartDynamics
End Sub

Private Sub IPrimitiveCommandEvents_Dynamics(Point As Point3d, ByVal View As View, ByVal DrawMode As MsdDrawingMode)
    On Error Resume Next
    Dim tbl As CellElement
    Set tbl = BuildManifestTableCell(Point, mTableScale)
    If Not tbl Is Nothing Then
        tbl.Redraw DrawMode
    End If
End Sub

Private Sub IPrimitiveCommandEvents_DataPoint(Point As Point3d, ByVal View As View)
    On Error GoTo ErrHandler
    Dim tbl As CellElement
    Set tbl = BuildManifestTableCell(Point, mTableScale)
    If tbl Is Nothing Then
        ShowError "No signs found in active model to build Manifest Table."
    Else
        ActiveModelReference.AddElement tbl
        tbl.Redraw msdDrawingModeNormal
        ShowStatus "Placed Sign Manifest Table."
    End If
    CommandState.StartDefaultCommand
    Exit Sub
ErrHandler:
    ShowError "Failed to place Manifest Table: " & Err.Description
    CommandState.StartDefaultCommand
End Sub

Private Sub IPrimitiveCommandEvents_Reset()
    CommandState.StartDefaultCommand
End Sub

Private Sub IPrimitiveCommandEvents_Cleanup()
    ShowPrompt ""
End Sub

Private Sub IPrimitiveCommandEvents_Keyin(ByVal Keyin As String)
End Sub
