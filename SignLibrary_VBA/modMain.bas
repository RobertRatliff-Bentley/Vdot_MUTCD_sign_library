Attribute VB_Name = "modMain"
Option Explicit

' =============================================================================
' MicroStation VBA Entry Point — VDOT / MUTCD 11th Ed. Traffic Sign Library
' Run via Key-in: vba run [Vdot_MUTCD_sign_library]modMain.ShowSignLibrary
' Created by Robert Ratliff
' =============================================================================

Public Sub Main()
    ShowSignLibrary
End Sub

Public Sub ShowSignLibrary()
    EnsureCatalogLoaded
    frmSignLibrary.Show vbModeless
End Sub
