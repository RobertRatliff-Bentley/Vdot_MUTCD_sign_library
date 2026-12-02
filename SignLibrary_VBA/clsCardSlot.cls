VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCardSlot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Clickable Sign Card Slot for Virtualized 4x3 Visual Sign Grid
' =============================================================================

Public WithEvents CardImg As MSForms.Image
Public SlotIndex As Long
Public OwnerUI As clsSignLibraryUI

Private Sub CardImg_Click()
    If Not OwnerUI Is Nothing Then
        OwnerUI.OnCardSlotClick SlotIndex
    End If
End Sub

Private Sub CardImg_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Not OwnerUI Is Nothing Then
        OwnerUI.OnCardSlotDblClick SlotIndex
    End If
End Sub
