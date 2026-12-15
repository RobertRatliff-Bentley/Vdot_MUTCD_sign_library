VDOT / MUTCD 11th Ed. Traffic Sign Library — MicroStation VBA Edition
=====================================================================
Created by Robert Ratliff  |  Build 2026-12-14  |  500 Official Signs

Files included in this folder:
  1. modMain.bas            - Entry point (ShowSignLibrary / Main)
  2. modSignCatalog.bas     - All 454 MUTCD 11th Ed. + VDOT VWAPM (2026) signs + FHWA silhouettes
  3. modSignGeometry.bas    - DGN cell builder (all shapes, colors, symbols, legends, Tag metadata)
  4. modSignManifest.bas    - Active-model manifest scanner, Clear Manifest, & DGN Manifest Table builder
  5. clsPlaceSignTool.cls   - Interactive cursor placement with live dynamics for signs
  6. clsPlaceManifestTool.cls - Interactive cursor placement with live dynamics for Manifest Table
  7. clsSignLibraryUI.cls   - Full Dark-Mode VDOT/MUTCD UserForm UI controller

How to load into MicroStation (4 quick steps):
  1. In MicroStation, open Utilities -> Macro -> Project Manager (or Key-in: VBA MANAGER).
  2. Click "Create Project..." and save it as:
       C:\Users\Robert.Ratliff\Desktop\SignLibrary\Vdot_MUTCD_sign_library.mvba
  3. Open the Visual Basic Editor (Alt+F11), right-click Vdot_MUTCD_sign_library -> Import File...,
     and import all .bas and .cls files from SignLibrary_VBA\.
  4. In the Visual Basic Editor, click Insert -> UserForm, change its (Name) property to:
       frmSignLibrary
     Double-click the blank UserForm and paste these lines:

       Option Explicit
       Private mUI As clsSignLibraryUI
       Private Sub UserForm_Initialize()
           Set mUI = New clsSignLibraryUI
           mUI.AttachToForm Me
       End Sub
       Private Sub UserForm_Activate()
           If Not mUI Is Nothing Then mUI.EnableFormResizing
       End Sub
       Private Sub UserForm_Resize()
           If Not mUI Is Nothing Then mUI.OnResize
       End Sub
       Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
           If Not mUI Is Nothing Then
               mUI.Cleanup
               Set mUI = Nothing
           End If
       End Sub
       Private Sub UserForm_Terminate()
           If Not mUI Is Nothing Then
               mUI.Cleanup
               Set mUI = Nothing
           End If
       End Sub

  5. Save the project (Ctrl+S). Run anytime in MicroStation with:
       vba run [Vdot_MUTCD_sign_library]modMain.ShowSignLibrary
