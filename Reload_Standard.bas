Attribute VB_Name = "Reload_Standard"
Option Explicit
Public swApp As SldWorks.SldWorks
Public filePath As String

Sub ReloadStandard()
    Dim Part As Object
    Dim boolStatus As Boolean
    Dim fileOptions As Long
    
    ' Initialize SolidWorks application
    Set swApp = Application.SldWorks
    Set Part = swApp.ActiveDoc
    
    ' Exit if no active document
    If Part Is Nothing Then Exit Sub

    ' Check document type
    Select Case Part.GetType
        Case swDocumentTypes_e.swDocPART, swDocumentTypes_e.swDocASSEMBLY, swDocumentTypes_e.swDocDRAWING
            ' Valid document type, continue
        Case Else
            Exit Sub
    End Select

    ' Retrieve saved file path
    filePath = GetSetting("MySolidWorksMacros", "DraftingStandard", "FilePath", "")

    ' If no file path stored or file is missing, prompt user to select a file
    If filePath = "" Or Dir(filePath) = "" Then
        filePath = swApp.GetOpenFileName2("Select Drafting Standard File", "", "SolidWorks Drafting Standard (*.sldstd)|*.sldstd", fileOptions, "", "", "")

        ' Exit if no file selected
        If filePath = "" Then Exit Sub

        ' Save the selected file path for future use
        SaveSetting "MySolidWorksMacros", "DraftingStandard", "FilePath", filePath
    End If

    ' Load the drafting standard
    boolStatus = Part.Extension.LoadDraftingStandard(filePath)
End Sub

