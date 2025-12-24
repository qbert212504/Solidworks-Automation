Attribute VB_Name = "m_DrawingTool"
Option Explicit

Dim swApp As Object

'--------------------- DISABLE SAVE MODEL DATA ---------------------'
Public Sub DisableSaveModelData()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If Not swModel Is Nothing Then
        If swModel.GetType = swDocumentTypes_e.swDocDRAWING Then
            swModel.Extension.SetUserPreferenceToggle swUserPreferenceToggle_e.swDetailingModeSaveModelData, swUserPreferenceOption_e.swDetailingNoOptionSpecified, False
            MsgBox "Save model data has been disabled."
        Else
            MsgBox "This macro only works with drawing documents."
        End If
    Else
        MsgBox "No active document found. Please open a drawing and try again."
    End If
End Sub

'--------------------- EXPORT DXF ---------------------
Public Sub ExportDXF()
    Dim swApp As Object
    Dim swModel As Object
    Dim swPart As Object
    Dim sModelName As String
    Dim dxfFolderPath As String
    Dim fso As Object
    Dim partName As String
    Dim exportName As String
    Dim fullExportPath As String
    Dim userChoice As VbMsgBoxResult
    Dim varAlignment As Variant
    Dim dataAlignment() As Double
    Dim dataViews(1) As String
    Dim varViews As Variant
    Dim result As Boolean
    Dim cleanupStatus As String
    Dim i As Integer
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        MsgBox "No active document found. Please open a part file and try again."
        Exit Sub
    End If
    
    If swModel.GetType <> swDocumentTypes_e.swDocPART Then
        MsgBox "The active document is not a part. Please open a part file and try again."
        Exit Sub
    End If
    
    sModelName = swModel.GetPathName
    If sModelName = "" Then
        MsgBox "Please save the part file first."
        Exit Sub
    End If
    
    ' Prepare folder and file name
    partName = Mid(sModelName, InStrRev(sModelName, "\") + 1, InStrRev(sModelName, ".") - InStrRev(sModelName, "\") - 1)
    dxfFolderPath = Left(sModelName, InStrRev(sModelName, "\")) & "DXF"
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FolderExists(dxfFolderPath) Then fso.CreateFolder (dxfFolderPath)
    
    exportName = partName & ".dxf"
    fullExportPath = dxfFolderPath & "\" & exportName
    
    ' If file exists ? ask user
    If fso.FileExists(fullExportPath) Then
        userChoice = MsgBox("DXF file already exists:" & vbCrLf & fullExportPath & vbCrLf & vbCrLf & _
                            "Do you want to overwrite it?" & vbCrLf & vbCrLf & _
                            "Yes = Overwrite" & vbCrLf & _
                            "No = Save as new FACE number", vbYesNo + vbQuestion + vbDefaultButton2, "DXF Export")
        
        If userChoice = vbNo Then
            exportName = GetNextFaceName(dxfFolderPath, partName)
            fullExportPath = dxfFolderPath & "\" & exportName
        End If
    End If
    
    ' Prepare export options
    Set swPart = swModel
    ReDim dataAlignment(0 To 2)
    For i = 0 To UBound(dataAlignment)
        dataAlignment(i) = 0#
    Next i
    varAlignment = dataAlignment
    dataViews(0) = "*Current"
    varViews = dataViews
    
    ' Export to DWG/DXF
    result = swPart.ExportToDWG2(fullExportPath, sModelName, swExportToDWG_ExportAnnotationViews, _
                                 False, varAlignment, False, False, 0, varViews)
    
    ' Run cleanup
    cleanupStatus = CleanUpDXFFileName(dxfFolderPath, partName)
    
    If result Then
        'MsgBox "DXF exported successfully:" & vbCrLf & fullExportPath & vbCrLf & vbCrLf & cleanupStatus, vbInformation
    Else
        MsgBox "Failed to export DXF.", vbCritical
    End If
    
    swApp.CloseDoc partName
End Sub

'--------------------- EXPORT DRAWINGS TO DXFS ---------------------
Sub ExportSheetsToDXF()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swDraw As SldWorks.DrawingDoc
    Dim swSheet As SldWorks.sheet
    Dim vSheetNames As Variant
    Dim sSheetName As String
    Dim i As Integer
    Dim bRet As Boolean
    Dim sModelPath As String
    Dim sDXFFolder As String
    Dim sDXFFilePath As String
    Dim exportCount As Integer
    Dim fso As Object
    Dim swExportData As SldWorks.ExportPdfData
    
    ' Connect to SolidWorks
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    ' Check if active document is a drawing
    If swModel Is Nothing Then
        MsgBox "No document is open!", vbExclamation
        Exit Sub
    End If
    
    If swModel.GetType <> swDocDRAWING Then
        MsgBox "Active document must be a drawing!", vbExclamation
        Exit Sub
    End If
    
    ' Check if drawing is saved
    sModelPath = swModel.GetPathName
    If sModelPath = "" Then
        MsgBox "Please save the drawing file first!", vbExclamation
        Exit Sub
    End If
    
    Set swDraw = swModel
    
    ' Create DXF folder path
    Dim sFolder As String
    sFolder = Left(sModelPath, InStrRev(sModelPath, "\"))
    sDXFFolder = sFolder & "DXF\"
    
    ' Create FileSystemObject to check/create folder
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Create DXF folder if it doesn't exist
    If Not fso.FolderExists(sDXFFolder) Then
        fso.CreateFolder sDXFFolder
    End If
    
    ' Get all sheet names
    vSheetNames = swDraw.GetSheetNames
    exportCount = 0
    
    ' Store original sheet to restore later
    Dim originalSheet As String
    originalSheet = swDraw.GetCurrentSheet.GetName
    
    ' Loop through all sheets
    For i = 0 To UBound(vSheetNames)
        sSheetName = vSheetNames(i)
        
        ' Activate the sheet
        bRet = swDraw.ActivateSheet(sSheetName)
        
        If bRet Then
            ' Get current sheet
            Set swSheet = swDraw.GetCurrentSheet
            
            ' Create DXF file path using sheet name only
            sDXFFilePath = sDXFFolder & sSheetName & ".dxf"
            
            ' Export current sheet to DXF
            Dim errors As Long, warnings As Long
            bRet = swModel.Extension.SaveAs(sDXFFilePath, swSaveAsVersion_e.swSaveAsCurrentVersion, _
                                            swSaveAsOptions_e.swSaveAsOptions_Silent, Nothing, errors, warnings)
            
            If bRet Then
                exportCount = exportCount + 1
            Else
                MsgBox "Failed to export sheet: " & sSheetName & " (Error: " & errors & ")", vbExclamation
            End If
        End If
    Next i
    
    ' Restore original sheet
    swDraw.ActivateSheet originalSheet
    
    ' Show results
    If exportCount > 0 Then
        MsgBox "Successfully exported " & exportCount & " sheet(s) to DXF!" & vbCrLf & _
               "Location: " & sDXFFolder, vbInformation
    Else
        MsgBox "No sheets were exported.", vbExclamation
    End If
    
    Set fso = Nothing
    
End Sub


