Attribute VB_Name = "m_RenameSheets"
Sub MainRenameSheets()
    FrmRenameSheets.Show vbModal
    'FrmRenameSheets.Show vbModeless
End Sub

Sub RenameSheetsByOrder()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swDraw As SldWorks.DrawingDoc
    Dim swSheet As SldWorks.sheet
    Dim sheetNames As Variant
    Dim currentName As String
    Dim expectedName As String
    Dim tempName As String
    Dim i As Integer

    ' Get the SolidWorks application object
    Set swApp = Application.SldWorks
    Debug.Print "SolidWorks application object obtained."
    
    ' Get the active document
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        Debug.Print "No active document found."
        Exit Sub
    End If
    Debug.Print "Active document obtained."
    
    ' Ensure the document is a drawing
    If swModel.GetType <> swDocumentTypes_e.swDocDRAWING Then
        Debug.Print "The active document is not a drawing."
        Exit Sub
    End If
    Debug.Print "Active document is a drawing."
    
    ' Get the active drawing document
    Set swDraw = swModel
    Debug.Print "Active drawing document obtained."
    
    ' Get all sheet names in the drawing
    sheetNames = swDraw.GetSheetNames
    Debug.Print "Sheet names obtained: " & Join(sheetNames, ", ")

    ' First pass: Rename sheets to temporary names to avoid conflicts
    For i = 0 To UBound(sheetNames)
        Set swSheet = swDraw.sheet(sheetNames(i))
        expectedName = "Sheet" & (i + 1)
        If sheetNames(i) <> expectedName Then
            Debug.Print "Sheet " & sheetNames(i) & " does not match expected name " & expectedName
            tempName = "Temp" & (i + 1)
            swSheet.SetName tempName
        End If
    Next i

    ' Second pass: Rename temp sheets to final names
    For i = 0 To UBound(sheetNames)
        expectedName = "Sheet" & (i + 1)
        On Error Resume Next
        Set swSheet = swDraw.sheet("Temp" & (i + 1))
        If Not swSheet Is Nothing Then
            Debug.Print "Renaming sheet from Temp" & (i + 1) & " to " & expectedName
            swSheet.SetName expectedName
        End If
        On Error GoTo 0
    Next i
    
    ' Rebuild the drawing
    swModel.EditRebuild3
    Debug.Print "Drawing rebuilt."
    Debug.Print "All sheets have been renamed in order."
End Sub

Sub RenameSheetsByPartNumber()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As ModelDoc2
    Dim swDraw As DrawingDoc
    Dim swSheet As sheet
    Dim sheetNames As Variant
    Dim usedNames As Object
    Dim view As view
    Dim modelRef As ModelDoc2
    Dim modelPath As String
    Dim fileName As String
    Dim i As Integer
    Dim baseName As String
    Dim newName As String
    Dim count As Integer
    Dim pos As Integer
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        Debug.Print "No active document found."
        Exit Sub
    End If
    
    If swModel.GetType <> swDocDRAWING Then
        Debug.Print "Please open a drawing document."
        Exit Sub
    End If
    
    Set swDraw = swModel
    sheetNames = swDraw.GetSheetNames
    Set usedNames = CreateObject("Scripting.Dictionary")
    
    For i = 0 To UBound(sheetNames)
        swDraw.ActivateSheet sheetNames(i)
        Set swSheet = swDraw.GetCurrentSheet
        
        ' Get the first model view
        Set view = swDraw.GetFirstView
        If Not view Is Nothing Then Set view = view.GetNextView
        
        If Not view Is Nothing Then
            Set modelRef = view.ReferencedDocument
            
            If Not modelRef Is Nothing Then
                ' Get the full path of the referenced model
                modelPath = modelRef.GetPathName
                
                If modelPath <> "" Then
                    ' Extract file name without extension
                    pos = InStrRev(modelPath, "\")
                    If pos > 0 Then
                        fileName = Mid(modelPath, pos + 1)
                    Else
                        fileName = modelPath
                    End If
                    
                    ' Remove file extension (.sldprt, .sldasm, etc.)
                    pos = InStrRev(fileName, ".")
                    If pos > 0 Then
                        fileName = Left(fileName, pos - 1)
                    End If
                    
                    baseName = fileName
                Else
                    ' Model not saved yet
                    baseName = modelRef.GetTitle
                End If
            Else
                baseName = "UnnamedModel"
            End If
        Else
            baseName = "NoView"
        End If
        
        ' Clean base name - remove invalid characters for sheet names
        baseName = Trim(baseName)
        baseName = Replace(baseName, "/", "-")
        baseName = Replace(baseName, "\", "-")
        baseName = Replace(baseName, ":", "-")
        baseName = Replace(baseName, "*", "-")
        baseName = Replace(baseName, "?", "-")
        baseName = Replace(baseName, """", "-")
        baseName = Replace(baseName, "<", "-")
        baseName = Replace(baseName, ">", "-")
        baseName = Replace(baseName, "|", "-")
        
        ' Ensure unique name with (i) suffix
        newName = baseName
        count = 1
        Do While usedNames.exists(newName)
            newName = baseName & "(" & count & ")"
            count = count + 1
        Loop
        
        usedNames.Add newName, True
        
        ' Rename the sheet
        On Error Resume Next
        swSheet.SetName newName
        On Error GoTo 0
        
        Debug.Print "Renamed sheet '" & sheetNames(i) & "' to '" & newName & "'"
    Next i
    
    ' Rebuild the drawing
    swModel.EditRebuild3
    
    Debug.Print "Drawing rebuilt."
    Debug.Print "Sheets renamed using actual file names with duplicates handled."
End Sub
