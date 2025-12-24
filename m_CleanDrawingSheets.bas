Attribute VB_Name = "m_CleanDrawingSheets"
Dim swApp As SldWorks.SldWorks

Sub CleanDrawing()

    Set swApp = Application.SldWorks
    
    Dim swModel As SldWorks.ModelDoc2
    Dim swDraw As SldWorks.DrawingDoc
    
    Set swModel = swApp.ActiveDoc
    Set swDraw = swModel

    If swDraw Is Nothing Then
        MsgBox "Please open a drawing document.", vbExclamation
        Exit Sub
    End If
    
    ' Show selection dialog
    Dim userChoice As String
    userChoice = InputBox("Select operation mode:" & vbCrLf & vbCrLf & _
                         "1 - Remove Cut/Detail Views" & vbCrLf & _
                         "2 - Delete Dimensions" & vbCrLf & _
                         "3 - Delete Tables" & vbCrLf & _
                         "4 - Delete Notes" & vbCrLf & _
                         "5 - Set Hidden Lines Removed" & vbCrLf & _
                         "6 - Export to DXF" & vbCrLf & _
                         "7 - Delete Invalid Sheets (keep xxW only)" & vbCrLf & _
                         "8 - Clean All (1-5)" & vbCrLf & _
                         "9 - Run Auto (Rename > Delete Invalid > Clean All)" & vbCrLf & vbCrLf & _
                         "Enter number:", "Drawing Operations", "")
    
    ' Exit if cancelled
    If userChoice = "" Then
        MsgBox "Operation cancelled.", vbInformation
        Exit Sub
    End If
    
    ' Execute based on selection
    Select Case userChoice
        Case "1"
            RemoveCutAndDetailViews swDraw, swModel
            swDraw.EditRebuild
            MsgBox "? Cut/Detail views removed!", vbInformation
            
        Case "2"
            DeleteAllDimensions swDraw, swModel
            swDraw.EditRebuild
            MsgBox "? Dimensions deleted!", vbInformation
            
        Case "3"
            DeleteAllTables swDraw, swModel
            swDraw.EditRebuild
            MsgBox "? Tables deleted!", vbInformation
            
        Case "4"
            DeleteAllNotes swDraw, swModel
            swDraw.EditRebuild
            MsgBox "? Notes deleted!", vbInformation
            
        Case "5"
            SetHiddenLinesRemoved swDraw
            swDraw.EditRebuild
            MsgBox "? Views set to Hidden Lines Removed!", vbInformation
            
        Case "6"
            ExportSheetsToDXF swDraw, swModel
            
        Case "7"
            DeleteInvalidSheets swDraw
            MsgBox "? Invalid sheets deleted!", vbInformation
            
        Case "8"
            RemoveCutAndDetailViews swDraw, swModel
            DeleteAllDimensions swDraw, swModel
            DeleteAllTables swDraw, swModel
            DeleteAllNotes swDraw, swModel
            SetHiddenLinesRemoved swDraw
            swDraw.EditRebuild
            MsgBox "? Drawing cleaned successfully!", vbInformation
            
        Case "9"
            RenameSheetsByPartNumber
            DeleteInvalidSheets swDraw
            RemoveCutAndDetailViews swDraw, swModel
            DeleteAllDimensions swDraw, swModel
            DeleteAllTables swDraw, swModel
            DeleteAllNotes swDraw, swModel
            SetHiddenLinesRemoved swDraw
            swDraw.EditRebuild
            MsgBox "? Auto sequence completed: Renamed > Deleted Invalid > Cleaned!", vbInformation

        Case Else
            MsgBox "Invalid selection. Please enter a number between 1 and 9.", vbExclamation
    End Select

End Sub

'-----------------------------------------
' Delete sheets that don't follow xxW pattern
'-----------------------------------------
Sub DeleteInvalidSheets(draw As SldWorks.DrawingDoc)
    Dim swModel As SldWorks.ModelDoc2
    Dim vSheetNames As Variant
    Dim sSheetName As String
    Dim i As Integer
    Dim deletedCount As Integer
    Dim bRet As Boolean
    Dim firstTwoChars As String
    Dim thirdChar As String
    Dim validSheetFound As Boolean
    Dim validSheet As String
    Dim sheetsToDelete As Collection
    
    Set swModel = draw
    Set sheetsToDelete = New Collection
    
    ' Get all sheet names
    vSheetNames = draw.GetSheetNames
    deletedCount = 0
    validSheetFound = False
    
    ' First pass: identify sheets to delete and find a valid sheet
    For i = 0 To UBound(vSheetNames)
        sSheetName = vSheetNames(i)
        
        ' Check if sheet name is at least 3 characters
        If Len(sSheetName) >= 3 Then
            firstTwoChars = Left(sSheetName, 2)
            thirdChar = Mid(sSheetName, 3, 1)
            
            ' Check if first two characters are digits
            If IsNumeric(firstTwoChars) Then
                ' Check if third character is "W"
                If UCase(thirdChar) = "W" Then
                    ' This is a VALID sheet
                    If Not validSheetFound Then
                        validSheet = sSheetName
                        validSheetFound = True
                    End If
                Else
                    ' This sheet should be deleted (pattern xxA, xxP, xxS, etc.)
                    Debug.Print "Invalid sheet found: " & sSheetName
                    sheetsToDelete.Add sSheetName
                End If
            End If
        End If
    Next i
    
    ' Check if we have a valid sheet to activate
    If sheetsToDelete.count > 0 And Not validSheetFound Then
        MsgBox "Cannot delete sheets - no valid 'xxW' pattern sheet found to keep active!", vbExclamation
        Debug.Print "? No valid xxW sheet found - aborting deletion"
        Exit Sub
    End If
    
    ' Activate a valid sheet before deleting
    If sheetsToDelete.count > 0 And validSheetFound Then
        bRet = draw.ActivateSheet(validSheet)
    End If
    
    ' Second pass: delete the identified sheets using SelectByID2 and DeleteSelection
    If sheetsToDelete.count > 0 Then
        For i = 1 To sheetsToDelete.count
            sSheetName = sheetsToDelete(i)
            
            ' Make sure we're not on the sheet we're trying to delete
            bRet = draw.ActivateSheet(validSheet)
            
            ' Select the sheet by name using SelectByID2
            bRet = swModel.Extension.SelectByID2(sSheetName, "SHEET", 0, 0, 0, False, 0, Nothing, 0)
            
            If bRet Then
                ' Delete the selected sheet
                swModel.DeleteSelection False
                deletedCount = deletedCount + 1
                Debug.Print "? Deleted: " & sSheetName
            Else
                Debug.Print "? Failed to select sheet: " & sSheetName
            End If
        Next i
    End If
    
    ' Reactivate valid sheet after deletion
    If validSheetFound Then
        draw.ActivateSheet validSheet
    End If
    
    If deletedCount > 0 Then
        Debug.Print "? Total deleted: " & deletedCount & " sheet(s)"
    Else
        Debug.Print "? No invalid sheets found"
    End If
End Sub


'-----------------------------------------
' Remove Cut and Detail Views
'-----------------------------------------
Sub RemoveCutAndDetailViews(draw As SldWorks.DrawingDoc, model As SldWorks.ModelDoc2)
    Dim vSheetNames As Variant
    Dim sSheetName As String
    Dim i As Integer
    Dim deletedCount As Integer
    Dim bRet As Boolean
    Dim viewType As Long
    Dim swView As SldWorks.view
    Dim swSheet As SldWorks.sheet
    
    vSheetNames = draw.GetSheetNames
    deletedCount = 0
    
    For i = 0 To UBound(vSheetNames)
        sSheetName = vSheetNames(i)
        bRet = draw.ActivateSheet(sSheetName)
        Set swSheet = draw.GetCurrentSheet
        Set swView = swSheet.GetViews()(0)
        
        Set swView = swView.GetNextView ' Skip sheet view
        Do While Not swView Is Nothing
            
            viewType = swView.Type
            
            If viewType = 3 Or viewType = 7 Then
                Dim viewName As String
                viewName = swView.name
                bRet = model.Extension.SelectByID2(viewName, "DRAWINGVIEW", 0, 0, 0, False, 0, Nothing, 0)
                If bRet Then
                    model.EditDelete
                    deletedCount = deletedCount + 1
                End If
            End If
            
            Set swView = swView.GetNextView
        Loop
    Next i
    
    If deletedCount > 0 Then
        Debug.Print "? Removed " & deletedCount & " cut/detail view(s)"
    Else
        Debug.Print "? No cut or detail views found"
    End If
End Sub


'-----------------------------------------
' Delete all Display Dimensions from all sheets
'-----------------------------------------
Sub DeleteAllDimensions(draw As SldWorks.DrawingDoc, model As SldWorks.ModelDoc2)
    Dim vSheets As Variant
    vSheets = draw.GetViews

    Dim swDispDims() As SldWorks.DisplayDimension
    Dim dimsInit As Boolean
    dimsInit = False
    
    Dim i As Long, j As Long
    For i = 0 To UBound(vSheets)
        Dim vViews As Variant
        vViews = vSheets(i)
        
        draw.ActivateSheet vViews(0).name
        
        For j = 0 To UBound(vViews)
            Dim swView As SldWorks.view
            Set swView = vViews(j)
            
            Dim swDispDim As SldWorks.DisplayDimension
            Set swDispDim = swView.GetFirstDisplayDimension5
            
            While Not swDispDim Is Nothing
                If dimsInit Then
                    ReDim Preserve swDispDims(UBound(swDispDims) + 1)
                Else
                    ReDim swDispDims(0)
                    dimsInit = True
                End If
                Set swDispDims(UBound(swDispDims)) = swDispDim
                Debug.Print "Found dimension: " & swDispDim.GetDimension2(0).FullName
                Set swDispDim = swDispDim.GetNext5
            Wend
        Next j
    Next i
    
    If dimsInit Then
        Dim selCount As Long
        selCount = model.Extension.MultiSelect2(swDispDims, False, Nothing)
        If selCount > 0 Then
            model.Extension.DeleteSelection2 swDeleteSelectionOptions_e.swDelete_Absorbed
            Debug.Print "? Deleted " & selCount & " dimensions from all sheets"
        Else
            Debug.Print "? Failed to select dimensions"
        End If
    Else
        Debug.Print "? No dimensions found"
    End If
End Sub


'-----------------------------------------
' Delete all Tables from all sheets
'-----------------------------------------
Sub DeleteAllTables(draw As SldWorks.DrawingDoc, model As SldWorks.ModelDoc2)
    Dim vSheets As Variant
    vSheets = draw.GetViews
    
    Dim deletedCount As Long
    deletedCount = 0
    
    Dim i As Long
    For i = 0 To UBound(vSheets)
        Dim vViews As Variant
        vViews = vSheets(i)
        draw.ActivateSheet vViews(0).name
        
        Dim j As Long
        For j = 0 To UBound(vViews)
            Dim swView As SldWorks.view
            Set swView = vViews(j)
            
            Dim vTableAnns As Variant
            On Error Resume Next
            vTableAnns = swView.GetTableAnnotations
            On Error GoTo 0
            
            If Not IsEmpty(vTableAnns) Then
                Dim k As Long
                For k = 0 To UBound(vTableAnns)
                    Dim swTable As SldWorks.TableAnnotation
                    Set swTable = vTableAnns(k)
                    
                    If Not swTable Is Nothing Then
                        Dim swAnn As SldWorks.Annotation
                        Set swAnn = swTable.GetAnnotation
                        
                        If swAnn.Select3(False, Nothing) Then
                            model.EditDelete
                            deletedCount = deletedCount + 1
                            Debug.Print "Deleted table: " & swTable.title
                        End If
                    End If
                Next k
            End If
        Next j
    Next i
    
    If deletedCount > 0 Then
        Debug.Print "? Deleted " & deletedCount & " tables from all sheets"
    Else
        Debug.Print "? No tables found in drawing"
    End If
End Sub


'-----------------------------------------
' Delete all Notes (Text Annotations)
'-----------------------------------------
Sub DeleteAllNotes(draw As SldWorks.DrawingDoc, model As SldWorks.ModelDoc2)
    Dim vSheets As Variant
    vSheets = draw.GetViews
    
    Dim swNotes() As SldWorks.Note
    Dim notesInit As Boolean
    notesInit = False
    
    Dim i As Long, j As Long
    For i = 0 To UBound(vSheets)
        Dim vViews As Variant
        vViews = vSheets(i)
        
        draw.ActivateSheet vViews(0).name
        
        For j = 0 To UBound(vViews)
            Dim swView As SldWorks.view
            Set swView = vViews(j)
            
            Dim vNotes As Variant
            vNotes = swView.GetNotes
            
            If Not IsEmpty(vNotes) Then
                Dim k As Long
                For k = 0 To UBound(vNotes)
                    Dim swNote As SldWorks.Note
                    Set swNote = vNotes(k)
                    
                    If Not swNote Is Nothing Then
                        If notesInit Then
                            ReDim Preserve swNotes(UBound(swNotes) + 1)
                        Else
                            ReDim swNotes(0)
                            notesInit = True
                        End If
                        Set swNotes(UBound(swNotes)) = swNote
                        Debug.Print "Found note: " & swNote.GetText
                    End If
                Next k
            End If
        Next j
    Next i
    
    If notesInit Then
        Dim selCount As Long
        selCount = model.Extension.MultiSelect2(swNotes, False, Nothing)
        If selCount > 0 Then
            model.Extension.DeleteSelection2 swDeleteSelectionOptions_e.swDelete_Absorbed
            Debug.Print "? Deleted " & selCount & " notes from all sheets"
        Else
            Debug.Print "? Failed to select notes"
        End If
    Else
        Debug.Print "? No notes found"
    End If
End Sub


'-----------------------------------------
' Set all drawing views to Hidden Lines Removed
'-----------------------------------------
Sub SetHiddenLinesRemoved(swDraw As SldWorks.DrawingDoc)

    Dim vSheets As Variant
    vSheets = swDraw.GetViews
    
    Dim i As Long, j As Long
    
    For i = 0 To UBound(vSheets)
        Dim vViews As Variant
        vViews = vSheets(i)
        
        swDraw.ActivateSheet vViews(0).name
        
        For j = 0 To UBound(vViews)
            Dim swView As SldWorks.view
            Set swView = vViews(j)
            
            If Not swView Is Nothing Then
                swView.SetDisplayMode swDisplayMode_e.swFACETED_HIDDEN
                Debug.Print "View: " & swView.name & " on Sheet: " & vViews(0).name & " ? Hidden Lines Removed"
            End If
        Next j
    Next i
    
    Debug.Print "? All views set to Hidden Lines Removed"
End Sub

Sub ExportSheetsToDXF(draw As SldWorks.DrawingDoc, model As SldWorks.ModelDoc2)

    Dim swApp As SldWorks.SldWorks: Set swApp = Application.SldWorks
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    
    Dim sModelPath As String, sFolder As String, sDXFFolder As String
    Dim beforeList As Collection: Set beforeList = New Collection
    Dim afterList As Collection: Set afterList = New Collection
    Dim newDXFs As Collection: Set newDXFs = New Collection
    
    Dim vSheets As Variant
    Dim i As Long, file As Object
    
    '--------------------------------------
    ' 1) KI?M TRA FILE ÐÃ SAVE CHUA
    '--------------------------------------
    sModelPath = model.GetPathName
    If sModelPath = "" Then
        MsgBox "Please save the drawing first!", vbExclamation
        Exit Sub
    End If
    
    sFolder = Left(sModelPath, InStrRev(sModelPath, "\"))
    sDXFFolder = sFolder & "DXF"
    If Not fso.FolderExists(sDXFFolder) Then fso.CreateFolder sDXFFolder
    
    '--------------------------------------
    ' 2) LUU DANH SÁCH FILE DXF TRU?C KHI EXPORT
    '--------------------------------------
    For Each file In fso.GetFolder(sDXFFolder).Files
        If LCase(Right(file.name, 4)) = ".dxf" Then
            beforeList.Add file.name
        End If
    Next file
    
    '--------------------------------------
    ' 3) EXPORT DXF 1 L?N DUY NH?T
    '--------------------------------------
    Dim errors As Long, warnings As Long
    Dim tempDXF As String
    tempDXF = sDXFFolder & "\BASE_EXPORT.dxf"   ' tên base không quan tr?ng
    
    model.Extension.SaveAs tempDXF, _
        swSaveAsCurrentVersion, _
        swSaveAsOptions_Silent, Nothing, errors, warnings
    
    '--------------------------------------
    ' 4) QUÉT L?I DANH SÁCH FILE DXF SAU EXPORT
    '--------------------------------------
    For Each file In fso.GetFolder(sDXFFolder).Files
        If LCase(Right(file.name, 4)) = ".dxf" Then
            afterList.Add file.name
        End If
    Next file
    
    '--------------------------------------
    ' 5) XÁC Ð?NH FILE DXF M?I T?O
    '--------------------------------------
    Dim found As Boolean, j As Long
    For i = 1 To afterList.count
        found = False
        
        For j = 1 To beforeList.count
            If afterList(i) = beforeList(j) Then
                found = True: Exit For
            End If
        Next j
        
        If Not found Then
            newDXFs.Add afterList(i)
        End If
    Next i
    
    '--------------------------------------
    ' 6) SORT DANH SÁCH DXF M?I THEO TÊN FILE
    '--------------------------------------
    Dim sorted() As String
    ReDim sorted(1 To newDXFs.count)
    
    For i = 1 To newDXFs.count
        sorted(i) = newDXFs(i)
    Next i
    
    Dim t As String
    For i = 1 To UBound(sorted)
        For j = i + 1 To UBound(sorted)
            If UCase(sorted(j)) < UCase(sorted(i)) Then
                t = sorted(i)
                sorted(i) = sorted(j)
                sorted(j) = t
            End If
        Next j
    Next i
    
    '--------------------------------------
    ' 7) RENAME THEO TH? T? SHEET + DEBUG (Sheet X)
    '--------------------------------------
    vSheets = draw.GetSheetNames
    
    For i = 1 To UBound(sorted)
    
        Dim oldName As String, newName As String
        Dim sheetName As String
        Dim sheetIndex As Long
        
        sheetName = vSheets(i - 1)
        sheetIndex = i   ' Sheet 1, Sheet 2, Sheet 3...
        
        oldName = sDXFFolder & "\" & sorted(i)
        newName = sDXFFolder & "\" & sheetName & ".dxf"
        
        ' Xóa n?u dã t?n t?i
        If fso.FileExists(newName) Then
            fso.DeleteFile newName, True
        End If
        
        ' Rename file
        Name oldName As newName
        
        ' DEBUG FORMAT:
        ' Renamed: 00_BASE_EXPORT.dxf -> 54W501LA-A-01-001.dxf (Sheet 1)
        Debug.Print "Renamed: "; sorted(i); " -> "; sheetName & ".dxf"; _
                    " (Sheet "; sheetIndex; ")"
    Next i

    
    '--------------------------------------
    ' 8) XÓA FILE BASE EXPORT
    '--------------------------------------
    If fso.FileExists(tempDXF) Then fso.DeleteFile tempDXF, True
    
    MsgBox "DXF Export Completed Successfully!", vbInformation

End Sub


