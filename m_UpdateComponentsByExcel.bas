Attribute VB_Name = "m_UpdateComponentsByExcel"
Option Explicit

' ===== Module: Export/Import properties to/from Excel (Feature tree order)
' Uses late-binding (no requirement to set SOLIDWORKS type library)
' Main improvements:
'  - Read/write properties for the configuration that the component actually references
'  - Write both model-level and config-level properties when importing
'  - Safer null checks and logging

' -----------------------
' EXPORT
' -----------------------
Public Sub ExportComponentPartNumbersToExcel()
    Dim swApp As Object, swModel As Object, swFeat As Object
    Dim filePath As String
    Dim xlApp As Object, xlWb As Object, xlWs As Object
    Dim startItemNo As Long

    On Error Resume Next
    Set swApp = GetObject(, "SldWorks.Application")
    If swApp Is Nothing Then
        Set swApp = CreateObject("SldWorks.Application")
    End If
    On Error GoTo 0

    If swApp Is Nothing Then
        MsgBox "Cannot connect to SolidWorks", vbCritical
        Exit Sub
    End If

    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then Exit Sub
    If swModel.GetType <> 2 Then Exit Sub ' swDocASSEMBLY

    filePath = Environ$("TEMP") & "\Property Table.xlsx"

    Dim colComponents As Collection
    Dim dictExported As Object
    Set colComponents = New Collection
    Set dictExported = CreateObject("Scripting.Dictionary")

    Debug.Print "=== Starting Export - Collecting components in Feature Tree order ==="

    Set swFeat = swModel.FirstFeature
    startItemNo = 1

    Do While Not swFeat Is Nothing
        CollectFromFeature swFeat, colComponents, startItemNo, dictExported
        Set swFeat = swFeat.GetNextFeature
    Loop

    Debug.Print "Total components collected: " & colComponents.count

    ' Write to Excel
    On Error GoTo ErrHandler
    Set xlApp = CreateObject("Excel.Application")
    Set xlWb = xlApp.Workbooks.Add
    Set xlWs = xlWb.sheets(1)

    Dim headers As Variant
    headers = Array("ITEM NO.", "PART NUMBER", "P-Rev", "Description", "Brand", "Project", _
                    "OG-Width", "OG-Depth", "OG-Height", "Material Note", "Finished", _
                    "Edge Banding 1", "Edge Banding 2", "Raw Code", "Finish Code")
    Dim i As Long
    For i = LBound(headers) To UBound(headers)
        xlWs.Cells(1, i + 1).value = headers(i)
    Next i

    Dim rowIdx As Long
    Dim compData As Object
    rowIdx = 2
    For i = 1 To colComponents.count
        Set compData = colComponents(i)

        xlWs.Cells(rowIdx, 1).value = compData("ItemNo")
        xlWs.Cells(rowIdx, 2).value = compData("PartNumber")
        xlWs.Cells(rowIdx, 3).value = compData("PRev")
        xlWs.Cells(rowIdx, 4).value = compData("Description")
        xlWs.Cells(rowIdx, 5).value = compData("Brand")
        xlWs.Cells(rowIdx, 6).value = compData("Project")
        xlWs.Cells(rowIdx, 7).value = compData("OGWidth")
        xlWs.Cells(rowIdx, 8).value = compData("OGDepth")
        xlWs.Cells(rowIdx, 9).value = compData("OGHeight")
        xlWs.Cells(rowIdx, 10).value = compData("MaterialNote")
        xlWs.Cells(rowIdx, 11).value = compData("Finished")
        xlWs.Cells(rowIdx, 12).value = compData("EdgeBanding1")
        xlWs.Cells(rowIdx, 13).value = compData("EdgeBanding2")
        xlWs.Cells(rowIdx, 14).value = compData("RawCode")
        xlWs.Cells(rowIdx, 15).value = compData("FinishCode")

        rowIdx = rowIdx + 1
    Next i

    xlApp.DisplayAlerts = False
    xlWb.SaveAs filePath, 51    ' xlOpenXMLWorkbook (*.xlsx)
    xlApp.DisplayAlerts = True

    xlApp.Visible = True
    xlWb.Activate

    Debug.Print "=== Exported Excel: " & filePath & " ==="
    MsgBox "Export complete! " & colComponents.count & " components exported to:" & vbCrLf & filePath, vbInformation
    Exit Sub

Cleanup:
    On Error Resume Next
    If Not xlWb Is Nothing Then xlWb.Close False
    If Not xlApp Is Nothing Then xlApp.Quit
    Set xlWs = Nothing: Set xlWb = Nothing: Set xlApp = Nothing
    Set colComponents = Nothing: Set dictExported = Nothing
    Exit Sub

ErrHandler:
    Debug.Print "Error in ExportComponentPartNumbersToExcel: " & Err.Number & " - " & Err.Description
    MsgBox "Error during export: " & Err.Description, vbCritical
    Resume Cleanup
End Sub

' -----------------------
' Collect traversal (feature tree)
' -----------------------
Private Sub CollectFromFeature(swFeat As Object, _
                               colComponents As Collection, _
                               ByRef itemNo As Long, _
                               dictExported As Object)
    If swFeat Is Nothing Then Exit Sub

    Dim featType As String
    featType = swFeat.GetTypeName2

    If featType = "Reference" Then
        Dim swComp As Object
        Set swComp = swFeat.GetSpecificFeature2

        If Not swComp Is Nothing Then
            CollectComponentData swComp, colComponents, itemNo, dictExported
        End If
    End If

    Dim swSubFeat As Object
    Set swSubFeat = swFeat.GetFirstSubFeature

    Do While Not swSubFeat Is Nothing
        CollectFromFeature swSubFeat, colComponents, itemNo, dictExported
        Set swSubFeat = swSubFeat.GetNextSubFeature
    Loop
End Sub

' -----------------------
' Collect data from a component instance
' -----------------------
Private Sub CollectComponentData(swComp As Object, _
                                 colComponents As Collection, _
                                 ByRef itemNo As Long, _
                                 dictExported As Object)
    On Error Resume Next
    Dim modelDoc As Object
    Dim fileName As String
    Dim partNo As String
    Dim pathName As String

    Set modelDoc = swComp.GetModelDoc2
    If modelDoc Is Nothing Then Exit Sub

    pathName = modelDoc.GetPathName
    If Len(pathName) > 0 Then
        fileName = Dir(pathName)
    Else
        fileName = modelDoc.GetTitle
    End If

    Dim dotPos As Long
    dotPos = InStrRev(fileName, ".")
    If dotPos > 0 Then
        partNo = Left(fileName, dotPos - 1)
    Else
        partNo = fileName
    End If

    If Not dictExported.exists(LCase(partNo)) Then
        dictExported.Add LCase(partNo), True

        Dim compData As Object
        Set compData = CreateObject("Scripting.Dictionary")
        compData("ItemNo") = itemNo
        compData("PartNumber") = partNo
        compData("PRev") = GetPropertyValue(swComp, "P-Rev")
        compData("Description") = GetPropertyValue(swComp, "Description")
        compData("Brand") = GetPropertyValue(swComp, "Brand")
        compData("Project") = GetPropertyValue(swComp, "Project")
        compData("OGWidth") = GetPropertyValue(swComp, "OG-Width")
        compData("OGDepth") = GetPropertyValue(swComp, "OG-Depth")
        compData("OGHeight") = GetPropertyValue(swComp, "OG-Height")
        compData("MaterialNote") = GetPropertyValue(swComp, "Material Note")
        compData("Finished") = GetPropertyValue(swComp, "Finished")
        compData("EdgeBanding1") = GetPropertyValue(swComp, "Edge Banding 1")
        compData("EdgeBanding2") = GetPropertyValue(swComp, "Edge Banding 2")
        compData("RawCode") = GetPropertyValue(swComp, "Raw Code")
        compData("FinishCode") = GetPropertyValue(swComp, "Finish Code")

        colComponents.Add compData

        Debug.Print "Collected item " & itemNo & " | " & partNo
        itemNo = itemNo + 1
    End If

    ' If it's a sub-assembly, traverse its features (recursion)
    If modelDoc.GetType = 2 Then ' swDocASSEMBLY
        Dim swSubFeat As Object
        Set swSubFeat = modelDoc.FirstFeature
        Do While Not swSubFeat Is Nothing
            CollectFromFeature swSubFeat, colComponents, itemNo, dictExported
            Set swSubFeat = swSubFeat.GetNextFeature
        Loop
    End If
End Sub

' -----------------------
' Get property value for the configuration actually referenced by the component
' -----------------------
Private Function GetPropertyValue(ByVal swComp As Object, ByVal propName As String) As String
    On Error Resume Next
    Dim swModel As Object
    Dim swCustProp As Object
    Dim val As String, resolvedVal As String
    Dim confName As String

    Set swModel = swComp.GetModelDoc2
    If swModel Is Nothing Then Exit Function

    ' Use the configuration that assembly references for this component (if any)
    confName = ""
    On Error Resume Next
    confName = swComp.ReferencedConfiguration
    On Error GoTo 0

    ' Try configuration-level property first (if confName not empty)
    If Len(Trim(confName)) > 0 Then
        Set swCustProp = swModel.Extension.CustomPropertyManager(confName)
        If Not swCustProp Is Nothing Then
            swCustProp.Get4 propName, False, val, resolvedVal
            If Len(Trim(resolvedVal)) > 0 Then
                GetPropertyValue = resolvedVal
                Exit Function
            End If
        End If
    End If

    ' Fallback to model-level (global) custom properties
    Set swCustProp = swModel.Extension.CustomPropertyManager("")
    If Not swCustProp Is Nothing Then
        swCustProp.Get4 propName, False, val, resolvedVal
        If Len(Trim(resolvedVal)) > 0 Then
            GetPropertyValue = resolvedVal
            Exit Function
        End If
    End If

    GetPropertyValue = ""
End Function

' =========================
' IMPORT
' =========================

Public Sub ImportPropertiesFromExcel()
    Dim swApp As Object
    Dim swModel As Object
    Dim swAsm As Object
    Dim filePath As String
    Dim data As Collection

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Or swModel.GetType <> 2 Then Exit Sub
    Set swAsm = swModel

    filePath = Environ$("TEMP") & "\Property Table.xlsx"
    If Dir(filePath) = "" Then
        Debug.Print "ImportPropertiesFromExcel: file not found: " & filePath
        Exit Sub
    End If

    Set data = ReadExcelToCollection(filePath)
    If data Is Nothing Then
        Debug.Print "ImportPropertiesFromExcel: no data read."
        Exit Sub
    End If

    Debug.Print "=== Importing properties from Excel: " & filePath & " ==="
    Dim dictImported As Object
    Set dictImported = CreateObject("Scripting.Dictionary")
    ProcessComponentsFromExcel swAsm.GetComponents(False), data, dictImported
    Debug.Print "=== Import complete ==="
End Sub

' -----------------------
' Read Excel into collection of dictionaries
' -----------------------
Private Function ReadExcelToCollection(ByVal filePath As String) As Collection
    Dim xlApp As Object, xlWb As Object, xlWs As Object
    Dim lastRow As Long, lastCol As Long
    Dim r As Long, c As Long
    Dim col As Collection
    On Error GoTo ErrHandler

    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = False
    Set xlWb = xlApp.Workbooks.Open(filePath, 0, True)
    Set xlWs = xlWb.sheets(1)

    lastRow = xlWs.Cells(xlWs.Rows.count, 1).End(-4162).row ' xlUp
    lastCol = xlWs.Cells(1, xlWs.Columns.count).End(-4159).Column ' xlToLeft
    If lastRow < 2 Or lastCol < 1 Then
        GoTo CleanExit
    End If

    Dim headers() As String
    ReDim headers(1 To lastCol)
    For c = 1 To lastCol
        headers(c) = CStr(Trim(xlWs.Cells(1, c).value))
    Next c

    Set col = New Collection
    For r = 2 To lastRow
        Dim dict As Object
        Set dict = CreateObject("Scripting.Dictionary")
        For c = 1 To lastCol
            Dim v As Variant
            v = xlWs.Cells(r, c).value
            If IsError(v) Then v = ""
            If IsNull(v) Then v = ""
            dict(headers(c)) = CStr(v)
        Next c
        col.Add dict
    Next r

CleanExit:
    On Error Resume Next
    xlWb.Close False
    xlApp.Quit
    Set xlWs = Nothing: Set xlWb = Nothing: Set xlApp = Nothing
    Set ReadExcelToCollection = col
    Exit Function

ErrHandler:
    Debug.Print "Error in ReadExcelToCollection: " & Err.Number & " - " & Err.Description
    Resume CleanExit
End Function

' -----------------------
' Process assembly components recursively (vComps = array from GetComponents)
' -----------------------
Private Sub ProcessComponentsFromExcel(vComps As Variant, data As Collection, dictImported As Object)
    If IsEmpty(vComps) Then Exit Sub

    Dim i As Long
    For i = 0 To UBound(vComps)
        Dim swComp As Object
        Set swComp = vComps(i)
        If swComp Is Nothing Then GoTo NextComp

        Dim swPart As Object
        Set swPart = swComp.GetModelDoc2
        If Not swPart Is Nothing Then
            Dim partNo As String, title As String
            title = swPart.GetTitle
            Dim dotPos As Long
            dotPos = InStrRev(title, ".")
            If dotPos > 0 Then
                partNo = Left(title, dotPos - 1)
            Else
                partNo = title
            End If

            Dim pathName As String
            pathName = swPart.GetPathName
            If Len(Trim(pathName)) > 0 Then
                Dim fname As String
                fname = Dir(pathName)
                If InStrRev(fname, ".") > 0 Then
                    partNo = Left(fname, InStrRev(fname, ".") - 1)
                Else
                    partNo = fname
                End If
            End If

            If Not dictImported.exists(LCase(partNo)) Then
                Dim rowDict As Object
                For Each rowDict In data
                    If rowDict.exists("PART NUMBER") Then
                        If StrComp(Trim(rowDict("PART NUMBER")), Trim(partNo), vbTextCompare) = 0 Then
                            Debug.Print "  --> Match found, updating: " & partNo
                            ' IMPORTANT: pass swComp so we can detect ReferencedConfiguration and write to that config
                            UpdatePropertiesFromDict swComp, rowDict
                            dictImported.Add LCase(partNo), True
                            Exit For
                        End If
                    End If
                Next rowDict
            End If
        End If
NextComp:
        ' recurse into children
        On Error Resume Next
        ProcessComponentsFromExcel swComp.GetChildren, data, dictImported
    Next i
End Sub

' -----------------------
' Update properties for a specific component instance (writes to model-level and config-level if applicable)
' -----------------------
Private Sub UpdatePropertiesFromDict(swComp As Object, row As Object)
    On Error Resume Next
    Dim swPart As Object
    Set swPart = swComp.GetModelDoc2
    If swPart Is Nothing Then Exit Sub

    Dim props As Variant
    props = Array("P-Rev", "Description", "Brand", "Project", "OG-Width", _
                  "OG-Depth", "OG-Height", "Material Note", "Finished", _
                  "Edge Banding 1", "Edge Banding 2", "Raw Code", "Finish Code")

    ' Get model-level manager
    Dim swCustPrpMgr As Object
    Set swCustPrpMgr = swPart.Extension.CustomPropertyManager("")

    ' Get configuration referenced by this component (if any)
    Dim confName As String
    confName = ""
    On Error Resume Next
    confName = swComp.ReferencedConfiguration
    On Error GoTo 0

    Dim swConfPrpMgr As Object
    If Len(Trim(confName)) > 0 Then
        Set swConfPrpMgr = swPart.Extension.CustomPropertyManager(confName)
    Else
        Set swConfPrpMgr = Nothing
    End If

    Dim i As Integer
    For i = LBound(props) To UBound(props)
        If row.exists(props(i)) Then
            Dim val As String
            val = CStr(row(props(i)))
            On Error Resume Next
            ' Add/replace at model level
            If Not swCustPrpMgr Is Nothing Then
                ' Use Add3: FieldName, Type (swCustomInfoText = 30), Value, option (replace)
                swCustPrpMgr.Add3 props(i), 30, val, 2
            End If
            ' Also add/replace at configuration level if applicable
            If Not swConfPrpMgr Is Nothing Then
                swConfPrpMgr.Add3 props(i), 30, val, 2
            End If
            On Error GoTo 0
            Debug.Print "    Updated: " & props(i) & " = " & val & " (conf: " & confName & ")"
        End If
    Next i

    ' Save the part silently (use numeric enum value 1 for swSaveAsOptions_Silent)
    On Error Resume Next
    Dim errs As Long, warns As Long
    swPart.Save3 1, errs, warns            ' swSaveAsOptions_Silent = &H1 (1)
    On Error GoTo 0
    Debug.Print "  --> Properties saved for: " & swPart.GetTitle
End Sub


