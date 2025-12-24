Attribute VB_Name = "m_PropertyTable"
Option Explicit

' === Constants ===
Const ANCHOR_TYPE As Integer = swBOMConfigurationAnchorType_e.swBOMConfigurationAnchor_TopLeft
Const BOM_TYPE As Integer = swBomType_e.swBomType_PartsOnly
Const INDENTED_NUMBERING_TYPE As Integer = swNumberingType_e.swNumberingType_Flat
Const DETAILED_CUT_LIST As Boolean = False
Const FOLLOW_ASSEMBLY_ORDER As Boolean = True

Const REG_APP As String = "MyMacros"
Const REG_SECTION As String = "BOM"
Const REG_KEY As String = "TemplatePath"

Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim swSelMgr As SldWorks.SelectionMgr

' === Entry Point ===
Sub PropertyTable()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Or swModel.GetType <> swDocDRAWING Then
        MsgBox "Please open a drawing document first.", vbExclamation
        Exit Sub
    End If
    
    Set swSelMgr = swModel.SelectionManager
    
    ' --- Check selected object type ---
    Dim selType As Long
    selType = swSelMgr.GetSelectedObjectType3(1, -1)
    
    Select Case selType
        Case swSelectType_e.swSelDRAWINGVIEWS
            ' View selected ? Insert BOM
            Dim swView As SldWorks.view
            Set swView = swSelMgr.GetSelectedObject6(1, -1)
            If Not swView Is Nothing Then
                InsertBOM swView
            End If
            
        Case swSelectType_e.swSelANNOTATIONTABLES
            ' Table selected ? Export CSV
            Dim swTable As SldWorks.TableAnnotation
            Set swTable = swSelMgr.GetSelectedObject6(1, -1)
            If Not swTable Is Nothing Then
                ExportBOMToCSV swTable
            End If
            
        Case Else
            MsgBox "Please select a View to insert BOM or a BOM table to export.", vbInformation
    End Select
End Sub

' === Insert BOM ===
Sub InsertBOM(swView As SldWorks.view)
    Dim templatePath As String
    templatePath = GetSetting(REG_APP, REG_SECTION, REG_KEY, "")
    
    If templatePath = "" Or Dir(templatePath) = "" Then
        templatePath = swApp.GetOpenFileName( _
            "Select BOM Template", "", _
            "BOM Templates (*.sldbomtbt)|*.sldbomtbt|All Files (*.*)|*.*", _
            0, "", "")
        
        If templatePath = "" Then
            MsgBox "No template selected. Cancelled.", vbExclamation
            Exit Sub
        End If
        
        SaveSetting REG_APP, REG_SECTION, REG_KEY, templatePath
    End If
    
    Dim swBomTableAnn As SldWorks.BomTableAnnotation
    Set swBomTableAnn = swView.InsertBomTable4(False, 0, 0, ANCHOR_TYPE, BOM_TYPE, "", templatePath, False, INDENTED_NUMBERING_TYPE, DETAILED_CUT_LIST)
    
    If Not swBomTableAnn Is Nothing Then
        swBomTableAnn.BomFeature.FollowAssemblyOrder2 = FOLLOW_ASSEMBLY_ORDER
        MsgBox "Inserted BOM for view: " & swView.name, vbInformation
    Else
        MsgBox "Failed to insert BOM for view: " & swView.name, vbCritical
    End If
End Sub

' === Export BOM to CSV ===
Sub ExportBOMToCSV(swTable As SldWorks.TableAnnotation)
    Dim drawingPath As String
    drawingPath = Environ$("TEMP") & "\Property Table.csv" 'swModel.GetPathName
    
    If drawingPath = "" Then
        MsgBox "Please save the drawing first.", vbExclamation
        Exit Sub
    End If
    
    Dim drawingDir As String
    drawingDir = Left(drawingPath, InStrRev(drawingPath, "\"))
    Dim savePath As String
    savePath = drawingDir & "Property Table.csv"
    
    ' Extract BOM data
    Dim rowCount As Long, colCount As Long
    rowCount = swTable.rowCount
    colCount = swTable.ColumnCount
    
    Dim tableData() As String
    ReDim tableData(rowCount - 1, colCount - 1)
    
    Dim i As Long, j As Long
    For i = 0 To rowCount - 1
        For j = 0 To colCount - 1
            tableData(i, j) = swTable.Text(i, j)
        Next j
    Next i
    
    ' Write BOM to CSV
    WriteCsvFile savePath, tableData, False
    
    ' Open CSV in Excel
    shell "cmd /c start """" """ & savePath & """", vbNormalFocus
    MsgBox "BOM exported to: " & vbCrLf & savePath, vbInformation
End Sub

' === Helper to write CSV ===
Sub WriteCsvFile(filePath As String, table As Variant, append As Boolean)
    Dim fileNmb As Integer
    fileNmb = FreeFile
    
    If append Then
        Open filePath For Append As #fileNmb
    Else
        Open filePath For Output As #fileNmb
    End If
    
    Dim i As Integer, j As Integer
    For i = 0 To UBound(table, 1)
        Dim rowContent As String
        rowContent = ""
        For j = 0 To UBound(table, 2)
            Dim cell As String
            cell = table(i, j)
            If HasSpecialSymbols(cell) Then
                cell = """" & ReplaceSpecialSymbols(cell) & """"
            End If
            rowContent = rowContent & IIf(j = 0, "", ",") & cell
        Next
        Print #fileNmb, rowContent
    Next
    
    Close #fileNmb
End Sub

Function HasSpecialSymbols(cell As String) As Boolean
    HasSpecialSymbols = InStr(cell, ",") > 0 Or InStr(cell, vbLf) > 0 Or InStr(cell, """") > 0
End Function

Function ReplaceSpecialSymbols(cell As String) As String
    cell = Replace(cell, """", """""")
    ReplaceSpecialSymbols = cell
End Function



