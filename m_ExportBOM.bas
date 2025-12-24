Attribute VB_Name = "m_ExportBOM"
Dim swApp As SldWorks.SldWorks
Dim swModDoc As SldWorks.IModelDoc2
Dim swTable As SldWorks.ITableAnnotation

Option Explicit

Public Sub BomWithTemplate()
    Dim swSM As SldWorks.ISelectionMgr
    Dim swSpecTable As SldWorks.IBomTableAnnotation
    Dim drawingPath As String
    Dim drawingName As String
    Dim drawingDir As String
    Dim savePath As String
    Dim pos As Long
    Dim status As Boolean

    Set swApp = Application.SldWorks
    Set swModDoc = swApp.ActiveDoc

    ' Check if the active document is a drawing
    If swModDoc Is Nothing Or swModDoc.GetType() <> swDocDRAWING Then
        MsgBox "Please open a drawing document."
        Exit Sub
    End If
    
    On Error GoTo DebugHandler
    Set swSM = swModDoc.SelectionManager
    Set swTable = swSM.GetSelectedObject6(1, -1)
    swModDoc.ClearSelection2 True
    
DebugHandler:
    ' Check if a table is selected
    If swTable Is Nothing Then
        MsgBox "Please select a BOM table before running the macro."
        Exit Sub
    End If

    Set swSpecTable = swTable

    ' Get the full path of the drawing file
    drawingPath = swModDoc.GetPathName

    ' Ensure the drawing is saved
    If drawingPath = "" Then
        MsgBox "Please save the drawing before running this macro."
        Exit Sub
    End If

    ' Extract directory and file name without extension
    drawingDir = Left(drawingPath, InStrRev(drawingPath, "\"))
    drawingName = Mid(drawingPath, InStrRev(drawingPath, "\") + 1)
    drawingName = Left(drawingName, InStrRev(drawingName, ".") - 1)

    ' Build the save path: BOM - [Drawing Name].xlsx
    savePath = drawingDir & "BOM - " & Left(drawingName, 11) & ".xlsx"

    ' Save the BOM table to Excel (.xlsx), including hidden cells and images
    status = swSpecTable.SaveAsExcel(savePath, True, True)

    If status Then
        MsgBox "Finish Publishing BOM"
    Else
        MsgBox "Failed to save BOM table."
    End If
End Sub

