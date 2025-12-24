Attribute VB_Name = "savePDF"
Option Explicit

Dim swApp As SldWorks.SldWorks

Sub SaveAsPDF()
    Dim swModel As SldWorks.ModelDoc2
    Dim swDraw As SldWorks.DrawingDoc
    Dim filePath As String
    Dim folderPath As String
    Dim fileName As String
    Dim fileNameWithoutExt As String
    Dim pdfPath As String
    Dim result As Boolean
    Dim response As VbMsgBoxResult
    Dim fso As Object

    ' Get the SolidWorks application object
    Set swApp = Application.SldWorks

    ' Get the active document
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "No active document found. Please open a drawing file and try again."
        Exit Sub
    End If

    ' Ensure the document is a drawing
    If swModel.GetType <> swDocDRAWING Then
        MsgBox "The active document is not a drawing. Please open a drawing file and try again."
        Exit Sub
    End If

    ' Get the active drawing document
    Set swDraw = swModel
        
    ' Confirm with the user before proceeding
    response = MsgBox("Do you want to save the drawing as a PDF?", vbYesNo + vbQuestion, "Save As PDF")
    If response = vbNo Then
        Exit Sub
    End If

    
    ' Get the current file path
    filePath = swModel.GetPathName
    Debug.Print "File Path: " & filePath

    ' Ensure the file is saved
    If filePath = "" Then
        MsgBox "Please save the drawing file first."
        Exit Sub
    End If
    
    swModel.Save
    
    ' Get the folder path and file name
    folderPath = Left(filePath, InStrRev(filePath, "\"))
    fileName = Mid(filePath, InStrRev(filePath, "\") + 1)
    fileNameWithoutExt = Left(fileName, InStrRev(fileName, ".") - 1)

    Debug.Print "Folder Path: " & folderPath
    Debug.Print "File Name: " & fileNameWithoutExt

    ' Define the PDF output path
    pdfPath = folderPath & fileNameWithoutExt & ".pdf"
    Debug.Print "PDF Path: " & pdfPath

    ' Create a FileSystemObject
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Check if the PDF file already exists
    If fso.FileExists(pdfPath) Then
        On Error Resume Next
        ' Attempt to delete the existing PDF file
        fso.DeleteFile pdfPath
        If Err.Number <> 0 Then
            MsgBox "Please close the PDF file before saving", vbCritical
            Debug.Print "Error deleting existing PDF file: " & Err.Description
            Exit Sub
        End If
        On Error GoTo 0
    End If

    ' Save the drawing as PDF
    result = swDraw.SaveAs(pdfPath)

    If result Then
        MsgBox "Drawing has been saved as PDF"
    Else
        MsgBox "Failed to save the drawing as PDF."
        Debug.Print "SaveAs method failed. PDF Path: " & pdfPath
    End If
End Sub

