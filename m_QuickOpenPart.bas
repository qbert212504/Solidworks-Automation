Attribute VB_Name = "m_QuickOpenPart"
Dim swApp As SldWorks.SldWorks
Dim swModel As ModelDoc2
Dim swDraw As DrawingDoc
Dim swView As view
Dim longstatus As Long
Dim longwarnings As Long

Sub ViewPartOpen()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "No document is open.", vbCritical
        Exit Sub
    End If

    If swModel.GetType <> swDocDRAWING Then
        MsgBox "Please run this macro from a drawing.", vbExclamation
        Exit Sub
    End If

    Set swDraw = swModel

    ' Get first model view (skip sheet format)
    Set swView = swDraw.GetFirstView
    If swView Is Nothing Then
        MsgBox "No views found in the drawing.", vbExclamation
        Exit Sub
    End If

    Set swView = swView.GetNextView ' First actual model view

    If swView Is Nothing Then
        MsgBox "No model views found in the drawing.", vbExclamation
        Exit Sub
    End If

    ' Get referenced model path
    Dim refModelPath As String
    refModelPath = swView.GetReferencedModelName

    If Dir(refModelPath) = "" Then
        MsgBox "Referenced model not found: " & refModelPath, vbCritical
        Exit Sub
    End If

    ' Open silently and activate
    swApp.OpenDoc6 refModelPath, swDocPART, swOpenDocOptions_Silent, "", longstatus, longwarnings
    swApp.ActivateDoc2 GetFileNameWithoutExtension(refModelPath), False, longstatus

    ' Optional: Zoom and maximize
    ' ZoomToFitAndMaximize swApp

    ' Optional: re-activate drawing
    ' swApp.ActivateDoc2 swDraw.GetTitle, False, longstatus

    ' Call custom post-open operation
    Call Activate
    
End Sub

Function GetFileNameWithoutExtension(filePath As String) As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    GetFileNameWithoutExtension = fso.GetBaseName(filePath)
End Function

' Optional helper
Sub ZoomToFitAndMaximize(swApp As SldWorks.SldWorks)
    Dim swModel As ModelDoc2
    Set swModel = swApp.ActiveDoc
    If Not swModel Is Nothing Then
        Dim swView As ModelView
        Set swView = swModel.ActiveView
        If Not swView Is Nothing Then
            swView.FrameState = swWindowStateMaximized
            swModel.ViewZoomtofit2
        End If
    End If
End Sub

