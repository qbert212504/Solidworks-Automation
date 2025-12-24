Attribute VB_Name = "m_SheetNavigation"
Option Explicit

' Navigation modes
Public Enum SheetNavMode
    navPrevious = -1
    navNext = 1
    navPrompt = 0
End Enum

' Main navigation routine
Public Sub NavigateSheet(mode As SheetNavMode)
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swDraw As SldWorks.DrawingDoc
    Dim swSheet As SldWorks.sheet
    Dim sheetNames As Variant
    Dim currentSheetName As String
    Dim targetSheetName As String
    Dim sheetNumber As String
    Dim i As Integer
    
    ' Get the SolidWorks application
    Set swApp = Application.SldWorks
    
    ' Get active doc
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "No active document found. Please open a drawing and try again.", vbExclamation
        Exit Sub
    End If
    
    ' Ensure drawing type
    If swModel.GetType <> swDocumentTypes_e.swDocDRAWING Then
        MsgBox "The active document is not a drawing. Please open a drawing and try again.", vbExclamation
        Exit Sub
    End If
    
    ' Get drawing + sheets
    Set swDraw = swModel
    sheetNames = swDraw.GetSheetNames
    
    ' Handle "jump to specific sheet"
    If mode = navPrompt Then
        sheetNumber = InputBox("Enter the sheet number you want to go to (e.g., 1, 2, 3):")
        If sheetNumber = "" Then Exit Sub
        If IsNumeric(sheetNumber) And sheetNumber > 0 And sheetNumber <= UBound(sheetNames) + 1 Then
            targetSheetName = sheetNames(CInt(sheetNumber) - 1)
            swDraw.ActivateSheet targetSheetName
            ZoomToSheet swModel
        Else
            MsgBox "Invalid sheet number. Please enter 1 to " & UBound(sheetNames) + 1 & ".", vbExclamation
        End If
        Exit Sub
    End If
    
    ' Otherwise: previous or next
    Set swSheet = swDraw.GetCurrentSheet
    currentSheetName = swSheet.GetName
    
    For i = LBound(sheetNames) To UBound(sheetNames)
        If sheetNames(i) = currentSheetName Then
            If (mode = navPrevious And i = LBound(sheetNames)) Then
                MsgBox "This is the first sheet.", vbInformation
                Exit Sub
            ElseIf (mode = navNext And i = UBound(sheetNames)) Then
                MsgBox "This is the last sheet.", vbInformation
                Exit Sub
            Else
                targetSheetName = sheetNames(i + mode)
                swDraw.ActivateSheet targetSheetName
                ZoomToSheet swModel
                Exit Sub
            End If
        End If
    Next i
End Sub

' Internal zoom helper
Private Sub ZoomToSheet(swModel As SldWorks.ModelDoc2)
    Dim swModelDocExt As SldWorks.ModelDocExtension
    If swModel Is Nothing Then Exit Sub
    If swModel.GetType <> swDocDRAWING Then Exit Sub
    
    Set swModelDocExt = swModel.Extension
    swModelDocExt.ViewZoomToSheet
End Sub

' Wrappers for keyboard shortcuts
Public Sub GoPreviousSheet()
    NavigateSheet navPrevious
End Sub

Public Sub GoNextSheet()
    NavigateSheet navNext
End Sub

Public Sub GoPromptSheet()
    NavigateSheet navPrompt
End Sub

