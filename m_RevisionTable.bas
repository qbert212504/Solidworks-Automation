Attribute VB_Name = "m_RevisionTable"
Option Explicit

' === Constants ===
Const ANCHOR_TYPE As Integer = swBOMConfigurationAnchorType_e.swBOMConfigurationAnchor_TopRight
Const SHAPE As Integer = swRevisionTableSymbolShape_e.swRevisionTable_CircleSymbol
Const AUTO_UPDATE_ZONE_CELLS As Boolean = True

' === Globals ===
Dim swApp As SldWorks.SldWorks
Dim swDraw As SldWorks.DrawingDoc

' === Entry Point ===
Sub LaunchRevisionForm()
    Set swApp = Application.SldWorks
    If swApp.ActiveDoc Is Nothing Or swApp.ActiveDoc.GetType <> swDocDRAWING Then
        MsgBox "Please open a drawing document first.", vbExclamation
        Exit Sub
    End If

    frmRevTable.Show
End Sub

' ================================================================
' Called by buttons in frmRevTable
' ================================================================
Public Sub RunRevisionProcess(processAllSheets As Boolean)
    ' Initialize SolidWorks application
    Set swApp = Application.SldWorks

    Dim swDraw As SldWorks.DrawingDoc
    Set swDraw = swApp.ActiveDoc

    If swDraw Is Nothing Then
        MsgBox "No active drawing document found.", vbExclamation
        Exit Sub
    End If

    Dim templatePath As String
    templatePath = frmRevTable.GetSelectedTemplatePath()
    If templatePath = "" Then Exit Sub

    Dim vSheets As Variant
    Dim swSheet As SldWorks.sheet
    Dim activeSheetName As String
    Dim i As Long, startIndex As Long

    vSheets = swDraw.GetSheetNames
    activeSheetName = swDraw.GetCurrentSheet.GetName

    If processAllSheets Then
        ' find index of current sheet in vSheets
        startIndex = -1
        For i = LBound(vSheets) To UBound(vSheets)
            If vSheets(i) = activeSheetName Then
                startIndex = i
                Exit For
            End If
        Next i

        ' If somehow not found (unlikely), default to 0
        If startIndex < 0 Then startIndex = LBound(vSheets)

        ' Loop from current sheet through the end
        For i = startIndex To UBound(vSheets)
            Set swSheet = swDraw.sheet(vSheets(i))
            ProcessSheet swDraw, swSheet, templatePath
        Next i

        ' Reactivate original sheet
        swDraw.ActivateSheet activeSheetName
    Else
        ' Only process the current sheet
        Set swSheet = swDraw.GetCurrentSheet
        ProcessSheet swDraw, swSheet, templatePath
    End If

    MsgBox "Revision table(s) processed successfully.", vbInformation
End Sub

' =============================================================
' Process individual sheet
' =============================================================
Private Sub ProcessSheet(draw As SldWorks.DrawingDoc, sheet As SldWorks.sheet, templatePath As String)
    On Error GoTo ErrHandler

    If False = draw.ActivateSheet(sheet.GetName()) Then
        Err.Raise vbError, "", "Failed to activate sheet " & sheet.GetName
    End If

    Dim swRevTable As SldWorks.RevisionTableAnnotation
    Set swRevTable = sheet.RevisionTable

    Dim newRevName As String
    Dim lastRev As String

    If swRevTable Is Nothing Then
        Debug.Print "No revision table found. Creating new one..."
        Set swRevTable = sheet.InsertRevisionTable2(True, 0, 0, ANCHOR_TYPE, templatePath, SHAPE, AUTO_UPDATE_ZONE_CELLS)

        If swRevTable Is Nothing Then
            MsgBox "Failed to create revision table.", vbCritical
            Exit Sub
        End If

        newRevName = "A"
    Else
        lastRev = GetLastRevision(swRevTable)
        newRevName = GetNextRevisionLetter(lastRev)
    End If

    ' Use value from textbox if user changed it
    If Trim(frmRevTable.txtRev.value) <> "" Then newRevName = frmRevTable.txtRev.value

    ' Check which option button is selected and call appropriate function
    If frmRevTable.optMLine.value = True Then
        ' Multi-line mode
        AddRevisionMultiLine swRevTable, newRevName, _
                    frmRevTable.txtDesc.value, _
                    frmRevTable.txtDate.value, _
                    frmRevTable.txtAppr.value
    Else
        ' Single-line mode (default)
        AddRevisionSingleLine swRevTable, newRevName, _
                    frmRevTable.txtDesc.value, _
                    frmRevTable.txtDate.value, _
                    frmRevTable.txtAppr.value
    End If

    Exit Sub

ErrHandler:
    MsgBox "Error while processing sheet '" & sheet.GetName & "': " & Err.Description, vbCritical
End Sub

' =============================================================
' Add revision entry - SINGLE LINE MODE
' =============================================================
Private Sub AddRevisionSingleLine(swRevTable As SldWorks.RevisionTableAnnotation, _
                        revName As String, desc As String, revDate As String, appr As String)

    Dim swTableAnn As SldWorks.TableAnnotation
    Set swTableAnn = swRevTable

    Dim revId As Long
    revId = swRevTable.AddRevision(revName)

    Dim rowIndex As Integer
    rowIndex = swRevTable.GetRowNumberForId(revId)

    If rowIndex <> -1 Then
        If desc <> "" Then swTableAnn.Text(rowIndex, 1) = desc
        If revDate <> "" Then swTableAnn.Text(rowIndex, 2) = revDate
        If appr <> "" Then swTableAnn.Text(rowIndex, 3) = appr
    Else
        MsgBox "Failed to get row index for new revision.", vbCritical
    End If
End Sub

' =============================================================
' Add revision entry - MULTI LINE MODE
' =============================================================
Private Sub AddRevisionMultiLine(swRevTable As SldWorks.RevisionTableAnnotation, _
                        revName As String, desc As String, revDate As String, appr As String)

    Dim swTableAnn As SldWorks.TableAnnotation
    Set swTableAnn = swRevTable

    ' Split description by line breaks
    Dim descriptions() As String
    Dim dates() As String
    Dim i As Integer
    Dim revId As Long
    Dim rowIndex As Integer
    Dim currentDate As String
    
    ' Try different line break methods for descriptions
    descriptions = Split(desc, vbCrLf)
    If UBound(descriptions) = 0 Then descriptions = Split(desc, vbLf)
    If UBound(descriptions) = 0 Then descriptions = Split(desc, vbCr)
    
    ' Try different line break methods for dates
    dates = Split(revDate, vbCrLf)
    If UBound(dates) = 0 Then dates = Split(revDate, vbLf)
    If UBound(dates) = 0 Then dates = Split(revDate, vbCr)
    
    ' Loop through each description line and create a row
    For i = 0 To UBound(descriptions)
        ' Skip empty description lines
        If Trim(descriptions(i)) <> "" Then
            ' Add a new revision row
            revId = swRevTable.AddRevision(revName)
            rowIndex = swRevTable.GetRowNumberForId(revId)
            
            If rowIndex <> -1 Then
                ' Fill in the description
                swTableAnn.Text(rowIndex, 1) = Trim(descriptions(i))
                
                ' Fill in the date - use corresponding date if available, otherwise use first/last date
                If i <= UBound(dates) Then
                    currentDate = Trim(dates(i))
                    If currentDate = "" And UBound(dates) >= 0 Then
                        currentDate = Trim(dates(0)) ' Use first date as fallback
                    End If
                Else
                    ' More descriptions than dates, use last available date
                    currentDate = Trim(dates(UBound(dates)))
                End If
                
                swTableAnn.Text(rowIndex, 2) = currentDate
                
                ' Fill in the approver
                swTableAnn.Text(rowIndex, 3) = appr
            Else
                MsgBox "Failed to get row index for revision line " & (i + 1), vbCritical
            End If
        End If
    Next i
End Sub

' =============================================================
' Utility functions
' =============================================================
Private Function GetLastRevision(swRevTable As SldWorks.RevisionTableAnnotation) As String
    Dim r As Integer
    For r = swRevTable.rowCount - 1 To 0 Step -1
        Dim revtxt As String
        revtxt = Trim(swRevTable.Text(r, 0))
        If revtxt <> "" Then
            GetLastRevision = revtxt
            Exit Function
        End If
    Next
    GetLastRevision = ""
End Function

Private Function GetNextRevisionLetter(lastRev As String) As String
    If lastRev = "" Then
        GetNextRevisionLetter = "A"
    Else
        GetNextRevisionLetter = Chr(Asc(UCase(lastRev)) + 1)
    End If
End Function

