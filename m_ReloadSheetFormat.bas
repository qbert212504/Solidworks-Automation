Attribute VB_Name = "m_ReloadSheetFormat"
Option Explicit
Const TEST_APPLY_CHANGES_TO_ALL = False
Sub ReloadSheetFormat()
    Dim swApp As SldWorks.SldWorks
    Set swApp = Application.SldWorks
    Dim swModel As ModelDoc2
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        Debug.Print "Create a new empty drawing and add a second sheet to the drawing."
        Exit Sub
    End If

    If swModel.GetType <> swDocDRAWING Then Exit Sub
    Dim swDrwng As DrawingDoc
    Set swDrwng = swModel
    'Get the current sheet
    Dim activeSheet As sheet
    Set activeSheet = swDrwng.GetCurrentSheet
    Debug.Print "Active sheet name: " & activeSheet.GetName
    'Get the sheet format template
    Dim templateName As String
    templateName = activeSheet.GetTemplateName()
    Debug.Print "Sheet format template name to modify: " & templateName
    swDrwng.EditTemplate
    
    ' Remove Note Adding Section
    
    swDrwng.EditSheet
    'At this point, the active sheet's format has changed
    If TEST_APPLY_CHANGES_TO_ALL Then
        'Save sheet format back to original sheet format template
        activeSheet.SaveFormat templateName
        'Reload all other sheets from the updated sheet format template
        Dim vSheetNames As Variant
        vSheetNames = swDrwng.GetSheetNames()
        Dim vName As Variant
        For Each vName In vSheetNames
            If Not vName = activeSheet.GetName Then
                Debug.Print "Other sheet name: " & vName
                Dim otherSheet As sheet
                Set otherSheet = swDrwng.sheet(vName)
                If otherSheet.GetTemplateName = templateName Then
                    Dim reloadResult As swReloadTemplateResult_e
                    'Keep modifications and reload all other elements
                    'from original sheet format template
                    reloadResult = otherSheet.ReloadTemplate(True)
                    Debug.Print "Reload sheet format for <" & otherSheet.GetName & ">: " & GetReloadResult(reloadResult)
                End If
            End If
        Next
        swDrwng.ActivateSheet activeSheet.GetName

    Else

        'Discard the changes and reload the original sheet format template
        reloadResult = activeSheet.ReloadTemplate(False)
        Debug.Print "Done - " & GetReloadResult(reloadResult)

    End If

End Sub

Private Function GetReloadResult(ByVal result As swReloadTemplateResult_e) As String
    Select Case result
    Case swReloadTemplate_Success
        GetReloadResult = "Success"
    Case swReloadTemplate_UnknownError
        GetReloadResult = "FAIL - Unknown Error"
    Case swReloadTemplate_FileNotFound
        GetReloadResult = "FAIL - File Not Found"
    Case swReloadTemplate_CustomSheet
        GetReloadResult = "FAIL - Custom Sheet"
    Case swReloadTemplate_ViewOnly
        GetReloadResult = "FAIL - View Only"
    Case Else
        GetReloadResult = "FAIL - <unrecognized error code - " & result & ">"
    End Select
End Function

