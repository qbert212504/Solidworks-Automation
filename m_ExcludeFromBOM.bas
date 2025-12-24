Attribute VB_Name = "m_ExcludeFromBOM"
Option Explicit

Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim swAssy As SldWorks.AssemblyDoc
Dim swSelMgr As SldWorks.SelectionMgr
Dim swComp As SldWorks.Component2
Dim i As Integer

Sub ExcludeFromBOM()

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        MsgBox "No document open.", vbExclamation
        Exit Sub
    End If
    
    If swModel.GetType <> swDocASSEMBLY Then
        MsgBox "Please run this macro in an Assembly document.", vbExclamation
        Exit Sub
    End If
    
    Set swAssy = swModel
    Set swSelMgr = swModel.SelectionManager
    
    If swSelMgr.GetSelectedObjectCount2(-1) = 0 Then
        MsgBox "Please select at least one component.", vbInformation
        Exit Sub
    End If
    
    ' Loop through selected components
    For i = 1 To swSelMgr.GetSelectedObjectCount2(-1)
        If swSelMgr.GetSelectedObjectType3(i, -1) = swSelectType_e.swSelCOMPONENTS Then
            Set swComp = swSelMgr.GetSelectedObjectsComponent3(i, -1)
            If Not swComp Is Nothing Then
                Debug.Print "Excluding from BOM: " & swComp.Name2
                swComp.ExcludeFromBOM = True
            End If
        End If
    Next i
    
    swModel.ForceRebuild3 False
    MsgBox "Selected components have been excluded from BOM.", vbInformation
    
End Sub




