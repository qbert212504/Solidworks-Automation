Attribute VB_Name = "m_VisibleComponents"
Sub UnhideAllComponents()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swAssy As SldWorks.AssemblyDoc
    Dim swConfig As SldWorks.Configuration
    Dim swRootComp As SldWorks.Component2
    Dim swComp As SldWorks.Component2
    Dim compArr As Variant
    Dim i As Integer
    
    ' Get the SolidWorks application object
    Set swApp = Application.SldWorks
    
    ' Get the active document
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "No active document found. Please open an assembly file and try again."
        Exit Sub
    End If
    
    ' Ensure the document is an assembly
    If swModel.GetType <> swDocumentTypes_e.swDocASSEMBLY Then
        MsgBox "The active document is not an assembly. Please open an assembly file and try again."
        Exit Sub
    End If
    
    ' Get the active assembly document
    Set swAssy = swModel
    Set swConfig = swAssy.GetActiveConfiguration
    Set swRootComp = swConfig.GetRootComponent3(True)
    
    ' Get all components in the assembly
    compArr = swRootComp.GetChildren
    
    ' Loop through each component
    For i = 0 To UBound(compArr)
        Set swComp = compArr(i)
        
        ' If the component is hidden, make it visible
        If swComp.Visible = False Then
            swComp.Visible = True
        End If
        
        ' Recursively unhide sub-components
        Call UnhideSubComponents(swComp)
    Next i
    
    'MsgBox "All hidden components have been made visible."
End Sub

Sub UnhideSubComponents(swComp As SldWorks.Component2)
    Dim compArr As Variant
    Dim i As Integer
    Dim subComp As SldWorks.Component2
    
    ' Get all child components of the current component
    compArr = swComp.GetChildren
    
    ' Loop through each child component
    For i = 0 To UBound(compArr)
        Set subComp = compArr(i)
        
        ' If the child component is hidden, make it visible
        If subComp.Visible = False Then
            subComp.Visible = True
        End If
        
        ' Recursively unhide sub-components
        Call UnhideSubComponents(subComp)
    Next i
End Sub


