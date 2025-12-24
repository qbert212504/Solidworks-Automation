Attribute VB_Name = "m_RenameDocumentAPI"
Option Explicit

' Module-level variables
Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim swExt As SldWorks.ModelDocExtension
Dim swAsm As SldWorks.AssemblyDoc
Dim swComp As SldWorks.Component2
Dim currentName As String
Dim newName As String
Dim result As Long
Dim errors As Long
Dim warnings As Long

' =========================
' ORIGINAL: Rename based on SolidWorks tree selection
' =========================
Sub RenameComponents()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "Open an assembly first."
        Exit Sub
    End If
    If swModel.GetType <> swDocumentTypes_e.swDocASSEMBLY Then
        MsgBox "You must run this macro inside an Assembly document."
        Exit Sub
    End If
    
    Dim swSelMgr As SldWorks.SelectionMgr
    Set swSelMgr = swModel.SelectionManager
    
    If swSelMgr.GetSelectedObjectCount2(-1) = 0 Then
        MsgBox "Select a component (part) in the assembly tree first."
        Exit Sub
    End If
    Set swComp = swSelMgr.GetSelectedObjectsComponent2(1)
    If swComp Is Nothing Then
        MsgBox "Selection is not a component."
        Exit Sub
    End If
    ' Get the real file name WITHOUT extension
    currentName = GetFileNameWithoutExtension(swComp.GetPathName)
    ' InputBox shows current name as default value
    newName = InputBox("Enter new component name:", "Rename Component", currentName)
    If newName = "" Then Exit Sub
    Set swExt = swModel.Extension
    result = swExt.RenameDocument(newName)
    If result = swRenameDocumentError_e.swRenameDocumentError_None Then
        MsgBox "Rename successful: " & currentName & " ? " & newName
        swModel.Save3 swSaveAsOptions_Silent, errors, warnings
    Else
        MsgBox "Rename FAILED. Error code: " & result
    End If
End Sub

' =========================
' NEW: Rename based on ListBox selection
' Call this from a button on frmRenameDocument
' =========================
Sub RenameComponentFromListBox()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        MsgBox "Open an assembly first.", vbExclamation
        Exit Sub
    End If
    
    If swModel.GetType <> swDocumentTypes_e.swDocASSEMBLY Then
        MsgBox "You must run this macro inside an Assembly document.", vbExclamation
        Exit Sub
    End If
    
    ' Get selected part number from listbox
    If frmRenameDocument.listComponent.ListIndex < 1 Then
        MsgBox "Please select a component from the list.", vbExclamation
        Exit Sub
    End If
    
    Dim selectedPartNumber As String
    selectedPartNumber = frmRenameDocument.listComponent.List(frmRenameDocument.listComponent.ListIndex, 0)
    
    ' Find the component in the assembly
    Set swAsm = swModel
    Dim vComps As Variant
    vComps = swAsm.GetComponents(False)
    
    If IsEmpty(vComps) Then
        MsgBox "No components found in assembly.", vbExclamation
        Exit Sub
    End If
    
    ' Search for the component matching the selected part number
    Dim found As Boolean
    found = False
    
    Dim i As Long
    For i = 0 To UBound(vComps)
        Set swComp = vComps(i)
        If Not swComp Is Nothing Then
            Dim compModel As SldWorks.ModelDoc2
            Set compModel = swComp.GetModelDoc2
            
            If Not compModel Is Nothing Then
                Dim fileName As String
                Dim pathName As String
                Dim partNo As String
                
                pathName = compModel.GetPathName
                If Len(pathName) > 0 Then
                    fileName = Dir(pathName)
                Else
                    fileName = compModel.GetTitle
                End If
                
                ' Remove extension to get part number
                Dim dotPos As Long
                dotPos = InStrRev(fileName, ".")
                If dotPos > 0 Then
                    partNo = Left(fileName, dotPos - 1)
                Else
                    partNo = fileName
                End If
                
                ' Check if this is the selected part
                If StrComp(partNo, selectedPartNumber, vbTextCompare) = 0 Then
                    found = True
                    
                    ' Get the real file name WITHOUT extension
                    currentName = GetFileNameWithoutExtension(swComp.GetPathName)
                    
                    ' InputBox shows current name as default value
                    newName = InputBox("Enter new component name:", "Rename Component", currentName)
                    
                    If newName = "" Then Exit Sub
                    
                    ' Select the component in the assembly first (required for RenameDocument)
                    Dim bRet As Boolean
                    swModel.ClearSelection2 True
                    bRet = swComp.Select4(False, Nothing, False)
                    
                    If Not bRet Then
                        MsgBox "Failed to select component.", vbExclamation
                        Exit Sub
                    End If
                    
                    ' Perform the rename
                    Set swExt = swModel.Extension
                    result = swExt.RenameDocument(newName)
                    
                    If result = swRenameDocumentError_e.swRenameDocumentError_None Then
                        MsgBox "Rename successful: " & currentName & " ? " & newName, vbInformation
                        swModel.Save3 swSaveAsOptions_Silent, errors, warnings
                        
                        ' Refresh the listbox to show the new name
                        Call frmRenameDocument.LoadComponentsToListBox
                    Else
                        MsgBox "Rename FAILED. Error code: " & result & vbCrLf & vbCrLf & _
                               "Possible reasons:" & vbCrLf & _
                               "- Component is suppressed or lightweight" & vbCrLf & _
                               "- File is read-only or locked" & vbCrLf & _
                               "- File name already exists" & vbCrLf & _
                               "- Multiple instances of the component exist", vbCritical
                    End If
                    
                    Exit For
                End If
            End If
        End If
    Next i
    
    If Not found Then
        MsgBox "Component not found: " & selectedPartNumber, vbExclamation
    End If
End Sub

' =========================
' Helper: extract filename without extension
' =========================
Function GetFileNameWithoutExtension(path As String) As String
    Dim f As String
    f = Dir(path)
    If InStrRev(f, ".") > 0 Then
        GetFileNameWithoutExtension = Left(f, InStrRev(f, ".") - 1)
    Else
        GetFileNameWithoutExtension = f
    End If
End Function


