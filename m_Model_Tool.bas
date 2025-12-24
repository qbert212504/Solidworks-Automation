Attribute VB_Name = "m_Model_Tool"
Option Explicit

' ------------------------------
' Global SolidWorks references
' ------------------------------
Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim swAssembly As SldWorks.AssemblyDoc
Dim swComp As SldWorks.Component2
Dim swGPData As SldWorks.BoundingBoxFeatureData
Dim feat As SldWorks.Feature
Dim featmgr As SldWorks.FeatureManager
Dim selMgr As SldWorks.SelectionMgr

' ==================================================
'   MAIN ENTRY POINT
' ==================================================
Public Sub RunBoundingBoxTool()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        MsgBox "Please open a part or assembly document.", vbExclamation, "Error"
        Exit Sub
    End If
    
    Select Case swModel.GetType
        Case swDocPART
            'RemoveBoundingBoxesFromSelected
            GetBoundingBox swModel
        Case swDocASSEMBLY
            'RemoveBoundingBoxesFromSelected
            MultiBoundingBoxes swModel
        Case Else
            MsgBox "Bounding box only works in Part or Assembly documents.", vbExclamation, "Error"
    End Select
    
    MsgBox "Bounding Box Added Successfully"
End Sub

' ==================================================
'   MULTI-BOUNDING BOXES (for selected components)
' ==================================================
Private Sub MultiBoundingBoxes(model As SldWorks.ModelDoc2)
    Set swAssembly = model
    Set selMgr = swAssembly.SelectionManager
    
    ' Check if any components are selected
    If selMgr.GetSelectedObjectCount2(-1) = 0 Then
        MsgBox "No components selected. Please select at least one component.", vbExclamation, "Warning"
        Exit Sub
    End If
    
    Dim i As Integer
    For i = 1 To selMgr.GetSelectedObjectCount2(-1)
        Set swComp = selMgr.GetSelectedObjectsComponent2(i)
        
        If Not swComp Is Nothing Then
            Dim swPart As SldWorks.ModelDoc2
            Set swPart = swComp.GetModelDoc2
            
            If Not swPart Is Nothing Then
                Set featmgr = swPart.FeatureManager
                Set swGPData = featmgr.CreateDefinition(swFmBoundingBox)
                swGPData.ReferenceFaceOrPlane = 1 ' default reference
                Set feat = featmgr.CreateFeature(swGPData)
                
                If Not feat Is Nothing Then
                    Debug.Print "Bounding box created for component: " & swComp.Name2
                Else
                    Debug.Print "Failed to create bounding box for component: " & swComp.Name2
                End If
            End If
        End If
    Next i
    
    HideAllBoundingBoxes
    'MsgBox "Bounding boxes created for selected components.", vbInformation, "Done"
End Sub

' ==================================================
'   REMOVE BOUNDING BOXES (for Parts or selected Assembly components)
' ==================================================
Public Sub RemoveBoundingBoxesFromSelected()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        MsgBox "Please open a document first.", vbExclamation, "Error"
        Exit Sub
    End If
    
    Dim removedCount As Long
    removedCount = 0
    
    Select Case swModel.GetType
        ' -----------------------------------
        ' If it's a PART - remove from this part
        ' -----------------------------------
        Case swDocPART
            removedCount = removedCount + RemoveBoundingBoxesInModel(swModel)
        
        ' -----------------------------------
        ' If it's an ASSEMBLY - check selection
        ' -----------------------------------
        Case swDocASSEMBLY
            Dim swAssembly As SldWorks.AssemblyDoc
            Dim selMgr As SldWorks.SelectionMgr
            Dim swComp As SldWorks.Component2
            Dim swPart As SldWorks.ModelDoc2
            Dim i As Long
            
            Set swAssembly = swModel
            Set selMgr = swModel.SelectionManager
            
            If selMgr.GetSelectedObjectCount2(-1) = 0 Then
                MsgBox "Please select at least one component.", vbExclamation, "No Selection"
                Exit Sub
            End If
            
            ' Loop through selected components
            For i = 1 To selMgr.GetSelectedObjectCount2(-1)
                Set swComp = selMgr.GetSelectedObjectsComponent2(i)
                
                If Not swComp Is Nothing Then
                    Set swPart = swComp.GetModelDoc2
                    If Not swPart Is Nothing Then
                        removedCount = removedCount + RemoveBoundingBoxesInModel(swPart)
                    End If
                End If
            Next i
        
        Case Else
            MsgBox "Bounding box removal only works in Part or Assembly documents.", vbExclamation, "Error"
            Exit Sub
    End Select
    
    ' -----------------------------------
    ' Final feedback (only if bounding boxes were removed)
    ' -----------------------------------
    If removedCount > 0 Then
        MsgBox removedCount & " bounding box feature(s) removed.", vbInformation, "Done"
    End If
    ' If no bounding boxes found, silently ignore (no message)
End Sub

' ==================================================
'   HELPER: Remove bounding boxes in a model
' ==================================================
Private Function RemoveBoundingBoxesInModel(model As SldWorks.ModelDoc2) As Long
    Dim swFeat As SldWorks.Feature
    Dim bRet As Boolean
    Dim count As Long
    count = 0
    
    Set swFeat = model.FirstFeature
    
    Do While Not swFeat Is Nothing
        If swFeat.GetTypeName2 = "BoundingBoxProfileFeat" Then
            ' Select and delete the feature
            bRet = swFeat.Select2(False, -1)
            If bRet Then
                bRet = model.Extension.DeleteSelection2(swDeleteSelectionOptions_e.swDelete_Absorbed)
                If bRet Then
                    count = count + 1
                    Debug.Print "Removed bounding box: " & swFeat.name
                End If
            End If
        End If
        Set swFeat = swFeat.GetNextFeature
    Loop
    
    RemoveBoundingBoxesInModel = count
End Function

' ==================================================
'   PRECISE BOUNDING BOX (on active part)
' ==================================================
Private Sub GetBoundingBox(model As SldWorks.ModelDoc2)
    Dim swFeat As SldWorks.Feature
    Set swFeat = GetBoundingBoxFeature(model)
    
    If Not swFeat Is Nothing Then
        Dim swSketch As SldWorks.Sketch
        Set swSketch = swFeat.GetSpecificFeature2
        
        Dim vSegs As Variant
        vSegs = swSketch.GetSketchSegments
        
        ' Example: convert to 3D sketch
        ' ConvertSegmentsIntoSketch model, vSegs
    Else
        'MsgBox "Failed to get bounding box feature", vbExclamation, "Error"
    End If
    
    HideAllBoundingBoxes
End Sub

Public Sub ConvertSegmentsIntoSketch(model As SldWorks.ModelDoc2, segs As Variant)
    If model.SketchManager.ActiveSketch Is Nothing Then
        model.SketchManager.Insert3DSketch True
    ElseIf model.SketchManager.ActiveSketch.Is3D = False Then
        Err.Raise vbError, "", "Only 3D sketch is supported"
    End If
    
    Dim i As Integer
    model.ClearSelection2 True
    
    For i = 0 To UBound(segs)
        Dim swSkSeg As SldWorks.SketchSegment
        Set swSkSeg = segs(i)
        swSkSeg.Select4 True, Nothing
    Next i
    
    model.SketchManager.SketchUseEdge3 False, False
    model.SketchManager.Insert3DSketch True
End Sub

' ==================================================
'   HIDE BOUNDING BOXES (supports Parts + selected Assembly components)
' ==================================================
Public Sub HideAllBoundingBoxes()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        MsgBox "Please open a document first.", vbExclamation, "Error"
        Exit Sub
    End If
    
    Dim hiddenCount As Long
    hiddenCount = 0
    
    Select Case swModel.GetType
        ' -----------------------------------
        ' If it's a PART - hide in this part
        ' -----------------------------------
        Case swDocPART
            hiddenCount = hiddenCount + HideBoundingBoxesInModel(swModel)
        
        ' -----------------------------------
        ' If it's an ASSEMBLY - check selection
        ' -----------------------------------
        Case swDocASSEMBLY
            Dim swAssembly As SldWorks.AssemblyDoc
            Dim selMgr As SldWorks.SelectionMgr
            Dim swComp As SldWorks.Component2
            Dim swPart As SldWorks.ModelDoc2
            Dim i As Long
            
            Set swAssembly = swModel
            Set selMgr = swModel.SelectionManager
            
            If selMgr.GetSelectedObjectCount2(-1) = 0 Then
                MsgBox "No components selected. Please select at least one component.", vbExclamation, "Warning"
                Exit Sub
            End If
            
            ' Loop through selected components
            For i = 1 To selMgr.GetSelectedObjectCount2(-1)
                Set swComp = selMgr.GetSelectedObjectsComponent2(i)
                
                If Not swComp Is Nothing Then
                    Set swPart = swComp.GetModelDoc2
                    If Not swPart Is Nothing Then
                        hiddenCount = hiddenCount + HideBoundingBoxesInModel(swPart)
                    End If
                End If
            Next i
    End Select
    
    ' -----------------------------------
    ' Final feedback
    ' -----------------------------------
'    If hiddenCount > 0 Then
'        MsgBox hiddenCount & " bounding box feature(s) hidden.", vbInformation, "Done"
'    Else
'        MsgBox "No bounding boxes found in the active context.", vbInformation, "Info"
'    End If
End Sub

Sub PropertySynchronization() '_AllComponents
    Dim swAsm As SldWorks.AssemblyDoc
    Dim swComp As SldWorks.Component2
    Dim vComps As Variant
    Dim i As Long
    Dim compPath As String
    Dim compModel As SldWorks.ModelDoc2
    Dim errors As Long, warnings As Long
    Dim swSelMgr As SldWorks.SelectionMgr
    Dim selCount As Long
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary") ' prevent duplicates
    
    ' Get active assembly
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "No document open."
        Exit Sub
    End If
    If swModel.GetType <> swDocASSEMBLY Then
        MsgBox "Active document is not an assembly."
        Exit Sub
    End If
    
    Set swAsm = swModel
    Set swSelMgr = swModel.SelectionManager
    selCount = swSelMgr.GetSelectedObjectCount2(-1)
    
    ' Check if there are selected components
    If selCount > 0 Then
        ' Process only selected components
        ReDim vComps(selCount - 1)
        Dim selIndex As Long
        selIndex = 0
        
        For i = 1 To selCount
            If swSelMgr.GetSelectedObjectType3(i, -1) = swSelCOMPONENTS Then
                Set swComp = swSelMgr.GetSelectedObject6(i, -1)
                If Not swComp Is Nothing Then
                    Set vComps(selIndex) = swComp
                    selIndex = selIndex + 1
                End If
            End If
        Next i
        
        ' Resize array to actual component count
        If selIndex > 0 Then
            ReDim Preserve vComps(selIndex - 1)
        Else
            MsgBox "No components selected."
            Exit Sub
        End If
    Else
        ' No selection - process all components
        vComps = swAsm.GetComponents(False) ' all top-level + children
        
        If IsEmpty(vComps) Then
            MsgBox "No components found."
            Exit Sub
        End If
    End If
    
    ' Process each component
    For i = 0 To UBound(vComps)
        Set swComp = vComps(i)
        If swComp Is Nothing Then GoTo NextComp
        
        compPath = swComp.GetPathName()
        If compPath = "" Then GoTo NextComp
        If Not dict.exists(LCase(compPath)) Then
            dict.Add LCase(compPath), True
            
            ' Force open
            Set compModel = swApp.OpenDoc6(compPath, _
                            IIf(LCase(Right(compPath, 6)) = ".sldasm", swDocASSEMBLY, swDocPART), _
                            swOpenDocOptions_Silent, "", errors, warnings)
            
            If Not compModel Is Nothing Then
                ' Activate the component so ActiveDoc = this model
                swApp.ActivateDoc3 compModel.GetTitle(), False, swDontRebuildActiveDoc, 0
                
                ' === MAIN CALL ===
'                Call TransferConfigToCustom
'                Call LoadCustomProperties
                
                Unload frmUser
                Load frmUser
                frmUser.Show vbModeless   'or vbModal, depending on what you want
                Call frmUser.writeBtn_Click
                Unload frmUser
                ' Save and close
                compModel.Save3 swSaveAsOptions_Silent, errors, warnings
                swApp.CloseDoc compModel.GetTitle()
            End If
        End If
NextComp:
    Next i
    
    If selCount > 0 Then
        MsgBox "Property synchronization complete for selected components."
    Else
        MsgBox "Property synchronization complete for all components."
    End If
End Sub

