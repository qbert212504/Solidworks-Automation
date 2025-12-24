Attribute VB_Name = "Core3_Function_Helper"
Option Explicit

Public DisableMsgBox As Boolean

Public swApp As SldWorks.SldWorks
Public swModel As SldWorks.ModelDoc2
Public swCustPrpMgr As SldWorks.CustomPropertyManager
Public swConfCustPrpMgr As SldWorks.CustomPropertyManager

' ------------------ ADD OR UPDATE PROPERTY FUNCTION ------------------ '
Public Sub AddOrUpdateProperty(swCustPrpMgr As SldWorks.CustomPropertyManager, propName As String, propValue As String)
    Dim vNameArr As Variant
    Dim vName As Variant
    Dim exists As Boolean: exists = False

    vNameArr = swCustPrpMgr.GetNames
    If Not IsEmpty(vNameArr) Then
        For Each vName In vNameArr
            If vName = propName Then
                exists = True
                Exit For
            End If
        Next vName
    End If

    If exists Then
        swCustPrpMgr.Set propName, propValue
    Else
        swCustPrpMgr.Add3 propName, swCustomInfoText, propValue, swCustomPropertyDeleteAndAdd
    End If
End Sub

' ------------------ PROPERTY FUNCTIONS ------------------ '
Public Function GetProperty(swCustPrpMgr As SldWorks.CustomPropertyManager, propName As String) As String
    Dim resolvedVal As String, wasResolved As Boolean, isLinked As Boolean
    Dim res As Long
    res = swCustPrpMgr.Get6(propName, False, "", resolvedVal, wasResolved, isLinked)

    If res <> swCustomInfoGetResult_e.swCustomInfoGetResult_NotPresent Then
        GetProperty = resolvedVal
    Else
        GetProperty = ""
    End If
End Function

' Extracts Raw Code from Raw Material property
Public Function ExtractRawCode(ByVal rawMaterial As String, ByVal fnCode As String) As String
    If rawMaterial <> "" And fnCode <> "" Then
        If InStr(rawMaterial, fnCode) > 0 Then
            ExtractRawCode = Replace(rawMaterial, fnCode, "")
        Else
            ExtractRawCode = rawMaterial
        End If
    Else
        ExtractRawCode = rawMaterial
    End If
End Function

' Extract Revision from Part Name
Public Function ExtractRevisionFromPartName(partTitle As String) As String
    Dim parts() As String, i As Integer, rev As String
    Dim dotPos As Integer
    dotPos = InStrRev(partTitle, ".")
    If dotPos > 0 Then partTitle = Left(partTitle, dotPos - 1)

    parts = Split(partTitle, "-")
    Dim mainPart As String
    mainPart = IIf(UBound(parts) >= 1, parts(0), partTitle)

    For i = Len(mainPart) To 1 Step -1
        If Mid(mainPart, i, 1) Like "[LRX]" Then
            If i < Len(mainPart) Then
                rev = Mid(mainPart, i + 1, 1)
                ExtractRevisionFromPartName = rev
                Exit Function
            End If
        End If
    Next

    ExtractRevisionFromPartName = ""
End Function

' Extract Finish Code and Surface Note
Public Function ExtractFinishProperties(finishedValue As String) As Variant
    If finishedValue = "" Then
        ExtractFinishProperties = Array("", "")
        Exit Function
    End If

    Dim parts() As String
    parts = Split(finishedValue, " ")

    Dim i As Integer, FinishCode As String, surfaceNote As String
    Dim startIndex As Integer
    
    ' Find the Finish Code (format: #7986K-12)
    For i = LBound(parts) To UBound(parts)
        If parts(i) Like "*#*-*" Then
            FinishCode = Replace(parts(i), "#", "") ' Remove #
            startIndex = i + 1
            Exit For
        End If
    Next i
    
    ' Extract only the Surface Note
    If startIndex > 0 Then
        For i = startIndex To UBound(parts)
            If UCase(parts(i)) = "ON" Or UCase(parts(i)) = "&" Then Exit For
            surfaceNote = surfaceNote & " " & parts(i)
        Next i
    End If
    
    ' Add "G" if "ON ONE SIDE" is found
    If InStr(UCase(finishedValue), "ON ONE SIDE") > 0 Then
        FinishCode = FinishCode & "G"
    End If
    
    ExtractFinishProperties = Array(FinishCode, Trim(surfaceNote))
End Function

' ------------------- FORMATTED EDGE TEXT -------------------
Public Function GetFormattedEdgeText(htxtVal As Variant, surfaceText As String, milValue As Double) As String
    ' Handle empty htxt case
    If Trim(htxtVal) = "" Then
        GetFormattedEdgeText = ""
        RunBoundingBoxTool
        UpdateCustomProperties
        Exit Function
    End If

    ' Validate numeric input
    If Not IsNumeric(htxtVal) Then
        MsgBox "Invalid height value in htxt.", vbExclamation
        GetFormattedEdgeText = ""
        RunBoundingBoxTool
        UpdateCustomProperties
        Exit Function
    End If

    Dim h As Double
    h = CDbl(htxtVal)

    ' Decimal-to-fraction mapping
    Dim thresholds As Variant
    Dim labels As Variant

    thresholds = Array(0.938, 1.188, 1.313, 1.625, 1.688, 2.25)
    labels = Array("15/16", "1-3/16", "1-5/16", "1-5/8", "1-11/16", "2-1/4")

    Dim i As Integer

    ' Special prompt when h = 1 OR h ˜ 1.058
    If Abs(h - 1) < 0.001 Or Abs(h - 1.058) < 0.001 Then
        Dim choice As VbMsgBoxResult
        choice = MsgBox("Use 1-3/16"" instead of 1-5/16"" for " & Format(h, "0.000") & " Core?", _
                        vbYesNo + vbQuestion + vbDefaultButton2, "Choose Banding Width")
        If choice = vbYes Then
            GetFormattedEdgeText = "- " & Format(milValue, "0.0") & "mil X 1-3/16 " & surfaceText
        Else
            GetFormattedEdgeText = "- " & Format(milValue, "0.0") & "mil X 1-5/16 " & surfaceText
        End If
        Exit Function
    End If

    ' Default behavior for other values
    For i = 0 To UBound(thresholds)
        If thresholds(i) >= h + 0.125 Then
            GetFormattedEdgeText = "- " & Format(milValue, "0.0") & "mil X " & labels(i) & " " & surfaceText
            Exit Function
        End If
    Next i

    ' Default to largest if no match
    GetFormattedEdgeText = "- " & Format(milValue, "0.0") & "mil X " & labels(UBound(labels)) & " " & surfaceText
End Function

' ------------------- CLEAN UP DXF FILENAME -------------------
Public Function CleanUpDXFFileName(folderPath As String, partName As String) As String
    On Error GoTo ErrorHandler
    
    Dim fso As Object
    Dim file As Object
    Dim cleanPath As String
    Dim filesFound As Boolean
    filesFound = False
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    For Each file In fso.GetFolder(folderPath).Files
        Dim fileName As String
        fileName = file.name
        
        ' Check for matching (Current) or (Front) DXF exports
        If (InStr(fileName, partName & " (Current)") > 0) Or _
           (InStr(fileName, partName & " (Front)") > 0) Or _
           (InStr(fileName, "FACE") > 0 And (InStr(fileName, "(Current)") > 0 Or InStr(fileName, "(Front)") > 0)) Then
           
            ' Determine clean name with FACE numbering if needed
            If InStr(fileName, "FACE") > 0 Then
                Dim faceNum As Integer
                faceNum = ExtractFaceNumber(fileName)
                cleanPath = folderPath & "\" & partName & " (FACE " & faceNum & ").dxf"
            Else
                cleanPath = folderPath & "\" & partName & ".dxf"
            End If
            
            ' Delete existing clean file if exists
            If fso.FileExists(cleanPath) Then fso.DeleteFile cleanPath, True
            
            ' Rename current file to cleaned name
            fso.MoveFile file.path, cleanPath
            filesFound = True
        End If
    Next
    
    If filesFound Then
        CleanUpDXFFileName = "DXF file names cleaned successfully."
    Else
        CleanUpDXFFileName = "No matching '(Current)' or '(Front)' files found."
    End If
    
    Exit Function
    
ErrorHandler:
    CleanUpDXFFileName = "Error during cleanup: " & Err.Description
End Function

' ------------------- GET NEXT FACE NAME -------------------
Public Function GetNextFaceName(folderPath As String, partName As String) As String
    Dim fso As Object, file As Object
    Dim maxFace As Integer, fileName As String
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    maxFace = 1
    
    For Each file In fso.GetFolder(folderPath).Files
        fileName = file.name
        If InStr(fileName, partName) > 0 And InStr(fileName, "FACE") > 0 Then
            Dim faceNum As Integer
            faceNum = ExtractFaceNumber(fileName)
            If faceNum > maxFace Then maxFace = faceNum
        End If
    Next
    
    GetNextFaceName = partName & " (FACE " & (maxFace + 1) & ").dxf"
End Function

' ------------------- EXTRACT FACE NUMBER -------------------
Private Function ExtractFaceNumber(fileName As String) As Integer
    Dim startPos As Integer, endPos As Integer, faceStr As String
    
    startPos = InStr(fileName, "FACE")
    If startPos > 0 Then
        endPos = InStr(startPos, fileName, ")")
        If endPos > startPos Then
            faceStr = Mid(fileName, startPos + 5, endPos - startPos - 5)
            If IsNumeric(faceStr) Then
                ExtractFaceNumber = CInt(faceStr)
                Exit Function
            End If
        End If
    End If
    ExtractFaceNumber = 1
End Function


' ==================================================
'   PUBLIC HELPERS (usable from other modules)
' ==================================================
Public Function RunBoundingBoxToolFeature(model As SldWorks.ModelDoc2) As SldWorks.Feature
    Dim swFeat As SldWorks.Feature
    Set swFeat = FindBoundingBoxFeature(model)
    
    If swFeat Is Nothing Then
        Dim status As Long
        model.FeatureManager.InsertGlobalBoundingBox _
            swGlobalBoundingBoxFitOptions_e.swBoundingBoxType_BestFit, _
            False, False, status
        
        Set swFeat = FindBoundingBoxFeature(model)
    End If
    
    Set RunBoundingBoxToolFeature = swFeat
End Function

Public Function GetBoundingBoxFeature(model As SldWorks.ModelDoc2) As SldWorks.Feature
    Dim swFeat As SldWorks.Feature
    Set swFeat = FindBoundingBoxFeature(model)
    
    If swFeat Is Nothing Then
        Dim status As Long
        model.FeatureManager.InsertGlobalBoundingBox _
            swGlobalBoundingBoxFitOptions_e.swBoundingBoxType_BestFit, _
            False, False, status
        
        Set swFeat = FindBoundingBoxFeature(model)
    End If
    
    Set GetBoundingBoxFeature = swFeat
End Function

Public Function FindBoundingBoxFeature(model As SldWorks.ModelDoc2) As SldWorks.Feature
    Dim swFeat As SldWorks.Feature
    Set swFeat = model.FirstFeature
    
    While Not swFeat Is Nothing
        If swFeat.GetTypeName2() = "BoundingBoxProfileFeat" Then
            Set FindBoundingBoxFeature = swFeat
            Exit Function
        End If
        Set swFeat = swFeat.GetNextFeature
    Wend
    
    Set FindBoundingBoxFeature = Nothing
End Function

' ==================================================
'   HELPER ? Hide all bounding boxes in a single model
' ==================================================
Public Function HideBoundingBoxesInModel(model As SldWorks.ModelDoc2) As Long
    Dim swFeat As SldWorks.Feature
    Dim count As Long
    count = 0
    
    Set swFeat = model.FirstFeature
    While Not swFeat Is Nothing
        If swFeat.GetTypeName2() = "BoundingBoxProfileFeat" Then
            swFeat.SetSuppression2 swFeatureSuppressionAction_e.swSuppressFeature, _
                                   swInConfigurationOpts_e.swAllConfiguration, Nothing
            count = count + 1
        End If
        Set swFeat = swFeat.GetNextFeature
    Wend
    
    HideBoundingBoxesInModel = count
End Function


' ==================================================
'   RE-ORDER FEATURE HELPERS
' ==================================================
Public Function TryGetBaseName(name As String, ByRef baseName As String) As Boolean
    
    TryGetBaseName = False
    baseName = ""
    
    Dim regex As Object
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.IgnoreCase = True
    regex.pattern = "(.+?)(\d+)$"
    
    Dim regExMatches As Object
    Set regExMatches = regex.Execute(name)
    
    If regExMatches.count = 1 Then
        If regExMatches(0).SubMatches.count = 2 Then
            baseName = regExMatches(0).SubMatches(0)
            TryGetBaseName = True
        End If
    End If
    
End Function

Public Function Contains(vArr As Variant, item As Object) As Boolean
    Dim i As Integer
    For i = 0 To UBound(vArr)
        If vArr(i) Is item Then
            Contains = True
            Exit Function
        End If
    Next
    Contains = False
End Function

Public Function GetSelectedComponents(selMgr As SldWorks.SelectionMgr) As Variant
    Dim isInit As Boolean
    isInit = False
    
    Dim swComps() As SldWorks.Component2
    Dim i As Integer
    
    For i = 1 To selMgr.GetSelectedObjectCount2(-1)
        Dim swComp As SldWorks.Component2
        Set swComp = selMgr.GetSelectedObjectsComponent4(i, -1)
        
        If Not swComp Is Nothing Then
            If Not isInit Then
                ReDim swComps(0)
                Set swComps(0) = swComp
                isInit = True
            Else
                If Not Contains(swComps, swComp) Then
                    ReDim Preserve swComps(UBound(swComps) + 1)
                    Set swComps(UBound(swComps)) = swComp
                End If
            End If
        End If
    Next

    If isInit Then
        GetSelectedComponents = swComps
    Else
        GetSelectedComponents = Empty
    End If
End Function

Public Function SafeMsgBox(prompt As String, Optional Buttons As VbMsgBoxStyle = vbOKOnly, _
                           Optional title As String = "") As VbMsgBoxResult
    If DisableMsgBox Then
        Debug.Print "MsgBox skipped: " & prompt
        SafeMsgBox = vbOK   'default return value
    Else
        SafeMsgBox = VBA.MsgBox(prompt, Buttons, title)
    End If
End Function

Sub TransferCustomToConfig()
    On Error Resume Next ' Ignore errors

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then Exit Sub

    ' Get the Custom Properties Manager
    Set swCustPrpMgr = swModel.Extension.CustomPropertyManager("")
    
    ' Get Configuration-Specific Properties Manager
    Dim activeConfName As String
    activeConfName = swModel.ConfigurationManager.ActiveConfiguration.name
    Set swConfCustPrpMgr = swModel.Extension.CustomPropertyManager(activeConfName)

    ' Get all custom properties
    Dim vNames As Variant, vTypes As Variant, vValues As Variant
    Dim i As Integer

    swCustPrpMgr.GetAll vNames, vTypes, vValues
    If IsEmpty(vNames) Then Exit Sub

    ' Transfer properties to configuration, including empty values
    For i = 0 To UBound(vNames)
        swConfCustPrpMgr.Add2 vNames(i), vTypes(i), vValues(i)
        swConfCustPrpMgr.Set2 vNames(i), vValues(i)
    Next
End Sub

Sub TransferConfigToCustom()
    On Error Resume Next ' Ignore errors

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then Exit Sub

    ' Get the Configuration-Specific Properties Manager
    Dim activeConfName As String
    activeConfName = swModel.ConfigurationManager.ActiveConfiguration.name
    Set swConfCustPrpMgr = swModel.Extension.CustomPropertyManager(activeConfName)

    ' Get Custom Property Manager
    Set swCustPrpMgr = swModel.Extension.CustomPropertyManager("")

    ' Get all configuration properties
    Dim vNames As Variant, vTypes As Variant, vValues As Variant
    Dim i As Integer

    swConfCustPrpMgr.GetAll vNames, vTypes, vValues
    If IsEmpty(vNames) Then Exit Sub

    ' Transfer properties to custom properties, including empty values
    For i = 0 To UBound(vNames)
        swCustPrpMgr.Add2 vNames(i), vTypes(i), vValues(i)
        swCustPrpMgr.Set2 vNames(i), vValues(i)
    Next
End Sub
