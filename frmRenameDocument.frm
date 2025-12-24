VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmRenameDocument 
   Caption         =   "Renaming Components"
   ClientHeight    =   3495
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6735
   OleObjectBlob   =   "frmRenameDocument.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmRenameDocument"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub listComponent_Click()
    ' Automatically update REV label when any row is selected
    Call UpdateRevLabel
End Sub

Private Sub listComponent_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    ' Double-click to open the part file
    Call OpenSelectedPart
End Sub

Private Sub CommandButton1_Click()
    Unload Me
End Sub

Private Sub txtFilter_Change()
    FilterComponentList
End Sub

Private Sub btnRename_Click()
    Call RenameComponentFromListBox
End Sub

Private Sub UserForm_Initialize()
    InitializeComponentListBox
    LoadComponentsToListBox
End Sub

' =========================
' FILTER LISTBOX - Call this when txtFilter changes
' =========================
Public Sub FilterComponentList()
    Dim swApp As Object
    Dim swModel As Object
    Dim swFeat As Object
    
    ' Get SolidWorks application
    On Error Resume Next
    Set swApp = GetObject(, "SldWorks.Application")
    If swApp Is Nothing Then
        Set swApp = CreateObject("SldWorks.Application")
    End If
    On Error GoTo 0
    
    If swApp Is Nothing Then Exit Sub
    
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then Exit Sub
    If swModel.GetType <> 2 Then Exit Sub ' swDocASSEMBLY
    
    ' Collections to preserve order
    Dim colComponents As Collection
    Dim dictExported As Object
    Set colComponents = New Collection
    Set dictExported = CreateObject("Scripting.Dictionary")
    
    ' Traverse Feature Manager Tree and collect data
    Set swFeat = swModel.FirstFeature
    Dim startItemNo As Long
    startItemNo = 1
    
    Do While Not swFeat Is Nothing
        Call CollectFromFeature(swFeat, colComponents, startItemNo, dictExported)
        Set swFeat = swFeat.GetNextFeature
    Loop
    
    ' Get filter keyword
    Dim filterKeyword As String
    filterKeyword = Trim(UCase(txtFilter.value))
    
    ' Clear and prepare the listbox
    listComponent.Clear
    
    ' Count filtered items
    Dim filteredCount As Long
    filteredCount = 0
    
    Dim i As Long
    Dim compData As Object
    Dim partNumber As String
    
    ' Count how many items match the filter
    For i = 1 To colComponents.count
        Set compData = colComponents(i)
        partNumber = compData("PartNumber")
        
        If filterKeyword = "" Or InStr(1, UCase(partNumber), filterKeyword, vbTextCompare) > 0 Then
            filteredCount = filteredCount + 1
        End If
    Next i
    
    ' Prepare data array (header + filtered data rows)
    Dim totalRows As Long
    totalRows = filteredCount + 1  ' +1 for header
    
    ReDim dataArray(0 To totalRows - 1, 0 To 0) As String  ' Single column array
    
    ' Add header row
    dataArray(0, 0) = "PART NUMBER"
    
    ' Populate filtered data rows
    Dim rowIndex As Long
    
    rowIndex = 1
    For i = 1 To colComponents.count
        Set compData = colComponents(i)
        partNumber = compData("PartNumber")
        
        ' Apply filter
        If filterKeyword = "" Or InStr(1, UCase(partNumber), filterKeyword, vbTextCompare) > 0 Then
            ' Add to array
            dataArray(rowIndex, 0) = partNumber
            
            rowIndex = rowIndex + 1
        End If
    Next i
    
    ' Load entire array into listbox at once
    listComponent.List = dataArray
    
    ' Cleanup
    Set colComponents = Nothing
    Set dictExported = Nothing
End Sub

' =========================
' UPDATE REV LABEL - Call this when a component is selected in listbox
' This should be called from frmRenameDocument.listComponent_Click() event
' =========================
Public Sub UpdateRevLabel()
    ' Get selected part number
    If frmRenameDocument.listComponent.ListIndex < 1 Then
        ' Header row or no selection - clear label
        frmRenameDocument.lblRev.Caption = ""
        Exit Sub
    End If
    
    Dim selectedPart As String
    selectedPart = frmRenameDocument.listComponent.List(frmRenameDocument.listComponent.ListIndex, 0)
    
    ' Extract and display REV in frmRenameDocument
    Dim revValue As String
    revValue = ExtractRevisionFromPartName(selectedPart)
    
    frmRenameDocument.lblRev.Caption = revValue
End Sub

' =========================
' TEST: OPEN PART FILE - Opens the part/assembly file when listbox row is clicked
' =========================
Public Sub OpenSelectedPart()
    Dim swApp As Object
    Dim swModel As Object
    Dim swAsm As Object
    Dim vComps As Variant
    Dim swComp As Object
    Dim i As Long
    
    ' Get selected part number from listbox
    If frmRenameDocument.listComponent.ListIndex < 1 Then
        Exit Sub
    End If
    
    Dim selectedPartNumber As String
    selectedPartNumber = frmRenameDocument.listComponent.List(frmRenameDocument.listComponent.ListIndex, 0)
    
    ' Get SolidWorks application
    On Error Resume Next
    Set swApp = GetObject(, "SldWorks.Application")
    If swApp Is Nothing Then
        Set swApp = CreateObject("SldWorks.Application")
    End If
    On Error GoTo 0
    
    If swApp Is Nothing Then Exit Sub
    
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then Exit Sub
    If swModel.GetType <> 2 Then Exit Sub ' swDocASSEMBLY
    
    Set swAsm = swModel
    vComps = swAsm.GetComponents(False)
    
    If IsEmpty(vComps) Then Exit Sub
    
    ' Search for the component matching the selected part number
    Dim found As Boolean
    found = False
    
    For i = 0 To UBound(vComps)
        Set swComp = vComps(i)
        If Not swComp Is Nothing Then
            Dim compModel As Object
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
                    
                    ' Open the part file
                    Dim errors As Long
                    Dim warnings As Long
                    
                    If Len(pathName) > 0 Then
                        ' Open the document
                        swApp.OpenDoc6 pathName, compModel.GetType, 1, "", errors, warnings
                        
                        ' Activate using filename without extension
                        Dim fileNameOnly As String
                        fileNameOnly = GetFileNameWithoutExtension(pathName)
                        
                        swApp.ActivateDoc2 fileNameOnly, False, errors
                    End If
                    
                    Exit For
                End If
            End If
        End If
    Next i
End Sub

' =========================
' INITIALIZE LISTBOX - Call this on UserForm_Initialize or before loading data
' =========================
Public Sub InitializeComponentListBox()
    With listComponent
        .Clear
        .ColumnCount = 1  ' Only 1 column now (Part Number)
        .ColumnHeads = False  ' We'll add headers manually as first row
        
        ' Column width in points
        .ColumnWidths = "150 pt"
        
        .TextColumn = -1
        .BoundColumn = 1
        .ListStyle = 0  ' fmListStylePlain
    End With
End Sub

' =========================
' DISPLAY Components in ListBox - TRUE Feature Tree Order
' =========================
Public Sub LoadComponentsToListBox()
    Dim swApp As Object
    Dim swModel As Object
    Dim swFeat As Object
    
    ' Get SolidWorks application
    On Error Resume Next
    Set swApp = GetObject(, "SldWorks.Application")
    If swApp Is Nothing Then
        Set swApp = CreateObject("SldWorks.Application")
    End If
    On Error GoTo 0
    
    If swApp Is Nothing Then Exit Sub
    
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then Exit Sub
    If swModel.GetType <> 2 Then Exit Sub ' swDocASSEMBLY
    
    ' Collections to preserve order
    Dim colComponents As Collection
    Dim dictExported As Object
    Set colComponents = New Collection
    Set dictExported = CreateObject("Scripting.Dictionary")
    
    ' Traverse Feature Manager Tree and collect data
    Set swFeat = swModel.FirstFeature
    Dim startItemNo As Long
    startItemNo = 1
    
    Do While Not swFeat Is Nothing
        Call CollectFromFeature(swFeat, colComponents, startItemNo, dictExported)
        Set swFeat = swFeat.GetNextFeature
    Loop
    
    ' Clear and prepare the listbox
    listComponent.Clear
    
    ' Prepare data array (header + data rows)
    Dim totalRows As Long
    totalRows = colComponents.count + 1  ' +1 for header
    
    ReDim dataArray(0 To totalRows - 1, 0 To 0) As String  ' Single column array
    
    ' Add header row
    dataArray(0, 0) = "PART NUMBER"
    
    ' Populate data rows
    Dim i As Long
    Dim compData As Object
    Dim partNumber As String
    
    For i = 1 To colComponents.count
        Set compData = colComponents(i)
        partNumber = compData("PartNumber")
        
        ' Add to array
        dataArray(i, 0) = partNumber
    Next i
    
    ' Load entire array into listbox at once
    listComponent.List = dataArray
    
    ' Cleanup
    Set colComponents = Nothing
    Set dictExported = Nothing
End Sub

Private Sub CollectFromFeature(swFeat As Object, _
                               colComponents As Collection, _
                               ByRef itemNo As Long, _
                               dictExported As Object)
    If swFeat Is Nothing Then Exit Sub
    
    Dim featType As String
    featType = swFeat.GetTypeName2
    
    ' Process component features
    If featType = "Reference" Then
        Dim swComp As Object
        Set swComp = swFeat.GetSpecificFeature2
        
        If Not swComp Is Nothing Then
            Call CollectComponentData(swComp, colComponents, itemNo, dictExported)
        End If
    End If
    
    ' Process sub-features (for patterns, etc.)
    Dim swSubFeat As Object
    Set swSubFeat = swFeat.GetFirstSubFeature
    
    Do While Not swSubFeat Is Nothing
        Call CollectFromFeature(swSubFeat, colComponents, itemNo, dictExported)
        Set swSubFeat = swSubFeat.GetNextSubFeature
    Loop
End Sub

Private Sub CollectComponentData(swComp As Object, _
                                 colComponents As Collection, _
                                 ByRef itemNo As Long, _
                                 dictExported As Object)
    Dim modelDoc As Object
    Dim fileName As String
    Dim partNo As String
    Dim pathName As String
    
    ' Get model document
    Set modelDoc = swComp.GetModelDoc2
    
    If Not modelDoc Is Nothing Then
        ' Get file name
        pathName = modelDoc.GetPathName
        If Len(pathName) > 0 Then
            fileName = Dir(pathName)
        Else
            fileName = modelDoc.GetTitle
        End If
        
        ' Remove extension to get part number
        Dim dotPos As Long
        dotPos = InStrRev(fileName, ".")
        If dotPos > 0 Then
            partNo = Left(fileName, dotPos - 1)
        Else
            partNo = fileName
        End If
        
        ' Skip if already processed (avoid duplicates)
        If Not dictExported.exists(LCase(partNo)) Then
            dictExported.Add LCase(partNo), True
            
            ' Create Dictionary to hold component data
            Dim compData As Object
            Set compData = CreateObject("Scripting.Dictionary")
            compData("ItemNo") = itemNo
            compData("PartNumber") = partNo
            compData("PRev") = GetPropertyValue(swComp, "P-Rev")
            compData("Description") = GetPropertyValue(swComp, "Description")
            compData("Brand") = GetPropertyValue(swComp, "Brand")
            compData("Project") = GetPropertyValue(swComp, "Project")
            compData("OGWidth") = GetPropertyValue(swComp, "OG-Width")
            compData("OGDepth") = GetPropertyValue(swComp, "OG-Depth")
            compData("OGHeight") = GetPropertyValue(swComp, "OG-Height")
            compData("MaterialNote") = GetPropertyValue(swComp, "Material Note")
            compData("Finished") = GetPropertyValue(swComp, "Finished")
            compData("EdgeBanding1") = GetPropertyValue(swComp, "Edge Banding 1")
            compData("EdgeBanding2") = GetPropertyValue(swComp, "Edge Banding 2")
            compData("RawCode") = GetPropertyValue(swComp, "Raw Code")
            compData("FinishCode") = GetPropertyValue(swComp, "Finish Code")
            
            ' Add to collection (maintains insertion order)
            colComponents.Add compData
            
            itemNo = itemNo + 1
        End If
        
        ' If it's a sub-assembly, recursively collect from its features
        If modelDoc.GetType = 2 Then ' swDocASSEMBLY
            Dim swSubFeat As Object
            Set swSubFeat = modelDoc.FirstFeature
            
            Do While Not swSubFeat Is Nothing
                Call CollectFromFeature(swSubFeat, colComponents, itemNo, dictExported)
                Set swSubFeat = swSubFeat.GetNextFeature
            Loop
        End If
    End If
End Sub

' =========================
' Get property value
' =========================
Private Function GetPropertyValue(ByVal swComp As Object, _
                                  ByVal propName As String) As String
    Dim swModel As Object
    Dim swConf As Object
    Dim swCustProp As Object
    Dim val As String, resolvedVal As String
    
    Set swModel = swComp.GetModelDoc2
    If swModel Is Nothing Then Exit Function
    
    Set swConf = swModel.GetActiveConfiguration
    If Not swConf Is Nothing Then
        Set swCustProp = swConf.CustomPropertyManager
        If Not swCustProp Is Nothing Then
            swCustProp.Get4 propName, False, val, resolvedVal
            If Len(resolvedVal) > 0 Then
                GetPropertyValue = resolvedVal
                Exit Function
            End If
        End If
    End If
    
    Set swCustProp = swModel.Extension.CustomPropertyManager("")
    If Not swCustProp Is Nothing Then
        swCustProp.Get4 propName, False, val, resolvedVal
        If Len(resolvedVal) > 0 Then
            GetPropertyValue = resolvedVal
            Exit Function
        End If
    End If
    
    GetPropertyValue = ""
End Function

' =========================
' Extract Revision from Part Name
' Pattern: Character after X, L, or R and before the first dash
' Example: 86W903XB-A-01-027 -> B
' Example: 86W903XB-01-002 -> B
' Example: 86L90A-01 -> A
' Example: 86R123C-test -> C
' =========================
Private Function ExtractRevisionFromPartName(partName As String) As String
    Dim regex As Object
    Dim matches As Object
    
    Set regex = CreateObject("VBScript.RegExp")
    
    ' Pattern: Match letter after X, L, or R, before first dash
    ' [XLR] matches X, L, or R
    ' ([A-Za-z]) captures the next letter (the revision)
    ' (?=-) ensures there's a dash after
    regex.pattern = "[XLR]([A-Za-z])(?=-)"
    regex.Global = False
    regex.IgnoreCase = True
    
    Set matches = regex.Execute(partName)
    
    If matches.count > 0 Then
        ' Return the captured group (the revision letter)
        ExtractRevisionFromPartName = matches(0).SubMatches(0)
    Else
        ExtractRevisionFromPartName = ""
    End If
End Function

' =========================
' Extract Color Code (last 3 digits from part name)
' Pattern: Last 3 consecutive digits in the part number
' Example: 86W903XB-A-01-027 -> 027
' Example: 86W903XB-01-002 -> 002
' Example: 637-334 -> 334
' =========================
Private Function ExtractColorCode(partName As String) As String
    Dim regex As Object
    Dim matches As Object
    
    Set regex = CreateObject("VBScript.RegExp")
    
    ' Pattern to match last 3 consecutive digits
    regex.pattern = "\d{3}(?=\D*$|$)"
    regex.Global = True
    
    Set matches = regex.Execute(partName)
    
    If matches.count > 0 Then
        ' Return the last match (last 3 digits)
        ExtractColorCode = matches(matches.count - 1).value
    Else
        ExtractColorCode = ""
    End If
End Function

' =========================
' Helper: Get filename without extension
' =========================
Private Function GetFileNameWithoutExtension(filePath As String) As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    GetFileNameWithoutExtension = fso.GetBaseName(filePath)
End Function

