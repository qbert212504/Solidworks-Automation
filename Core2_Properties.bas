Attribute VB_Name = "Core2_Properties"
Option Explicit

' ------------------ LOAD PROPERTIES INTO USERFORM ------------------ '
Public Sub LoadCustomProperties()
    Debug.Print "LoadCustomProperties() is running..."

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swCustPrpMgr As SldWorks.CustomPropertyManager
    Dim partTitle As String
    Dim extractedRev As String
    Dim finishedValue As String
    Dim extractedData As Variant
    Dim RawCode As String
    Dim bRet As Boolean
    Dim vNameArr As Variant
    Dim vName As Variant
    Dim existingPRev As String
    
    ' Get active SOLIDWORKS model
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then Exit Sub

    ' Get Custom Property Manager
    Set swCustPrpMgr = swModel.Extension.CustomPropertyManager("")

    ' Extract Revision from Part Name
    partTitle = swModel.GetTitle
    extractedRev = ExtractRevisionFromPartName(partTitle)
    Debug.Print ("Rev: " & extractedRev)
    
    ' Only update P-Rev if extractedRev is not empty
    If extractedRev <> "" Then
        ' Ensure "P-Rev" property exists
        vNameArr = swCustPrpMgr.GetNames
        If Not IsEmpty(vNameArr) Then
            For Each vName In vNameArr
                If vName = "P-Rev" Then
                    swCustPrpMgr.Set "P-Rev", extractedRev
                    GoTo SkipAdd
                End If
            Next vName
        End If

        ' Add "P-Rev" if not found
        bRet = swCustPrpMgr.Add3("P-Rev", swCustomInfoText, extractedRev, swCustomPropertyDeleteAndAdd)
    Else
        ' If extractedRev is empty, get existing P-Rev value (if any)
        existingPRev = GetProperty(swCustPrpMgr, "P-Rev")
        extractedRev = existingPRev ' Use existing value for display
    End If
    
SkipAdd:
    ' Get Finished property and extract Finish Code & Surface Note
    finishedValue = GetProperty(swCustPrpMgr, "Finished")
    extractedData = ExtractFinishProperties(finishedValue)

    ' Get Raw Code
    RawCode = GetProperty(swCustPrpMgr, "Raw Code")

    ' Store extracted values
    If extractedData(0) <> "" Then swCustPrpMgr.Set "Finish Code", extractedData(0)
    If extractedData(1) <> "" Then swCustPrpMgr.Set "Surface Note", extractedData(1)

    ' ------------------ UPDATE USERFORM CONTROLS ------------------ '
    With frmUser
        ' Text fields
        .revtxt.value = extractedRev
        .destxt.value = GetProperty(swCustPrpMgr, "Description")
        .prjtxt.value = GetProperty(swCustPrpMgr, "Project")
        .wtxt.value = GetProperty(swCustPrpMgr, "Total Bounding Box Width")
        .dtxt.value = GetProperty(swCustPrpMgr, "Total Bounding Box Length")
        .htxt.value = GetProperty(swCustPrpMgr, "Total Bounding Box Thickness")
        .colortxt.value = finishedValue
        .coretxt.value = GetProperty(swCustPrpMgr, "Material Note")
        .edge1txt.value = GetProperty(swCustPrpMgr, "Edge Banding 1")
        .edge2txt.value = GetProperty(swCustPrpMgr, "Edge Banding 2")
        .fncodetxt.value = extractedData(0)
        .surfacetxt.value = extractedData(1)
        .OG_w.value = GetProperty(swCustPrpMgr, "OG-Width")
        .OG_d.value = GetProperty(swCustPrpMgr, "OG-Depth")
        .OG_H.value = GetProperty(swCustPrpMgr, "OG-Height")
        .fabsizetxt.value = GetProperty(swCustPrpMgr, "Fabric Size")
        .EE_note.value = GetProperty(swCustPrpMgr, "EE")
        .Fab_esti_txt.value = GetProperty(swCustPrpMgr, "Fabric Estimate")
        '.cost_txt.Value = GetProperty(swCustPrpMgr, "COSTING")

        ' Combo boxes
        .Qtz_material.value = GetProperty(swCustPrpMgr, "Qtz MATERIAL")
        .QtzColor.value = GetProperty(swCustPrpMgr, "Quarzt")
        .Qtz_sink.value = GetProperty(swCustPrpMgr, "Sink")
        .Qtz_faucet.value = GetProperty(swCustPrpMgr, "Faucet")
        .brandCmb.value = GetProperty(swCustPrpMgr, "Brand")
        .Fab_used.value = GetProperty(swCustPrpMgr, "Fabric Used")
        .fn1Cmb.value = GetProperty(swCustPrpMgr, "Finish 1")
        .fn2Cmb.value = GetProperty(swCustPrpMgr, "Finish 2")
        .mtl1Cmb.value = GetProperty(swCustPrpMgr, "Metal 1")
        .mtl2Cmb.value = GetProperty(swCustPrpMgr, "Metal 2")
        .qtz1Cmb.value = GetProperty(swCustPrpMgr, "Quartz 1")
        .qtz2Cmb.value = GetProperty(swCustPrpMgr, "Quartz 2")
        .fab1Cmb.value = GetProperty(swCustPrpMgr, "Fabric 1")
        .fab2Cmb.value = GetProperty(swCustPrpMgr, "Fabric 2")
        .fnLegendCmb.value = GetProperty(swCustPrpMgr, "Finish Legend")
        .FAB_List.value = GetProperty(swCustPrpMgr, "FAB List")
        
        ' Raw Code + Material
        .rawtxt.value = RawCode
        .materialtxt.value = .rawtxt.value & .fncodetxt.value
    End With

    Debug.Print "Custom properties loaded successfully."
End Sub

' ------------------ WRITE USERFORM DATA TO PROPERTIES ------------------ '
Public Sub UpdateCustomProperties()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swCustPrpMgr As SldWorks.CustomPropertyManager
    Dim properties As Object
    Dim extractedValues As Variant
    Dim key As Variant

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        MsgBox "No active document found.", vbExclamation, "Error"
        Exit Sub
    End If
    
    Set swCustPrpMgr = swModel.Extension.CustomPropertyManager("")

    ' Dictionary of properties
    Set properties = CreateObject("Scripting.Dictionary")
    
    With frmUser
        properties.Add "P-Rev", .revtxt.value
        properties.Add "Description", .destxt.value
        properties.Add "Brand", .brandCmb.value
        properties.Add "Project", .prjtxt.value
        properties.Add "Width", .wtxt.value
        properties.Add "Depth", .dtxt.value
        properties.Add "Height", .htxt.value
        properties.Add "Finished", .colortxt.value
        properties.Add "Material Note", .coretxt.value
        properties.Add "Edge Banding 1", .edge1txt.value
        properties.Add "Edge Banding 2", .edge2txt.value
        properties.Add "OG-Width", .OG_w.value
        properties.Add "OG-Depth", .OG_d.value
        properties.Add "OG-Height", .OG_H.value
        properties.Add "Qtz MATERIAL", .Qtz_material.value
        properties.Add "Quarzt", .QtzColor.value
        properties.Add "Sink", .Qtz_sink.value
        properties.Add "Faucet", .Qtz_faucet.value
        properties.Add "Fabric Used", .Fab_used.value
        properties.Add "Fabric Size", .fabsizetxt.value
        properties.Add "Fabric Estimate", .Fab_esti_txt.value
        properties.Add "EE", .EE_note.value
        'properties.Add "COSTING", .cost_txt.Value

        properties.Add "Finish 1", .fn1Cmb.value
        properties.Add "Finish 2", .fn2Cmb.value
        properties.Add "Metal 1", .mtl1Cmb.value
        properties.Add "Metal 2", .mtl2Cmb.value
        properties.Add "Quartz 1", .qtz1Cmb.value
        properties.Add "Quartz 2", .qtz2Cmb.value
        properties.Add "Fabric 1", .fab1Cmb.value
        properties.Add "Fabric 2", .fab2Cmb.value
        properties.Add "Finish Legend", .fnLegendCmb.value
        properties.Add "FAB List", .FAB_List.value

        ' Extract Finish Code & Surface Note
        extractedValues = ExtractFinishProperties(.colortxt.value)
        properties.Add "Finish Code", extractedValues(0)
        properties.Add "Surface Note", extractedValues(1)
        .fncodetxt.value = extractedValues(0)

        ' Raw Code
        properties.Add "Raw Code", .rawtxt.value

        ' Material (Raw + Finish Code)
        .materialtxt.value = .rawtxt.value & .fncodetxt.value
        properties.Add "Raw Material", .materialtxt.value
    End With

    ' Write properties
    For Each key In properties.Keys
        AddOrUpdateProperty swCustPrpMgr, CStr(key), properties(key)
    Next key
    
    ' Refresh form after writing
    LoadCustomProperties
End Sub

' ------------------ LOADING CONFIGS ------------------ '
Public Sub LoadConfigurationsToForm(frm As Object)
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim vConfigNames As Variant
    Dim i As Integer
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If Not swModel Is Nothing Then
        vConfigNames = swModel.GetConfigurationNames
        
        frm.cmbConfigs.Clear
        For i = 0 To UBound(vConfigNames)
            frm.cmbConfigs.AddItem vConfigNames(i)
        Next i
        
        ' Preselect active config
        frm.cmbConfigs.value = swModel.GetActiveConfiguration.name
    End If
End Sub

' ------------------ EMBEDDING CONFIGS ------------------ '
Public Sub OverrideConfigs(swModel As SldWorks.ModelDoc2, frm As Object)
    If swModel Is Nothing Then
        MsgBox "No active document found.", vbExclamation, "Error"
        Exit Sub
    End If
    
    Dim vConfigs As Variant
    vConfigs = swModel.GetConfigurationNames
    
    Dim i As Integer
    For i = 0 To UBound(vConfigs)
        Dim swCustPrpMgr As SldWorks.CustomPropertyManager
        Set swCustPrpMgr = swModel.Extension.CustomPropertyManager(vConfigs(i))
        
        ' Define properties and values
        Dim properties As Object
        Set properties = CreateObject("Scripting.Dictionary")
        
        properties.Add "P-Rev", frm.revtxt.value
        properties.Add "Description", frm.destxt.value
        properties.Add "Brand", frm.brandCmb.value
        properties.Add "Project", frm.prjtxt.value
        properties.Add "Width", frm.wtxt.value
        properties.Add "Depth", frm.dtxt.value
        properties.Add "Height", frm.htxt.value
        properties.Add "Finished", frm.colortxt.value
        properties.Add "Material Note", frm.coretxt.value
        properties.Add "Edge Banding 1", frm.edge1txt.value
        properties.Add "Edge Banding 2", frm.edge2txt.value
        properties.Add "OG-Width", frm.OG_w.value
        properties.Add "OG-Depth", frm.OG_d.value
        properties.Add "OG-Height", frm.OG_H.value
        properties.Add "Qtz MATERIAL", frm.Qtz_material.value
        properties.Add "Quarzt", frm.QtzColor.value
        properties.Add "Sink", frm.Qtz_sink.value
        properties.Add "Faucet", frm.Qtz_faucet.value
        properties.Add "Fabric Used", frm.Fab_used.value
        properties.Add "Fabric Size", frm.fabsizetxt.value
        properties.Add "Fabric Estimate", frm.Fab_esti_txt.value
        properties.Add "EE", frm.EE_note.value
        'properties.Add "COSTING", frm.cost_txt.Value
        
        properties.Add "Finish 1", frm.fn1Cmb.value
        properties.Add "Finish 2", frm.fn2Cmb.value
        properties.Add "Metal 1", frm.mtl1Cmb.value
        properties.Add "Metal 2", frm.mtl2Cmb.value
        properties.Add "Quartz 1", frm.qtz1Cmb.value
        properties.Add "Quartz 2", frm.qtz2Cmb.value
        properties.Add "Fabric 1", frm.fab1Cmb.value
        properties.Add "Fabric 2", frm.fab2Cmb.value
        properties.Add "Finish Legend", frm.fnLegendCmb.value
        properties.Add "FAB List", frm.FAB_List.value
        
        ' Extract Finish Code & Surface Note
        Dim extractedValues As Variant
        extractedValues = ExtractFinishProperties(frm.colortxt.value)
        properties.Add "Finish Code", extractedValues(0)
        properties.Add "Surface Note", extractedValues(1)
        frm.fncodetxt.value = extractedValues(0)
        
        ' Store Raw Code from rawtxt
        properties.Add "Raw Code", frm.rawtxt.value
        
        ' Create materialtxt (concatenation of rawtxt and fncodetxt without space)
        frm.materialtxt.value = frm.rawtxt.value & frm.fncodetxt.value
        properties.Add "Raw Material", frm.materialtxt.value

        ' Iterate through dictionary and update
        Dim key As Variant
        For Each key In properties.Keys
            Call AddOrUpdateProperty(swCustPrpMgr, CStr(key), properties(key))
        Next key
    Next i
    
    MsgBox "Properties updated for all configurations.", vbInformation
    Call LoadCustomProperties
End Sub

' ------------------------------------------------------------
' ClearCustomProperties.bas
' Description: Clears all custom properties from the active
'              SolidWorks part or assembly document.
Sub ClearCustomProperties()

    Dim swApp As SldWorks.SldWorks
    Dim swModel As ModelDoc2
    Dim swCustPrpMgr As CustomPropertyManager
    Dim vPropNames As Variant
    Dim vPropTypes As Variant
    Dim vPropValues As Variant
    Dim i As Integer
    Dim response As VbMsgBoxResult

    ' Get SolidWorks application object
    Set swApp = Application.SldWorks
    If swApp Is Nothing Then
        MsgBox "SolidWorks is not running.", vbCritical
        Exit Sub
    End If

    ' Get the active document
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "Please open a part or assembly document.", vbExclamation
        Exit Sub
    End If

    ' Confirm user action
    response = MsgBox("Are you sure you want to clear ALL custom properties?" & vbCrLf & _
                      "This action cannot be undone.", vbYesNo + vbExclamation, "Clear Custom Properties")
    If response = vbNo Then Exit Sub

    ' Get custom property manager for the active configuration
    Set swCustPrpMgr = swModel.Extension.CustomPropertyManager("")

    ' Get all property names
    swCustPrpMgr.GetAll vPropNames, vPropTypes, vPropValues

    ' Exit if no properties exist
    If IsEmpty(vPropNames) Then
        MsgBox "No custom properties found.", vbInformation
        Exit Sub
    End If

    ' Loop through and delete each property
    For i = 0 To UBound(vPropNames)
        swCustPrpMgr.Delete vPropNames(i)
    Next i

    MsgBox "All custom properties have been cleared.", vbInformation

End Sub



