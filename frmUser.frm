VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmUser 
   ClientHeight    =   7410
   ClientLeft      =   105
   ClientTop       =   450
   ClientWidth     =   19755
   OleObjectBlob   =   "frmUser.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private comboEvents As Collection
Private macroMap As Object

Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim isUpdating As Boolean ' Prevents infinite loops
Public myPart As ModelDoc2

Private Sub UserForm_Click()
    cmdList.ListIndex = -1
End Sub

Private Sub UserForm_Initialize()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        Me.Caption = "No active document found."
        prpFrame.Enabled = False
        convFrm.Enabled = False
    Else
        Dim swConfig As SldWorks.Configuration
        Dim cfgName As String
        
        ' Get active configuration (if available)
        On Error Resume Next
        Set swConfig = swModel.GetActiveConfiguration
        If Not swConfig Is Nothing Then
            cfgName = " [" & swConfig.name & "]"
        Else
            cfgName = ""
        End If
        On Error GoTo 0
        
        ' Update form caption with document title + config name
        Select Case swModel.GetType
            Case swDocumentTypes_e.swDocPART
                Me.Caption = "Active Part: " & swModel.GetTitle & cfgName
                InitPropertyData
                lstMacrosInit
                'cmbMacrosInit
                cmbConfigBoxInit
                prpFrame.Enabled = True
                convFrm.Enabled = True
                Call TransferConfigToCustom
                Call LoadConfigurationsToForm(Me)
                Call LoadCustomProperties
            Case swDocumentTypes_e.swDocASSEMBLY
                Me.Caption = "Active Assembly: " & swModel.GetTitle & cfgName
                InitPropertyData
                lstMacrosInit
                'cmbMacrosInit
                cmbConfigBoxInit
                prpFrame.Enabled = True
                convFrm.Enabled = True
                Call TransferConfigToCustom
                Call LoadConfigurationsToForm(Me)
                Call LoadCustomProperties
            Case swDocumentTypes_e.swDocDRAWING
                Me.Caption = "Active Drawing: " & swModel.GetTitle
                'cmbMacrosInit
                lstMacrosInit
                prpFrame.Enabled = False
                convFrm.Enabled = True
            Case Else
                Me.Caption = "Active Document: Unknown type"
                prpFrame.Enabled = False
                convFrm.Enabled = False
        End Select
    End If
    

    frmUser.FAB_List.List = Array("FAB01", "FAB02", "FAB03")
    Me.EE_note.value = "EE = Eased and Polished Edge (nom. 1/16"" Radius)"

End Sub

Private Sub lstMacrosInit()
    With cmdList
        .AddItem "Parent Folder"
        .AddItem "Visible Parts"
        .AddItem "Revision Table"
        .AddItem "Dis/Model Data"
        .AddItem "Export DXF"
        .AddItem "Reload Sheet"
        .AddItem "Rename Sheets"
        .AddItem "Rename DXF"
        .AddItem "Save PDF"
        .AddItem "Clean Drawing"
        .AddItem "Remove Boundingbox"
    End With
    
    SortListBox cmdList
End Sub

Private Sub SortListBox(lst As MSForms.ListBox)
    Dim i As Long, j As Long
    Dim temp As String
    
    For i = 0 To lst.ListCount - 2
        For j = i + 1 To lst.ListCount - 1
            If lst.List(i) > lst.List(j) Then
                temp = lst.List(i)
                lst.List(i) = lst.List(j)
                lst.List(j) = temp
            End If
        Next j
    Next i
End Sub

Private Sub cmdList_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If cmdList.ListIndex = -1 Then Exit Sub
    
    Select Case cmdList.value
        Case "Parent Folder": Call OpenParentFolder
        Case "Visible Parts": Call UnhideAllComponents
        Case "Revision Table": Call LaunchRevisionForm
        Case "Dis/Model Data": Call DisableSaveModelData
        Case "Export DXF": Call ExportDXF
        Case "Reload Sheet": Call ReloadSheetFormat
        Case "Rename Sheets": Call MainRenameSheets
        Case "Rename DXF": Call RenameDXF_Form
        Case "Save PDF": Call SaveAsPDF
        Case "Clean Drawing": Call CleanDrawing
        Case "Remove Boundingbox": Call RemoveBoundingBoxesFromSelected
    End Select
End Sub

Private Sub cmbConfigBoxInit()
    Dim vConfigNames As Variant
    Dim i As Integer
    
    If swModel Is Nothing Then Exit Sub
    
    ' Get all configuration names
    vConfigNames = swModel.GetConfigurationNames
    
    ' Populate combo
    Me.cmbConfigs.Clear
    For i = LBound(vConfigNames) To UBound(vConfigNames)
        Me.cmbConfigs.AddItem vConfigNames(i)
    Next
    
    ' Select active configuration
    Me.cmbConfigs.value = swModel.ConfigurationManager.ActiveConfiguration.name
    
    ' If only one config exists ? disable dropdown arrow
    If UBound(vConfigNames) = LBound(vConfigNames) Then
        Me.cmbConfigs.Enabled = False    ' disables whole box (greyed out)
        ' OR alternative if you want text enabled but no dropdown:
        ' Me.cmbConfigs.Style = fmStyleDropDownCombo
        ' Me.cmbConfigs.MatchRequired = False
    Else
        Me.cmbConfigs.Enabled = True
        Me.cmbConfigs.Style = fmStyleDropDownList
    End If
End Sub

Private Sub btnRefresh_Click()
    Call UpdateCustomProperties
    Call LoadCustomProperties
End Sub

Private Sub clearBtn_Click()
    Call ClearCustomProperties
    Call LoadCustomProperties
End Sub

Private Sub syncBtn_Click()
    Call TransferConfigToCustom
    Call LoadCustomProperties
End Sub

Public Sub writeBtn_Click()
    Call UpdateCustomProperties
    Call TransferCustomToConfig
    'MsgBox "Writing Properties Successfully!", vbOKOnly, "Property Writer"
End Sub

Private Sub bdgBoxBtn_Click()
    Call RunBoundingBoxTool
    Call UserForm_Initialize
End Sub

Private Sub BtnRemoveBndBox_Click()
    Call RemoveBoundingBoxesFromSelected
End Sub

Private Sub cancelBtn_Click()
    Unload Me
End Sub

Private Sub intxt_Change()
    If isUpdating Or Not IsNumeric(intxt.value) Then Exit Sub
    isUpdating = True
    UpdateValues "inch", CDbl(intxt.value)
    isUpdating = False
End Sub

Private Sub mmtxt_Change()
    If isUpdating Or Not IsNumeric(mmtxt.value) Then Exit Sub
    isUpdating = True
    UpdateValues "mm", CDbl(mmtxt.value)
    isUpdating = False
End Sub

Private Sub cmtxt_Change()
    If isUpdating Or Not IsNumeric(cmtxt.value) Then Exit Sub
    isUpdating = True
    UpdateValues "cm", CDbl(cmtxt.value)
    isUpdating = False
End Sub

Private Sub mtxt_Change()
    If isUpdating Or Not IsNumeric(mtxt.value) Then Exit Sub
    isUpdating = True
    UpdateValues "m", CDbl(mtxt.value)
    isUpdating = False
End Sub

Private Sub UpdateValues(ByVal unit As String, ByVal value As Double)
    Select Case unit
        Case "inch"
            mmtxt.value = Format(value * 25.4, "0.000")
            cmtxt.value = Format(value * 2.54, "0.000")
            mtxt.value = Format(value * 0.0254, "0.000")
        Case "mm"
            intxt.value = Format(value / 25.4, "0.000")
            cmtxt.value = Format(value / 10, "0.000")
            mtxt.value = Format(value / 1000, "0.000")
        Case "cm"
            intxt.value = Format(value / 2.54, "0.000")
            mmtxt.value = Format(value * 10, "0.000")
            mtxt.value = Format(value / 100, "0.000")
        Case "m"
            intxt.value = Format(value * 39.3701, "0.000")
            mmtxt.value = Format(value * 1000, "0.000")
            cmtxt.value = Format(value * 100, "0.000")
    End Select
End Sub

Private Sub edge1txt_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If IsNumeric(htxt.value) Then
        edge1txt.value = GetFormattedEdgeText(CDbl(htxt.value), surfacetxt.value, 2#)
    Else
        MsgBox "Invalid height value in htxt", vbExclamation
    End If
End Sub

Private Sub edge2txt_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If IsNumeric(htxt.value) Then
        edge2txt.value = GetFormattedEdgeText(CDbl(htxt.value), surfacetxt.value, 0.5)
    Else
        MsgBox "Invalid height value in htxt", vbExclamation
    End If
End Sub

Private Sub edgeBtn_Click()
    If IsNumeric(htxt.value) Then
        edge1txt.value = GetFormattedEdgeText(CDbl(htxt.value), surfacetxt.value, 2#)
        edge2txt.value = GetFormattedEdgeText(CDbl(htxt.value), surfacetxt.value, 0.5)
    Else
        MsgBox "Invalid height value in htxt", vbExclamation
    End If
End Sub

Private Sub sizeOpt1_Click()
    ' 48" selected
    fabsizetxt.value = "(For size 48"" WIDTH)"
End Sub

Private Sub sizeOpt2_Click()
    ' 58" selected
    fabsizetxt.value = "(For size 58"" WIDTH)"
End Sub

Private Sub editCSVBtn_Click()
    EditCSVData
End Sub

Private Sub fablen_txt_AfterUpdate()
    Dim inputValue As Double
    Dim a As Double
    Dim B As Double
    
    On Error GoTo ErrorHandler

    ' Get the input from fablen_txt
    inputValue = CDbl(Trim(fablen_txt.Text))

    ' Step 1: Calculate A
    a = ((inputValue + 6) / 36) + 0.125

    ' Step 2: Round A to the nearest 0.125 (1/8th)
    B = RoundToNearestIncrement(a, 0.125)

    ' Output to fab_esti_txt
    Fab_esti_txt.Text = Format(B, "0.000") ' Format to 3 decimal places if needed

    Exit Sub

ErrorHandler:
    'MsgBox "Please enter a valid number in Fabric Length.", vbExclamation
    Fab_esti_txt.Text = ""
End Sub

Private Function RoundToNearestIncrement(value As Double, increment As Double) As Double
    RoundToNearestIncrement = Round(value / increment, 0) * increment
End Function

Private Sub cmbConfigs_Change()
    Dim swConfig As SldWorks.Configuration
    
    If Not swModel Is Nothing Then
        Set swConfig = swModel.GetConfigurationByName(Me.cmbConfigs.value)
        If Not swConfig Is Nothing Then
            swModel.ShowConfiguration2 swConfig.name
            Me.Caption = "Active " & IIf(swModel.GetType = swDocASSEMBLY, "Assembly: ", "Part: ") & swModel.GetTitle & " [" & swConfig.name & "]"
            
            ' Reload properties for this config
            Call TransferConfigToCustom
            Call LoadCustomProperties
        End If
    End If
End Sub

Private Sub overrideBtn_Click()
    Call OverrideConfigs(swModel, Me)
End Sub

Private Sub btnQuickPart_Click()
    Me.Hide                       ' Hide main form
    frmQuickPart.Show vbModeless  ' Show sub-form
End Sub

'Private Sub btnSyncProps_Click()
'    PropertySynchronization
'End Sub
'
'Private Sub btnEditProps_Click()
'    ExportComponentPartNumbersToExcel
'End Sub
'
'Private Sub btnImportProps_Click()
'    ImportPropertiesFromExcel
'End Sub

Private Sub OptEditProps_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    ExportComponentPartNumbersToExcel
End Sub

Private Sub OptImpProps_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    ImportPropertiesFromExcel
End Sub

Private Sub OptSyncProps_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    PropertySynchronization
End Sub

Private Sub colortxt_Change()
    On Error Resume Next
    ' Convert all input in the textbox to uppercase
    If colortxt.Text <> UCase(colortxt.Text) Then
        colortxt.Text = UCase(colortxt.Text)
        ' Restore cursor position at the end of text after modification
        colortxt.SelStart = Len(colortxt.Text)
    End If
    Call btnRefresh_Click
End Sub

