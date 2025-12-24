Attribute VB_Name = "Core5_CSV_Data"
Option Explicit

Public comboMapping As Object ' Dictionary: header -> array of ComboBox controls
Private CSV_FILE As String
Private AutoCompleteList As Collection

' ------------------ SETUP CSV PATH ------------------ '
Private Sub InitCSVPath()
    Dim swApp As Object
    Set swApp = Application.SldWorks
    
    Dim macroPath As String
    macroPath = swApp.GetCurrentMacroPathFolder
    
    CSV_FILE = macroPath & "\Property Data.csv"
End Sub

' ------------------ MAIN ENTRY ------------------ '
Sub InitPropertyData()
    InitCSVPath
    BuildComboMapping
    EnsureCSVExists
    LoadCombosFromCSV
End Sub

' ------------------ BUILD COMBOBOX MAPPING ------------------ '
Private Sub BuildComboMapping()
    Set comboMapping = CreateObject("Scripting.Dictionary")
    
    ' Map headers to arrays of controls (use arrays even for single controls)
    comboMapping.Add "Brand", Array(frmUser.brandCmb)
    comboMapping.Add "Sink", Array(frmUser.Qtz_sink)
    comboMapping.Add "Quartz", Array(frmUser.QtzColor, frmUser.qtz1Cmb, frmUser.qtz2Cmb)
    comboMapping.Add "Faucet", Array(frmUser.Qtz_faucet)
    comboMapping.Add "Fabric", Array(frmUser.Fab_used, frmUser.fab1Cmb, frmUser.fab2Cmb)
    comboMapping.Add "HPL/TFL Finishing", Array(frmUser.fn1Cmb, frmUser.fn2Cmb)
    comboMapping.Add "Metal Finishing", Array(frmUser.mtl1Cmb, frmUser.mtl2Cmb)
    comboMapping.Add "Finish Legend", Array(frmUser.fnLegendCmb)
End Sub

' ------------------ ENSURE CSV EXISTS ------------------ '
Private Sub EnsureCSVExists()
    Dim fso As Object, f As Object, headers As String, key As Variant
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FileExists(CSV_FILE) Then
        headers = ""
        For Each key In comboMapping.Keys
            headers = headers & key & ","
        Next key
        headers = Left(headers, Len(headers) - 1)
        
        Set f = fso.CreateTextFile(CSV_FILE, True)
        f.WriteLine headers
        f.Close
    End If
End Sub

' ------------------ LOAD COMBOS FROM CSV ------------------ '
Private Sub LoadCombosFromCSV()
    Dim fso As Object, ts As Object
    Dim lines As Variant, headers As Variant
    Dim i As Long, j As Long
    Dim headerDict As Object
    Dim valuesDict As Object
    Dim cols As Variant
    Dim key As Variant
    Dim ctrlArray As Variant
    Dim k As Long
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(CSV_FILE) Then Exit Sub
    
    Set ts = fso.OpenTextFile(CSV_FILE, 1, False, -2)
    If ts.AtEndOfStream Then Exit Sub
    lines = Split(ts.ReadAll, vbCrLf)
    ts.Close
    
    If UBound(lines) < 1 Then Exit Sub
    
    headers = Split(lines(0), ",")
    
    ' Build header dictionary: name -> column index
    Set headerDict = CreateObject("Scripting.Dictionary")
    For j = LBound(headers) To UBound(headers)
        headerDict(headers(j)) = j
    Next j
    
    ' Debug print headers to Immediate Window
    PrintHeadersToImmediate headerDict
    
    ' Clear old items in all combos
    For Each key In comboMapping.Keys
        ctrlArray = comboMapping(key)
        For k = LBound(ctrlArray) To UBound(ctrlArray)
            ctrlArray(k).Clear
        Next k
    Next key
    
    ' Load unique values into each combo box control in the arrays
    For Each key In comboMapping.Keys
        If headerDict.exists(key) Then
            j = headerDict(key)
            Set valuesDict = CreateObject("Scripting.Dictionary")
            
            For i = 1 To UBound(lines)
                If Trim(lines(i)) <> "" Then
                    cols = Split(lines(i), ",")
                    If UBound(cols) >= j Then
                        If Len(cols(j)) > 0 Then
                            If Not valuesDict.exists(cols(j)) Then
                                valuesDict.Add cols(j), 1
                                
                                ' Add item to all combos mapped to this header
                                ctrlArray = comboMapping(key)
                                For k = LBound(ctrlArray) To UBound(ctrlArray)
                                    ctrlArray(k).AddItem cols(j)
                                Next k
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    Next key
End Sub

' ------------------ OPEN CSV MANUALLY ------------------ '
Public Sub EditCSVData()
    InitCSVPath ' Ensure CSV_FILE path is set
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If fso.FileExists(CSV_FILE) Then
        ' Open the CSV file using the default associated application (usually Excel)
        shell "cmd /c start """" """ & CSV_FILE & """", vbNormalFocus
    Else
        MsgBox "CSV file not found at: " & CSV_FILE, vbExclamation, "File Not Found"
    End If
End Sub

' ---------------- UTILITY: ADD UNIQUE VALUE ----------------
Public Sub SafeAdd(col As Collection, val As String)
    On Error Resume Next
    If Len(val) > 0 Then col.Add val, val
    On Error GoTo 0
End Sub

' ---------------- UTILITY: POPULATE COMBOBOX ----------------
Public Sub PopulateCombo(cmb As MSForms.ComboBox, col As Collection)
    Dim item As Variant
    cmb.Clear
    For Each item In col
        cmb.AddItem item
    Next item
    cmb.Style = fmStyleDropDownCombo ' Editable dropdown
End Sub

' ---------------- HOOK COMBO EVENTS ----------------
Public Sub HookComboEvents()
    Dim key As Variant
    Dim evt As clsComboEvents
    Dim ctrl As Variant
    
    ' Make sure the global collection exists
    Set comboEvents = New Collection
    
    ' Loop through each header in the mapping
    For Each key In comboMapping.Keys
        ' Loop through each ComboBox linked to this header
        For Each ctrl In comboMapping(key)
            If Not ctrl Is Nothing Then
                Set evt = New clsComboEvents
                evt.Init ctrl, CStr(key)
                comboEvents.Add evt
            End If
        Next ctrl
    Next key
    
    Debug.Print "Hooked " & comboEvents.count & " ComboBoxes."
End Sub

'------------------------- AUTO COMPLETE HELPER -------------------------'
Public Sub InitAutoComplete()
    Dim ac As clsComboAutoComplete
    
    Set AutoCompleteList = New Collection
    
    ' Example: Project/Brand combo
    Set ac = New clsComboAutoComplete
    ac.Init frmUser.brandCmb
    AutoCompleteList.Add ac
    
    ' Example: Finish combos
    Set ac = New clsComboAutoComplete
    ac.Init frmUser.fn1Cmb
    AutoCompleteList.Add ac
    
    Set ac = New clsComboAutoComplete
    ac.Init frmUser.fn2Cmb
    AutoCompleteList.Add ac
    
    ' Example: Materials
    Set ac = New clsComboAutoComplete
    ac.Init frmUser.mtl1Cmb
    AutoCompleteList.Add ac
    
    Set ac = New clsComboAutoComplete
    ac.Init frmUser.mtl2Cmb
    AutoCompleteList.Add ac
    
    ' Example: Quartz
    Set ac = New clsComboAutoComplete
    ac.Init frmUser.qtz1Cmb
    AutoCompleteList.Add ac
    
    Set ac = New clsComboAutoComplete
    ac.Init frmUser.qtz2Cmb
    AutoCompleteList.Add ac
    
    ' Example: Fabrication
    Set ac = New clsComboAutoComplete
    ac.Init frmUser.fab1Cmb
    AutoCompleteList.Add ac
    
    Set ac = New clsComboAutoComplete
    ac.Init frmUser.fab2Cmb
    AutoCompleteList.Add ac
End Sub

' ------------------ DEBUG: PRINT HEADERS ------------------ '
Private Sub PrintHeadersToImmediate(headerDict As Object)
    Dim key As Variant
    Debug.Print "---- CSV Headers ----"
    For Each key In headerDict.Keys
        Debug.Print "Header: " & key & " | Column Index: " & headerDict(key)
    Next key
    Debug.Print "---------------------"
End Sub

