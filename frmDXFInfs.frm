VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDXFInfs 
   Caption         =   "Rename DXF"
   ClientHeight    =   4905
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4425
   OleObjectBlob   =   "frmDXFInfs.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmDXFInfs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public fileCount As Integer
Sub LoadDXFFilesIntoListBox()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim docPath As String
    Dim dxfFolderPath As String
    Dim fileName As String

    
    ' Get SolidWorks application
    Set swApp = Application.SldWorks
    
    ' Get active document
    Set swModel = swApp.ActiveDoc
    
    ' Check if a document is open
    If swModel Is Nothing Then
        MsgBox "No active document. Please open a SolidWorks file first.", vbExclamation
        Exit Sub
    End If
    
    ' Get the path of the active document
    docPath = swModel.GetPathName
    
    ' Check if document has been saved
    If docPath = "" Then
        MsgBox "Please save the document first.", vbExclamation
        Exit Sub
    End If
    
    ' Extract folder path and create DXF subfolder path
    dxfFolderPath = Left(docPath, InStrRev(docPath, "\")) & "DXF\"
    
    ' Check if DXF folder exists
    If Dir(dxfFolderPath, vbDirectory) = "" Then
        MsgBox "DXF folder not found at: " & dxfFolderPath, vbExclamation
        Exit Sub
    End If
    
    ' Clear the listbox
    ListBox1.Clear
    
    ' Get first DXF file
    fileName = Dir(dxfFolderPath & "*.DXF")
    
    ' Loop through all DXF files
    fileCount = 0
    Do While fileName <> ""
        ListBox1.AddItem fileName
        fileCount = fileCount + 1
        fileName = Dir()
    Loop
    
    ' Show result
    If fileCount = 0 Then
        MsgBox "No DXF files found in the DXF folder.", vbInformation
    Else
        'MsgBox fileCount & " DXF file(s) loaded.", vbInformation
    End If
End Sub


Private Sub CommandButton1_Click()
    Unload Me
End Sub

' Initialize UserForm - call this in UserForm_Initialize event
Sub UserForm_Initialize()
    LoadDXFFilesIntoListBox
    With Label1
        .Caption = "FILE NAME " & "(" & fileCount & ")"
        .AutoSize = True
    End With
End Sub


' Get selected DXF file with full path
Function GetSelectedDXFPath() As String
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim docPath As String
    Dim dxfFolderPath As String
    Dim selectedFile As String
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        GetSelectedDXFPath = ""
        Exit Function
    End If
    
    docPath = swModel.GetPathName
    If docPath = "" Then
        GetSelectedDXFPath = ""
        Exit Function
    End If
    
    dxfFolderPath = Left(docPath, InStrRev(docPath, "\")) & "DXF\"
    
    ' Check if something is selected
    If ListBox1.ListIndex <> -1 Then
        selectedFile = ListBox1.List(ListBox1.ListIndex)
        GetSelectedDXFPath = dxfFolderPath & selectedFile
    Else
        GetSelectedDXFPath = ""
    End If
End Function


' Example: Open selected DXF file in SolidWorks
Sub OpenSelectedDXF()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim dxfPath As String
    Dim errors As Long
    Dim warnings As Long
    
    Set swApp = Application.SldWorks
    
    ' Get selected DXF path
    dxfPath = GetSelectedDXFPath()
    
    If dxfPath = "" Then
        MsgBox "Please select a DXF file first.", vbExclamation
        Exit Sub
    End If
    
    ' Open the DXF file
    Set swModel = swApp.OpenDoc6(dxfPath, swDocDRAWING, swOpenDocOptions_Silent, "", errors, warnings)
    
    If swModel Is Nothing Then
        MsgBox "Failed to open DXF file.", vbCritical
    Else
        MsgBox "DXF file opened successfully!", vbInformation
    End If
End Sub

' Refresh the list (useful if files are added/removed)
Sub RefreshDXFList()
    LoadDXFFilesIntoListBox
End Sub

Private Sub txtNewDigits_AfterUpdate()
    RenameDXFFiles
    LoadDXFFilesIntoListBox
End Sub

' Alternative: TextBox Change Event (triggers as user types)

' Private Sub txtNewDigits_Change()
'     If Len(txtNewDigits.Text) = 3 Then
'         RenameDXFFiles
'     End If
' End Sub


Sub RenameDXFFiles()
    Dim folderPath As String
    Dim dxfFolderPath As String
    Dim oldDigits As String
    Dim newDigits As String
    Dim fileSystem As Object
    Dim folder As Object
    Dim file As Object
    Dim oldName As String
    Dim newName As String
    Dim renameCount As Integer
    
    ' Get the active model document
    Dim swApp As SldWorks.SldWorks
    Dim model As SldWorks.ModelDoc2
    Set swApp = Application.SldWorks
    Set model = swApp.ActiveDoc
    
    If model Is Nothing Then
        MsgBox "No active document found. Please open a part file and try again.", vbExclamation
        Exit Sub
    End If
    
    ' Get the current folder path of the active document
    folderPath = Left(model.GetPathName, InStrRev(model.GetPathName, "\") - 1)
    
    ' Define the path to the "DXF" folder within the current folder
    dxfFolderPath = folderPath & "\DXF"
    
    ' Check if the "DXF" folder exists
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    If Not fileSystem.FolderExists(dxfFolderPath) Then
        MsgBox "The 'DXF' folder does not exist in the current folder.", vbExclamation
        Exit Sub
    End If
    
    ' Get old digits from txtOldDigits textbox
    oldDigits = Trim(txtOldDigits.Text)
    
    ' Validate old digits
    If oldDigits = "" Then
        MsgBox "Please enter the old 3 digits in the 'Old Digits' textbox.", vbExclamation
        txtOldDigits.SetFocus
        Exit Sub
    End If
    
    If Len(oldDigits) <> 3 Or Not IsNumeric(oldDigits) Then
        MsgBox "Old digits must be exactly 3 numeric digits.", vbExclamation
        txtOldDigits.SetFocus
        Exit Sub
    End If
    
    ' Get new digits from txtNewDigits textbox
    newDigits = Trim(txtNewDigits.Text)
    
    ' Validate new digits
    If newDigits = "" Then
        Exit Sub
    End If
    
    If Len(newDigits) <> 3 Or Not IsNumeric(newDigits) Then
        MsgBox "Invalid input. Please enter exactly 3 digits.", vbExclamation
        txtNewDigits.SetFocus
        Exit Sub
    End If
    
    ' Check if old and new are the same
    If oldDigits = newDigits Then
        MsgBox "New digits are the same as old digits. No changes needed.", vbInformation
        Exit Sub
    End If
    
    ' Set the folder to the "DXF" folder
    Set folder = fileSystem.GetFolder(dxfFolderPath)
    
    ' Loop through each file in the "DXF" folder
    renameCount = 0
    For Each file In folder.Files
        oldName = file.name
        ' Find and replace the old digits with the new digits
        If InStr(oldName, "-" & oldDigits) > 0 Then
            newName = Replace(oldName, "-" & oldDigits, "-" & newDigits)
            Name dxfFolderPath & "\" & oldName As dxfFolderPath & "\" & newName
            renameCount = renameCount + 1
        End If
    Next file
    
    If renameCount > 0 Then
        MsgBox renameCount & " file(s) renamed successfully!", vbInformation
        ' Update txtOldDigits to the new value for next rename
        txtOldDigits.Text = newDigits
        txtNewDigits.Text = ""
    Else
        MsgBox "No files found with '-" & oldDigits & "' in the name.", vbInformation
    End If
End Sub
