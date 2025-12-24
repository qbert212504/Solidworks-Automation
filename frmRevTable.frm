VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmRevTable 
   Caption         =   "Revision Table"
   ClientHeight    =   2100
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8295.001
   OleObjectBlob   =   "frmRevTable.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmRevTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public dictTemplates As Object
Private Const REG_KEY As String = "HKEY_CURRENT_USER\Software\RevisionTableTool\"
Private Const REG_VALUE As String = "TemplateFolderPath"

Private Sub UserForm_Initialize()
    On Error GoTo ErrorHandler
    Me.optSLine.value = True
    Set dictTemplates = CreateObject("Scripting.Dictionary")

    ' Get folder path from registry or prompt user to select
    Dim folderPath As String
    folderPath = GetTemplateFolderPath()
    
    If folderPath = "" Then
        ' User cancelled - close form silently
        Me.Hide
        Exit Sub
    End If
    
    ' Populate templates automatically from folder
    Dim f As String
    f = Dir(folderPath & "*.sldrevtbt")
    
    If f = "" Then
        MsgBox "No template files (*.sldrevtbt) found in selected folder." & vbCrLf & _
               "Folder: " & folderPath, vbExclamation
        Me.Hide
        Exit Sub
    End If
    
    Do While f <> ""
        dictTemplates.Add f, folderPath & f
        cmbTemplate.AddItem f
        f = Dir
    Loop

    ' Default textbox values - only set if we got here successfully
    On Error Resume Next
    txtRev.value = "A"
    txtDesc.value = "RELEASE FOR PRODUCTION"
    txtDate.value = Format(Date, "m/d/yyyy")
    txtAppr.value = "MNP"
    On Error GoTo 0
    
    Exit Sub

ErrorHandler:
    ' Silently hide form on any error during initialization
    On Error Resume Next
    Me.Hide
End Sub

' =============================================
' Get template folder path from registry or prompt user
' =============================================
Private Function GetTemplateFolderPath() As String
    On Error GoTo ErrorHandler

    Dim folderPath As String
    Dim shell As Object
    Dim folder As Object
    Dim regKeyExists As Boolean
    
    Set shell = CreateObject("WScript.Shell")

    ' --- Try to read from registry safely ---
    On Error Resume Next
    folderPath = shell.RegRead(REG_KEY & REG_VALUE)
    If Err.Number <> 0 Then
        regKeyExists = False
        Err.Clear
    Else
        regKeyExists = True
    End If
    On Error GoTo ErrorHandler

    ' --- If not found or invalid, prompt user to select folder ---
    If regKeyExists = False Or folderPath = "" Or Dir(folderPath, vbDirectory) = "" Then
        Set folder = BrowseForFolder("Select Template Folder")

        If Not folder Is Nothing Then
            folderPath = folder.Self.path

            ' Ensure trailing backslash
            If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

            ' Save to registry for next use
            shell.RegWrite REG_KEY & REG_VALUE, folderPath, "REG_SZ"
            MsgBox "Template folder saved: " & folderPath, vbInformation
        Else
            ' User cancelled selection
            folderPath = ""
        End If
    Else
        ' Ensure trailing backslash
        If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    End If

    GetTemplateFolderPath = folderPath

Cleanup:
    Set shell = Nothing
    Set folder = Nothing
    Exit Function

ErrorHandler:
    GetTemplateFolderPath = ""
    Resume Cleanup
End Function

' =============================================
' Browse for folder dialog
' =============================================
Private Function BrowseForFolder(ByVal title As String) As Object
    On Error Resume Next
    
    Dim shellApp As Object
    Dim folder As Object
    
    Set shellApp = CreateObject("Shell.Application")
    Set folder = shellApp.BrowseForFolder(0, title, 0, "D:\00. PS Work\05. Templates\3.DWG\")
    
    Set BrowseForFolder = folder
    Set shellApp = Nothing
End Function

' =============================================
' Reset folder path (optional - for testing or changing folder)
' =============================================
Public Sub ResetFolderPath()
    On Error Resume Next
    Dim shell As Object
    Set shell = CreateObject("WScript.Shell")
    shell.RegDelete REG_KEY & REG_VALUE
    Set shell = Nothing
    MsgBox "Template folder path has been reset. You will be prompted to select a folder next time.", vbInformation
End Sub

Private Sub btnCreate1_Click()
    m_RevisionTable.RunRevisionProcess False
End Sub

Private Sub btnCreate2_Click()
    m_RevisionTable.RunRevisionProcess True
End Sub

' =============================================
' Get selected template path from dictionary
' =============================================
Public Function GetSelectedTemplatePath() As String
    Dim selName As String
    selName = cmbTemplate.value

    If dictTemplates.exists(selName) Then
        GetSelectedTemplatePath = dictTemplates(selName)
    Else
        MsgBox "Template not found in dictionary.", vbCritical
        GetSelectedTemplatePath = ""
    End If
End Function

Private Sub btnCancel_Click()
    Unload Me
End Sub

' =============================================
' TEST CODE - Add this as a new button or Sub to test
' =============================================
Public Sub TestBreaklineDetection()
    Dim longDescription As String
    Dim descriptions() As String
    Dim i As Integer
    Dim resultMsg As String
    
    ' Get text from description textbox
    longDescription = txtDesc.value
    
    ' Check if there's any text
    If Trim(longDescription) = "" Then
        MsgBox "Description textbox is empty!", vbExclamation
        Exit Sub
    End If
    
    ' Try different line break methods
    ' Method 1: vbCrLf (Windows standard)
    descriptions = Split(longDescription, vbCrLf)
    
    ' If only 1 element, try vbLf only
    If UBound(descriptions) = 0 Then
        descriptions = Split(longDescription, vbLf)
    End If
    
    ' If still only 1 element, try vbCr only
    If UBound(descriptions) = 0 Then
        descriptions = Split(longDescription, vbCr)
    End If
    
    ' Build result message
    resultMsg = "Found " & (UBound(descriptions) + 1) & " lines:" & vbCrLf & vbCrLf
    
    For i = 0 To UBound(descriptions)
        If Trim(descriptions(i)) <> "" Then ' Skip empty lines
            resultMsg = resultMsg & "Line " & (i + 1) & ": " & descriptions(i) & vbCrLf
        End If
    Next i
    
    ' Show result
    MsgBox resultMsg, vbInformation, "Breakline Detection Test"
    
    ' Also output to Immediate Window for debugging
    Debug.Print "=== BREAKLINE TEST ==="
    For i = 0 To UBound(descriptions)
        Debug.Print "Line " & i & ": [" & descriptions(i) & "]"
    Next i
    Debug.Print "======================"
End Sub

Private Sub btnTest_Click()
    TestBreaklineDetection
End Sub

Private Sub txtDate_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    txtDate.value = Format(Date, "m/d/yyyy")
End Sub

