Attribute VB_Name = "m_File_Ultis"
Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" ( _
    ByVal hwnd As LongPtr, ByVal lpOperation As String, ByVal lpFile As String, _
    ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Dim swApp As Object
Dim Drawing As Object
Dim sFileName As String
Dim sFolderPath As String

Sub OpenParentFolder()
    Set swApp = Application.SldWorks
    Set Drawing = swApp.ActiveDoc
    If Not Drawing Is Nothing Then
        sFileName = Drawing.GetPathName
        sFolderPath = Left(sFileName, InStrRev(sFileName, "\")) ' Removing the last backslash
        Debug.Print "File Name: " & sFileName
        Debug.Print "Folder Path: " & sFolderPath
        'MsgBox "Opening folder: " & sFolderPath
        ShellExecute 0, "open", sFolderPath, vbNullString, vbNullString, 1
    Else
        'MsgBox ("No document is currently open.")
    End If
End Sub






