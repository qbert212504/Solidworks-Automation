Attribute VB_Name = "m_RunTaskManager"
Sub RunTaskManager()
    Dim exePath As String
    Dim exeName As String
    Dim fullPath As String
    Dim retVal As Long
    
    ' Set the path and executable name
    exePath = "D:\00. PS Work\Task Manager\"
    exeName = "Task Manager.exe"
    fullPath = exePath & exeName
    
    ' Check if file exists
    If Dir(fullPath) = "" Then
        MsgBox "Task Manager.exe not found at: " & fullPath, vbCritical, "File Not Found"
        Exit Sub
    End If
    
    ' Run the executable
    ' Use Shell function to launch the program
    On Error GoTo ErrorHandler
    
    retVal = shell(Chr(34) & fullPath & Chr(34), vbNormalFocus)
    
    'MsgBox "Task Manager launched successfully!", vbInformation, "Success"
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error launching Task Manager: " & Err.Description, vbCritical, "Error"
End Sub
