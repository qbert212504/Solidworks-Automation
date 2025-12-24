Attribute VB_Name = "m_RenameDXF_OLD"
Sub RenameDXF()
    Dim folderPath As String
    Dim dxfFolderPath As String
    Dim oldDigits As String
    Dim newDigits As String
    Dim fileSystem As Object
    Dim folder As Object
    Dim file As Object
    Dim oldName As String
    Dim newName As String

    ' Get the active model document
    Dim swApp As SldWorks.SldWorks
    Dim model As SldWorks.ModelDoc2
    Set swApp = Application.SldWorks
    Set model = swApp.ActiveDoc

    If model Is Nothing Then
        MsgBox "No active document found. Please open a part file and try again."
        Exit Sub
    End If

    ' Get the current folder path of the active document
    folderPath = Left(model.GetPathName, InStrRev(model.GetPathName, "\") - 1)

    ' Define the path to the "DXF" folder within the current folder
    dxfFolderPath = folderPath & "\DXF"

    ' Check if the "DXF" folder exists
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    If Not fileSystem.FolderExists(dxfFolderPath) Then
        MsgBox "The 'DXF' folder does not exist in the current folder."
        Exit Sub
    End If

    ' Prompt the user to enter the old digits until valid input is received
    Do
        oldDigits = InputBox("Enter the old 3 digits to be renamed (or press Esc to cancel):")
        If oldDigits = "" Then
            'MsgBox "Operation cancelled."
            Exit Sub
        End If
        If Len(oldDigits) <> 3 Or Not IsNumeric(oldDigits) Then
            MsgBox "Invalid input. Please enter exactly 3 digits."
        End If
    Loop Until Len(oldDigits) = 3 And IsNumeric(oldDigits)

    ' Prompt the user to enter the new digits until valid input is received
    Do
        newDigits = InputBox("Enter the new 3 digits (or press Esc to cancel):")
        If newDigits = "" Then
            'MsgBox "Operation cancelled."
            Exit Sub
        End If
        If Len(newDigits) <> 3 Or Not IsNumeric(newDigits) Then
            MsgBox "Invalid input. Please enter exactly 3 digits."
        End If
    Loop Until Len(newDigits) = 3 And IsNumeric(newDigits)

    ' Set the folder to the "DXF" folder
    Set folder = fileSystem.GetFolder(dxfFolderPath)

    ' Loop through each file in the "DXF" folder
    For Each file In folder.Files
        oldName = file.name

        ' Find and replace the old digits with the new digits
        If InStr(oldName, "-" & oldDigits) > 0 Then
            newName = Replace(oldName, "-" & oldDigits, "-" & newDigits)
            Name dxfFolderPath & "\" & oldName As dxfFolderPath & "\" & newName
        End If
    Next file

    MsgBox "Files renamed successfully!"
End Sub

