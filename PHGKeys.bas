Attribute VB_Name = "PHGKeys"
Option Explicit
Public swApp As SldWorks.SldWorks
Public excelApp As Object
Public workbook As Object
Public filePath As String
Public isOpen As Boolean

Sub PHG_Keys()
    Dim filter As String
    Dim fileName As String
    Dim fileConfig As String
    Dim fileDispName As String
    Dim fileDisplayState As String
    Dim fileOptions As Long
    
    On Error GoTo ErrorHandler
    
    ' Initialize SolidWorks application
    Set swApp = Application.SldWorks
    
    ' Check if file path is stored
    filePath = GetSetting("MyApp", "Settings", "ExcelFilePath", "")
    
    ' If no file path stored or file is missing, prompt user to select a file
    If filePath = "" Or Dir(filePath) = "" Then
        filter = "Excel Files (*.xls; *.xlsx)|*.xls;*.xlsx|All Files (*.*)|*.*|"
        filePath = swApp.GetOpenFileName2("Select Excel File", "", filter, fileOptions, fileConfig, fileDispName, fileDisplayState)
        
        If filePath = "" Then
            MsgBox "No file selected. Exiting macro."
            Exit Sub
        End If
        
        ' Save the selected file path
        SaveSetting "MyApp", "Settings", "ExcelFilePath", filePath
    End If
    
    ' Check if Excel is already running
    On Error Resume Next
    Set excelApp = GetObject(, "Excel.Application")
    On Error GoTo 0
    
    If excelApp Is Nothing Then
        ' If Excel is not running, start a new instance
        Set excelApp = CreateObject("Excel.Application")
    End If
    
    ' Check if the workbook is already open
    isOpen = False
    For Each workbook In excelApp.Workbooks
        If workbook.FullName = filePath Then
            isOpen = True
            Exit For
        End If
    Next workbook
    
    If Not isOpen Then
        ' Open the Excel file as read-only
        Set workbook = excelApp.Workbooks.Open(filePath, ReadOnly:=True)
    End If
    
    ' Make Excel visible
    excelApp.Visible = True
    
    ' Clean up
    Set workbook = Nothing
    Set excelApp = Nothing
    Set swApp = Nothing
    
    Exit Sub

ErrorHandler:
    MsgBox "An error occurred: " & Err.Description
    ' Clean up in case of error
    If Not workbook Is Nothing Then
        workbook.Close False ' Close without saving changes
        Set workbook = Nothing
    End If
    If Not excelApp Is Nothing Then
        excelApp.Quit
        Set excelApp = Nothing
    End If
    Set swApp = Nothing
End Sub


