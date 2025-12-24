VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FrmRenameSheets 
   Caption         =   "Renaming Style"
   ClientHeight    =   720
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   3255
   OleObjectBlob   =   "FrmRenameSheets.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "FrmRenameSheets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOrders_Click()
    RenameSheetsByOrder
    Unload Me
End Sub

Private Sub btnPtNumb_Click()
    RenameSheetsByPartNumber
    Unload Me
End Sub
