VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmQuickPart 
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5655
   OleObjectBlob   =   "frmQuickPart.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmQuickPart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCancel_Click()
    Unload frmQuickPart
End Sub

Private Sub OptionButton1_Click()

End Sub

Private Sub UserForm_Initialize()
    frmQuickPart.Caption = "Create Part"
End Sub

Private Sub UserForm_Terminate()
    frmUser.Show vbModeless       ' Show main form again
    
    If frmQuickPart.Visible = False Then
        frmQuickPart.Show vbModeless
    End If
End Sub

