VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmExportPDF 
   Caption         =   "UserForm1"
   ClientHeight    =   1500
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4605
   OleObjectBlob   =   "frmExportPDF.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmExportPDF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOK_Click()
    Me.Tag = "OK"
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    Me.Tag = "Cancel"
    Me.Hide
End Sub

Private Sub chkOpenAfterExport_Click()

End Sub
