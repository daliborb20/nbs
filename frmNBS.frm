VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmNBS 
   Caption         =   "Srednji kurs NBS"
   ClientHeight    =   8205.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12345
   OleObjectBlob   =   "frmNBS.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmNBS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Label1_Click()

End Sub

Private Sub UserForm_Click()
Option Explicit

Private Sub UserForm_Initialize()
    txtFrom.Text = Format(Date - 30, "dd.mm.yyyy.")
    txtTo.Text = Format(Date, "dd.mm.yyyy.")
    cboCur.AddItem "EUR"
    cboCur.AddItem "USD"
    cboCur.AddItem "GBP"
    cboCur.AddItem "CHF"
    cboCur.Value = "EUR"
End Sub

Private Sub btnLoad_Click()
    LoadNBSRates txtFrom.Text, txtTo.Text, cboCur.Value
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

