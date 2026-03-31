VERSION 5.00
Begin VB.UserForm frmLanguageSelector 
   Caption         =   "Select Code Language"
   ClientHeight    =   2160
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3600
   StartUpPosition =   1  ' CenterOwner
End
Attribute VB_Name = "frmLanguageSelector"
Option Explicit

Private Sub UserForm_Initialize()
    With Me.cmbLanguages
        .Clear
        .AddItem "Python"
        .AddItem "C/C++"
        .AddItem "JavaScript"
        .AddItem "HTML"
    End With
End Sub

Private Sub btnOK_Click()
    If Me.cmbLanguages.ListIndex = -1 Then
        MsgBox "Please choose a language.", vbInformation
        Exit Sub
    End If
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    Me.cmbLanguages.Value = ""
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' Handle the user clicking the X button — treat it like Cancel
    If CloseMode = vbFormControlMenu Then
        Me.cmbLanguages.Value = ""
        Me.Hide
        Cancel = True   ' Prevent unloading so the form can be reused
    End If
End Sub
