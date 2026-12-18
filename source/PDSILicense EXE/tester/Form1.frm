VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   5595
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   5595
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox List1 
      Height          =   5325
      Left            =   15
      TabIndex        =   0
      Top             =   90
      Width           =   4575
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
On Error Resume Next
Dim obj As PDSILicense.RWebLicenseManager
Dim CKey As CrypKeySDK7

List1.AddItem "create object: PDSILicense_PE.RWebLicenseManager"
Set obj = New PDSILicense.RWebLicenseManager
If Err.Number = 0 Then
    List1.AddItem "success.."
Else
    List1.AddItem "error: " & Err.Description
End If
List1.AddItem "-------------------------------------------------"

DoEvents

List1.AddItem "create object: CrypKeySDK7"
Set CKey = New CrypKeySDK7
If Err.Number = 0 Then
    List1.AddItem "success.."
Else
    List1.AddItem "error: " & Err.Description
End If
List1.AddItem "-------------------------------------------------"

DoEvents

obj.Init lmtClient, App.Path
obj.LocalExeFolder = App.Path

List1.AddItem obj.GetSiteCode()

End Sub
