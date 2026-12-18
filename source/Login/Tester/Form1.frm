VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   1905
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3645
   LinkTopic       =   "Form1"
   ScaleHeight     =   1905
   ScaleWidth      =   3645
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Open Login Form"
      Height          =   495
      Left            =   435
      TabIndex        =   1
      Top             =   975
      Width           =   2640
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Open Security Module"
      Height          =   495
      Left            =   435
      TabIndex        =   0
      Top             =   375
      Width           =   2640
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const cstrConnection As String = "Provider=sqloledb; Data source=BEAST; Initial Catalog=RWebDefault;User ID=rweb_login;Password=power"
Const cstrWellId As String = ""
Const cstrHoleId As String = ""

Dim objFacade As PDSISecurity3.clsSecurityFacade

Private Sub Command1_Click()
    objFacade.ShowWellSecurityDialog
End Sub

Private Sub Command2_Click()
    On Error Resume Next
    Dim objLogin As clsLogin
    Set objLogin = objFacade.Login
    
    If Not objLogin Is Nothing Then
        MsgBox "Login successfull"
    Else
        MsgBox "Login failed"
    End If
    
End Sub

Private Sub Form_Load()
    Set objFacade = New clsSecurityFacade
    objFacade.Init cstrConnection
    
End Sub
