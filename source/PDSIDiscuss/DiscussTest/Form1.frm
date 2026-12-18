VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   495
      Left            =   1800
      TabIndex        =   0
      Top             =   1320
      Width           =   1215
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim oDiscuss As PDSIDiscuss.StdFunctions

Private Sub Command1_Click()
Set oDiscuss = New PDSIDiscuss.StdFunctions
   With oDiscuss
      .connectionString = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=BEAST;User ID=RWEB_Login;Password=power;Initial Catalog=RWebPremier2;Data Provider=SQLOLEDB"
      .WellID = "{B4CDFFF8-5E5A-45FF-B546-3D0EEB9738CD}"
      .HoleID = "{2B504EB0-8DCF-4CAA-9C4E-8EDB6B006DF7}"
      .UserSet = 2

      .RWEB_Path = "C:\Users\Arnold\AppData\Roaming\RWEB\"
      .WriteOK = True 'bWriteOK And
      .Sec_Level = 2  'ops_user
      .userId = "{EB7773D3-B17D-11D5-A285-000039DC3080}"
      .UserName = "Operations"
      .SetHelp "" ' "D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEB-5.chm"
      
      Screen.MousePointer = vbDefault
      .ShowDiscussion 0 ', mdiGeois.hWnd   'hOwner
   End With
End Sub
