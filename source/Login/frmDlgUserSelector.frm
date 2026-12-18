VERSION 5.00
Begin VB.Form frmDlgUserSelector 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select User"
   ClientHeight    =   3600
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4740
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDlgUserSelector.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   4740
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   360
      Left            =   3525
      TabIndex        =   3
      Top             =   3090
      Width           =   1065
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   360
      Left            =   2370
      TabIndex        =   2
      Top             =   3090
      Width           =   1065
   End
   Begin VB.ListBox lstUsers 
      Height          =   2400
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   4455
   End
   Begin VB.Label Label1 
      Height          =   255
      Left            =   150
      TabIndex        =   1
      Top             =   120
      Width           =   4425
   End
End
Attribute VB_Name = "frmDlgUserSelector"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private objUsers As clsLoginCol
Private mblnIsCancel As Boolean
Private mobjUser As clsLogin
'

Public Sub Init(ByRef Users As clsLoginCol)
    
    Set objUsers = Users
    
End Sub

Public Property Get IsCancel() As Boolean
    IsCancel = mblnIsCancel
End Property

Public Property Get User() As clsLogin
    Set User = mobjUser
End Property
    
Private Sub cmdCancel_Click()
    
    mblnIsCancel = True
    Unload Me
    
End Sub

Private Sub cmdOK_Click()
    
    mblnIsCancel = False
    Set mobjUser = objUsers.Item(lstUsers.ListIndex + 1)
    Unload Me
    
End Sub

Private Sub Form_Load()
    
    mblnIsCancel = True
    PopulateUsersList
    SetDialogText
    
End Sub

Private Sub PopulateUsersList()
        
    Dim objUser As clsLogin
    For Each objUser In objUsers
        lstUsers.AddItem objUser.User
    Next objUser
    
    If lstUsers.ListCount > 0 Then
        lstUsers.ListIndex = 0
    End If
    
End Sub

Private Sub SetDialogText()
    
    Dim strText As String
    If objUsers Is Nothing Then
        strText = "There is no user available."
    ElseIf objUsers.Count = 0 Then
        strText = "There is no user available."
    ElseIf objUsers.Count = 1 Then
        strText = "You are about to login as the following user:"
    ElseIf objUsers.Count > 1 Then
        strText = "Please select an R-WEB user to use:"
    End If
    
    Label1.Caption = strText
    
End Sub
