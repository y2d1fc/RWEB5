VERSION 5.00
Begin VB.Form fPwd 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Confirm New Password"
   ClientHeight    =   1065
   ClientLeft      =   8010
   ClientTop       =   1770
   ClientWidth     =   3030
   Icon            =   "fPwd.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1065
   ScaleWidth      =   3030
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmd 
      Cancel          =   -1  'True
      Caption         =   "C&ancel"
      Height          =   360
      Index           =   0
      Left            =   120
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   360
      Index           =   1
      Left            =   1680
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   600
      Width           =   1215
   End
   Begin VB.TextBox tLog 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   240
      MaxLength       =   20
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   120
      Width           =   2535
   End
End
Attribute VB_Name = "fPwd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private sStuff As String
Private bConfirm As Boolean
Private ActMode As optAction


Public Property Let Action(ByVal Val As optAction)
    ActMode = Val
    If ActMode = act_Tbl Or ActMode = act_View Then
        tLog.PasswordChar = ""
    ElseIf ActMode = act_Login Then
        tLog.PasswordChar = "*"
    End If
End Property


Public Property Get Stuff() As String
    Stuff = sStuff
End Property
Public Property Let Stuff(ByVal sVal As String)
    sStuff = sVal
    If ActMode = act_Tbl Then tLog.Text = sVal
End Property


Public Property Get Confirm() As Boolean
    Confirm = bConfirm
End Property


Private Sub cmd_Click(Index As Integer)
    If Index Then
        If ActMode = act_Login Then
            If Trim$(tLog.Text) <> sStuff Then
                MsgBox "Password confirmation aborted", vbInformation Or vbOKOnly, App.EXEName
            Else
                bConfirm = True
                Me.Hide
            End If
        ElseIf ActMode = act_Tbl Or ActMode = act_View Then
            sStuff = Trim$(tLog.Text)
            If Len(sStuff) <> 0 Then
                bConfirm = True
                Me.Hide
            End If
        End If
    Else
        Me.Hide
    End If
End Sub


Private Sub Form_Load()
    'CenterForm Me
End Sub


Private Sub Form_Unload(Cancel As Integer)
    Set fPwd = Nothing
End Sub


Private Sub tLog_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then KeyCode = 0
End Sub


Private Sub tLog_KeyPress(KeyAscii As Integer)

    Select Case KeyAscii
        Case vbKeyReturn
            KeyAscii = 0
        Case vbKeyEscape
            KeyAscii = 0
        Case vbKeyBack
        Case 48 To 57, 65 To 90, 95, 97 To 122
'            OverStrike tLog
        Case Else
            KeyAscii = 0
    End Select
End Sub
