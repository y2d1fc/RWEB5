VERSION 5.00
Begin VB.Form frmChangePW 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Change Password"
   ClientHeight    =   2010
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4440
   ControlBox      =   0   'False
   Icon            =   "frmChangePW.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2010
   ScaleWidth      =   4440
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   372
      Left            =   1650
      TabIndex        =   3
      Top             =   1530
      Width           =   1095
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   372
      Left            =   2910
      TabIndex        =   2
      Top             =   1530
      Width           =   1095
   End
   Begin VB.TextBox txtNewPW2 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   2070
      MaxLength       =   8
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   780
      Width           =   1725
   End
   Begin VB.TextBox txtNewPW1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   2070
      MaxLength       =   8
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   390
      Width           =   1725
   End
   Begin VB.Label Label1 
      Caption         =   "Re-Type Password"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   510
      TabIndex        =   5
      Top             =   840
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "New Password"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   510
      TabIndex        =   4
      Top             =   450
      Width           =   1335
   End
End
Attribute VB_Name = "frmChangePW"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Public UserID As String
'Public cnn As ADODB.Connection
Private mobjUser As clsLogin
'

Public Sub Init(ByRef User As clsLogin)
    Set mobjUser = User
End Sub

Private Sub cmdCancel_Click()
  Unload Me
  
End Sub

Private Sub cmdOK_Click()

    On Error GoTo ErrorHandler
    
'Dim objEncrypt As New clsEncryption
'Dim sSQL As String
'
'  If Len(Trim(txtNewPW1)) > 0 And _
'     Len(Trim(txtNewPW2)) > 0 _
'  Then
'     If txtNewPW1 = txtNewPW2 Then
'        ' ## Due to the encryption, SQL Injection attacks are not valid. Also the
'        ' ## textboxes themselves have been limited to 8 characters.
'        sSQL = "Update tblSecurity_User SET Sec_Password = '" & objEncrypt.EncryptDecryptSameSize(txtNewPW1.Text) & "'"
'        sSQL = sSQL & " WHERE sec_User = '" & UserID & "'"
'        On Error Resume Next
'        cnn.Open
'        cnn.Execute sSQL
'        If Err.Number <> 0 Then
'          MsgBox "Password change was not successful.  " & Err.Description, vbOKOnly
'          Err.Clear
'        Else
'          MsgBox "Password change was successful.", vbOKOnly
'        End If
'        cnn.Close
'     Else
'        MsgBox "Please re-type new password", vbOKOnly + vbInformation, "No match"
'        txtNewPW2.SetFocus
'        Exit Sub
'     End If
'  Else
'     If Len(Trim(txtNewPW1)) = 0 Then
'       MsgBox "Password must not be empty", vbOKOnly + vbInformation, "Invalid password"
'       txtNewPW1.SetFocus
'     Else
'       MsgBox "Please re-type new password", vbOKOnly + vbInformation, "No match"
'       txtNewPW2.SetFocus
'       Exit Sub
'     End If
'  End If
    
    If Not IsInputValid() Then
        Exit Sub
    End If
    
    mobjUser.Password = Trim$(txtNewPW1.Text)
    
    Dim objSecMngr As clsSecurityManager
    Set objSecMngr = New clsSecurityManager
    objSecMngr.SaveOrUpdateUser mobjUser
    
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
  
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
' If the Close button was pressed, hide the
   '   dialog box instead of unloading it.
   If UnloadMode = vbFormControlMenu Then
      Cancel = True
      Me.Visible = False
   End If
   
End Sub

Private Sub txtNewPW1_GotFocus()
    UIHelper.HilightTextBox txtNewPW1
End Sub

Private Sub txtNewPW2_GotFocus()
    UIHelper.HilightTextBox txtNewPW2
End Sub

Private Function IsInputValid() As Boolean
    
    IsInputValid = False
    
    If Trim$(txtNewPW1.Text) = "" Then
        MsgBox "Please enter a new password.", vbExclamation
        txtNewPW1.SetFocus
        Exit Function
    End If
    
    If Trim$(txtNewPW2.Text) <> Trim$(txtNewPW1.Text) Then
        MsgBox "The password was not correctly confirmed. Please ensure that the password and confirmation match exactly.", vbExclamation
        txtNewPW2.SetFocus
        Exit Function
    End If
    
    IsInputValid = True
    
End Function
