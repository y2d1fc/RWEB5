VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Begin VB.Form frmUserList 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB Users"
   ClientHeight    =   5475
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9750
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmUserList.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5475
   ScaleWidth      =   9750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Delete..."
      Height          =   360
      Left            =   2760
      TabIndex        =   4
      Top             =   5010
      Width           =   1245
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Add..."
      Height          =   360
      Left            =   120
      TabIndex        =   3
      Top             =   5010
      Width           =   1245
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "&Edit..."
      Height          =   360
      Left            =   1425
      TabIndex        =   2
      Top             =   5010
      Width           =   1245
   End
   Begin TrueDBGrid60.TDBGrid tdgUsers 
      Height          =   4665
      Left            =   90
      OleObjectBlob   =   "frmUserList.frx":000C
      TabIndex        =   1
      Top             =   120
      Width           =   9555
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   360
      Left            =   8400
      TabIndex        =   0
      Top             =   5010
      Width           =   1245
   End
End
Attribute VB_Name = "frmUserList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private objUsers As clsLoginCol
Private objSecurityManager As clsSecurityManager

Private Sub Form_Initialize()
    
    Set objSecurityManager = New clsSecurityManager
    
End Sub

Private Sub Form_Load()

    RefreshDataGrid
    
End Sub

Private Sub cmdAdd_Click()
    
    Dim objUser As clsLogin
    Set objUser = New clsLogin
    ShowUserDialog objUser
    
End Sub

Private Sub cmdDelete_Click()
    
    On Error GoTo ErrorHandler
    
    Dim objUser As clsLogin
    Set objUser = GetSelectedUser()
    
    If vbYes <> MsgBox("Are you sure want to delete user '" + Trim$(objUser.User) + "'?", vbQuestion + vbYesNoCancel) Then
        Exit Sub
    End If
    
    objSecurityManager.DeleteUser objUser
    RefreshDataGrid
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub cmdEdit_Click()
    
    'get selected user
    Dim objUser As clsLogin
    Set objUser = GetSelectedUser()
    ShowUserDialog objUser
    
End Sub

Private Sub cmdCancel_Click()

    Unload Me
    
End Sub

Private Sub ShowUserDialog(ByRef User As clsLogin)
    
    Dim frm As frmDlgUser
    Set frm = New frmDlgUser
    frm.Init User
    frm.Show vbModal, Me
    
    If Not frm.IsCancel Then
        RefreshDataGrid
    End If
    
    Set frm = Nothing
    
End Sub

Private Sub RefreshDataGrid()
    
    Set objUsers = objSecurityManager.GetAllUsers()
    PopulateUsers
    
End Sub

Private Sub PopulateUsers()
    
    Dim objArray As XArrayDB
    Set objArray = New XArrayDB
    objArray.ReDim 0, objUsers.Count - 1, 0, 2
    
    Dim objUser As clsLogin, i As Long
    For Each objUser In objUsers
        objArray.Value(i, 0) = objUser.User
        objArray.Value(i, 1) = objUser.SecurityLevel.LevelName
        objArray.Value(i, 2) = objUser.Remarks
        i = i + 1
    Next objUser
    
    tdgUsers.Array = objArray
    tdgUsers.ReBind
    
End Sub

'Abstract   : Get currently active user (highlited row).
Private Function GetSelectedUser() As clsLogin
    
    Dim objUser As clsLogin
    Set objUser = objUsers.Item(tdgUsers.Row + 1)
    Set GetSelectedUser = objUser
    
End Function
