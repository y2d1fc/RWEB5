VERSION 5.00
Begin VB.Form frmLogin 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Login"
   ClientHeight    =   2310
   ClientLeft      =   2835
   ClientTop       =   3480
   ClientWidth     =   3750
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmLogin.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2310
   ScaleWidth      =   3750
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboServer 
      Height          =   315
      Left            =   1290
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   120
      Width           =   2325
   End
   Begin VB.TextBox txtUserName 
      Height          =   345
      Left            =   1290
      TabIndex        =   1
      Text            =   "sa"
      Top             =   495
      Width           =   2325
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   495
      TabIndex        =   3
      Top             =   1500
      Width           =   1140
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   2100
      TabIndex        =   4
      Top             =   1500
      Width           =   1140
   End
   Begin VB.TextBox txtPassword 
      Height          =   345
      IMEMode         =   3  'DISABLE
      Left            =   1290
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   885
      Width           =   2325
   End
   Begin VB.Label lblStatus 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   5
      Top             =   2055
      Visible         =   0   'False
      Width           =   3750
   End
   Begin VB.Label lblLabels 
      Caption         =   "&Server:"
      Height          =   270
      Index           =   2
      Left            =   120
      TabIndex        =   6
      Top             =   150
      Width           =   1080
   End
   Begin VB.Label lblLabels 
      Caption         =   "&User Name:"
      Height          =   270
      Index           =   0
      Left            =   105
      TabIndex        =   7
      Top             =   510
      Width           =   1080
   End
   Begin VB.Label lblLabels 
      Caption         =   "&Password:"
      Height          =   270
      Index           =   1
      Left            =   105
      TabIndex        =   8
      Top             =   900
      Width           =   1080
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public LoginSucceeded As Boolean

Dim dmoSvrs As SQLDMO.RegisteredServers
Dim aSvr As SQLDMO.RegisteredServer
Dim aSvrGroup As SQLDMO.ServerGroup



Private Sub cboServer_GotFocus()
   cboServer.SelStart = 0
   cboServer.SelLength = Len(cboServer.Text)
End Sub

Private Sub cmdCancel_Click()
    'set the global var to false
    'to denote a failed login
    LoginSucceeded = False
    Me.Hide
End Sub


Private Sub cmdOK_Click()
Dim sName As String
Dim sTxt As String
Dim aSvrGroup As SQLDMO.ServerGroup
Dim aSvr As SQLDMO.RegisteredServer
Dim bFoundServer As Boolean

    On Error GoTo err_handler
    
    LoginSucceeded = False
    
    'check for correct password
    
    If Trim$(cboServer.Text) = "" Then 'cboServer.ListIndex < 0 Then
        MsgBox "No Server selected"
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    Set objServer = New SQLServer

    On Error Resume Next
    objServer.Connect cboServer.Text, txtUserName.Text, txtPassword.Text
    
    'Set objServer = Nothing
    'On Error Resume Next
    'Set objServer = dmoApp.SQLServers(cboServer.Text)
    If Err <> 0 Then
        If Err.Number = -2147221504 Then
            If MsgBox("The Server '" & cboServer.Text & "' does not exist or is not running.  Do want to start it?", vbQuestion + vbYesNo, "Login") = vbYes Then
                On Error GoTo err_handler
                objServer.Start False, cboServer.Text ', txtUserName.Text, txtPassword.Text
                GoTo exit_sub
            Else
                GoTo exit_sub
            End If
        Else
            GoTo err_handler
        End If
    End If
        
    On Error GoTo err_handler
    
    sTxt = "SaLogin - " & IIf(objServer.SaLogin, "True", "False") & vbCrLf
    sTxt = sTxt & "Isdbcreator - " & IIf(objServer.Isdbcreator, "True", "False") & vbCrLf
    sTxt = sTxt & "TrueName - " & objServer.TrueName
    
    'MsgBox sTxt
    
lblStatus.Visible = True
DoEvents

    sName = objServer.TrueName
lblStatus.Caption = "Disconnecting..."
DoEvents
    objServer.Disconnect
    'objServer.Close

lblStatus.Caption = "Connecting..."
DoEvents
    objServer.Connect sName, txtUserName.Text, txtPassword.Text
    
lblStatus.Caption = "Looking for Registered Server..."
DoEvents
    
    bFoundServer = False
    For Each aSvrGroup In dmoApp.ServerGroups
lblStatus.Caption = "Server Group: " & aSvrGroup.Name
DoEvents
        'MsgBox aSvrGroup.Name & "RegisteredServers = " & aSvrGroup.RegisteredServers.Count
        For Each aSvr In aSvrGroup.RegisteredServers
lblStatus.Caption = "  Server Name: " & aSvr.Name
DoEvents
            If aSvr.Name = sName Then
                bFoundServer = True
                Exit For
            End If
        Next
    Next
    
    If bFoundServer = False Then
lblStatus.Caption = "Registered Server not found"
DoEvents
        If dmoApp.ServerGroups.Count <= 0 Then
lblStatus.Caption = "Adding Server Group"
DoEvents
            Set aSvrGroup = New SQLDMO.ServerGroup
            aSvrGroup.Name = "SQL Server Group"
            dmoApp.ServerGroups.Add aSvrGroup
            dmoApp.ServerGroups.Refresh
lblStatus.Caption = "Server Group Added"
DoEvents
        End If
        Set aSvr = New SQLDMO.RegisteredServer
        aSvr.Login = txtUserName.Text
        aSvr.Password = txtPassword.Text
        aSvr.Name = sName
        aSvr.UseTrustedConnection = 0
lblStatus.Caption = "Adding Registered Server"
DoEvents
        'dmoApp.ServerGroups(1).RegisteredServers.Add aSvr  'Seems to lock up here
        'aSvrGroup.RegisteredServers.Add aSvr
If (dmoApp.ServerGroups.Count > 0) Then
  dmoApp.ServerGroups("SQL Server Group").RegisteredServers.Add aSvr  'Seems to lock up here
  lblStatus.Caption = "Registered Server Added"
Else
  lblStatus.Caption = "Adding Registered Server Failed. Retrying later."
End If

DoEvents
    End If
    
'    aSQLSvr.Connect aSvr.Name, "sa", "sa"
    
    'If txtPassword = "password" Then
    '    'place code to here to pass the
    '    'success to the calling sub
    '    'setting a global var is the easiest
    '    LoginSucceeded = True
    '    Me.Hide
    'Else
    '    MsgBox "Invalid Password, try again!", , "Login"
    '    txtPassword.SetFocus
    '    SendKeys "{Home}+{End}"
    'End If
    
    LoginSucceeded = True
    Me.Hide
    
exit_sub:
    
    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
        
    Screen.MousePointer = vbDefault
    If Err.Number = -2147203048 Then
        MsgBox "Login failed for user '" & txtUserName.Text & "'" & vbCrLf & vbCrLf & "Please Try again.", vbExclamation, "Login"
    Else
        MsgBox Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & "Invalid Password, try again!", , "Login"
    End If
    
    If Not (objServer Is Nothing) Then
        Set objServer = Nothing
    End If
    
    txtPassword.SetFocus
    SendKeys "{Home}+{End}"
    
    Resume exit_sub
Resume
End Sub


Private Sub Form_Load()
Dim iVar As Long
Dim nServers As Long
Dim objRegServer As SQLDMO.RegisteredServer
Dim bFound As Boolean
Dim sName As String
Dim lpBuff As String, sCompName
Dim lRet As Long
Dim cbBuff As Long

    Set dmoApp = New SQLDMO.Application
    
    'Set aSvr = dmoApp.ServerGroups(1).RegisteredServers("MIKEM")
    cboServer.Clear
    
'    MsgBox "dmoApp.ServerGroups = " & dmoApp.ServerGroups.Count
'
'    For Each aSvrGroup In dmoApp.ServerGroups
'        MsgBox aSvrGroup.Name & "RegisteredServers = " & aSvrGroup.RegisteredServers.Count
'        For Each aSvr In aSvrGroup.RegisteredServers
'            cboServer.AddItem aSvr.Name
'        Next
'    Next
    With dmoApp
'        nServers = .ListAvailableSQLServers.Count
'        For iVar = 1 To nServers
'            sName = .ListAvailableSQLServers(iVar)
'            cboServer.AddItem sName
'        Next iVar
    End With
    
    sName = ""
    
    'If cboServer.ListCount = 0 Then
        For Each aSvrGroup In dmoApp.ServerGroups
            'MsgBox aSvrGroup.Name & "RegisteredServers = " & aSvrGroup.RegisteredServers.Count
            For Each aSvr In aSvrGroup.RegisteredServers
                sName = aSvr.Name
                bFound = False
                For iVar = 0 To cboServer.ListCount - 1
                    If sName = cboServer.List(iVar) Then
                        bFound = True
                        Exit For
                    End If
                Next iVar
                
                If Not bFound Then
                    cboServer.AddItem sName
                End If
            Next
        Next
    'End If
    
    lpBuff = Space$(250)
    cbBuff = Len(lpBuff)
    sCompName = ""
    lRet = GetComputerName(lpBuff, cbBuff)
    If cbBuff > 0 Then
        sCompName = Left(lpBuff, cbBuff)
    End If
    'sCompName = Left(lpBuff, InStr(lpBuff, Chr$(0)) - 1)
    
    If cboServer.ListCount > 0 Then
        cboServer.ListIndex = 0
    End If
    
    For iVar = 0 To cboServer.ListCount - 1
        If sCompName = cboServer.List(iVar) Then
            cboServer.ListIndex = iVar
            Exit For
        End If
    Next iVar
    
    'txtUserName.Text = "sa"
End Sub


Private Sub txtPassword_GotFocus()
   txtPassword.SelStart = 0
   txtPassword.SelLength = Len(txtPassword.Text)
End Sub

Private Sub txtUserName_GotFocus()
   txtUserName.SelStart = 0
   txtUserName.SelLength = Len(txtUserName.Text)
End Sub
