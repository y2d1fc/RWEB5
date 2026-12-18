VERSION 5.00
Begin VB.Form frmSetupDBConnection 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Connect to database"
   ClientHeight    =   2805
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5460
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   66
   Icon            =   "frmSetupDBConnection.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2805
   ScaleWidth      =   5460
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdTryLastUsed 
      Caption         =   "Try Last Used"
      Height          =   375
      Left            =   3900
      TabIndex        =   11
      Top             =   690
      Width           =   1395
   End
   Begin VB.TextBox txtPassword 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   1470
      PasswordChar    =   "*"
      TabIndex        =   10
      Top             =   930
      Width           =   1575
   End
   Begin VB.TextBox txtUser 
      Height          =   315
      Left            =   1470
      TabIndex        =   8
      Top             =   600
      Width           =   1575
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2910
      TabIndex        =   6
      Top             =   1980
      Width           =   1395
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Enabled         =   0   'False
      Height          =   375
      Left            =   1200
      TabIndex        =   5
      Top             =   1980
      Width           =   1395
   End
   Begin VB.ComboBox cboDatabase 
      Height          =   315
      Left            =   1470
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1470
      Width           =   2355
   End
   Begin VB.CommandButton cmdConnect 
      Caption         =   "Connect Server"
      Height          =   375
      Left            =   3900
      TabIndex        =   2
      Top             =   240
      Width           =   1395
   End
   Begin VB.ComboBox cboServer 
      Height          =   315
      Left            =   1470
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   270
      Width           =   2355
   End
   Begin VB.Label Label4 
      Caption         =   "Password"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   1245
   End
   Begin VB.Label Label3 
      Caption         =   "User"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   630
      Width           =   1245
   End
   Begin VB.Label Label2 
      Caption         =   "Database"
      Enabled         =   0   'False
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   1500
      Width           =   1260
   End
   Begin VB.Label Label1 
      Caption         =   "Database Server"
      Height          =   195
      Left            =   120
      TabIndex        =   1
      Top             =   300
      Width           =   1260
   End
End
Attribute VB_Name = "frmSetupDBConnection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'AS-20150725
'this form is modified version of RWEB's form
'many not-related code is remarked

Option Explicit

Dim dmoApp As sqldmo.Application

Dim dmoSvrs As sqldmo.RegisteredServers
Dim aSvr As sqldmo.RegisteredServer
Dim aSvrGroup As sqldmo.ServerGroup
Dim objServer As sqldmo.SQLServer2

Public sLoginName As String
Public sLoginPassword As String

Dim sTrueName As String
Public ServerName As String
Public DatabaseName As String
Public bOK As Boolean
Public TryLastUsed As Boolean


Private Sub cmdCancel_Click()
   ServerName = ""
   DatabaseName = ""
   TryLastUsed = False
   
   bOK = False
   Unload Me
End Sub


Private Sub cmdConnect_Click()
Dim sTxt As String
'Dim aSvrGroup As SQLDMO.ServerGroup
'Dim aSvr As SQLDMO.RegisteredServer
Dim bFoundServer As Boolean
Dim objDatabases As sqldmo.Databases
Dim objDatabase As sqldmo.Database
Dim cn As ADODB.Connection
Dim sDatabaseName As String
Dim bDontShow As Boolean

    On Error GoTo err_handler
    
   cboDatabase.Clear
   cboDatabase.Enabled = False
   Label2.Enabled = False
   cmdOk.Enabled = False
    
'    LoginSucceeded = False
    
    'check for correct password
    
    If Trim$(cboServer.Text) = "" Then 'cboServer.ListIndex < 0 Then
        MsgBox "No Server selected", vbExclamation
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    DoEvents
    
'Set cn = New ADODB.Connection
'   cn.Provider = "SQLOLEDB"
'   cn.Properties("Data Source") = cboServer.Text
'   cn.Properties("Password") = sLoginPassword
'   cn.Properties("User ID") = sLoginName
'   cn.Properties("General Timeout") = 2
'   cn.ConnectionTimeout = 2
'   cn.Open
'   cn.Close
   
    Set objServer = New SQLServer '2

    sLoginName = txtUser.Text
    sLoginPassword = txtPassword.Text
    
    On Error Resume Next
    objServer.LoginTimeout = 60 '5
    objServer.Connect cboServer.Text, sLoginName, sLoginPassword
    
    'Set objServer = Nothing
    'On Error Resume Next
    'Set objServer = dmoApp.SQLServers(cboServer.Text)
    If Err <> 0 Then
        If Err.Number = -2147221504 Then
            'If MsgBox("The Server '" & cboServer.Text & "' does not exist or is not running.  Do want to start it?", vbQuestion + vbYesNo, "Login") = vbYes Then
            MsgBox "The Server '" & cboServer.Text & "' does not exist or is not running.", vbExclamation, "Login"
            '    On Error GoTo err_handler
            '    objServer.Start False, cboServer.Text ', txtUserName.Text, txtPassword.Text
            '    GoTo exit_sub
            'Else
                GoTo exit_sub
            'End If
        Else
            GoTo err_handler
        End If
    End If
        
    On Error GoTo err_handler
    
    sTxt = "SaLogin - " & IIf(objServer.SaLogin, "True", "False") & vbCrLf
    sTxt = sTxt & "Isdbcreator - " & IIf(objServer.Isdbcreator, "True", "False") & vbCrLf
    sTxt = sTxt & "TrueName - " & objServer.TrueName
    
    'MsgBox sTxt
    
    sTrueName = objServer.TrueName
    objServer.Disconnect
    'objServer.Close
    
    objServer.Connect sTrueName, sLoginName, sLoginPassword
    
'''    bFoundServer = False
'''    For Each aSvrGroup In dmoApp.ServerGroups
'''        'MsgBox aSvrGroup.Name & "RegisteredServers = " & aSvrGroup.RegisteredServers.Count
'''        For Each aSvr In aSvrGroup.RegisteredServers
'''            If aSvr.Name = sName Then
'''                bFoundServer = True
'''                Exit For
'''            End If
'''        Next
'''    Next
'''
'''    If bFoundServer = False Then
'''        If dmoApp.ServerGroups.Count <= 0 Then
'''            Set aSvrGroup = New SQLDMO.ServerGroup
'''            aSvrGroup.Name = "SQL Server Group"
'''            dmoApp.ServerGroups.Add aSvrGroup
'''        End If
'''        Set aSvr = New SQLDMO.RegisteredServer
'''        aSvr.Login = txtUserName.Text
'''        aSvr.Password = txtPassword.Text
'''        aSvr.Name = sName
'''        aSvr.UseTrustedConnection = 0
'''        dmoApp.ServerGroups(1).RegisteredServers.Add aSvr
'''    End If
    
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
    
'    LoginSucceeded = True
'    Me.Hide
    
    
    
   cboDatabase.Clear
   Set objDatabases = objServer.Databases
   For Each objDatabase In objDatabases
      sDatabaseName = UCase(objDatabase.Name)
      
      bDontShow = False
      
'      If Not bShowPublishedDatabases Then
'         On Error Resume Next
'         If objServer.Replication.ReplicationDatabases(objDatabase.Name).MergePublications.Count <> 0 Then
'            bDontShow = True
'         End If
'         On Error GoTo err_handler
'      End If
      
      If sDatabaseName <> "MASTER" And sDatabaseName <> "MODEL" And sDatabaseName <> "NORTHWIND" _
      And sDatabaseName <> "PUBS" And sDatabaseName <> "RWEB_DIST" And sDatabaseName <> "TEMPDB" _
      And sDatabaseName <> "MSDB" And Not bDontShow Then
         cboDatabase.AddItem objDatabase.Name
      End If
   
   Next
    
   cboDatabase.Enabled = True
   Label2.Enabled = True
   If cboDatabase.ListCount > 0 Then
      cboDatabase.ListIndex = 0
   End If
   
   cmdOk.Enabled = True
   
   
exit_sub:
    
    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
        
    Screen.MousePointer = vbDefault
    If Err.Number = -2147203048 Then
        MsgBox "Login failed for user '" & sLoginName & "'" & vbCrLf & vbCrLf & "Please Try again.", vbExclamation, "Login"
    Else
        MsgBox Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & "Invalid Password, try again!", , "Login"
    End If
    
    If Not (objServer Is Nothing) Then
        Set objServer = Nothing
    End If
    
    'txtPassword.SetFocus
    'SendKeys "{Home}+{End}"
    
    Resume exit_sub
    
End Sub


Private Sub cmdOK_Click()
   ServerName = sTrueName 'cboServer.Text
   DatabaseName = cboDatabase.Text
   TryLastUsed = False
   
   bOK = True
   Unload Me
End Sub


Private Sub cmdTryLastUsed_Click()
   'ServerName = sTrueName 'cboServer.Text
   'DatabaseName = cboDatabase.Text
   TryLastUsed = True

   bOK = True
   Unload Me
End Sub


Private Sub Form_Load()
Dim iVar As Long
Dim nServers As Long
Dim objRegServer As sqldmo.RegisteredServer
Dim bFound As Boolean
Dim sName As String
Dim lpBuff As String, sCompName
Dim lRet As Long
Dim cbBuff As Long
Dim bErr As Boolean

   'LogMode=0 - Source
   'LogMode=1 - EXE
   If App.LogMode = 0 Then
      cmdTryLastUsed.Visible = True
      cmdTryLastUsed.Enabled = True
   Else
      cmdTryLastUsed.Visible = False
      cmdTryLastUsed.Enabled = False
   End If

   ServerName = ""
   DatabaseName = ""
   bOK = False
   TryLastUsed = False
   
   sLoginName = "RWEB_Login"
   sLoginPassword = "password"
   
   txtUser.Text = sLoginName
   txtPassword.Text = sLoginPassword
   
   cboDatabase.Clear
   cboDatabase.Enabled = False
   
   cboServer.Clear
   
    
   On Error Resume Next
   Err.Clear
   Set dmoApp = New sqldmo.Application
   If Err.Number <> 0 Then
      MsgBox "Unable to connect to SQLDMO library.", vbExclamation
      On Error GoTo 0
      Exit Sub
   End If
   
   On Error GoTo 0
    
    'Set aSvr = dmoApp.ServerGroups(1).RegisteredServers("MIKEM")
    
'    MsgBox "dmoApp.ServerGroups = " & dmoApp.ServerGroups.Count
'
'    For Each aSvrGroup In dmoApp.ServerGroups
'        MsgBox aSvrGroup.Name & "RegisteredServers = " & aSvrGroup.RegisteredServers.Count
'        For Each aSvr In aSvrGroup.RegisteredServers
'            cboServer.AddItem aSvr.Name
'        Next
'    Next

    'MsgBox "SQLDMO version: " & sqldmo.Application.VersionMajor & "." & sqldmo.Application.VersionMinor & "." & sqldmo.Application.VersionBuild
        
    Dim servers As sqldmo.NameList
    Set servers = dmoApp.ListAvailableSQLServers
    
    Dim s As Variant
    
    For Each s In servers
        cboServer.AddItem s
    Next
                           
    If cboServer.ListCount = 0 Then
        For Each aSvrGroup In dmoApp.ServerGroups
'            MsgBox aSvrGroup.Name & "RegisteredServers = " & aSvrGroup.RegisteredServers.Count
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
    End If
    
'    lpBuff = Space$(250)
'    cbBuff = Len(lpBuff)
'    sCompName = ""
'    lRet = GetComputerName(lpBuff, cbBuff)
'    If cbBuff > 0 Then
'        sCompName = Left(lpBuff, cbBuff)
'    End If
'    'sCompName = Left(lpBuff, InStr(lpBuff, Chr$(0)) - 1)
'
'    If cboServer.ListCount > 0 Then
'        cboServer.ListIndex = 0
'    End If
'
'    For iVar = 0 To cboServer.ListCount - 1
'        If sCompName = cboServer.List(iVar) Then
'            cboServer.ListIndex = iVar
'            Exit For
'        End If
'    Next iVar
    
    'txtUserName.Text = "sa"
End Sub
