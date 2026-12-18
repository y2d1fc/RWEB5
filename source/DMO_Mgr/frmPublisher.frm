VERSION 5.00
Begin VB.Form frmPublisher 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Published Database"
   ClientHeight    =   3330
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3750
   Icon            =   "frmPublisher.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3330
   ScaleWidth      =   3750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2220
      TabIndex        =   10
      Top             =   2760
      Width           =   1395
   End
   Begin VB.CommandButton cmdUse 
      Caption         =   "Use"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   2760
      Width           =   1395
   End
   Begin VB.CommandButton cmdConnect 
      Caption         =   "Connect"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2250
      TabIndex        =   8
      Top             =   1380
      Width           =   1395
   End
   Begin VB.ComboBox cboDatabase 
      Enabled         =   0   'False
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
      Left            =   1305
      TabIndex        =   6
      Text            =   "Combo1"
      Top             =   2010
      Width           =   2325
   End
   Begin VB.TextBox txtPassword 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      IMEMode         =   3  'DISABLE
      Left            =   1305
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   885
      Width           =   2325
   End
   Begin VB.TextBox txtUserName 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1305
      TabIndex        =   1
      Top             =   495
      Width           =   2325
   End
   Begin VB.ComboBox cboServer 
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
      Left            =   1305
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   120
      Width           =   2325
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000014&
      X1              =   150
      X2              =   2760
      Y1              =   1890
      Y2              =   1890
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000010&
      X1              =   150
      X2              =   2760
      Y1              =   1875
      Y2              =   1875
   End
   Begin VB.Label lblLabels 
      Caption         =   "&Available Publications:"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   3
      Left            =   120
      TabIndex        =   7
      Top             =   1980
      Width           =   1080
   End
   Begin VB.Label lblLabels 
      Caption         =   "&Password:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Top             =   900
      Width           =   1080
   End
   Begin VB.Label lblLabels 
      Caption         =   "&User Name:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   510
      Width           =   1080
   End
   Begin VB.Label lblLabels 
      Caption         =   "&Server:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   2
      Left            =   135
      TabIndex        =   3
      Top             =   150
      Width           =   1080
   End
End
Attribute VB_Name = "frmPublisher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public objPubServer As SQLDMO.SQLServer
Private bLoginSucceeded As Boolean
Public bPassBack As Boolean

Public sPublisher As String
Public sPublication As String
Public sPublicationDB As String
Public sDistributor As String
Public sDistLogin As String
Public sDistPass As String
Public sPubLogin As String
Public sPubPass As String


Private Sub cboServer_Change()
    'Clear databases
    lblLabels(3).Enabled = False
    cboDatabase.Enabled = False
    cboDatabase.Clear
    cmdUse.Enabled = False
End Sub


Private Sub cmdCancel_Click()
    bPassBack = False
    Unload Me
End Sub


Private Sub cmdConnect_Click()
Dim sName As String
Dim sTxt As String
'Dim objDatabase As SQLDMO.Database
Dim objReplication As SQLDMO.Replication
Dim sDatabase As String
Dim objRepDatabase As SQLDMO.ReplicationDatabase
'Dim objQryResults As SQLDMO.QueryResults

Dim sServerName As String
Dim sUserName As String
Dim sPassword As String
Dim objDistPublication  As SQLDMO.DistributionPublication

    On Error GoTo err_handler
    
    lblLabels(3).Enabled = False
    cboDatabase.Enabled = False
    cboDatabase.Clear
    cmdUse.Enabled = False
    DoEvents
    
    bLoginSucceeded = False
    
    'check for correct password
    
    If Trim$(cboServer.Text) = "" Then 'cboServer.ListIndex < 0 Then
        MsgBox "No Server selected"
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    Set objPubServer = New SQLServer

    sServerName = cboServer.Text
    sUserName = txtUserName.Text
    sPassword = txtPassword.Text
    
    sTxt = "Server - '" & sServerName & "'" & vbCrLf
    sTxt = sTxt & "Login - '" & sUserName & "'" & vbCrLf
    sTxt = sTxt & "Password - '" & sPassword & "'" & vbCrLf
    'sTxt = sTxt & "TrueName - " & objPubServer.TrueName
    'MsgBox sTxt
    

    On Error Resume Next
    objPubServer.Connect sServerName, sUserName, sPassword
    If Err <> 0 Then
        If Err.Number = -2147221504 Then
            If MsgBox("The Server '" & cboServer.Text & "' does not exist or is not running.  Do want to start it?", vbQuestion + vbYesNo, "Login") = vbYes Then
                On Error GoTo err_handler
                objPubServer.Start True, sServerName, sUserName, sPassword
            Else
                GoTo exit_sub
            End If
        Else
            GoTo err_handler
        End If
    End If

    
    sTxt = "SaLogin - " & IIf(objPubServer.SaLogin, "True", "False") & vbCrLf
    sTxt = sTxt & "Isdbcreator - " & IIf(objPubServer.Isdbcreator, "True", "False") & vbCrLf
    sTxt = sTxt & "TrueName - " & objPubServer.TrueName
    
    'MsgBox sTxt
    
    sName = objPubServer.TrueName
    objPubServer.Disconnect
    'objServer.Close
    
    objPubServer.Connect sName, sUserName, sPassword
    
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
    
    bLoginSucceeded = True
    'Me.Hide
    
    cboDatabase.Clear
    
    Set objReplication = objPubServer.Replication
    
    For Each objDistPublication In objPubServer.Replication.Distributor.DistributionPublishers(objPubServer.TrueName).DistributionPublications
    'For Each objRepDatabase In objReplication.ReplicationDatabases
    '    sDatabase = objRepDatabase.Name
    '    If objReplication.ReplicationDatabases(sDatabase).MergePublications.Count <> 0 Then
    '        cboDatabase.AddItem sDatabase
    '    End If
        If objDistPublication.PublicationType = SQLDMOPublication_Merge Then
            sDatabase = objDistPublication.Name
            cboDatabase.AddItem sDatabase
        End If
    Next
    
    If cboDatabase.ListCount > 0 Then
        lblLabels(3).Enabled = True
        cboDatabase.Enabled = True
        cboDatabase.ListIndex = 0
        cmdUse.Enabled = True
    Else
        'MsgBox "No Published databases on Server [" & sName & "]"
        MsgBox "No Publications on Server [" & sName & "]"
    End If
    
    
    'Set objQryResults = objReplication.Publisher.EnumPublications(SQLDMORepType_Merge, "RWebDB_Pub", objPubServer.TrueLogin, True)
    
exit_sub:
    'If Not (objQryResults Is Nothing) Then
    '    Set objQryResults = Nothing
    'End If
    
    If Not (objRepDatabase Is Nothing) Then
        Set objRepDatabase = Nothing
    End If
    
    'If Not (objDatabase Is Nothing) Then
    '    Set objDatabase = Nothing
    'End If
    
    'If Not (objPubServer Is Nothing) Then
    '    Set objPubServer = Nothing
    'End If
    
    Screen.MousePointer = vbDefault
    
    Exit Sub
    
err_handler:
        
    Screen.MousePointer = vbDefault
    If bLoginSucceeded = False Then
        MsgBox Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & "Invalid Password, try again!", , "Login"
        txtPassword.SetFocus
        SendKeys "{Home}+{End}"
    Else
        ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdConnect_Click"
        bLoginSucceeded = False
    End If
    
    Resume exit_sub

End Sub


Private Sub cmdUse_Click()
Dim objRepDatabase As SQLDMO.ReplicationDatabase
Dim objDistPublication As SQLDMO.DistributionPublication

    On Error GoTo err_handler
    
    'Set objRepDatabase = objPubServer.Replication.ReplicationDatabases(cboDatabase.Text)
    Set objDistPublication = objPubServer.Replication.Distributor.DistributionPublishers(objPubServer.TrueName).DistributionPublications(cboDatabase.Text)
    
    sPublisher = objPubServer.TrueName
    'sPublication = objRepDatabase.MergePublications(1).Name
    sPublication = objDistPublication.Name
    'sPublicationDB = objRepDatabase.Name
    sPublicationDB = objDistPublication.PublicationDB
    sDistributor = objPubServer.TrueName
    sDistLogin = objPubServer.TrueLogin
    sDistPass = objPubServer.Password
    sPubLogin = objPubServer.TrueLogin
    sPubPass = objPubServer.Password
    
    bPassBack = True
    Unload Me

exit_sub:
    If Not (objRepDatabase Is Nothing) Then
        Set objRepDatabase = Nothing
    End If
    Exit Sub

err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & "cmdUse_Click"
    Resume exit_sub
End Sub


Private Sub Form_Load()
Dim iVar As Long
Dim nServers As Long
Dim aSvrGroup As SQLDMO.ServerGroup
Dim aRegServer As SQLDMO.RegisteredServer
Dim sName As String
Dim bFound As Boolean

    bPassBack = False
    'Set dmoApp = New SQLDMO.Application
    
    'Set aSvr = dmoApp.ServerGroups(1).RegisteredServers("MIKEM")
    cboServer.Clear
    
    'Clear databases
    lblLabels(3).Enabled = False
    cboDatabase.Enabled = False
    cboDatabase.Clear
    cmdUse.Enabled = False
    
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
'            cboServer.AddItem .ListAvailableSQLServers(iVar)
'        Next iVar
    End With
    
    'If cboServer.ListCount = 0 Then
        For Each aSvrGroup In dmoApp.ServerGroups
            'MsgBox aSvrGroup.Name & "RegisteredServers = " & aSvrGroup.RegisteredServers.Count
            For Each aRegServer In aSvrGroup.RegisteredServers
                sName = aRegServer.Name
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
    
    If cboServer.ListCount > 0 Then
        cboServer.ListIndex = 0
    End If
    
    If Trim$(sPubLogin) <> "" Then
        txtUserName.Text = sPubLogin
        txtPassword.Text = sPubPass
        
        txtUserName.Locked = True
        txtUserName.BackColor = vbButtonFace
        txtPassword.Locked = True
        txtPassword.BackColor = vbButtonFace
    Else
        txtUserName.Text = "sa"
    End If
    
    If Not (aSvrGroup Is Nothing) Then
        Set aSvrGroup = Nothing
    End If
    If Not (aRegServer Is Nothing) Then
        Set aRegServer = Nothing
    End If
    
End Sub


Private Sub Form_Resize()
    Line1.X1 = Me.ScaleLeft
    Line1.X2 = Me.ScaleWidth - Me.ScaleLeft
    Line2.X1 = Line1.X1
    Line2.X2 = Line1.X2
End Sub


Private Sub Form_Unload(Cancel As Integer)
    If Not (objPubServer Is Nothing) Then
        Set objPubServer = Nothing
    End If
End Sub


Private Sub txtPassword_DblClick()
    txtPassword.Locked = False
    txtPassword.BackColor = vbWindowBackground
End Sub


Private Sub txtUserName_DblClick()
    txtUserName.Locked = False
    txtUserName.BackColor = vbWindowBackground
End Sub
