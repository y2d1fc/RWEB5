VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmMain 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Replication Manager"
   ClientHeight    =   9180
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8175
   ForeColor       =   &H80000017&
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9180
   ScaleWidth      =   8175
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdClear 
      Caption         =   "Clear"
      Height          =   405
      Left            =   5670
      TabIndex        =   23
      Top             =   6420
      Width           =   945
   End
   Begin VB.TextBox txtStatus 
      BackColor       =   &H00000000&
      ForeColor       =   &H0000C000&
      Height          =   1965
      Left            =   30
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   22
      Top             =   6810
      Width           =   8115
   End
   Begin MSComDlg.CommonDialog dlgFile 
      Left            =   4830
      Top             =   6420
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdRestore 
      Caption         =   "Restore"
      Height          =   525
      Left            =   2880
      TabIndex        =   21
      Top             =   6210
      Width           =   1125
   End
   Begin VB.CommandButton cmdBackup 
      Caption         =   "Backup"
      Height          =   525
      Left            =   1590
      TabIndex        =   20
      Top             =   6210
      Width           =   1125
   End
   Begin MSComctlLib.StatusBar sbrReplicate 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   19
      Top             =   8805
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   661
      Style           =   1
      SimpleText      =   "Ready"
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdDropSubscriber 
      Caption         =   "Drop Subscriber"
      Height          =   525
      Left            =   2640
      TabIndex        =   18
      Top             =   3780
      Width           =   1125
   End
   Begin VB.CommandButton cmdInstallDistributor 
      Caption         =   "Create Distibutor"
      Height          =   525
      Left            =   150
      TabIndex        =   7
      Top             =   3780
      Width           =   1125
   End
   Begin VB.CommandButton cmdUninstallDistributor 
      Caption         =   "Drop Distributor"
      Height          =   525
      Left            =   1380
      TabIndex        =   8
      Top             =   3780
      Width           =   1125
   End
   Begin VB.CommandButton cmdMergePull 
      BackColor       =   &H00008080&
      Caption         =   "Merge Pull"
      Height          =   375
      Left            =   6780
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   6210
      Width           =   1125
   End
   Begin VB.CommandButton cmdSubscribePull 
      Caption         =   "Subscribe Pull"
      Height          =   525
      Left            =   150
      TabIndex        =   16
      Top             =   6210
      Width           =   1125
   End
   Begin VB.CommandButton cmdUnSubscribeDatabase 
      Caption         =   "Un-Subscribe Database"
      Height          =   525
      Left            =   1380
      TabIndex        =   15
      Top             =   5490
      Width           =   1125
   End
   Begin VB.CommandButton cmdSubscribeDatabase 
      Caption         =   "Subscribe Database"
      Enabled         =   0   'False
      Height          =   525
      Left            =   150
      TabIndex        =   14
      Top             =   5490
      Width           =   1125
   End
   Begin VB.TextBox txtServer 
      BackColor       =   &H80000018&
      ForeColor       =   &H80000017&
      Height          =   735
      Left            =   3060
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   13
      Top             =   30
      Width           =   5025
   End
   Begin VB.CommandButton cmdUnPublishDatabase 
      Caption         =   "Un-Publish Database"
      Height          =   525
      Left            =   1380
      TabIndex        =   10
      Top             =   4800
      Width           =   1125
   End
   Begin VB.CommandButton cmdPublishDatabase 
      Caption         =   "Publish Database"
      Height          =   525
      Left            =   150
      TabIndex        =   9
      Top             =   4800
      Width           =   1125
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   2985
      Left            =   180
      TabIndex        =   6
      Top             =   600
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   5265
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   353
      LineStyle       =   1
      Style           =   7
      Appearance      =   1
   End
   Begin VB.CommandButton cmdMerge 
      BackColor       =   &H00008000&
      Caption         =   "Merge"
      Height          =   375
      Left            =   6780
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   5310
      Width           =   1125
   End
   Begin VB.CommandButton cmdSnapshot 
      Caption         =   "Snapshot"
      Height          =   375
      Left            =   5400
      TabIndex        =   4
      Top             =   5310
      Width           =   1125
   End
   Begin VB.ListBox List2 
      Height          =   2790
      Left            =   5460
      TabIndex        =   3
      Top             =   810
      Width           =   2265
   End
   Begin VB.ListBox List1 
      Height          =   2790
      Left            =   3060
      TabIndex        =   2
      Top             =   810
      Width           =   2295
   End
   Begin VB.CommandButton cmdRemoveTables 
      Caption         =   "Un-Publish"
      Height          =   375
      Left            =   4020
      TabIndex        =   1
      Top             =   5310
      Visible         =   0   'False
      Width           =   1125
   End
   Begin VB.CommandButton cmdPublish 
      Caption         =   "Publish Article"
      Height          =   525
      Left            =   3060
      TabIndex        =   0
      Top             =   4800
      Width           =   1125
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Server"
      Height          =   195
      Left            =   180
      TabIndex        =   12
      Top             =   240
      Width           =   465
   End
   Begin VB.Label lblConnection 
      BackColor       =   &H80000018&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000017&
      Height          =   315
      Left            =   840
      TabIndex        =   11
      Top             =   210
      Width           =   1905
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Dim dmoApp As SQLDMO.Application

Dim dmoSvrs As SQLDMO.RegisteredServers
Dim aSvr As SQLDMO.RegisteredServer
'Dim aSQLSvr As SQLDMO.SQLServer
Dim aRep As SQLDMO.Replication
Dim aMrg As MergeArticle
Dim aMrg2 As MergeArticle


Dim bPubBold As Boolean
Dim lPubColr As Long

Dim bSubBold As Boolean
Dim lSubColr As Long

Dim bSubPullBold As Boolean
Dim lSubPullColr As Long

Dim WithEvents aBackup As SQLDMO.Backup
Attribute aBackup.VB_VarHelpID = -1
Dim WithEvents aRestore As SQLDMO.Restore
Attribute aRestore.VB_VarHelpID = -1

Dim frmRestoreProgress As frmProgress


Private Sub aBackup_Complete(ByVal Message As String)
    sbrReplicate.SimpleText = Message
End Sub

Private Sub aBackup_PercentComplete(ByVal Message As String, ByVal Percent As Long)
    sbrReplicate.SimpleText = Message & ": " & Percent
End Sub


Private Sub aRestore_Complete(ByVal Message As String)
    'sbrReplicate.SimpleText = Message
    If Not (frmRestoreProgress Is Nothing) Then
        On Error Resume Next
        Unload frmRestoreProgress
        Set frmRestoreProgress = Nothing
    End If
    
    MsgBox "Restore Complete"
End Sub


Private Sub aRestore_PercentComplete(ByVal Message As String, ByVal Percent As Long)
    'sbrReplicate.SimpleText = Message & ": " & Percent
    frmRestoreProgress.ProgressBar1.Value = Percent
    DoEvents
End Sub


Private Sub cmdBackup_Click()
Dim aDatabase As SQLDMO.Database
Dim aBackupDevice As SQLDMO.BackupDevice
Dim aNode As MSComctlLib.Node
Dim sDatabase As String

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler

    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    'If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) Then
        If MsgBox("Backup Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    'Else
    '    Exit Sub
    'End If

    'Set aDatabase = aSQLSvr.Databases("RWebCopy")
    'Debug.Print aDatabase.Script
    'Debug.Print aDatabase.ScriptTransfer
    If objServer.BackupDevices.Count = 0 Then
        Set aBackupDevice = New SQLDMO.BackupDevice
        aBackupDevice.Name = sDatabase & "_Bak" '"RWebCopy_Bak"
        aBackupDevice.PhysicalLocation = "C:\Program Files\Microsoft SQL Server\MSSQL\data\" & sDatabase & "_Bakup.Bak"
        aBackupDevice.Type = SQLDMODevice_DiskDump
        
        'aBackupDevice.Properties.Count
        objServer.BackupDevices.Add aBackupDevice
    'Else
    '    Set aBackupDevice = aSQLSvr.BackupDevices(1)
    '    aBackupDevice.Remove
    End If
    
    Set aBackup = New SQLDMO.Backup
    aBackup.Database = sDatabase '"RWebCopy"
    'aBackup.Devices = aSQLSvr.BackupDevices(1).Name 'sDatabase & "_Bak" 'RWebCopy_Bak"
    'aBackup.Files = "C:\Program Files\Microsoft SQL Server\MSSQL\BACKUP\" & sDatabase & "_Bakup.Bak"
    aBackup.Files = sDatabase & "_Bakup.Bak"
    aBackup.Initialize = True
    'aBackup.
    'aBackup.MediaName = "RWebCopy_Bak"
    'aBackup.MediaDescription = "RWebCopy_Bak"
    'aBackup.Action = SQLDMOBackup_Database
    'aBackup.BackupSetName = "RWebCopy_Bak"
    aBackup.PercentCompleteNotification = 1
    aBackup.SQLBackup objServer

exit_sub:
    
    If Not (aBackupDevice Is Nothing) Then
        Set aBackupDevice = Nothing
    End If
    If Not (aBackup Is Nothing) Then
        Set aBackup = Nothing
    End If
    If Not (aDatabase Is Nothing) Then
        Set aDatabase = Nothing
    End If
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
    
    Exit Sub
    
err_handler:
    MsgBox Err.Number & ": " & Err.Description
    Resume exit_sub

End Sub


Private Sub cmdClear_Click()
    ClearStatus
End Sub


Private Sub cmdDropSubscriber_Click()
    If aRep.Publisher.RegisteredSubscribers.Count > 0 Then
        'aRep.Publisher.RegisteredSubscribers("MIKEM").Remove
        aRep.Publisher.RegisteredSubscribers(objServer.Name).Remove
    End If

End Sub


Private Sub cmdInstallDistributor_Click()
Dim aDistDataBase As SQLDMO.DistributionDatabase
Dim aDistPublisher As SQLDMO.DistributionPublisher
'Dim aSQLSvr As SQLDMO.SQLServer

    On Error GoTo err_handler
    
    
    Screen.MousePointer = vbHourglass
    DoEvents
    
    'Set aSQLSvr = New SQLServer
    'aSQLSvr.Connect aSvr.Name, "sa", "sa"
    'aRep.Uninstall
    
    AddToStatus "--Install Distributor--"
    AddToStatus "DistributorAvailable=" & aRep.Distributor.DistributorAvailable
    AddToStatus "DistributorInstalled=" & aRep.Distributor.DistributorInstalled
    
    If aRep.Distributor.DistributorInstalled <> True Then
    
        Set aDistDataBase = New SQLDMO.DistributionDatabase
        aDistDataBase.Name = "RWeb_Dist"
        aDistDataBase.SecurityMode = SQLDMOSecurity_Normal
        aDistDataBase.StandardLogin = objServer.TrueLogin '"sa"
        aDistDataBase.StandardPassword = objServer.Password '"sa"
        aDistDataBase.DataFolder = "C:\Work\Data\" '"C:\Program Files\Microsoft SQL Server\MSSQL\data\"
        aDistDataBase.DataFile = "RWeb_Dist_Data.MDF"
        'aDistDataBase.DataFileSize = 15
        aDistDataBase.LogFolder = "C:\Work\Data\" '"C:\Program Files\Microsoft SQL Server\MSSQL\data\"
        aDistDataBase.LogFile = "RWeb_Dist_Log.LDF"
        'aDistDataBase.LogFileSize = 15
        aRep.Distributor.DistributionDatabases.Add aDistDataBase
        aRep.Distributor.DistributionServer = objServer.TrueName
        aRep.Distributor.Install
    End If
    
    If aRep.Distributor.DistributionPublishers.Count <= 0 Then
        Set aDistPublisher = New SQLDMO.DistributionPublisher
        aDistPublisher.Name = objServer.TrueName
        aDistPublisher.DistributionDatabase = "RWeb_Dist"
        'aDistPublisher.DistributionWorkingDirectory = "C:\Program Files\Microsoft SQL Server\MSSQL\REPLDATA"
        aDistPublisher.DistributionWorkingDirectory = "\\" & objServer.TrueName & "\C$\Work\Data" '"\\MIKEM\C$\Program Files\Microsoft SQL Server\MSSQL\ReplData"
        
        aDistPublisher.PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
        aDistPublisher.PublisherSecurity.StandardLogin = objServer.TrueLogin '"sa"
        aDistPublisher.PublisherSecurity.StandardPassword = objServer.Password '"sa"
        
        aRep.Distributor.DistributionPublishers.Add aDistPublisher
    End If
    
    'aRep.Distributor.DistributionPublishers("MIKEM").BeginAlter
    'aRep.Distributor.DistributionPublishers("MIKEM").PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
    'aRep.Distributor.DistributionPublishers("MIKEM").PublisherSecurity.StandardLogin = "sa"
    'aRep.Distributor.DistributionPublishers("MIKEM").PublisherSecurity.StandardPassword = "sa"
    'aRep.Distributor.DistributionPublishers("MIKEM").DoAlter
    
exit_sub:
    If Not (aDistPublisher Is Nothing) Then
        Set aDistPublisher = Nothing
    End If
    If Not (aDistDataBase Is Nothing) Then
        Set aDistDataBase = Nothing
    End If

    'If Not (aSQLSvr Is Nothing) Then
    '    Set aSQLSvr = Nothing
    'End If

    Screen.MousePointer = vbDefault
    Exit Sub
    
err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & "cmdInstallDistributor_Click"
    AddToStatusErr Err.Number, Err.Description, Me.Name & "cmdInstallDistributor_Click"
    Resume exit_sub
End Sub


Private Sub cmdMerge_Click()
Dim aDistPublication As SQLDMO.DistributionPublication
Dim aMrgPullSubs As SQLDMO.MergePullSubscription
Dim aJobSvr As SQLDMO.JobServer
Dim aJob As SQLDMO.Job
Dim sJobID As String
Dim sPublicationName As String

Dim sSubscriber As String
Dim sPublisher As String
Dim iVar As Integer
Dim aNode As MSComctlLib.Node
Dim aQryResult As SQLDMO.QueryResults
Dim aMrgSub As SQLDMO.MergeSubscription
Dim aTmpSub As SQLDMO.MergeSubscription

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo Error_Handler

    sSubscriber = aNode.Text  '"RWEBDB_Sub"
    If (aNode.ForeColor <> lSubColr) Then
        Exit Sub
    End If

    'Set aDistPublication = Nothing
    
    'Set aDistPublication = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    
        
        
    'Debug.Print aRep.Distributor.DistributionDatabases(1).AgentsStatus
    
    'aDistPublication.SnapshotAgent = "MIKEM-RWEBDB-RWEBDB-2"
    
    'sWorkDB = "RWEBDB_Sub"
    sPublisher = "RWEBDB_Pub"
    
    If aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).SnapshotAvailable = True Then
        
        If MsgBox("Merger of Database '" & sSubscriber & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
        
        'Print aRep.ReplicationDatabases(3).MergePublications(1).SnapshotAvailable
        'Print aRep.ReplicationDatabases(4).MergePullSubscriptions(1).Publication
        
        'sPublicationName = aRep.ReplicationDatabases(sWorkDB).MergePullSubscriptions(1).Publication
        
        Set aJobSvr = objServer.JobServer
        
        'For iVar = 1 To aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions.Count
        '    If aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(iVar).Publication = sPublisher Then
        '        Set aMrgPullSubs = aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(iVar)
        '        Exit For
        '    End If
        'Next iVar
        
        
        'For iVar = 1 To aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions.Count
        '    If aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions(iVar).SubscriptionDB = sSubscriber Then
        '        Set aMrgSub = aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions(iVar)
        '        Exit For
        '    End If
        'Next iVar
        For Each aTmpSub In aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions
            If aTmpSub.SubscriptionDB = sSubscriber Then
                Set aMrgSub = aTmpSub
                Exit For
            End If
        Next
        
        
        'If Not (aMrgPullSubs Is Nothing) Then
        '    sJobID = aMrgPullSubs.MergeJobID
        '
        '    Set aJob = aJobSvr.GetJobByID(sJobID)
        '    Set aQryResult = aJob.EnumHistory
        '    On Error Resume Next
        '    'If aJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
        '        aJob.Invoke
        '    'End If
        'End If
        If Not (aMrgSub Is Nothing) Then
            sJobID = aMrgSub.MergeJobID
            
            Set aJob = aJobSvr.GetJobByID(sJobID)
            Set aQryResult = aJob.EnumHistory
            On Error Resume Next
            'If aJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
                aJob.Invoke
            'End If
            Set aQryResult = aJob.EnumHistory
        End If
        
        
    Else
        MsgBox "No snapshot available to merge."
    End If
    
exit_sub:
    If Not (aJob Is Nothing) Then
        Set aJob = Nothing
    End If
    If Not (aMrgPullSubs Is Nothing) Then
        Set aMrgPullSubs = Nothing
    End If
    If Not (aJobSvr Is Nothing) Then
        Set aJobSvr = Nothing
    End If
    
    Exit Sub

Error_Handler:
    MsgBox "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
    Resume exit_sub
End Sub


Private Sub cmdMergePull_Click()
'Dim aDistPublication As SQLDMO.DistributionPublication
Dim aMrgPullSubs As SQLDMO.MergePullSubscription
Dim aMrgPullSubs2 As SQLDMO.MergePullSubscription2
Dim aJobSvr As SQLDMO.JobServer
Dim aJobSvr2 As SQLDMO.JobServer2
Dim aJob As SQLDMO.Job
Dim sJobID As String
'Dim sPublicationName As String

Dim sSubscriber As String
Dim sPublisher As String
Dim iVar As Integer
Dim aNode As MSComctlLib.Node
Dim aQryResult As SQLDMO.QueryResults
'xDim aMrgSub As SQLDMO.MergeSubscription
'xDim aTmpSub As SQLDMO.MergeSubscription

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo Error_Handler

    sSubscriber = aNode.Text  '"RWEBDB_Sub"
    If (aNode.ForeColor <> lSubPullColr) Then
        Exit Sub
    End If

    'Set aDistPublication = Nothing
    
    'Set aDistPublication = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    
        
        
    'Debug.Print aRep.Distributor.DistributionDatabases(1).AgentsStatus
    
    'aDistPublication.SnapshotAgent = "MIKEM-RWEBDB-RWEBDB-2"
    
    'sWorkDB = "RWEBDB_Sub"
    sPublisher = "RWEBDB_Pub"
    
    If aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).SnapshotAvailable = True Then
        
        If MsgBox("Pull Merger of Database '" & sSubscriber & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
        
        'Print aRep.ReplicationDatabases(3).MergePublications(1).SnapshotAvailable
        'Print aRep.ReplicationDatabases(4).MergePullSubscriptions(1).Publication
        
        'sPublicationName = aRep.ReplicationDatabases(sWorkDB).MergePullSubscriptions(1).Publication
        
        Set aJobSvr = objServer.JobServer
        'Set aJobSvr = aSQLSvr.JobServer2
        
        aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions.Refresh
        
        For iVar = 1 To aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions.Count
            If aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(iVar).Publication = sPublisher Then
                Set aMrgPullSubs = aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(iVar)
                Set aMrgPullSubs2 = aRep.ReplicationDatabases(sSubscriber).MergePullSubscriptions(iVar)
                Exit For
            End If
        Next iVar
        
        
        ''For iVar = 1 To aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions.Count
        ''    If aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions(iVar).SubscriptionDB = sSubscriber Then
        ''        Set aMrgSub = aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions(iVar)
        ''        Exit For
        ''    End If
        ''Next iVar
        'For Each aTmpSub In aRep.ReplicationDatabases(sPublisher).MergePublications(sPublisher).MergeSubscriptions
        '    If aTmpSub.SubscriptionDB = sSubscriber Then
        '        Set aMrgSub = aTmpSub
        '        Exit For
        '    End If
        'Next
        
        
        If Not (aMrgPullSubs Is Nothing) Then
            sJobID = aMrgPullSubs.MergeJobID
        
            Set aJob = aJobSvr.GetJobByID(sJobID)
            aJob.Refresh
            
            Set aQryResult = aJob.EnumHistory
            On Error Resume Next
            
            'SQLDMOJobExecution_Idle=4
            'SQLDMOJobExecution_Executing=1
            Me.MousePointer = vbHourglass
            
            If aJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
                aJob.Invoke
            End If
        
            aJob.Refresh
            Do While aJob.CurrentRunStatus <> SQLDMOJobExecution_Idle '= SQLDMOJobExecution_Executing
                aJob.Refresh
                DoEvents
            Loop
            
            Me.MousePointer = vbDefault
        End If
        'If Not (aMrgSub Is Nothing) Then
        '    sJobID = aMrgSub.MergeJobID
        '
        '    Set aJob = aJobSvr.GetJobByID(sJobID)
        '    Set aQryResult = aJob.EnumHistory
        '    On Error Resume Next
        '    'If aJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
        '        aJob.Invoke
        '    'End If
        '    Set aQryResult = aJob.EnumHistory
        'End If
        
        
    Else
        MsgBox "No snapshot available to merge."
    End If
    
exit_sub:
    If Not (aJob Is Nothing) Then
        Set aJob = Nothing
    End If
    If Not (aMrgPullSubs Is Nothing) Then
        Set aMrgPullSubs = Nothing
    End If
    If Not (aJobSvr Is Nothing) Then
        Set aJobSvr = Nothing
    End If
    
    Exit Sub

Error_Handler:
    MsgBox "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
    Resume exit_sub
End Sub


Private Sub cmdPublish_Click()
Dim sTable As String
Dim sOwner As String
Dim aMrgArticle As MergeArticle
Dim aRepTable As ReplicationTable
Dim sPublication As String
    
    sTable = List1.Text
    
    If MsgBox("Publish table '" & sTable & "'.", vbQuestion + vbYesNo) = vbNo Then
        Exit Sub
    End If

    'Set aRepTable = aRep.ReplicationDatabases(3).ReplicationTables(sTable)
    'sOwner = aRep.ReplicationDatabases(3).ReplicationTables(List1.ListIndex + 1).Owner
    sPublication = TreeView1.SelectedItem.Text
    sOwner = aRep.ReplicationDatabases(sPublication).ReplicationTables(List1.ListIndex + 1).Owner
    'sOwner = aRep.ReplicationDatabases(3).ReplicationTables(sTable).c
    
    Set aMrgArticle = Nothing
    
    Me.MousePointer = vbHourglass
    
    On Error Resume Next
    Err.Clear
    AddToStatus "--Publish Article--"
    Set aMrgArticle = aRep.ReplicationDatabases(sPublication).MergePublications(sPublication).MergeArticles(sTable)
    If Err <> 0 And Err <> &H80045510 Then
        ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
        AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
    Else
        If (aMrgArticle Is Nothing) Then
        
            'Publish Replication Table
            Set aMrgArticle = New MergeArticle
            
            With aMrgArticle
                .Name = sTable
                .ArticleType = SQLDMORep_TableBased
                .SourceObjectName = sTable
                .SourceObjectOwner = sOwner
                .PreCreationMethod = SQLDMOPreArt_DropTable 'SQLDMOPreArt_None
                        
                Err.Clear
                aRep.ReplicationDatabases(sPublication).MergePublications(sPublication).MergeArticles.Add aMrgArticle
                If Err <> 0 Then 'And Err <> &H80045510 Then
                    ErrorMessage Err.Number, Err.Description, Me.Name & ".cmdPublish"
                    AddToStatusErr Err.Number, Err.Description, Me.Name & ".cmdPublish"
                End If
            End With
        End If
    End If
    
    'Set aRep = Nothing
    'Set aRep = aSQLSvr.Replication
    
    'Refresh list
    '=============
    List2.Clear
    For Each aMrgArticle In aRep.ReplicationDatabases(sPublication).MergePublications(sPublication).MergeArticles
        List2.AddItem aMrgArticle.Name
    Next

    Me.MousePointer = vbDefault


'Dim iVar As Integer
'Dim sTable As String
'Dim sOwner As String
'Dim Qry As QueryResults

'    Exit Sub
'
'    'set dmo = new SQLDMO.
'    Set dmoApp = New SQLDMO.Application
'    Debug.Print "Server Count " & dmoApp.SQLServers.Count
'    'set dmoSvrs=dmoApp.SQLServers(0).c
'    'For Each dmoSvr In dmoApp.SQLServers
'
'    'Next
'    Set aSvr = dmoApp.ServerGroups(1).RegisteredServers(2)
'    'Set asvr2 = dmoApp.ListAvailableSQLServers(4)
'
'    Set asvr2 = New SQLServer'
'
'    asvr2.Connect "MIKEM", "sa", "sa"
'    Set aRep = asvr2.Replication'
'
''    Set aMrg = New MergeArticle
'
''    Print aMrg.Description
''    Set aMrg = Nothing
''    Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles("Core Chips Table")
'
'    Set Qry = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1).EnumSnapshotAgentView
'
'    'Publish Replication Tables
'    For iVar = 1 To aRep.ReplicationDatabases(3).ReplicationTables.Count
'
'        sTable = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Name
'        sOwner = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Owner 'dbo
'
'        Set aMrg = Nothing
'        On Error Resume Next
'        Err.Clear
'        Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles(sTable)
'        If Err <> 0 And Err <> &H80045510 Then
'            MsgBox "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
'        Else
'            If (aMrg Is Nothing) Then
'                Set aMrg = New SQLDMO.MergeArticle
'                aMrg.Name = sTable
'                aMrg.ArticleType = SQLDMORep_TableBased
'                aMrg.SourceObjectName = sTable
'                aMrg.SourceObjectOwner = sOwner
'
'                aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg
'            End If
'        End If
'    Next iVar
'
''    aMrg.Name = "Core Chips Table"
''    aMrg.SourceObjectName = "Core Chips Table"
''    'aMrg.SnapshotObjectName = "Core Chips Table"
''    aMrg.ArticleType = SQLDMORep_TableBased
''    aMrg.SourceObjectOwner = "dbo"
''    aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg'
'
End Sub


Private Sub cmdPublishDatabase_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
'Dim aDistPub As SQLDMO.DistributionPublication
'Dim aGoodPub As SQLDMO.DistributionPublication
'Dim aDistArt As SQLDMO.DistributionArticle
Dim aMrgArt As SQLDMO.MergeArticle
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase

    If aRep.Distributor.DistributorInstalled <> True Then
        MsgBox "Distributer is not installed"
        Exit Sub
    End If

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) Then
        If MsgBox("Publish Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    Else
        Exit Sub
    End If
    
    'Set aGoodPub = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    
'x    Set aDistPub = Nothing
'x    Set aDistPub = New SQLDMO.DistributionPublication
'x
'x    With aDistPub
'x        .Name = sDatabase
'x        .PublicationDB = sDatabase
'x        .PublicationType = SQLDMOPublication_Merge
'x        .Description = "Sample Publication Definition"
'x        '.PublicationAttributes = SQLDMOPubAttrib_AllowPull + SQLDMOPubAttrib_AllowAnonymous 'SQLDMOPubAttrib_AllowPush
'x        .PublicationAttributes = SQLDMOPubAttrib_IndependentAgent Or SQLDMOPubAttrib_ImmediateSync Or SQLDMOPubAttrib_AllowAnonymous Or SQLDMOPubAttrib_AllowPull Or SQLDMOPubAttrib_AllowPush
'x        '.PublicationAttributes = .PublicationAttributes Or SQLDMOPubAttrib_AllowPull Or SQLDMOPubAttrib_AllowAnonymous Or SQLDMOPubAttrib_ImmediateSync
'x
'x        '.PublicationAttributes = SQLDMOPubAttrib_AllowPull
'x        '.VendorName = ""
'x
'x'        aRep.Distributor.DistributionPublishers("MIKEM").DistributionPublications.Add aDistPub
'x    End With
    
'x    Set aDistArt = New SQLDMO.DistributionArticle
'x    With aDistArt
'x        .SourceObjectName = "Contactors_Table"
'x        .SourceObjectOwner = "dbo"
'x        .Name = "Contactors_Table"
'x
'x        'aMrgArt.ArticleType = SQLDMORep_TableBased
'x'        aDistPub.DistributionArticles.Add aDistArt
'x    End With
    
    AddToStatus "--Publish Database [" & sDatabase & "]--"
    aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = True
    Set aMergePub = New SQLDMO.MergePublication
    With aMergePub
        .Name = sDatabase
        .Description = "Merge publication of RWEBDB_Pub database from Publisher MIKEM."
        .Enabled = True
        '.PublicationAttributes = SQLDMOPubAttrib_ImmediateSync Or SQLDMOPubAttrib_Default Or SQLDMOPubAttrib_AllowPull Or SQLDMOPubAttrib_AllowAnonymous
        .PublicationAttributes = .PublicationAttributes Or SQLDMOPubAttrib_AllowPull Or SQLDMOPubAttrib_AllowAnonymous
        'aMergePub.PublicationAttributes
        aRep.ReplicationDatabases(sDatabase).MergePublications.Add aMergePub
    End With
    
    
    'aMergePub.SnapshotMethod =
'y    Set aMrgArt = New MergeArticle
'y    With aMrgArt
'y        .ArticleType = SQLDMORep_TableBased
'y        .Name = "Contractors_Table"
'y        .SourceObjectName = "Contractors_Table"
'y        .SourceObjectOwner = "dbo"
'y        .PreCreationMethod = SQLDMOPreArt_None
'y
'y        aMergePub.MergeArticles.Add aMrgArt
'y    End With
    
    TreeView1.Nodes.Clear
    DoEvents
    For Each aRepDBase In aRep.ReplicationDatabases
        Set aNode = TreeView1.Nodes.Add(, , , aRepDBase.Name)
        If aRepDBase.MergePublications.Count <> 0 Then
            If aRepDBase.EnableMergePublishing = True Then
                aNode.ForeColor = lPubColr
                aNode.Bold = bPubBold
            End If
        End If
        
        If aRepDBase.MergePullSubscriptions.Count <> 0 Then
            aNode.ForeColor = lSubColr
            aNode.Bold = bSubBold
        End If
    Next
    
    'aMergePub.
    
    'aRep.Distributor.DistributionPublishers(1).DistributionPublications.Add aDistPub
   '
    'Set aArticle = New SQLDMO.DistributionArticle
    'aArticle.Name = "Contractors Table"
    'aArticle.SourceObjectName = "Contractors Table"
    'aArticle.SourceObjectOwner = "dbo"
    'aDistPub.DistributionArticles.Add aArticle
    
exit_sub:
    If Not (aMrgArt Is Nothing) Then
        Set aMrgArt = Nothing
    End If
    If Not (aMergePub Is Nothing) Then
        Set aMergePub = Nothing
    End If
'x    If Not (aDistPub Is Nothing) Then
'x        Set aDistPub = Nothing
'x    End If
    If Not (aRepDBase Is Nothing) Then
        Set aRepDBase = Nothing
    End If
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
    
    Exit Sub
    
err_handler:
    ErrorMessage Err.Number, Err.Description, Me.Name & "cmdPublishDatabase"
    AddToStatusErr Err.Number, Err.Description, Me.Name & "cmdPublishDatabase"
    Resume exit_sub
End Sub


Private Sub cmdRemoveTables_Click()
Dim iVar As Integer
Dim sTable As String
Dim sOwner As String
Dim Qry As QueryResults

    Exit Sub
    
    'set dmo = new SQLDMO.
    'Set dmoApp = New SQLDMO.Application
    'Debug.Print "Server Count " & dmoApp.SQLServers.Count
    'set dmoSvrs=dmoApp.SQLServers(0).c
    'For Each dmoSvr In dmoApp.SQLServers
        
    'Next
    'Set aSvr = dmoApp.ServerGroups(1).RegisteredServers(2)
    'Set asvr2 = dmoApp.ListAvailableSQLServers(4)
    
    'Set aSQLSvr = New SQLServer

    'aSQLSvr.Connect "MIKEM", "sa", "sa"
    'Set aRep = aSQLSvr.Replication

    aRep.ReplicationDatabases(3).MergePublications(1).Remove
    'aRep.ReplicationDatabases(3).MergePullSubscriptions

'    Set aMrg = New MergeArticle
    
'    Print aMrg.Description
'    Set aMrg = Nothing
'    Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles("Core Chips Table")
    
    Set Qry = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1).EnumSnapshotAgentView
    
    'Publish Replication Tables
    For iVar = 1 To aRep.ReplicationDatabases(3).ReplicationTables.Count
    
        sTable = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Name
        sOwner = aRep.ReplicationDatabases(3).ReplicationTables(iVar).Owner 'dbo
        
        Set aMrg = Nothing
        On Error Resume Next
        Err.Clear
'        Set aMrg = aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles(sTable)
        aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Remove (sTable)
        If Err <> 0 And Err <> &H80045510 Then
            MsgBox "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
        Else
'            If (aMrg Is Nothing) Then
'                Set aMrg = New SQLDMO.MergeArticle
'                aMrg.Name = sTable
'                aMrg.ArticleType = SQLDMORep_TableBased
'                aMrg.SourceObjectName = sTable
'                aMrg.SourceObjectOwner = sOwner
'
'                aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg
'            End If
        End If
    Next iVar
    
'    aMrg.Name = "Core Chips Table"
'    aMrg.SourceObjectName = "Core Chips Table"
'    'aMrg.SnapshotObjectName = "Core Chips Table"
'    aMrg.ArticleType = SQLDMORep_TableBased
'    aMrg.SourceObjectOwner = "dbo"
'    aRep.ReplicationDatabases(3).MergePublications(1).MergeArticles.Add aMrg

End Sub


Private Sub cmdRestore_Click()
Dim aDatabase As SQLDMO.Database
Dim aBackupDevice As SQLDMO.BackupDevice
Dim aNode As MSComctlLib.Node
Dim sDatabase As String
Dim sRestoreFile As String
Dim sPhysicalDB As String
Dim sPhysicalLog As String
Dim sLogicalDB As String
Dim sLogicalLog As String

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler

    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    'If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) Then
        If MsgBox("Restore Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    'Else
    '    Exit Sub
    'End If

    Err.Clear
    dlgFile.CancelError = True
    dlgFile.Filter = "Backup Files (*.bak)|*.bak"
    dlgFile.ShowOpen
    DoEvents
    
    sRestoreFile = dlgFile.FileName
    'Set aDatabase = aSQLSvr.Databases("RWebCopy")
    'Debug.Print aDatabase.Script
    'Debug.Print aDatabase.ScriptTransfer
'    If objServer.BackupDevices.Count = 0 Then
'        Set aBackupDevice = New SQLDMO.BackupDevice
'        aBackupDevice.Name = sDatabase & "_Bak" '"RWebCopy_Bak"
'        aBackupDevice.PhysicalLocation = "C:\Program Files\Microsoft SQL Server\MSSQL\data\" & sDatabase & "_Bakup.Bak"
'        aBackupDevice.Type = SQLDMODevice_DiskDump
'
'        'aBackupDevice.Properties.Count
'        objServer.BackupDevices.Add aBackupDevice
'    'Else
'    '    Set aBackupDevice = aSQLSvr.BackupDevices(1)
'    '    aBackupDevice.Remove
'    End If
    
    Set aRestore = New SQLDMO.Restore
     
    'aRestore.Database = aSQLSvr.BackupDevices(1).ReadBackupHeader.GetColumnString(1, 10)  'sDatabase '"RWebCopy"
    aRestore.Database = sDatabase '"RWeb_Mike"
    aRestore.Action = SQLDMORestore_Database
    
    'aRestore.Devices = aSQLSvr.BackupDevices(1).Name 'sDatabase & "_Bak" 'RWebCopy_Bak"
    aRestore.Files = sRestoreFile 'Database & "_Bakup.Bak"
    'aRestore.RelocateFiles = "[RWeb_Mike_dat]" + "," + "[C:\Program Files\Microsoft SQL Server\MSSQL\data\RWeb_Mike.mdf]" + "," + "[RWeb_Mike_log]" + "," + "[C:\Program Files\Microsoft SQL Server\MSSQL\data\RWeb_Mike.ldf]"
    
    sPhysicalDB = Trim$(objServer.Databases(sDatabase).FileGroups(1).DBFiles(1).PhysicalName)
'MsgBox "Physical DB - " & sPhysicalDB
    sPhysicalLog = Trim$(objServer.Databases(sDatabase).TransactionLog.LogFiles(1).PhysicalName)
'MsgBox "Physical Log - " & sPhysicalLog
        
        
    sLogicalDB = Trim$(objServer.Databases(sDatabase).FileGroups(1).DBFiles(1).Name)
    sLogicalLog = Trim$(objServer.Databases(sDatabase).TransactionLog.LogFiles(1).Name)
        
    On Error Resume Next
'MsgBox "Rows - " & aRestore.ReadFileList(objServer).Rows
'MsgBox "Columns - " & aRestore.ReadFileList(objServer).Columns

'MsgBox "aRestore.RelocateFiles - Starting"
    sLogicalDB = aRestore.ReadFileList(objServer).GetColumnString(1, 1)
'MsgBox "Logical DB - " & sLogicalDB
    sLogicalLog = aRestore.ReadFileList(objServer).GetColumnString(2, 1)
'MsgBox "Logical Log - " & sLogicalLog
    On Error GoTo err_handler
        
    aRestore.RelocateFiles = "[" & sLogicalDB & "]" + "," + "[" & sPhysicalDB & "]" + "," + "[" & sLogicalLog & "]" + "," + "[" & sPhysicalLog & "]"
    
    'aRestore.RelocateFiles = "[" & aRestore.ReadFileList(objServer).GetColumnString(1, 1) & "]" + "," + "[" & sPhysicalDB & "]" + "," + "[" & aRestore.ReadFileList(objServer).GetColumnString(2, 1) & "]" + "," + "[" & sPhysicalLog & "]"
'MsgBox "aRestore.RelocateFiles - Ended"
    
    
    aRestore.ReplaceDatabase = True
    
    aRestore.PercentCompleteNotification = 1
    
    Set frmRestoreProgress = New frmProgress
    frmRestoreProgress.Caption = "Restoring database - " & sDatabase
    frmRestoreProgress.ProgressBar1.Min = 0
    frmRestoreProgress.ProgressBar1.Max = 100
    frmRestoreProgress.ProgressBar1.Value = 0
    frmRestoreProgress.Show
    DoEvents
    
'MsgBox aRestore.RelocateFiles

    aRestore.SQLRestore objServer

exit_sub:
    If Not (frmRestoreProgress Is Nothing) Then
        On Error Resume Next
        Unload frmRestoreProgress
        Set frmRestoreProgress = Nothing
    End If
    
    If Not (aBackupDevice Is Nothing) Then
        Set aBackupDevice = Nothing
    End If
    If Not (aRestore Is Nothing) Then
        Set aRestore = Nothing
    End If
    If Not (aDatabase Is Nothing) Then
        Set aDatabase = Nothing
    End If
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
    
    Exit Sub
    
err_handler:
    If Err.Number <> 32755 Then
        MsgBox Err.Number & ": " & Err.Description & vbCrLf & Err.LastDllError & vbCrLf & Err.Source
    End If
    Resume exit_sub

End Sub


Private Sub cmdSnapshot_Click()
Dim sTable As String
Dim sOwner As String
Dim aMrgArticle As MergeArticle
Dim aRepTable As ReplicationTable
Dim aSS As Schedule
Dim aSchedule As SQLDMO.Schedule

Dim aDistPublication As SQLDMO.DistributionPublication
Dim aMrgPullSubs As SQLDMO.MergePullSubscription

Dim aStr As String
Dim aJobSvr As JobServer
Dim aJobShedule As JobSchedule
Dim sJobID As String
Dim aJob As SQLDMO.Job

Dim sWorkDB As String
Dim sPublisher As String
Dim iVar As Integer
Dim sPublication As String
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase

    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo Error_Handler
    
    sPublication = aNode.Text '"RWEBDB"

    If (aNode.ForeColor = lPubColr) Then
        If MsgBox("Snapshot of Database '" & sPublication & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    Else
        Exit Sub
    End If

    sPublisher = objServer.Name '"MIKEM"
    'sPublication = "RWEBDB"

    Set aDistPublication = Nothing
    
    'Set aDistPublication = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    'Set aDistPublication = aRep.Distributor.DistributionPublishers(sPublisher).DistributionPublications(sPublication)
    
        
        
    'Debug.Print aRep.Distributor.DistributionDatabases(1).AgentsStatus
    
    'aDistPublication.SnapshotAgent = "MIKEM-RWEBDB-RWEBDB-2"
    
    sJobID = ""
    sJobID = aRep.ReplicationDatabases(sPublication).MergePublications(sPublication).SnapshotJobID
    
    Set aJobSvr = objServer.JobServer
    Set aJob = Nothing
    'Set aJob = aJobSvr.Jobs(aDistPublication.SnapshotAgent)
    Set aJob = aJobSvr.GetJobByID(sJobID)
    Me.MousePointer = vbHourglass
    aJob.Refresh
    If aJob.CurrentRunStatus = SQLDMOJobExecution_Idle Then
        aJob.Invoke
    End If
    
        aJob.Refresh
        'Debug.Print aJob.CurrentRunStatus
        Do While aJob.CurrentRunStatus <> SQLDMOJobExecution_Idle '= SQLDMOJobExecution_Executing
            aJob.Refresh
        '    Debug.Print aJob.CurrentRunStatus
            DoEvents
        Loop
    
    Me.MousePointer = vbDefault
    
exit_sub:
    Exit Sub

Error_Handler:
    MsgBox "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
    Resume exit_sub
End Sub


Private Sub cmdSubscribeDatabase_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
Dim aMergePullSub As SQLDMO.MergePullSubscription
Dim aMergeSub As SQLDMO.MergeSubscription
Dim aDistPub As SQLDMO.DistributionPublication
Dim aGoodPub As SQLDMO.DistributionPublication
Dim aArticle As SQLDMO.DistributionArticle
Dim aMrgArt As SQLDMO.MergeArticle
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim aRepSecurity As SQLDMO.ReplicationSecurity
Dim aDistSub As SQLDMO.DistributionSubscription

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) Then
        If MsgBox("Subscribe Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    Else
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    Set aMergePullSub = New SQLDMO.MergePullSubscription
    'aMergeSub.Name = sDatabase

    
    'aMergePullSub.SubscriptionType = SQLDMOSubscription_Pull
    'aMergePullSub.PublicationDB = "RWEBDB_Pub"
    'aMergePullSub.Distributor = "MIKEM"
    'aMergePullSub.Publication = "RWEBDB_Pub"
    'aMergePullSub.Publisher = "MIKEM"
    'aMergePullSub.SubscriberSecurityMode = SQLDMOSecurity_Normal
    'aMergePullSub.SubscriberLogin = "sa"
    'aMergePullSub.SubscriberPassword = "sa"
    '
    'aMergePullSub.DistributorSecurity.SecurityMode = SQLDMOReplSecurity_Normal
    'aMergePullSub.DistributorSecurity.StandardLogin = "sa"
    'aMergePullSub.DistributorSecurity.StandardPassword = "sa"
    'aMergePullSub.PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
    'aMergePullSub.PublisherSecurity.StandardLogin = "sa"
    'aMergePullSub.PublisherSecurity.StandardPassword = "sa"
    '
    'aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions.Add aMergePullSub
    
    Set aMergeSub = New SQLDMO.MergeSubscription
    With aMergeSub
        .SubscriptionDB = sDatabase
        '.SubscriptionType = SQLDMOSubscription_Push    'Pull
        .Subscriber = objServer.Name '"MIKEM"
        .SyncType = SQLDMOSubSync_Auto
        
       ' aMergeSub.PublicationDB = "RWEBDB_Pub"
       ' aMergeSub.Distributor = "MIKEM"
       ' aMergeSub.Publication = "RWEBDB_Pub"
       ' aMergeSub.Publisher = "MIKEM"
       ' aMergeSub.SubscriberSecurityMode = SQLDMOSecurity_Normal
       ' aMergeSub.SubscriberLogin = "sa"
       ' aMergeSub.SubscriberPassword = "sa"
       '
       ' aMergeSub.DistributorSecurity.SecurityMode = SQLDMOReplSecurity_Normal
       ' aMergeSub.DistributorSecurity.StandardLogin = "sa"
       ' aMergeSub.DistributorSecurity.StandardPassword = "sa"
       ' aMergeSub.PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
       ' aMergeSub.PublisherSecurity.StandardLogin = "sa"
       ' aMergeSub.PublisherSecurity.StandardPassword = "sa"
        
        'aRep.ReplicationDatabases(sDatabase).MergeSubscriptions.Add aMergeSub
        aRep.ReplicationDatabases("RWEBDB_Pub").MergePublications("RWEBDB_Pub").MergeSubscriptions.Add aMergeSub
        
    End With
    
    'aRep.Distributor.DistributionPublishers(1).Name
    
   ' Set aDistSub = New SQLDMO.DistributionSubscription
   ' aDistSub.SubscriptionType = SQLDMOSubscription_Pull
   ' aDistSub.SubscriptionDB = sDatabase
   '
   ' aRep.Distributor.DistributionPublishers(1).DistributionPublications(2).DistributionSubscriptions.Add aDistSub
    
    TreeView1.Nodes.Clear
    DoEvents
    For Each aRepDBase In aRep.ReplicationDatabases
        Set aNode = TreeView1.Nodes.Add(, , , aRepDBase.Name)
        If aRepDBase.MergePublications.Count <> 0 Then
            If aRepDBase.EnableMergePublishing = True Then
                aNode.ForeColor = lPubColr
                aNode.Bold = bPubBold
            End If
        End If
        If aRepDBase.MergePullSubscriptions.Count <> 0 Then
            aNode.ForeColor = lSubColr
            aNode.Bold = bSubBold
        End If
    Next
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub cmdSubscribePull_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
Dim aMergePullSub As SQLDMO.MergePullSubscription
Dim aMergeSub As SQLDMO.MergeSubscription
Dim aDistPub As SQLDMO.DistributionPublication
Dim aGoodPub As SQLDMO.DistributionPublication
Dim aArticle As SQLDMO.DistributionArticle
Dim aMrgArt As SQLDMO.MergeArticle
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim aRepSecurity As SQLDMO.ReplicationSecurity
Dim aDistSub As SQLDMO.DistributionSubscription
Dim sPub As String
Dim sSub As String
Dim aRegSub As SQLDMO.RegisteredSubscriber

Dim frmPubConnect As frmPublisher

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.ForeColor <> lPubColr) And (aNode.ForeColor <> lSubColr) And (aNode.ForeColor <> lSubPullColr) Then
        If MsgBox("Pull Subscribe Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    Else
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    AddToStatus "--Subscribe Pull--"
    Set frmPubConnect = New frmPublisher
    Screen.MousePointer = vbDefault
    frmPubConnect.Show vbModal, Me
    
Screen.MousePointer = vbDefault
Exit Sub

    Set aMergePullSub = New SQLDMO.MergePullSubscription
    With aMergePullSub
        '.Name = sDatabase
        
        .SubscriberType = SQLDMOMergeSubscriber_Default
        .SubscriptionType = SQLDMOSubscription_Pull
        .SyncType = SQLDMOSubSync_Auto
        
        .Publisher = objServer.Name ' "MIKEM"
        .Publication = "RWEBDB_Pub"
        .PublicationDB = "RWEBDB_Pub"
        
        .Distributor = objServer.Name ' "MIKEM"
        
        .SubscriberSecurityMode = SQLDMOSecurity_Normal
        .SubscriberLogin = objServer.TrueLogin
        .SubscriberPassword = objServer.Password
        
        .DistributorSecurity.SecurityMode = SQLDMOReplSecurity_Normal
        .DistributorSecurity.StandardLogin = objServer.TrueLogin
        .DistributorSecurity.StandardPassword = objServer.Password
        
        .PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
        .PublisherSecurity.StandardLogin = objServer.TrueLogin
        .PublisherSecurity.StandardPassword = objServer.Password
        
        aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions.Add aMergePullSub
    End With
    
    Set aDistSub = New SQLDMO.DistributionSubscription
    With aDistSub
        .Subscriber = objServer.Name ' "MIKEM"
        .SubscriptionType = SQLDMOSubscription_Pull
        .SubscriptionDB = sDatabase
        'Debug.Print .Name
    End With
    
    'aRep.Distributor.DistributionPublishers("MIKEM").RegisteredSubscribers.Add("RWEBDB_Pub").rDistributionSubscriptions.Add aDistSub
    Set aRegSub = New SQLDMO.RegisteredSubscriber
    aRegSub.Name = objServer.Name ' "MIKEM"
    aRep.Publisher.RegisteredSubscribers.Add aRegSub
    
    'aRep.ReplicationDatabases("RWEBDB_Pub").EnableMergeSubscription "MIKEM", sDatabase, "RWEBDB_Pub", SQLDMOSubscription_Pull, SQLDMOSubSync_Auto, SQLDMOMergeSubscriber_Default
    aRep.ReplicationDatabases("RWEBDB_Pub").EnableMergeSubscription objServer.Name, sDatabase, "RWEBDB_Pub", SQLDMOSubscription_Pull, SQLDMOSubSync_Auto, SQLDMOMergeSubscriber_Default
    
    'Set aMergeSub = New sqldmo.MergeSubscription
       ' aMergeSub.PublicationDB = "RWEBDB_Pub"
       ' aMergeSub.Distributor = "MIKEM"
       ' aMergeSub.Publication = "RWEBDB_Pub"
       ' aMergeSub.Publisher = "MIKEM"
       ' aMergeSub.SubscriberSecurityMode = SQLDMOSecurity_Normal
       ' aMergeSub.SubscriberLogin = "sa"
       ' aMergeSub.SubscriberPassword = "sa"
       '
       ' aMergeSub.DistributorSecurity.SecurityMode = SQLDMOReplSecurity_Normal
       ' aMergeSub.DistributorSecurity.StandardLogin = "sa"
       ' aMergeSub.DistributorSecurity.StandardPassword = "sa"
       ' aMergeSub.PublisherSecurity.SecurityMode = SQLDMOReplSecurity_Normal
       ' aMergeSub.PublisherSecurity.StandardLogin = "sa"
       ' aMergeSub.PublisherSecurity.StandardPassword = "sa"
        
        'aRep.ReplicationDatabases(sDatabase).MergeSubscriptions.Add aMergeSub
    '    aRep.ReplicationDatabases("RWEBDB_Pub").MergePublications("RWEBDB_Pub").MergeSubscriptions.Add aMergeSub
        
    'aRep.Distributor.DistributionPublishers(1).Name
    
   '
   ' aRep.Distributor.DistributionPublishers(1).DistributionPublications(2).DistributionSubscriptions.Add aDistSub
    
    TreeView1.Nodes.Clear
    DoEvents
    For Each aRepDBase In aRep.ReplicationDatabases
        sPub = aRepDBase.Name
        Set aNode = TreeView1.Nodes.Add(, , sPub, sPub)
        aNode.Expanded = True
        
        If aRepDBase.MergePublications.Count <> 0 Then
            If aRepDBase.EnableMergePublishing = True Then
                aNode.ForeColor = lPubColr
                aNode.Bold = bPubBold
            End If
        
            For Each aMergeSub In aRepDBase.MergePublications(sPub).MergeSubscriptions
                sSub = aMergeSub.SubscriptionDB
                Set aNode = TreeView1.Nodes.Add(aNode.Key, tvwChild, sPub & "/" & sSub, sSub)
                aNode.ForeColor = lSubColr
                aNode.Bold = bSubBold
                'aNode.EnsureVisible = True
                aNode.Expanded = True
            Next
        End If
        
        If aRepDBase.MergePullSubscriptions.Count <> 0 Then
            aNode.ForeColor = lSubPullColr
            aNode.Bold = bSubPullBold
        End If
    Next
    
    Screen.MousePointer = vbDefault
    
End Sub


Private Sub cmdUninstallDistributor_Click()

    On Error GoTo err_handler
    
    Screen.MousePointer = vbHourglass
    
    
    DoEvents
    If aRep.Distributor.DistributorInstalled = False Then
        Exit Sub
    End If
    
    AddToStatus "--Uninstall Distributor--"
    
    If aRep.Distributor.DistributionDatabases.Count > 0 Then
        'aRep.Distributor.DistributionDatabases("RWeb_Dist").AgentsStatus
        On Error Resume Next
        aRep.Publisher.Uninstall
        If Err.Number <> 0 Then
            AddToStatus Err.Number & ": " & Err.Description & vbCrLf & "aRep.Publisher.Uninstall"
        End If
        'aRep.Distributor.DistributionDatabases("RWeb_Dist").Remove
    End If
    On Error Resume Next
    aRep.Distributor.Uninstall
    If Err.Number <> 0 Then
        AddToStatus Err.Number & ": " & Err.Description & vbCrLf & "aRep.Distributor.Uninstall"
    End If

    On Error Resume Next
    aRep.Uninstall False
    If Err.Number <> 0 Then
        AddToStatus Err.Number & ": " & Err.Description & vbCrLf & "aRep.Publisher.Uninstall"
    End If
        
    On Error Resume Next
    aRep.Distributor.CleanUpDistributionPublisherByName objServer.TrueName
    If Err.Number <> 0 Then
        AddToStatus Err.Number & ": " & Err.Description & vbCrLf & "aRep.Publisher.Uninstall"
    End If
    
    
exit_sub:
    
    Screen.MousePointer = vbDefault
    Exit Sub

err_handler:
    MsgBox Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & Me.Name & ".cmdUninstallDistributor"
    AddToStatus Err.Number & ": " & Err.Description & vbCrLf & Me.Name & ".cmdUninstallDistributor"
    Resume exit_sub
End Sub


Private Sub cmdUnPublishDatabase_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
Dim aDistPub As SQLDMO.DistributionPublication
Dim aGoodPub As SQLDMO.DistributionPublication
Dim aArticle As SQLDMO.DistributionArticle
Dim aMrgArt As SQLDMO.MergeArticle
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.ForeColor = lPubColr) Then
        If MsgBox("Un-Publish Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    Else
        Exit Sub
    End If
    
    aRep.ReplicationDatabases(sDatabase).MergePublications.Remove (sDatabase)
    aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = False
    'aRep.ReplicationDatabases(sDatabase).AllowMergePublication = False
    'aRep.Distributor.DistributionPublishers("MIKEM").DistributionPublications.Remove (sDatabase)
    
    TreeView1.Nodes.Clear
    For Each aRepDBase In aRep.ReplicationDatabases
        Set aNode = TreeView1.Nodes.Add(, , , aRepDBase.Name)
        'aRepDBase.AllowMergePublication = False
        'aRep.Distributor.DistributionPublishers.Count
        
        If aRepDBase.MergePublications.Count <> 0 Then
            If aRepDBase.EnableMergePublishing = True Then
                aNode.ForeColor = lPubColr
                aNode.Bold = bPubBold
            End If
        End If
        If aRepDBase.MergePullSubscriptions.Count <> 0 Then
            aNode.ForeColor = lSubColr
            aNode.Bold = bSubBold
        End If
    Next
    
Exit Sub

    Set aGoodPub = aRep.Distributor.DistributionPublishers(1).DistributionPublications(1)
    'Set aDistPub.r = Nothing
    Set aDistPub = New SQLDMO.DistributionPublication
    
    aDistPub.Name = sDatabase
    aDistPub.PublicationDB = sDatabase
    aDistPub.PublicationType = SQLDMOPublication_Merge
    
    'aDistPub.PublicationAttributes
    'aDistPub.VendorName
    aRep.ReplicationDatabases(sDatabase).EnableMergePublishing = True
    Set aMergePub = New SQLDMO.MergePublication
    aMergePub.Name = sDatabase
    aMergePub.Description = "Merge publication of RWEBDB_Pub database from Publisher MIKEM."
    aMergePub.Enabled = True
    'aMergePub.PublicationAttributes
    
    'aMergePub.SnapshotMethod =
    Set aMrgArt = New MergeArticle
    aMrgArt.ArticleType = SQLDMORep_TableBased
    aMrgArt.Name = "Contractors Table"
    aMrgArt.SourceObjectName = "Contractors Table"
    aMrgArt.SourceObjectOwner = "dbo"
    aMergePub.MergeArticles.Add aMrgArt
    
    'aMergePub.
    
    'aRep.Distributor.DistributionPublishers(1).DistributionPublications.Add aDistPub
   '
    'Set aArticle = New SQLDMO.DistributionArticle
    'aArticle.Name = "Contractors Table"
    'aArticle.SourceObjectName = "Contractors Table"
    'aArticle.SourceObjectOwner = "dbo"
    'aDistPub.DistributionArticles.Add aArticle
End Sub


Private Sub cmdUnSubscribeDatabase_Click()
Dim sDatabase As String
Dim aMergePub As SQLDMO.MergePublication
Dim aDistPub As SQLDMO.DistributionPublication
Dim aGoodPub As SQLDMO.DistributionPublication
Dim aArticle As SQLDMO.DistributionArticle
Dim aMrgArt As SQLDMO.MergeArticle
Dim iVar
Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim sSubName As String
Dim sPubName As String

    'TreeView1.Index
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    'sDatabase = TreeView1.SelectedItem.Text
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    On Error GoTo err_handler
    
    sDatabase = aNode.Text
    'If TreeView1.SelectedItem.Bold = False Then
    If (aNode.ForeColor = lSubColr) Or (aNode.ForeColor = lSubPullColr) Then
        If MsgBox("Un-Subscribe Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    Else
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    'aRep.ReplicationDatabases(sDatabase).MergePublications.Remove (sDatabase)
    sSubName = aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions(1).Name
    sPubName = aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions(1).PublicationDB
    aRep.ReplicationDatabases(sDatabase).MergePullSubscriptions.Remove 1
    'aRep.ReplicationDatabases(sPubName).DisableMergeSubscription sSubName, sDatabase, sPubName
    
    'aRep.ReplicationDatabases(sPubName).DisableMergeSubscription "MIKEM", sDatabase, sPubName
    aRep.ReplicationDatabases(sPubName).DisableMergeSubscription objServer.Name, sDatabase, sPubName
    
show_databases:
    TreeView1.Nodes.Clear
    For Each aRepDBase In aRep.ReplicationDatabases
        Set aNode = TreeView1.Nodes.Add(, , , aRepDBase.Name)
        If aRepDBase.MergePublications.Count <> 0 Then
            If aRepDBase.EnableMergePublishing = True Then
                aNode.ForeColor = lPubColr
                aNode.Bold = bPubBold
            End If
        End If
        If aRepDBase.MergePullSubscriptions.Count <> 0 Then
            aNode.ForeColor = lSubColr
            aNode.Bold = bSubBold
        End If
    Next
    
    
exit_sub:
    Screen.MousePointer = vbDefault
    Exit Sub

err_handler:
    If Err.Number = &H800436E7 Then
        Resume show_databases
    End If
    
    MsgBox Err.Number & ": " & Err.Description
    Resume exit_sub
End Sub




Private Sub Form_Load()
Dim iVar As Integer
Dim sTable As String
Dim sOwner As String
Dim Qry As QueryResults
Dim aRepTable As ReplicationTable
Dim aMrgArticle As MergeArticle

Dim aNode As MSComctlLib.Node
Dim aRepDBase As SQLDMO.ReplicationDatabase
Dim sVersion As String
Dim sPub As String
Dim ssSub As String
Dim sSub As String
Dim aMrgSub As SQLDMO.MergeSubscription

    
    bPubBold = True
    lPubColr = &HC0& '&H80
    
    bSubBold = True
    lSubColr = &H8000& '&HC000&

    bSubPullBold = True
    lSubPullColr = &H8080&     '&H0000C0C0&

    Show
    DoEvents
    
    Screen.MousePointer = vbHourglass
    DoEvents
    
    'set dmo = new SQLDMO.
'    Set dmoApp = New SQLDMO.Application
    'set dmoSvrs=dmoApp.SQLServers(0).c
    'For Each dmoSvr In dmoApp.SQLServers
        
    'Next
    'Set aSvr = dmoApp.ServerGroups(1).RegisteredServers("STENSRV2")
'    Set aSvr = dmoApp.ServerGroups(1).RegisteredServers("MIKEM")
    'Set aSvr = dmoApp.ServerGroups(1).RegisteredServers("DAVIDFJ")
    'Set asvr2 = dmoApp.ListAvailableSQLServers(4)
    
'    Set aSQLSvr = New SQLServer

'    aSQLSvr.Connect aSvr.Name, "sa", "sa"
    
    With objServer
        lblConnection.Caption = .Name
        lblConnection.ToolTipText = "Version - " & .VersionMajor & "." & .VersionMinor
        sVersion = .VersionString
        sVersion = Replace(sVersion, vbTab, "")
        sVersion = Replace(sVersion, vbLf, vbCrLf)
    End With
    
    txtServer.Text = sVersion
    DoEvents
    
    Set aRep = objServer.Replication

    Screen.MousePointer = vbHourglass

    
    
    TreeView1.Nodes.Clear
    For Each aRepDBase In aRep.ReplicationDatabases
        sPub = aRepDBase.Name
        Set aNode = TreeView1.Nodes.Add(, , sPub, sPub)
        aNode.Expanded = True
        
        If aRepDBase.MergePublications.Count <> 0 Then
            If aRepDBase.EnableMergePublishing = True Then
                aNode.ForeColor = lPubColr
                aNode.Bold = bPubBold
            End If
            
            For Each aMrgSub In aRepDBase.MergePublications(sPub).MergeSubscriptions
                sSub = aMrgSub.SubscriptionDB
                Set aNode = TreeView1.Nodes.Add(aNode.Key, tvwChild, sPub & "/" & sSub, sSub)
                aNode.ForeColor = lSubColr
                aNode.Bold = bSubBold
                'aNode.EnsureVisible = True
                aNode.Expanded = True
            Next
            
        End If
        
        If aRepDBase.MergePullSubscriptions.Count <> 0 Then
            aNode.ForeColor = lSubPullColr
            aNode.Bold = bSubPullBold
        End If
        DoEvents
    Next
    
    Screen.MousePointer = vbDefault
    
    If Not (aNode Is Nothing) Then
        Set aNode = Nothing
    End If
    
    
End Sub


Private Sub Form_Unload(Cancel As Integer)
    If Not (objServer Is Nothing) Then
        objServer.DisConnect
        objServer.Close
        Set objServer = Nothing
    End If

    If Not (dmoApp Is Nothing) Then
        dmoApp.Quit
        Set dmoApp = Nothing
    End If
    
    'End
End Sub


Private Sub TreeView1_NodeClick(ByVal Node As MSComctlLib.Node)
Dim aRepTable As SQLDMO.ReplicationTable
Dim aMrgArticle As SQLDMO.MergeArticle
Dim aNode As MSComctlLib.Node
Dim sDatabase As String
    
    On Error Resume Next
    Err.Clear
    Set aNode = TreeView1.SelectedItem
    If Err <> 0 Or (aNode Is Nothing) Then
        Exit Sub
    End If
    On Error GoTo 0
    
    sDatabase = aNode.Text
    If (aNode.ForeColor = lPubColr) Then
        'If MsgBox("Un-Publish Database '" & sDatabase & "'.", vbQuestion + vbYesNo) = vbNo Then
        '    Exit Sub
        'End If
    Else
        Exit Sub
    End If

    'Publish Replication Tables
    'For iVar = 1 To aRep.ReplicationDatabases(3).ReplicationTables.Count
    List1.Clear
    For Each aRepTable In aRep.ReplicationDatabases(sDatabase).ReplicationTables
        List1.AddItem aRepTable.Name
    Next
    
    List2.Clear
    For Each aMrgArticle In aRep.ReplicationDatabases(sDatabase).MergePublications(sDatabase).MergeArticles
        List2.AddItem aMrgArticle.Name
    Next

End Sub
