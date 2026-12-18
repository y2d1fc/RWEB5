VERSION 5.00
Begin VB.Form frmSyncHistory 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Synchronization History"
   ClientHeight    =   7500
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7740
   Icon            =   "frmSyncHistory.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7500
   ScaleWidth      =   7740
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Copy to Clipboard"
      Height          =   405
      Left            =   3030
      TabIndex        =   2
      Top             =   7020
      Width           =   1425
   End
   Begin VB.TextBox Text1 
      Height          =   6855
      Left            =   60
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   60
      Width           =   7635
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "Refresh"
      Default         =   -1  'True
      Height          =   405
      Left            =   1500
      TabIndex        =   1
      Top             =   7020
      Width           =   1305
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   405
      Left            =   4680
      TabIndex        =   3
      Top             =   7020
      Width           =   1305
   End
End
Attribute VB_Name = "frmSyncHistory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public sJobID As String

Dim objJob As SQLDMO.Job
Dim objServer As Object


Private Sub cmdClose_Click()
    Unload Me
End Sub


'Private Sub cmdEmailRWEB_Click()
'MAPISession1.SignOn
'
'MAPIMessages1.SessionID = MAPISession1.SessionID
'MAPIMessages1.Compose
'MAPIMessages1.RecipAddress = "Support@r-web.com"
''MAPIMessages1.ResolveName
'MAPIMessages1.MsgSubject = "Synchronisation History"
'MAPIMessages1.MsgNoteText = Text1.Text
'MAPIMessages1.RecipType = 1   'To
'MAPIMessages1.RecipDisplayName = "Support"
'MAPIMessages1.Send True
'
'MAPISession1.SignOff
''MAPISession1.UserName = ""
'End Sub

Private Sub cmdRefresh_Click()
    ShowJob
End Sub


Private Sub Command1_Click()
    Clipboard.SetText Text1.Text
End Sub


Private Sub Form_Load()
   FontFormControls Me
    Text1.Locked = True
    ShowJob
End Sub


Private Sub Form_Unload(Cancel As Integer)
    
    If Not (objJob Is Nothing) Then
        Set objJob = Nothing
    End If

End Sub


Private Sub ShowJob()
Dim sTxt As String
Dim aJob As SQLDMO.Job
Dim lRow As Long, lCol As Long
Dim nRows As Long, nCols As Long
Dim objQryResults As SQLDMO.QueryResults
Dim sServer As String
Dim sSubscriberDB As String
Dim sLogin As String
Dim sPassword As String

    Set objServer = CreateObject("SQLDMO.SQLServer") 'New SQLDMO.SQLServer
    sServer = cnRweb.Properties("Data Source")
    sSubscriberDB = cnRweb.Properties("Initial Catalog")
    
    If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
        sLogin = cnRweb.Properties("User ID").Value         '(RWEB_Login)
        sPassword = cnRweb.Properties("Password").Value     '(power)
    End If
    
    'objServer.Connect sServer, "RWEB_Login", "power"
    objServer.Connect sServer, sLogin, sPassword
    
    sJobID = objServer.Replication.ReplicationDatabases(sSubscriberDB).MergePullSubscriptions(1).MergeJobID

    'Set objJob = objServer.JobServer.Jobs(sJobID)
    sTxt = ""
    Text1.Text = sTxt
    DoEvents
    
    'objServer.JobServer.Refresh
    
    For Each aJob In objServer.JobServer.Jobs
        If aJob.JobID = sJobID Then
            Set objJob = aJob
            Exit For
        End If
    Next
    
    If objJob Is Nothing Then
        Exit Sub
    End If

    'sTxt = sTxt & "Category=" & objJob.Category & vbCrLf
    'sTxt = sTxt & "JobID=" & objJob.JobID & vbCrLf
    'sTxt = sTxt & "Name=" & objJob.Name & vbCrLf
    
'objJob.CurrentRunRetryAttempt
'objJob.CurrentRunStatus
'objJob.CurrentRunStep
'objJob.Description
    'objJob.CurrentRunStatus
    sTxt = sTxt & "Current Run Status="
    Select Case objJob.CurrentRunStatus
        Case SQLDMOJobExecution_Unknown '0
            sTxt = sTxt & "Unknown"
        Case SQLDMOJobExecution_Executing '1
            sTxt = sTxt & "Executing"
        Case SQLDMOJobExecution_WaitingForWorkerThread '2
            sTxt = sTxt & "WaitingForWorkerThread"
        Case SQLDMOJobExecution_BetweenRetries '3
            sTxt = sTxt & "_BetweenRetries"
        Case SQLDMOJobExecution_Idle '4
            sTxt = sTxt & "Idle"
        Case SQLDMOJobExecution_Suspended '5
            sTxt = sTxt & "Suspended"
        Case SQLDMOJobExecution_WaitingForStepToFinish '6
            sTxt = sTxt & "WaitingForStepToFinish"
        Case SQLDMOJobExecution_PerformingCompletionActions '7
            sTxt = sTxt & "PerformingCompletionActions"
        Case Else
            sTxt = sTxt & "Unknown"
    End Select
    
    sTxt = sTxt & vbCrLf
    
    sTxt = sTxt & "LastRunOutcome="
    Select Case objJob.LastRunOutcome
        Case SQLDMOJobOutcome_Failed
            sTxt = sTxt & "Failed" '=0
        Case SQLDMOJobOutcome_Succeeded
            sTxt = sTxt & "Succeeded" '=1
        Case SQLDMOJobOutcome_Cancelled
            sTxt = sTxt & "Cancelled" '=3
        Case SQLDMOJobOutcome_InProgress
            sTxt = sTxt & "InProgress" '=4
        Case SQLDMOJobOutcome_Unknown
            sTxt = sTxt & "Unknown" '=5
        Case Else
            sTxt = sTxt & "Unknown"
    End Select
'SQLDMOJobOutcome_Cancelled  3   Execution canceled by user action.
'SQLDMOJobOutcome_Failed 0   Execution failed.
'SQLDMOJobOutcome_InProgress 4   Job or job step is executing.
'SQLDMOJobOutcome_Succeeded  1   Execution succeeded.
'SQLDMOJobOutcome_Unknown    5   Unable to determine execution state.
    sTxt = sTxt & vbCrLf

    sTxt = sTxt & "LastRunDate=" & objJob.LastRunDate & vbCrLf
    sTxt = sTxt & "LastRunTime=" & objJob.LastRunTime & vbCrLf
'    sTxt = sTxt & "NextRunTime=" & objJob.NextRunTime & vbCrLf
'    sTxt = sTxt & "NextRunDate=" & objJob.NextRunDate & vbCrLf
    sTxt = sTxt & vbCrLf
    
    
    Set objQryResults = objJob.EnumHistory
    nRows = objQryResults.Rows
    'nCols = objQryResults.Columns
    'For lCol = 1 To nCols
    '    Debug.Print objQryResults.ColumnName(lCol) & vbTab;
    'Next
    'Debug.Print "" 'vbCrLf
    
    'SQLDMO_JOBOUTCOME_TYPE.

    Dim lJobOutcome As SQLDMO_JOBOUTCOME_TYPE
    
    For lRow = 1 To nRows
        lJobOutcome = objQryResults.GetColumnLong(lRow, 9)
        
        If lJobOutcome <> SQLDMOJobOutcome_InProgress Then
            Select Case lJobOutcome
                Case SQLDMOJobOutcome_Cancelled   '3
                    sTxt = sTxt & vbCrLf & "Run Status: Cancelled"
                Case SQLDMOJobOutcome_Failed      '0
                    sTxt = sTxt & vbCrLf & "Run Status: Failed"
                Case SQLDMOJobOutcome_InProgress  '4
                    'sTxt = sTxt & vbCrLf & "Run Status: InProgress" & vbCrLf
                Case SQLDMOJobOutcome_Succeeded   '1
                    sTxt = sTxt & vbCrLf & "Run Status: Succeeded"
                Case SQLDMOJobOutcome_Unknown     '5
                    sTxt = sTxt & vbCrLf & "Run Status: Unknown"
                Case Else
                    sTxt = sTxt & vbCrLf & "Run Status: Unknown (" & lJobOutcome & ")"
            End Select
            sTxt = sTxt & " " & objQryResults.GetColumnString(lRow, 10)
            sTxt = sTxt & " " & objQryResults.GetColumnString(lRow, 11)
            sTxt = sTxt & vbCrLf
        End If
        
        sTxt = sTxt & objQryResults.GetColumnString(lRow, 8) & vbCrLf 'Message
        
        'Debug.Print lRow & " : "; objQryResults.GetColumnString(lRow, 11) & " || " & objQryResults.GetColumnString(lRow, 8)
        'For lCol = 1 To nCols
        '    Debug.Print objQryResults.GetColumnString(lRow, lCol) & vbTab;
        'Next
        '
        'Debug.Print "" 'vbCrLf
    
    Next lRow
    
'    nRows = objQryResults.Rows
'    nCols = objQryResults.Columns
'
'    For lCol = 1 To nCols
'        Debug.Print objQryResults.ColumnName(lCol) & vbTab
'        For lRow = 1 To nRows
'            Debug.Print objQryResults.GetColumnString(lRow, lCol) & vbTab
'        Next lRow
'        Debug.Print "" 'vbCrLf
'    Next
'    Debug.Print "" 'vbCrLf
    
    
    
    sTxt = sTxt & vbCrLf
    
    Text1.Text = sTxt
End Sub

