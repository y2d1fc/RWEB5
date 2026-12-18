VERSION 5.00
Begin VB.Form frmJobs 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "View Job"
   ClientHeight    =   5490
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6780
   Icon            =   "frmJobs.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5490
   ScaleWidth      =   6780
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   3660
      TabIndex        =   2
      Top             =   4920
      Width           =   1245
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "Refresh"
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
      Height          =   465
      Left            =   2100
      TabIndex        =   1
      Top             =   4920
      Width           =   1245
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4305
      Left            =   180
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   240
      Width           =   6405
   End
End
Attribute VB_Name = "frmJobs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public sJobID As String

Dim objJob As SQLDMO.Job


Private Sub cmdClose_Click()
    Unload Me
End Sub


Private Sub cmdRefresh_Click()
    ShowJob
End Sub


Private Sub Form_Load()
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
Dim sInstID As String
Dim sRunTime As String
Dim sTmpRunTime As String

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

    sTxt = sTxt & "Category=" & objJob.Category & vbCrLf
    sTxt = sTxt & "JobID=" & objJob.JobID & vbCrLf
    sTxt = sTxt & "Name=" & objJob.Name & vbCrLf
    
'objJob.CurrentRunRetryAttempt
'objJob.CurrentRunStatus
'objJob.CurrentRunStep
'objJob.Description
    'objJob.CurrentRunStatus
    sTxt = sTxt & "CurrentRunStatus="
    Select Case objJob.CurrentRunStatus
        Case SQLDMOJobExecution_Unknown '0
            sTxt = sTxt & "SQLDMOJobExecution_Unknown"
        Case SQLDMOJobExecution_Executing '1
            sTxt = sTxt & "SQLDMOJobExecution_Executing"
        Case SQLDMOJobExecution_WaitingForWorkerThread '2
            sTxt = sTxt & "SQLDMOJobExecution_WaitingForWorkerThread"
        Case SQLDMOJobExecution_BetweenRetries '3
            sTxt = sTxt & "SQLDMOJobExecution_BetweenRetries"
        Case SQLDMOJobExecution_Idle '4
            sTxt = sTxt & "SQLDMOJobExecution_Idle"
        Case SQLDMOJobExecution_Suspended '5
            sTxt = sTxt & "SQLDMOJobExecution_Suspended"
        Case SQLDMOJobExecution_WaitingForStepToFinish '6
            sTxt = sTxt & "SQLDMOJobExecution_WaitingForStepToFinish"
        Case SQLDMOJobExecution_PerformingCompletionActions '7
            sTxt = sTxt & "SQLDMOJobExecution_PerformingCompletionActions"
        Case Else
            sTxt = sTxt & "Unknown"
    End Select
    
    sTxt = sTxt & vbCrLf
    
    sTxt = sTxt & "LastRunOutcome="
    Select Case objJob.LastRunOutcome
        Case SQLDMOJobOutcome_Failed
            sTxt = sTxt & "SQLDMOJobOutcome_Failed" '=0
        Case SQLDMOJobOutcome_Succeeded
            sTxt = sTxt & "SQLDMOJobOutcome_Succeeded" '=1
        Case SQLDMOJobOutcome_Cancelled
            sTxt = sTxt & "SQLDMOJobOutcome_Cancelled" '=3
        Case SQLDMOJobOutcome_InProgress
            sTxt = sTxt & "SQLDMOJobOutcome_InProgress" '=4
        Case SQLDMOJobOutcome_Unknown
            sTxt = sTxt & "SQLDMOJobOutcome_Unknown" '=5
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
    sTxt = sTxt & "NextRunTime=" & objJob.NextRunTime & vbCrLf
    sTxt = sTxt & "NextRunDate=" & objJob.NextRunDate & vbCrLf
    sTxt = sTxt & vbCrLf
    
    
    Set objQryResults = objJob.EnumHistory
    nRows = objQryResults.Rows
    'nCols = objQryResults.Columns
    'For lCol = 1 To nCols
    '    Debug.Print objQryResults.ColumnName(lCol) & vbTab;
    'Next
    'Debug.Print "" 'vbCrLf
    
    For lRow = 1 To nRows
      sTxt = sTxt
      sTmpRunTime = objQryResults.GetColumnString(lRow, 10) & " " & objQryResults.GetColumnString(lRow, 11)
      If sTmpRunTime <> sRunTime Then
         sRunTime = sTmpRunTime
         sTxt = sTxt & vbCrLf & "Run Time: " & sRunTime & vbCrLf
      End If
        sTxt = sTxt & "RunStatus: " & objQryResults.GetColumnString(lRow, 9) & " : " & objQryResults.GetColumnString(lRow, 8) & vbCrLf   'Message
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
