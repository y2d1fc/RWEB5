VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSync 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Synchronize Database"
   ClientHeight    =   2730
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4995
   Icon            =   "frmSync.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2730
   ScaleWidth      =   4995
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   285
      Left            =   240
      TabIndex        =   3
      Top             =   1410
      Width           =   4515
      _ExtentX        =   7964
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSComCtl2.Animation Animation1 
      Height          =   585
      Left            =   270
      TabIndex        =   2
      Top             =   150
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   1032
      _Version        =   393216
      FullWidth       =   49
      FullHeight      =   39
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2640
      TabIndex        =   1
      Top             =   2100
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Synchronize"
      Height          =   375
      Left            =   1140
      TabIndex        =   0
      Top             =   2100
      Width           =   1215
   End
   Begin VB.Label lblInformation 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Press the 'Synchronize' button to start the synchronization process with Head Office."
      Height          =   615
      Left            =   240
      TabIndex        =   5
      Top             =   570
      Width           =   4515
   End
   Begin VB.Label lblProcess 
      Caption         =   "Label1"
      Height          =   855
      Left            =   270
      TabIndex        =   4
      Top             =   1140
      Width           =   4425
   End
End
Attribute VB_Name = "frmSync"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private bSynchronizing As Boolean

Dim objServer As Object 'SQLDMO.SQLServer
Dim sServer As String
Dim sSubscriberDB As String
Dim sMergeJobID As String

Dim bCancelPressed As Boolean

Private Sub CancelButton_Click()
    On Error GoTo err_handler
    
    bCancelPressed = True
    
    If bSynchronizing = True Then
        Animation1.Stop
    End If
    
exit_sub:
    If Not bSynchronizing = True Then
        Screen.MousePointer = vbDefault
        bSynchronizing = False
        Unload Me
    End If
    
    Exit Sub
    
err_handler:
    bSynchronizing = False
    Resume exit_sub
End Sub


Private Sub Form_Load()
Dim sLogin As String
Dim sPassword As String

    FontFormControls Me
    
    bCancelPressed = False
    
    Animation1.Visible = False
    lblProcess.Visible = False
    ProgressBar1.Visible = False
    
    lblInformation.Visible = True
    
    Set objServer = CreateObject("SQLDMO.SQLServer") 'New SQLDMO.SQLServer
    sServer = cnRweb.Properties("Data Source")
    sSubscriberDB = cnRweb.Properties("Initial Catalog")
    
    If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
        sLogin = cnRweb.Properties("User ID").Value         '(RWEB_Login)
        sPassword = cnRweb.Properties("Password").Value     '(power)
    End If
    
    'objServer.Connect sServer, "RWEB_Login", "power"
    objServer.Connect sServer, sLogin, sPassword
    
    sMergeJobID = objServer.Replication.ReplicationDatabases(sSubscriberDB).MergePullSubscriptions(1).MergeJobID
    
End Sub


Private Sub Form_Unload(Cancel As Integer)
    If bSynchronizing Then
        Cancel = True
        Exit Sub
    End If
End Sub


Private Sub OKButton_Click()
Dim bMustExit As Boolean
Dim objJob As SQLDMO.Job
Dim objQryResult As SQLDMO.QueryResults
Dim sErr As String
Dim sInitialMessage As String
Dim sMsg As String

    bMustExit = False
    
    OKButton.Enabled = False
    
    Screen.MousePointer = vbHourglass
    
    CancelButton.MousePointer = vbDefault
    
    bSynchronizing = True
    
    On Error GoTo err_handler
    
   
    If objServer.JobServer.Status <> SQLDMOSvc_Running Then         'SQLDMOSvc_Running=1
        If objServer.JobServer.Status <> SQLDMOSvc_Starting Then    'SQLDMOSvc_Starting=4
            If MsgBox("The SQLServerAgent is not currently running." & vbCrLf & vbCrLf & "Do you want to try and start it?", vbQuestion + vbYesNo) = vbYes Then
                objServer.JobServer.Start
                bMustExit = True
                GoTo exit_sub
            Else
                bMustExit = True
                GoTo exit_sub
            End If
        Else
            MsgBox "The SQLServerAgent is currently starting."
            bMustExit = True
            GoTo exit_sub
        End If
    End If
        
    
    lblInformation.Visible = False
    
    Animation1.Visible = True
    lblProcess.Caption = "Synchronizing Database"
    lblProcess.Visible = True
    ProgressBar1.Visible = False 'True
    
    DoEvents
    
On Error Resume Next
    Animation1.Open App.Path & "\FileCopy.AVI"
    Animation1.Play
On Error GoTo err_handler
    
    Set objJob = objServer.JobServer.GetJobByID(sMergeJobID)
    objJob.Refresh
    
    'Set objQryResult = objJob.EnumHistory
    'On Error Resume Next
    If objJob.EnumHistory.Rows > 0 Then
      sInitialMessage = objJob.EnumHistory.GetColumnString(1, 8)
    End If
    'lblProcess.Caption = "Synchronizing Database"
    'lblProcess.Refresh
    
    'SQLDMOJobExecution_Idle=4
    'SQLDMOJobExecution_Executing=1
    

    If objJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then     'SQLDMOJobExecution_Executing=1
        objJob.Invoke
        objJob.Refresh
        DoEvents
    End If
    
    'make sure is running
    If objJob.CurrentRunStatus <> SQLDMOJobExecution_Executing Then
        Do While objJob.CurrentRunStatus <> SQLDMOJobExecution_Executing
            lblInformation.Caption = objJob.CurrentRunStatus
            objJob.Refresh
            DoEvents
            'bMustExit = True
            'GoTo exit_sub
        Loop
    End If
    'Set objQryResult = objJob.EnumHistory
    'If objQryResult.Rows > 0 And objQryResult.Columns > 8 Then
    'Do While objQryResult.GetColumnString(1, 8)
    'Loop
    
    'Set objQryResult = objJob.EnumHistory
    'If objQryResult.Rows > 0 And objQryResult.Columns > 8 Then
    '  If objQryResult.GetColumnString(1, 9) = 1 Then
    
        Do While objJob.CurrentRunStatus = SQLDMOJobExecution_Executing
        'Do While objQryResult.GetColumnString(1, 9) = SQLDMOJobExecution_Executing
            Set objQryResult = objJob.EnumHistory
            If objQryResult.Rows > 0 And objQryResult.Columns > 8 Then
                sMsg = objQryResult.GetColumnString(1, 8)
                If sMsg <> sInitialMessage Then     'Get past last history
                    lblProcess.Caption = sMsg
                    lblProcess.Refresh
                    DoEvents
                End If
            End If
            
            DoEvents
            
            If bCancelPressed Then
                objJob.Stop
            End If
            
            objJob.Refresh
            
            'Set objQryResult = objJob.EnumHistory
        Loop
    '  End If
    'End If
    
On Error Resume Next
    Animation1.Stop
On Error GoTo err_handler
    
   objJob.Refresh
   Set objQryResult = objJob.EnumHistory
   If objQryResult.Rows > 0 And objQryResult.Columns > 8 Then
       sMsg = objQryResult.GetColumnString(1, 8)
       If sMsg <> sInitialMessage Then     'Get past last history
           lblProcess.Caption = sMsg
           lblProcess.Refresh
           DoEvents
       End If
   End If
   
   DoEvents
    
    If objJob.LastRunOutcome <> SQLDMOJobOutcome_Succeeded Then
        Select Case objJob.LastRunOutcome
            Case SQLDMOJobOutcome_Cancelled:  sErr = "[Cancelled]"
            Case SQLDMOJobOutcome_Failed:     sErr = "[Failed]"
            Case SQLDMOJobOutcome_InProgress: sErr = "[InProgress]"
            Case SQLDMOJobOutcome_Unknown:    sErr = "[Unknown]"
        End Select
        
        MsgBox "Database synchronization outcome: " & sErr, vbInformation
    Else
        MsgBox "Database has been synchronized.", vbInformation
    End If

    'bMustExit = True
    'lblInformation.Caption = objJob.CurrentRunStep
    'GoTo exit_sub
    
    
    bSynchronizing = False
    Call CancelButton_Click
    
exit_sub:
    If bMustExit = True Then
        
        lblInformation.Visible = True
        
        Animation1.Visible = False
        'lblProcess.Caption = "Synchronizing Database"
'        lblProcess.Visible = False
        ProgressBar1.Visible = False
        
        bSynchronizing = False
        OKButton.Enabled = True
        Screen.MousePointer = vbDefault
    End If
    
    Exit Sub
    
err_handler:
    bMustExit = True
    Resume exit_sub
End Sub
