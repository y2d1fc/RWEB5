VERSION 5.00
Begin VB.Form frmReplication3 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Synchronisation Wizard"
   ClientHeight    =   3804
   ClientLeft      =   6036
   ClientTop       =   4296
   ClientWidth     =   4032
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3804
   ScaleWidth      =   4032
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command3 
      Caption         =   "Finish"
      Height          =   375
      Left            =   2640
      TabIndex        =   4
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton Command2 
      Caption         =   "<<Back"
      Height          =   375
      Left            =   1440
      TabIndex        =   3
      Top             =   3360
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   3360
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Caption         =   "Summary"
      Height          =   3015
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3735
      Begin VB.Label lblSummary 
         Height          =   2655
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   3495
      End
   End
End
Attribute VB_Name = "frmReplication3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim response As Integer

response = MsgBox("Are you sure you wish to quit?", 36, "Quit Synchronization?")

If response = 6 Then
   frmReplication3.Hide
   Unload frmReplication3
End If

End Sub

Private Sub Command2_Click()
frmReplication3.Hide
Unload frmReplication3
frmReplication2.Show vbModal
End Sub


Private Sub Command3_Click()
  'CommsReplicate   'dao replication
  JRO_Replicate     'jro replication
End Sub


Private Sub Form_Load()
On Error GoTo err_handler

  Dim recPath As DAO.Recordset, db As DAO.Database
  Dim strSummary As String

  Set db = OpenDatabase(sDBAutoText)
  Set recPath = db.OpenRecordset("SELECT * " _
                    & "FROM [tblsync] WHERE [Well Sequence] = " _
                    & Str$(WellID))
  strSummary = "Synchronization Path:" & Chr(10) & Chr(10)
  strSummary = strSummary & recPath("syncpath") & Chr(10) & Chr(10)
  strSummary = strSummary & "Synchronization Type:" & Chr(10) & Chr(10)

  If recPath.Fields("twoway") = True Then
    strSummary = strSummary & "Two Way"
  Else
    If recPath.Fields("import") = True Then
       strSummary = strSummary & "One Way - Import"
    Else
       strSummary = strSummary & "One Way - Export"
    End If
  End If

  lblSummary.Caption = strSummary

  recPath.Close
  Set recPath = Nothing
  db.Close
  Set db = Nothing
    
exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmReplication3.Form_Load:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent Now() & ":  Error " & Err.Number & " from frmReplication3.Form_Load:  " & Err.Description
  Resume exit_sub
  
End Sub
