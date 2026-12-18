VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmReplicate 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Database Synchronization Wizard"
   ClientHeight    =   2880
   ClientLeft      =   4956
   ClientTop       =   5052
   ClientWidth     =   6216
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   2880
   ScaleWidth      =   6216
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command2 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1920
      TabIndex        =   6
      Top             =   2400
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   1212
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   6135
      Begin VB.Label lblAdmin 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   $"frmReplicate.frx":0000
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   7.8
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   852
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   6012
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Browse..."
      Height          =   375
      Left            =   4920
      TabIndex        =   3
      Top             =   1800
      Width           =   1215
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   5640
      Top             =   2280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox txtPath 
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   1800
      Width           =   4695
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Next>>"
      Height          =   375
      Left            =   3120
      TabIndex        =   0
      Top             =   2400
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Please select the path of the (remote) database you wish to synchronize with:"
      Height          =   372
      Left            =   120
      TabIndex        =   2
      Top             =   1320
      Width           =   5772
   End
End
Attribute VB_Name = "frmReplicate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnAdmin_Click()
    Load frmAdmin
    frmAdmin.Show vbModal
End Sub

Private Sub btnAdmin_GotFocus()
    'lblAdmin.Visible = True
End Sub

Private Sub btnAdmin_LostFocus()
'lblAdmin.Visible = False
End Sub

Private Sub btnClose_Click()
On Error GoTo err_handler

Dim SyncPath As Variant

SyncPath = Trim(txtPath.Text)

'No!!
'If SyncPath <> Null Or SyncPath <> "" Then
'
'try
 If Not IsNull(SyncPath) And SyncPath <> "" Then
    Dim recPath As DAO.Recordset
    Dim db As DAO.Database
    
    Set db = DBEngine.OpenDatabase(sDBAutoText)
    Set recPath = db.OpenRecordset("SELECT * " _
                        & "FROM [tblsync] WHERE [Well Sequence] = " _
                        & Str$(WellID))
    
    If recPath.EOF = True Then
       With recPath
            .AddNew
            ![well sequence] = WellID
            !SyncPath = SyncPath
            !TwoWay = False
            .Update
       End With
    Else
       If SyncPath <> recPath("syncpath") Then
          recPath.Edit
          recPath("Syncpath") = SyncPath
          recPath.Update
       End If

    End If
    
    recPath.Close
    Set recPath = Nothing
    db.Close
    Set db = Nothing
    
 Else
    MsgBox "Please enter a path!", 48, "Error"
    Me!txtPath.SetFocus
    Exit Sub
    
End If

frmReplicate.Hide
Unload frmReplicate
frmReplication2.Show vbModal


exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmReplicate.btn_Close: " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent Now() & ":  Error " & Err.Number & " from frmReplicate.btn_Close: " & Err.Description
  Resume exit_sub
  
End Sub

Private Sub btnEmail_GotFocus()
'lblSendData.Visible = True
End Sub

Private Sub btnEmail_LostFocus()
'lblSendData.Visible = False
End Sub

Sub btnReplicate_Click()
    
 CommsReplicate
 
End Sub


Public Sub Initialise()

    Centre Me
    
    lblAdmin.Visible = True
    lblSendData.Visible = True
    lblSyncronize.Visible = True
    
End Sub

Private Sub btnReplicate_GotFocus()
    'lblSyncronize.Visible = True
End Sub

Private Sub btnReplicate_LostFocus()
    'lblSyncronize.Visible = False
End Sub

Private Sub Command1_Click()
On Error GoTo err_handler

'uses common dialog to get location of files

  Dim SyncFile As String

' Specify default filter.
  CommonDialog1.Filter = "Access Database (*.mdb)|*.mdb|"
  CommonDialog1.FilterIndex = 1

  CommonDialog1.Flags = cdlOFNHideReadOnly Or cdlOFNLongNames _
  Or cdlOFNFileMustExist Or cdlOFNNoReadOnlyReturn
  
  CommonDialog1.CancelError = True

' Display the Open dialog box.
  CommonDialog1.ShowOpen
  
' Call the open file procedure.
  SyncFile = CommonDialog1.FileName
  txtPath.Text = SyncFile


exit_sub:
  Exit Sub
  
err_handler:
  If Err.Number = cdlCancel Then
    Err.Clear
    Resume exit_sub
  Else
    MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmReplicate.Command1_Click: " & Err.Description, vbOKOnly, "Unexpected Error"
    App.LogEvent Now() & ":  Error " & Err.Number & " from frmReplicate.Command1_Click: " & Err.Description
    Resume exit_sub
  End If
  
End Sub

Private Sub Command2_Click()

Dim response As Integer

response = MsgBox("Are you sure you wish to quit?", 36, "Quit Replication?")

If response = 6 Then
   frmReplicate.Hide
   Unload frmReplicate
End If

End Sub

Private Sub Form_Load()
On Error GoTo err_handler

 ' get path from database to display on the form

Dim recPath As DAO.Recordset
Dim db As DAO.Database

Set db = OpenDatabase(sDBAutoText)

Set recPath = db.OpenRecordset("SELECT * " _
                        & "FROM [tblsync] WHERE [Well Sequence] = " _
                        & Str$(WellID))
If Not recPath.EOF Then
   txtPath.Text = recPath("syncpath")
End If

recPath.Close
Set recPath = Nothing
db.Close
Set db = Nothing

exit_sub:
  Exit Sub
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmReplicate.Form_Load: " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent Now() & ":  Error " & Err.Number & " from frmReplicate.Form_Load: " & Err.Description
  Resume exit_sub
  
End Sub


