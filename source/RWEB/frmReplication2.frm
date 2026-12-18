VERSION 5.00
Begin VB.Form frmReplication2 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Synchronization Wizard"
   ClientHeight    =   3660
   ClientLeft      =   4950
   ClientTop       =   4290
   ClientWidth     =   6270
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3660
   ScaleWidth      =   6270
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnNext 
      Caption         =   "Next>>"
      Height          =   375
      Left            =   3840
      TabIndex        =   15
      Top             =   3120
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1440
      TabIndex        =   14
      Top             =   3120
      Width           =   975
   End
   Begin VB.CommandButton btnBack 
      Caption         =   "<<Back"
      Height          =   375
      Left            =   2640
      TabIndex        =   13
      Top             =   3120
      Width           =   975
   End
   Begin VB.Frame Frame4 
      Height          =   2295
      Left            =   0
      TabIndex        =   2
      Top             =   720
      Width           =   6255
      Begin VB.Frame Frame2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   2520
         TabIndex        =   6
         Top             =   720
         Width           =   2655
         Begin VB.OptionButton chkTo 
            Caption         =   "Import"
            Height          =   255
            Left            =   240
            TabIndex        =   8
            Top             =   120
            Width           =   735
         End
         Begin VB.OptionButton chkFrom 
            Caption         =   "Export"
            Height          =   255
            Left            =   1680
            TabIndex        =   7
            Top             =   120
            Width           =   855
         End
      End
      Begin VB.Frame Frame3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1815
         Left            =   1800
         TabIndex        =   3
         Top             =   240
         Width           =   375
         Begin VB.OptionButton chkOneWay 
            Height          =   255
            Left            =   120
            TabIndex        =   5
            Top             =   0
            Width           =   255
         End
         Begin VB.OptionButton chkTwoWay 
            Height          =   255
            Left            =   120
            TabIndex        =   4
            Top             =   1440
            Width           =   375
         End
      End
      Begin VB.Label Label1 
         Caption         =   "One Way Synchronization"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Choose this option if you would like to either import or export your data"
         Height          =   495
         Left            =   2400
         TabIndex        =   11
         Top             =   240
         Width           =   3495
      End
      Begin VB.Label Label3 
         Caption         =   "Two Way Synchronization"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   120
         TabIndex        =   10
         Top             =   1680
         Width           =   1695
      End
      Begin VB.Label Label4 
         Caption         =   "Choose this option if you would like to send and receive a copy of the data"
         Height          =   495
         Left            =   2400
         TabIndex        =   9
         Top             =   1680
         Width           =   3735
      End
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6255
      Begin VB.Label Label5 
         Caption         =   "Please choose the method of synchronization you would like to use."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   6015
      End
   End
End
Attribute VB_Name = "frmReplication2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnBack_Click()
frmReplication2.Hide
Unload frmReplication2

frmReplicate.Show vbModal

End Sub

Private Sub btnNext_Click()
On Error GoTo err_handler

  Dim TwoWay As Boolean
  Dim OneWay As Boolean
  Dim recPath As DAO.Recordset, db As DAO.Database

  Set db = OpenDatabase(sDBAutoText)
  Set recPath = db.OpenRecordset("SELECT * " _
                    & "FROM [tblsync] WHERE [Well Sequence] = " _
                    & Str$(WellID))

  If Me!chkTwoWay.Value = False And Me!chkOneWay.Value = False Then
    MsgBox " Please select An option!", 48, "Error"
    Exit Sub
  Else
    recPath.Edit
    If Me!chkTwoWay.Value = True Then
       recPath.Fields("twoway") = True
    Else
       recPath.Fields("twoWay") = False
       
       If Me!chkTo = True Then
          recPath.Fields("import") = True
       Else
          recPath.Fields("import") = False
       End If
              
    End If

  End If
  recPath.Update
  recPath.Close
  Set recPath = Nothing
  db.Close
  Set db = Nothing

  frmReplication2.Hide
  Unload frmReplication2
  frmReplication3.Show vbModal

exit_sub:
  Exit Sub
  
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmReplication2.btnNext_Click:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent Now() & ":  Error " & Err.Number & " from frmReplication2.btnNext_Click:  " & Err.Description
  Resume exit_sub
        

End Sub

Private Sub ChkOneWay_Click()


   Me!chkTo.Enabled = True
   Me!chkFrom.Enabled = True
   

End Sub

Private Sub chkTwoWay_Click()
   Me!chkTo.Enabled = False
   Me!chkFrom.Enabled = False
 
End Sub

Private Sub Command1_Click()
Dim response As Integer

response = MsgBox("Are you sure you wish to quit?", 36, "Quit Replication?")

If response = 6 Then
   frmReplication2.Hide
   Unload frmReplication2
End If

End Sub

Private Sub Form_Load()
On Error GoTo err_handler

  Dim recPath As DAO.Recordset, db As DAO.Database

  Set db = OpenDatabase(sDBAutoText)
  Set recPath = db.OpenRecordset("SELECT * " _
                    & "FROM [tblsync] WHERE [Well Sequence] = " _
                    & Str$(WellID))

  If recPath.EOF = False Then

  If recPath("twoway") = True Then
       Me!chkTwoWay.Value = 1
    Else
       Me!chkOneWay.Value = 1
       If recPath("import") = True Then
          Me!chkTo.Value = True
       Else
          Me!chkFrom.Value = True
       End If
    
    End If

  End If
  
  recPath.Close
  Set recPath = Nothing
  db.Close
  Set db = Nothing
  
exit_sub:
  Exit Sub
  
  
err_handler:
  MsgBox "Please contact Stenning Group.  Error " & Err.Number & " from frmfrmReplication2.Form_Load:  " & Err.Description, vbOKOnly, "Unexpected Error"
  App.LogEvent Now() & ":  Error " & Err.Number & " from frmfrmReplication2.Form_Load:  " & Err.Description
  Resume exit_sub
        
End Sub

