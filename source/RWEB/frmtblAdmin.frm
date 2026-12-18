VERSION 5.00
Begin VB.Form frmAdmin 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Replication Administration"
   ClientHeight    =   4395
   ClientLeft      =   3510
   ClientTop       =   3015
   ClientWidth     =   6300
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4395
   ScaleWidth      =   6300
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000006&
      Height          =   255
      Left            =   5160
      TabIndex        =   15
      TabStop         =   0   'False
      Text            =   "(HO/RIG)"
      Top             =   1560
      Width           =   735
   End
   Begin VB.Frame Frame2 
      Height          =   1095
      Left            =   120
      TabIndex        =   14
      Top             =   2520
      Width           =   6015
      Begin VB.CommandButton btnNext 
         Height          =   495
         Left            =   3960
         Picture         =   "frmtblAdmin.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   240
         Width           =   495
      End
      Begin VB.CommandButton btnPrevious 
         Height          =   495
         Left            =   1800
         Picture         =   "frmtblAdmin.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   240
         Width           =   495
      End
      Begin VB.CommandButton btnnew 
         Caption         =   "Add &New"
         Height          =   300
         Left            =   480
         TabIndex        =   16
         Top             =   1320
         Width           =   975
      End
      Begin VB.Data datPrimaryRS 
         Caption         =   " "
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         EOFAction       =   2  'Add New
         Exclusive       =   0   'False
         Height          =   345
         Left            =   2280
         Negotiate       =   -1  'True
         Options         =   32
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "select * from tblAdmin order by wellsite"
         Top             =   1320
         Width           =   1260
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add"
         Height          =   300
         Left            =   4920
         TabIndex        =   6
         Top             =   1320
         Width           =   975
      End
      Begin VB.CommandButton cmdDelete 
         Height          =   495
         Left            =   3240
         Picture         =   "frmtblAdmin.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   240
         Width           =   495
      End
      Begin VB.CommandButton cmdClose 
         Height          =   495
         Left            =   2520
         Picture         =   "frmtblAdmin.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   240
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2415
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6015
      Begin VB.TextBox txtSite 
         DataField       =   "WellSite"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   1
         Top             =   360
         Width           =   3975
      End
      Begin VB.TextBox txtMaster 
         DataField       =   "MasterPath"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   2
         Top             =   720
         Width           =   3975
      End
      Begin VB.TextBox txtReplica 
         DataField       =   "ReplicaPath"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   3
         Top             =   1080
         Width           =   3975
      End
      Begin VB.TextBox txtLocation 
         DataField       =   "Location"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   4
         Top             =   1440
         Width           =   3135
      End
      Begin VB.TextBox txtEmail 
         DataField       =   "Email"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   5
         Top             =   1800
         Width           =   3975
      End
      Begin VB.Label lblLabels 
         Alignment       =   1  'Right Justify
         Caption         =   "Site Negotiating With"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label lblLabels 
         Alignment       =   1  'Right Justify
         Caption         =   "Master Path"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   12
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label lblLabels 
         Alignment       =   1  'Right Justify
         Caption         =   "Replica Path"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   11
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label lblLabels 
         Alignment       =   1  'Right Justify
         Caption         =   "This Location"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   10
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label lblLabels 
         Alignment       =   1  'Right Justify
         Caption         =   "Email To Send To"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   9
         Top             =   1800
         Width           =   1455
      End
   End
End
Attribute VB_Name = "frmAdmin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnnew_Click()
 datPrimaryRS.Recordset.AddNew
 Me!txtSite.SetFocus
End Sub

Private Sub cmdAdd_Click()

Dim rstAdmin As Recordset
Dim wrkJet As Workspace
Dim dbsWell As Database
Dim strTemp As String


If Me!txtSite = "" Or Me!txtMaster = "" Or Me!txtReplica = "" Or Me!txtLocation = "" Or Me!txtEmail = "" Then
   MsgBox "Please fill out all the details", 48, "Missing Data"
   Me!txtSite.SetFocus
   Exit Sub
End If

    ' Create Microsoft Jet Workspace object.
  'Set wrkJet = CreateWorkspace("", "admin", "", dbUseJet)

    ' Open Database object from saved Microsoft Jet database
    ' for exclusive use.
  Set dbsWell = DBEngine.Workspaces(0).OpenDatabase(CurDir & "\well.mdb", True)
  Set rstAdmin = dbsWell.OpenRecordset("tbladmin", dbOpenDynaset)
  With rstAdmin
       .Edit
       !wellsite = txtSite
       !masterpath = txtMaster
       !replicapath = txtReplica
       !Location = txtLocation
       !email = txtEmail
       .Update
    End With
  Set rstAdmin = Nothing
  dbsWell.Close
  'wrkJet.Close
End Sub

Private Sub cmdDelete_Click()
  With datPrimaryRS.Recordset

    If Not .EOF Then
       .Delete
       .MoveNext
    End If
  End With
datPrimaryRS.UpdateRecord
  datPrimaryRS.Recordset.Bookmark = datPrimaryRS.Recordset.LastModified
End Sub

Private Sub cmdRefresh_Click()
  'This is only needed for multi user apps
  datPrimaryRS.Refresh
End Sub

Private Sub cmdUpdate_Click()
  datPrimaryRS.UpdateRecord
  datPrimaryRS.Recordset.Bookmark = datPrimaryRS.Recordset.LastModified
End Sub

Private Sub cmdClose_Click()
  Screen.MousePointer = vbDefault
  Unload Me
End Sub
Private Sub datPrimaryRS_Error(DataErr As Integer, Response As Integer)
  'This is where you would put error handling code
  'If you want to ignore errors, comment out the next line
  'If you want to trap them, add code here to handle them
  MsgBox "Data error event hit err:" & Error$(DataErr)
  Response = 0  'Throw away the error
End Sub

Private Sub datPrimaryRS_Reposition()
  Screen.MousePointer = vbDefault
  On Error Resume Next
  'This will display the current record position for dynasets and snapshots
  datPrimaryRS.Caption = "Record: " & (datPrimaryRS.Recordset.AbsolutePosition + 1)
End Sub


Private Sub datPrimaryRS_Validate(Action As Integer, Save As Integer)
If Me!txtSite = "" Or Me!txtMaster = "" Or Me!txtReplica = "" Or Me!txtLocation = "" Or Me!txtEmail = "" Then
   MsgBox "Please fill out all the details", 48, "Missing Data"
   Me!txtSite.SetFocus
End If
End Sub

Private Sub Form_Load()

datPrimaryRS.DatabaseName = sDBPathName
datPrimaryRS.RecordSource = "Select * From tblAdmin ORder By WellSite"


End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

