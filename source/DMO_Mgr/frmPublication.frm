VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmPublication 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "New Publication"
   ClientHeight    =   8310
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   7005
   Icon            =   "frmPublication.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8310
   ScaleWidth      =   7005
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSnapshotLocation 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6600
      TabIndex        =   11
      Top             =   960
      Width           =   285
   End
   Begin VB.TextBox txtSnapshotLocation 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   1560
      MultiLine       =   -1  'True
      TabIndex        =   9
      Top             =   960
      Width           =   4995
   End
   Begin VB.CheckBox chkPublishAll 
      Alignment       =   1  'Right Justify
      Caption         =   "Publish all Wells"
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
      Height          =   285
      Left            =   90
      TabIndex        =   8
      Top             =   3360
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   1545
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   150
      Top             =   2070
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPublication.frx":014A
            Key             =   "imgWell"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TreeView tvwWells 
      Height          =   3135
      Left            =   1440
      TabIndex        =   6
      Top             =   3750
      Visible         =   0   'False
      Width           =   2985
      _ExtentX        =   5265
      _ExtentY        =   5530
      _Version        =   393217
      HideSelection   =   0   'False
      LabelEdit       =   1
      Style           =   7
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      Appearance      =   1
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox txtPublication 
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
      Left            =   1560
      TabIndex        =   5
      Top             =   570
      Width           =   2985
   End
   Begin VB.TextBox txtDatabase 
      BackColor       =   &H8000000F&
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
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   180
      Width           =   2985
   End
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
      Left            =   3210
      TabIndex        =   1
      Top             =   7200
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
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
      Left            =   1890
      TabIndex        =   0
      Top             =   7200
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Snapshot Location"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   10
      Top             =   1020
      Width           =   1425
   End
   Begin VB.Label lblSelectWell 
      Caption         =   "Select Wells to publish"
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
      Height          =   465
      Left            =   120
      TabIndex        =   7
      Top             =   3720
      Visible         =   0   'False
      Width           =   1365
   End
   Begin VB.Label Label2 
      Caption         =   "Publication Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   630
      Width           =   1305
   End
   Begin VB.Label Label1 
      Caption         =   "Database"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   210
      Width           =   1290
   End
End
Attribute VB_Name = "frmPublication"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public sDatabase As String
Public sPublication As String
'Public iUsage As Integer
Public cWells As Collection
Public bAllWells As Boolean
Public sSnapshotLocation As String

Public bOK As Boolean


Private Sub chkPublishAll_Click()
Dim oNode As MSComctlLib.Node
Dim lBakColr As Long
Dim lForColr As Long

    If chkPublishAll.Value = vbChecked Then
        lblSelectWell.Enabled = False
        tvwWells.Enabled = False
        lBakColr = GetSysColor(COLOR_BTNFACE)
        lForColr = GetSysColor(COLOR_GRAYTEXT)
        'tvwWells.Refresh
    Else
        lblSelectWell.Enabled = True
        tvwWells.Enabled = True
        lBakColr = GetSysColor(COLOR_WINDOW)
        lForColr = GetSysColor(COLOR_WINDOWTEXT)
    End If

    SetTVBackColour tvwWells.hWnd, lBakColr
    For Each oNode In tvwWells.Nodes
         oNode.BackColor = lBakColr
         oNode.ForeColor = lForColr
    Next
End Sub


Private Sub cmdCancel_Click()
    bOK = False
    Unload Me
End Sub


Private Sub cmdOK_Click()
Dim oNode As MSComctlLib.Node

    sPublication = Trim$(txtPublication.Text)
    
    If chkPublishAll.Value = vbChecked Then
        bAllWells = True
    Else
        bAllWells = False
    End If
    
    If bAllWells = False Then
        Set cWells = New Collection
        
        For Each oNode In tvwWells.Nodes
            If oNode.Checked = True Then
                cWells.Add oNode.key
            End If
        Next
        
    End If
    
    sSnapshotLocation = txtSnapshotLocation.Text
    
    'iUsage = cboUsage.ListIndex
    'If iUsage < 0 Then
    '    iUsage = 0
    'End If
    
    bOK = True

    Unload Me
End Sub


Private Sub cmdSnapshotLocation_Click()
Dim oSnapshotLocation As frmSnapshotLocation 'frmBackupLocation

   Set oSnapshotLocation = New frmSnapshotLocation 'frmBackupLocation
   
'   oSnapshotLocation.IsSnaphotPathMode = True
   
   oSnapshotLocation.Show vbModal, Me
   
   If oSnapshotLocation.DialogResult = True Then
      'txtSnapshotLocation.Text = oSnapshotLocation.SnapshotPath
      txtSnapshotLocation.Text = GetUNCNameNT(oSnapshotLocation.SnapshotPath)
      sSnapshotLocation = txtSnapshotLocation.Text
   End If
   
   ReleaseObject oSnapshotLocation
End Sub

Private Sub Form_Load()
    
   bOK = False

   cmdCancel.Top = txtSnapshotLocation.Top + txtSnapshotLocation.Height + (Screen.TwipsPerPixelY * 30)
   cmdCancel.Left = Me.ScaleWidth - cmdCancel.Width - (Screen.TwipsPerPixelX * 8)
   
   cmdOK.Top = cmdCancel.Top
   cmdOK.Left = cmdCancel.Left - cmdOK.Width - (Screen.TwipsPerPixelX * 8)
   
   Me.Height = cmdCancel.Top + cmdCancel.Height + (Screen.TwipsPerPixelY * 8) + (Me.Height - Me.ScaleHeight)
End Sub


Public Sub Initialise()
Dim sSQL As String
Dim objQryResults As SQLDMO.QueryResults
Dim lRow As Long
Dim nRows As Long
Dim sWell As String
Dim sSeq As String
Dim iWellCol As Long
Dim iSeqCol As Long

    bOK = False
    'cboUsage.ListIndex = 1
    
    Set cWells = Nothing
    
    txtDatabase.Text = sDatabase
    txtPublication.Text = sPublication
    
    txtSnapshotLocation.Text = objServer.Replication.Distributor.DistributionPublishers(1).DistributionWorkingDirectory
    
    tvwWells.Nodes.Clear
    tvwWells.ImageList = ImageList1
    tvwWells.FullRowSelect = False
    
    
    
'    sSQL = "SELECT Well, Seq FROM Well_Table"
'    Set objQryResults = objServer.Databases(sDatabase).ExecuteWithResults(sSQL)
'    nRows = objQryResults.Rows
'    If objQryResults.ColumnName(1) = "Well" Then
'        iWellCol = 1
'        iSeqCol = 2
'    Else
'        iWellCol = 2
'        iSeqCol = 1
'    End If
'
'    For lRow = 1 To nRows
'        sWell = objQryResults.GetColumnString(lRow, iWellCol)
'        sSeq = objQryResults.GetColumnString(lRow, iSeqCol)
'        tvwWells.Nodes.Add , , sSeq, sWell, 1
'    Next
'
'    lblSelectWell.Enabled = False
'    tvwWells.Enabled = False
    
exit_sub:
    ReleaseObject objQryResults
    Exit Sub
    
End Sub


Public Sub ShowFilteredWells()
Dim lVar As Long

   If cWells Is Nothing Then
      Exit Sub
   End If
   
   For lVar = 1 To cWells.Count
      On Error Resume Next
      tvwWells.Nodes(cWells(lVar)).Checked = True
      
   Next
   
   If cWells.Count > 0 Then
      chkPublishAll.Value = vbUnchecked
   Else
      chkPublishAll.Value = vbChecked
   End If
End Sub


