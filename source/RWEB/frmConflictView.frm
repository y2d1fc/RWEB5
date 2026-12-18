VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmConflictView 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Conflict Viewer"
   ClientHeight    =   5730
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4155
   Icon            =   "frmConflictView.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5730
   ScaleWidth      =   4155
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdView 
      Caption         =   "View"
      Height          =   405
      Left            =   150
      TabIndex        =   6
      Top             =   5220
      Width           =   1395
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   405
      Left            =   2520
      TabIndex        =   7
      Top             =   5220
      Width           =   1395
   End
   Begin MSComctlLib.ListView lvwConflict 
      Height          =   3585
      Left            =   120
      TabIndex        =   5
      Top             =   1260
      Width           =   3795
      _ExtentX        =   6694
      _ExtentY        =   6324
      View            =   2
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   480
      Left            =   150
      Picture         =   "frmConflictView.frx":058A
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   8
      Top             =   180
      Width           =   480
   End
   Begin VB.Label Label3 
      Caption         =   "Tables with conflicts:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   1020
      Width           =   1605
   End
   Begin VB.Label lblDatabase 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1860
      TabIndex        =   3
      Top             =   510
      Width           =   2175
   End
   Begin VB.Label lblServer 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1860
      TabIndex        =   1
      Top             =   120
      Width           =   2175
   End
   Begin VB.Label Label2 
      Caption         =   "Database:"
      Height          =   225
      Left            =   810
      TabIndex        =   2
      Top             =   510
      Width           =   885
   End
   Begin VB.Label Label1 
      Caption         =   "Server:"
      Height          =   255
      Left            =   810
      TabIndex        =   0
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "frmConflictView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim objServer As Object 'SQLDMO.SQLServer
Dim sServer As String
Dim sSubscriberDB As String
Dim sMergeJobID As String


Public Sub Initialise()
Dim objQueryResults As SQLDMO.QueryResults
Dim nRows As Long
Dim lRow As Long
Dim objCommand As ADODB.Command
Dim objParam As ADODB.Parameter
Dim objRS As ADODB.Recordset
Dim objListItem As MSComctlLib.ListItem
Dim sConflictKey As String
Dim sConflictText As String
Dim sLogin As String
Dim sPassword As String

    Set objServer = CreateObject("SQLDMO.SQLServer") 'New SQLDMO.SQLServer
    sServer = cnRweb.Properties("Data Source")
    sSubscriberDB = cnRweb.Properties("Initial Catalog")
    
    lblServer.Caption = sServer
    lblDatabase.Caption = sSubscriberDB
    
    lvwConflict.ListItems.Clear
    
    If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
        sLogin = cnRweb.Properties("User ID").Value         '(RWEB_Login)
        sPassword = cnRweb.Properties("Password").Value     '(power)
    End If
    'objServer.Connect sServer, "RWEB_Login", "power"
    objServer.Connect sServer, sLogin, sPassword
    
    
    Set objQueryResults = objServer.Replication.ReplicationDatabases(sSubscriberDB).EnumConflictTables
    nRows = objQueryResults.Rows
    
    lvwConflict.ColumnHeaders.Clear
    lvwConflict.ColumnHeaders.Add , , "Table", lvwConflict.Width
    
    For lRow = 1 To nRows
    
        sConflictText = objQueryResults.GetColumnString(lRow, 3)
        sConflictKey = objQueryResults.GetColumnString(lRow, 4)
        
        'Debug.Print objQueryResults.GetColumnString(lRow, 1)
        
        Set objCommand = New ADODB.Command
        RWEB_Open
        Set objCommand.ActiveConnection = cnRweb
        'objCommand.Name = "sp_helpmergeconflictrows"
        objCommand.CommandType = adCmdStoredProc
        objCommand.CommandText = "sp_helpmergeconflictrows"
        'objCommand.Parameters("@conflict_table") = objQueryResults.GetColumnString(1, 4)
        
        
        'objCommand.Parameters.Delete (0)
        
        Set objParam = New ADODB.Parameter
        objParam.Name = "@publication"
        objParam.Value = "%" 'objServer.Replication.ReplicationDatabases(sSubscriberDB).MergePullSubscriptions(1).Publication
        objParam.Direction = adParamInput
        objParam.Type = adVarChar
        objParam.Size = 100
        objCommand.Parameters.Append objParam
                
        Set objParam = New ADODB.Parameter
        objParam.Name = "@conflict_table"
        objParam.Value = objQueryResults.GetColumnString(lRow, 4)
        objParam.Direction = adParamInput
        objParam.Type = adVarChar
        objParam.Size = 100
        objCommand.Parameters.Append objParam
                
        Set objRS = objCommand.Execute
        
        Set objRS.ActiveConnection = Nothing
        Set objCommand.ActiveConnection = Nothing
        RWEB_Close
        
        objRS.MoveLast
        
        sConflictText = sConflictText & " (" & Format$(objRS.RecordCount) & ")"
        Set objListItem = lvwConflict.ListItems.Add(, sConflictKey, sConflictText)
        
    Next lRow
    
exit_sub:
    ReleaseObject objQueryResults
    ReleaseObject objParam
    ReleaseObject objCommand
    ReleaseObject objRS
    
    Exit Sub
    
End Sub


Private Sub cmdClose_Click()
    Unload Me
End Sub


Private Sub cmdView_Click()
Dim frmConflictDetail As frmConflictViewDetail
Dim sWrk As String
Dim iOfs As Long
Dim objItem As MSComctlLib.ListItem

    On Error GoTo err_handler
    
    If lvwConflict.ListItems.Count = 0 Then
        Exit Sub
    End If
    
    On Error Resume Next
    ReleaseObject objItem
    
    On Error Resume Next
    Set objItem = lvwConflict.SelectedItem
    If (objItem Is Nothing) Then
        Exit Sub
    End If
    
    On Error GoTo err_handler
    
    Set frmConflictDetail = New frmConflictViewDetail
    Load frmConflictDetail
    
    With frmConflictDetail
'Public ConflictTable As String
'Public ConflictCount As Long
'Public ConflictSourceTable As String
        .ConflictTable = lvwConflict.SelectedItem.Key
        sWrk = lvwConflict.SelectedItem.Text
        .ConflictSourceTable = sWrk
        .ConflictCount = 0
        iOfs = InStr(1, sWrk, "(")
        If iOfs > 0 Then
            On Error Resume Next
            .ConflictCount = Abs(CLng(Mid$(sWrk, iOfs)))
            .ConflictSourceTable = Trim$(Left$(sWrk, iOfs - 1))
            On Error GoTo 0
        End If
        
        .Initialise
        
        .Show vbModal, Me
    End With
    
exit_sub:
    ReleaseObject frmConflictDetail
    Exit Sub
    
err_handler:
    Resume exit_sub
    
End Sub


Private Sub Form_Load()
   FontFormControls Me
   
    lblDatabase.BorderStyle = 0
    lblServer.BorderStyle = 0
    
    lvwConflict.View = lvwReport
    lvwConflict.FullRowSelect = True
    lvwConflict.HideSelection = False
    lvwConflict.HideColumnHeaders = True
    
    
End Sub


Private Sub Form_Resize()
    
    cmdClose.Top = Me.ScaleHeight - cmdClose.Height - Screen.TwipsPerPixelY * 6
    cmdClose.Left = Me.ScaleWidth - cmdClose.Width - Screen.TwipsPerPixelX * 8
    
    lvwConflict.Left = Screen.TwipsPerPixelX * 8
    'lvwConflict.Top = Screen.TwipsPerPixelY * 6
    lvwConflict.Width = Me.ScaleWidth - (Screen.TwipsPerPixelY * 8) * 2
    lvwConflict.Height = cmdClose.Top - lvwConflict.Top - Screen.TwipsPerPixelY * 6

End Sub
