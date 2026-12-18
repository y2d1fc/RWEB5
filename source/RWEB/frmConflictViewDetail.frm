VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmConflictViewDetail 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Conflict Viewer for 'RWEB_Office' -- 'Well_Table (1)'"
   ClientHeight    =   5385
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6870
   Icon            =   "frmConflictViewDetail.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5385
   ScaleWidth      =   6870
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   5550
      TabIndex        =   1
      Top             =   4860
      Width           =   1215
   End
   Begin MSComctlLib.ListView lvwConflict 
      Height          =   4755
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6825
      _ExtentX        =   12039
      _ExtentY        =   8387
      View            =   2
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
End
Attribute VB_Name = "frmConflictViewDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public ConflictTable As String
Public ConflictCount As Long
Public ConflictSourceTable As String

Dim objServer As Object 'SQLDMO.SQLServer
Dim sServer As String
Dim sSubscriberDB As String
'Dim sMergeJobID As String


Private Sub cmdClose_Click()
    Unload Me
End Sub


Public Sub Initialise()
Dim lVar As Long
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
    
    Me.Caption = "Conflict Viewer for " & "'" & sServer & "' -- '" & ConflictSourceTable & " (" & Format$(ConflictCount) & ")'"
    
    'lblServer.Caption = sServer
    'lblDatabase.Caption = sSubscriberDB
    
    lvwConflict.ListItems.Clear
    
    If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") = 0 Then
        sLogin = cnRweb.Properties("User ID").Value         '(RWEB_Login)
        sPassword = cnRweb.Properties("Password").Value     '(power)
    End If
    
    'objServer.Connect sServer, "RWEB_Login", "power"
    objServer.Connect sServer, sLogin, sPassword
    
    
    
    lvwConflict.ColumnHeaders.Clear
        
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
    objParam.Value = ConflictTable
    objParam.Direction = adParamInput
    objParam.Type = adVarChar
    objParam.Size = 100
    objCommand.Parameters.Append objParam
            
    Set objRS = objCommand.Execute
    
    Set objRS.ActiveConnection = Nothing
    Set objCommand.ActiveConnection = Nothing
    RWEB_Close
        
    If objRS.State = adStateOpen Then
        For lVar = 0 To objRS.Fields.Count - 6
            lvwConflict.ColumnHeaders.Add , , objRS.Fields(lVar).Name
        Next
        
        Do While Not objRS.EOF
            For lVar = 0 To objRS.Fields.Count - 6
                If lVar = 0 Then
                    Set objListItem = lvwConflict.ListItems.Add(, , objRS.Fields(lVar).Value)
                Else
                    If IsNull(objRS.Fields(lVar).Value) Then
                        objListItem.ListSubItems.Add , , ""
                    Else
                        objListItem.ListSubItems.Add , , objRS.Fields(lVar).Value
                    End If
                End If
            Next
            objRS.MoveNext
        Loop
    End If
    
exit_sub:
    ReleaseObject objParam
    ReleaseObject objCommand
    ReleaseObject objRS
    ReleaseObject objListItem
    
    Exit Sub
    
End Sub

Private Sub Form_Load()
    
FontFormControls Me

    lvwConflict.View = lvwReport
    lvwConflict.FullRowSelect = True
    lvwConflict.HideSelection = False
    lvwConflict.HideColumnHeaders = False

End Sub
