VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsWellData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const SQL_SELECT_WELL_COUNT As String = "Select Count(*) From Well_Table"
Private Const SQL_SELECT_WELL_BY_PROJECT As String = _
            "SELECT dbo.Well_Projects.Project_ID, dbo.Well_Projects.Project_Name, " _
            & "dbo.Well_Table.Well AS Well_Name, dbo.Well_Table.Seq AS Well_Id " _
            & "FROM dbo.Well_Projects INNER JOIN " _
            & "dbo.Well_Table ON dbo.Well_Projects.Project_ID = dbo.Well_Table.Project_ID " _
            & "ORDER BY dbo.Well_Projects.Project_Name, dbo.Well_Table.Well"
Private Const SQL_SELECT_ALL_WELL As String = "Select Seq From Well_Table"
'

Public Function GetWellData() As ADODB.Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open SQL_SELECT_WELL_BY_PROJECT, Database.Connection, adOpenStatic, adLockReadOnly, adCmdText
    Set adr.ActiveConnection = Nothing
    Set GetWellData = adr
    
End Function

Public Function GetAllWells() As Collection
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Open SQL_SELECT_ALL_WELL, Database.Connection, adOpenForwardOnly, adLockReadOnly
    
    Dim col As Collection
    Set col = New Collection
    
    Do While Not adr.EOF
        col.Add Trim$(adr("Seq") & "")
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing
    
    Set GetAllWells = col
    
End Function
