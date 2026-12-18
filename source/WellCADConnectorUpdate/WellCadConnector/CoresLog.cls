VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CoresLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit


Implements ILogGenerator

Private Const FieldNameTopDepth As String = "Top_Depth"
Private Const FieldNameBottomDepth As String = "Bottom_Depth"
Private Const FieldNameDescriptions As String = "Comments"
Private Const TableName As String = "Core_Header_Table"
'

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean
    ILogGenerator_CanDrawLog = (Log.Type = 8)   'Comment log
End Function

Private Sub ILogGenerator_ClearLog(ByVal Log As Object)
    LogUtil.ClearCommentLog Log
End Sub

Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)
    
    'Get data
    Dim strSql As String
    strSql = MakeSql(HoleId, DepthType)
    Dim adrData As ADODB.Recordset
    Set adrData = SqlUtil.GetRecordset(Connection, strSql)
    
    If adrData Is Nothing Then
        Exit Sub
    End If
    
    If adrData.RecordCount = 0 Then
        Exit Sub
    End If
    
    Dim sngTopDepth As Single, sngBottomDepth As Single, strComments As String
    Do While Not adrData.EOF
        sngTopDepth = UnitUtil.ToCurrentUnitSystem(TableName, adrData.Fields(FieldNameTopDepth), "Start_Depth")
        sngBottomDepth = UnitUtil.ToCurrentUnitSystem(TableName, adrData.Fields(FieldNameBottomDepth), "End_Depth")
        strComments = Trim$(adrData("Core_Number") & "")
        Log.InsertNewCommentBox sngTopDepth, sngBottomDepth, strComments
        adrData.MoveNext
    Loop
    
    adrData.Close
    Set adrData = Nothing
    
End Sub

Private Function MakeSql(ByVal HoleId As String, ByVal DepthType As DepthType) As String

    MakeSql = "Select Core_Header_Table.Start_Depth as [Top_Depth], Core_Header_Table.End_Depth as [Bottom_Depth], Core_Header_Table.Core_Number " + _
        "From Core_Header_Table Where Core_Header_Table.HoleId = '" + SqlUtil.SqlSafe(HoleId) + "'"
    If Not Config.AllDepths Then
        MakeSql = MakeSql + " And " + SqlUtil.MakeDepthFilter("Core_Header_Table.Start_Depth") + " ORder By Core_Header_Table.Start_Depth Asc"
    End If
    
End Function





