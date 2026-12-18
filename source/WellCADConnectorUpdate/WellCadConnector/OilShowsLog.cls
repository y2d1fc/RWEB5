VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "OilShowsLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit


Implements ILogGenerator

Private Const FieldNameTopDepth As String = "Top_Depth"
Private Const FieldNameBottomDepth As String = "Bottom_Depth"
Private Const FieldNameDescriptions As String = "Comments"
Private Const TableName As String = "MR_Shows_Table"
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
        sngTopDepth = UnitUtil.ToCurrentUnitSystem(TableName, adrData.Fields(FieldNameTopDepth), "Top_Depth")
        sngBottomDepth = UnitUtil.ToCurrentUnitSystem(TableName, adrData.Fields(FieldNameBottomDepth), "Bottom_Depth")
        strComments = Trim$(adrData("Shows") & "")
        Log.InsertNewCommentBox sngTopDepth, sngBottomDepth, strComments
        adrData.MoveNext
    Loop
    
    adrData.Close
    Set adrData = Nothing
    
End Sub

Private Function MakeSql(ByVal HoleId As String, ByVal DepthType As DepthType) As String

    MakeSql = "Select MR_Shows_Table.Top_Depth as [Top_Depth], MR_Shows_Table.Bottom_Depth as [Bottom_Depth], MR_Shows_Table.Shows " + _
        "From MR_Shows_Table Inner Join Morning_Report_Table on MR_Shows_Table.MRAuto = Morning_Report_Table.MRAuto Where Morning_Report_Table.HoleId = '" + SqlUtil.SqlSafe(HoleId) + "'"
    If Not Config.AllDepths Then
        MakeSql = MakeSql + " And " + SqlUtil.MakeDepthFilter("MR_Shows_Table.Top_Depth") + " ORder By MR_Shows_Table.Top_Depth Asc"
    End If
    
End Function



