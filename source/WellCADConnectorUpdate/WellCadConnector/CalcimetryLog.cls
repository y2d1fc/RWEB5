VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CalcimetryLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements ILogGenerator

Private Const FieldNameTopDepth As String = "Top_Depth"
Private Const FieldNameBottomDepth As String = "Bottom_Depth"
Private Const FieldNameComments As String = "Calcite"
Private Const TableName As String = "MR_Calcimetry_Table"
'

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean
    
    ILogGenerator_CanDrawLog = (Log.Type = 8) 'Comment log
    
End Function

Private Sub ILogGenerator_ClearLog(ByVal Log As Object)

    LogUtil.ClearCommentLog Log
    
End Sub

Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)
    
    'Define SQL
    Dim strSql As String
    strSql = MakeSql(HoleId, DepthType)
    
    'Get data
    Dim adr As ADODB.Recordset
    Set adr = SqlUtil.GetRecordset(Connection, strSql)
    
    If adr Is Nothing Then
        Exit Sub
    End If
    
    If adr.RecordCount = 0 Then
        Exit Sub
    End If
    
    Dim objLog As WellCAD.Log
    'Set objLog = Log
    
    Dim sngTopDepth As Single, sngBottomDepth As Single, strDescription As String
    Do While Not adr.EOF
        'Get data
        sngTopDepth = UnitUtil.ToCurrentUnitSystem(TableName, adr.Fields(FieldNameTopDepth))
        sngBottomDepth = UnitUtil.ToCurrentUnitSystem(TableName, adr.Fields(FieldNameBottomDepth))
        strDescription = Trim$(adr(FieldNameComments) & "")
        
        'Draw our log
        Log.InsertNewCommentBox sngTopDepth, sngBottomDepth, strDescription
        
        'To next row
        adr.MoveNext
    Loop
    
    'Clean up
    adr.Close
    Set adr = Nothing
    
End Sub

Private Function MakeSql(ByVal HoleId As String, ByVal DepthType As DepthType) As String
    
    'TODO: Is DepthType important?
    Dim strSql As String
    strSql = "SELECT MR_Calcimetry_Table.Top_Depth, MR_Calcimetry_Table.Bottom_Depth, MR_Calcimetry_Table.Calcite " + _
        "From Morning_Report_Table Inner Join MR_Calcimetry_Table On Morning_Report_Table.MRAuto = MR_Calcimetry_Table.MRAuto " + _
        "Where Morning_Report_Table.HoleID = '" + SqlUtil.SqlSafe(HoleId) + "'"
    
    If Not Config.AllDepths Then
        strSql = strSql + " And " + SqlUtil.MakeDepthFilter("MR_Calcimetry_Table.Top_Depth", "MR_Calcimetry_Table.Bottom_Depth") + " Order By MR_Calcimetry_Table.Bottom_Depth Asc"
    End If
    
    MakeSql = strSql
 
End Function
