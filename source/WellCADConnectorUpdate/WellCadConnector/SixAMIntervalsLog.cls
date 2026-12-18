VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SixAMIntervalsLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements ILogGenerator

Private Const FieldNameTopDepth As String = "Top_Depth"
Private Const FieldNameBottomDepth As String = "Bottom_Depth"

Private Const FieldNameTopDepthTVD As String = "Top_Depth_TVD"
Private Const FieldNameBottomDepthTVD As String = "Bottom_Depth_TVD"

Private Const FieldNameDescriptions As String = "Descriptions"

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean

    ILogGenerator_CanDrawLog = (Log.Type = 8)   'Comments log

End Function

Private Sub ILogGenerator_ClearLog(ByVal Log As Object)
    
    LogUtil.ClearCommentLog Log
    
End Sub

Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)
    
    Dim adrComments As ADODB.Recordset
    Set adrComments = GetData(Connection, HoleId, DepthType)
    
    If adrComments Is Nothing Then
        Exit Sub
    End If
    
    If adrComments.RecordCount = 0 Then
        Exit Sub
    End If
    
    Dim objLog As WellCAD.Log
    'Set objLog = Log
    
    Dim dblTopDepth As Double, dblBottomDepth As Double
    Dim strComments As String
    Do While Not adrComments.EOF
        dblTopDepth = UnitUtil.ToCurrentUnitSystem("Interval_Table", adrComments.Fields(FieldNameTopDepthTVD))
        dblBottomDepth = UnitUtil.ToCurrentUnitSystem("Interval_Table", adrComments.Fields(FieldNameBottomDepthTVD))
        strComments = Trim$(adrComments(FieldNameDescriptions) & "")
        Log.InsertNewCommentBox dblTopDepth, dblBottomDepth, strComments
        
        adrComments.MoveNext
    Loop
    
    adrComments.Close
    Set adrComments = Nothing
    
End Sub

'Abstract   : Get data required to draw comments log from R-WEB.
Private Function GetData(ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType) As ADODB.Recordset
    
    Dim strSql As String
    strSql = MakeSql(HoleId, DepthType)
    
    Dim adr As ADODB.Recordset
    Set adr = SqlUtil.GetRecordset(Connection, strSql)
    
    Set GetData = adr
    
End Function

'Abstract   : Create SQL to retrieve intervals and their comments from R-WEB database.
Private Function MakeSql(ByVal HoleId As String, ByVal DepthType As DepthType) As String
    
    Dim strSql As String
'    If DepthType = MD Then
'        strSql = "Select Interval_Table.Top_Depth, Interval_Table.Bottom_Depth, Descriptions "
'    ElseIf DepthType = TVD Then
'        strSql = "Select Interval_Table.Top_Depth, Interval_Table.Bottom_Depth, Interval_Table.Top_Depth_TVD, Interval_Table.Bottom_Depth_TVD, Descriptions "
'    End If
    
    strSql = "Select Interval_Table.Top_Depth, Interval_Table.Bottom_Depth, Interval_Table.Top_Depth_TVD, Interval_Table.Bottom_Depth_TVD, Descriptions " + _
        "From Interval_Table Inner Join Morning_Report_Table " + _
        "On Interval_Table.MRAuto = Morning_Report_Table.MRAuto " + _
        "Where Morning_Report_Table.HoleId = '" + SqlUtil.SqlSafe(HoleId) + "'"
    If Not Config.AllDepths Then
        strSql = strSql + " And " + SqlUtil.MakeDepthFilter("Interval_Table.Top_Depth_TVD", "Interval_Table.Bottom_Depth_TVD") + " Order By Interval_Table.Top_Depth Asc "
    End If
    MakeSql = strSql
    
End Function
