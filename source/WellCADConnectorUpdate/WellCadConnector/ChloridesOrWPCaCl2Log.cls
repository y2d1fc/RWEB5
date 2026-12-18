VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ChloridesOrWPCaCl2Log"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements ILogGenerator

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean
    ILogGenerator_CanDrawLog = (Log.Type = 1)   'Well's log
End Function

Private Sub ILogGenerator_ClearLog(ByVal Log As Object)
    LogUtil.ClearLog Log
End Sub

Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)

    Dim strSql As String
    strSql = MakeSql(HoleId)
    
    Dim adrData As ADODB.Recordset
    Set adrData = SqlUtil.GetRecordset(Connection, strSql)
    
    If SqlUtil.IsRecordsetNullOrEmpty(adrData) Then
        Exit Sub
    End If
    
    Dim objArray()
    ReDim objArray(0 To adrData.RecordCount, 0 To 1)
    objArray(0, 0) = "Depth"
    objArray(0, 1) = "Northing"
    
    Dim dblDepth As Double, dblNorthing As Double, intRow As Integer
    intRow = 1
    Do While Not adrData.EOF
        If Not IsNull(adrData("Survey_Depth")) Then
            If Not IsNull(adrData("Local_Y")) Then
                dblDepth = UnitUtil.ToCurrentUnitSystem("Dir_Survey_Station", adrData.Fields("Survey_Depth"))
                dblNorthing = SqlUtil.GetDoubleValue(adrData("Local_Y"))
                'Log.InsertDataAtDepth dblDepth, dblNorthing
                objArray(intRow, 0) = dblDepth
                objArray(intRow, 1) = dblNorthing
            End If
        End If
        adrData.MoveNext
        intRow = intRow + 1
    Loop
    
    Log.DataTable = objArray
    
    'Set minimum and maximum
    Log.ScaleLow = Log.DataMin
    Log.ScaleHigh = Log.DataMax
    
    adrData.Close
    Set adrData = Nothing
End Sub

Private Function MakeSql(ByVal HoleId As String) As String
    
    MakeSql = "Select Chlorides, WP_CaCl2, [Type] From Morning_Report_Table Where HoleID = '" + SqlUtil.SqlSafe(HoleId) + "'"
    
    If Not Config.AllDepths Then
        MakeSql = MakeSql + " And " + SqlUtil.MakeDepthFilter("")
    End If
    
End Function
