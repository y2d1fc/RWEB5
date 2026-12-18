VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PVAndYPRatioLog"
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
    
    'Get valid data's count
    Dim intRowCount As Integer
    Do While Not adrData.EOF
        If UnitUtil.ToCurrentUnitSystem("Morning_Report_Table", adrData.Fields("YP")) <> 0 Then
            intRowCount = intRowCount + 1
        End If
        
        adrData.MoveNext
    Loop
    
    Dim objArray()
    
    Dim intRow As Integer
    objArray = MakeArray(Log, intRowCount, intRow)
    
    Dim dblPV As Double, dblYP As Double
    adrData.MoveFirst
    Do While Not adrData.EOF
        dblYP = UnitUtil.ToCurrentUnitSystem("Morning_Report_Table", adrData.Fields("YP"))
        If dblYP <> 0 Then
            dblPV = UnitUtil.ToCurrentUnitSystem("Morning_Report_Table", adrData.Fields("PV"))
            objArray(intRow, 0) = UnitUtil.ToCurrentUnitSystem("Morning_Report_Table", adrData.Fields("Six_am_Depth"))
            objArray(intRow, 1) = dblPV / dblYP
            intRow = intRow + 1
        End If
        adrData.MoveNext
    Loop
    
    If Not Config.NewDocument Then
        ILogGenerator_ClearLog Log
    End If
    Log.DataTable = objArray
    
    'Set minimum and maximum
    Log.ScaleLow = Log.DataMin
    Log.ScaleHigh = Log.DataMax
    
    Log.LogUnit = UnitUtil.GetCurrentUnit("Morning_Report_Table", "PV") & "/" & UnitUtil.GetCurrentUnit("Morning_Report_Table", "YP")
    
    adrData.Close
    Set adrData = Nothing
End Sub

Private Function MakeSql(ByVal HoleId As String) As String
    
    MakeSql = "Select Six_am_Depth, PV, YP From Morning_Report_Table Where HoleID = '" + SqlUtil.SqlSafe(HoleId) + "'"
    If Not Config.AllDepths Then
        MakeSql = MakeSql + " And " + SqlUtil.MakeDepthFilter("Six_am_Depth") + " Order By Six_am_Depth Asc "
    End If
    
End Function

Private Function MakeArray(ByVal Log As Object, ByVal RecordCount As Long, ByRef StartRow As Integer) As Variant()
    
    On Error GoTo ErrorHandler
    
    If Config.NewDocument Then
        MakeArray = MakeNewArray(RecordCount)
        StartRow = 1
        Exit Function
    End If
    
    Dim objExistingData()
    objExistingData = Log.DataTable
    
    If Not IsArray(objExistingData) Then
        MakeArray = MakeNewArray(RecordCount)
        StartRow = 1
        Exit Function
    End If
    
    Dim objArr()
    ReDim objArr(0 To (UBound(objExistingData, 1) + RecordCount), 0 To 5)
    CopyArray objExistingData, objArr
    StartRow = UBound(objExistingData, 1) + 1
    MakeArray = objArr
    
    Exit Function
    
ErrorHandler:
    
    MakeArray = MakeNewArray(RecordCount)
    StartRow = 1
    
End Function

Private Function MakeNewArray(ByVal RecordCount As Long) As Variant()
    
    Dim objArray()
    ReDim objArray(0 To RecordCount, 0 To 1)
    objArray(0, 0) = "Depth"
    objArray(0, 1) = "PV_YP"
    
    MakeNewArray = objArray
    
End Function




