VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "NorthingLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements ILogGenerator

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean
    ILogGenerator_CanDrawLog = (Log.Type = 1)   'Well log
End Function

Private Sub ILogGenerator_ClearLog(ByVal Log As Object)
    LogUtil.ClearLog Log
End Sub

Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)
    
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
    
    Dim objArray()
    
    
    Dim dblDepth As Double, dblNorthing As Double, intRow As Integer
    objArray = MakeArray(Log, adrData.RecordCount, intRow)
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
    
    If Not Config.NewDocument Then
        ILogGenerator_ClearLog Log
    End If
    Log.DataTable = objArray
    
    'Set minimum and maximum
    Log.ScaleLow = Log.DataMin
    Log.ScaleHigh = Log.DataMax
    
    adrData.Close
    Set adrData = Nothing
    
End Sub

Private Function MakeSql(ByVal HoleId As String, ByVal DepthType As DepthType) As String
    
    MakeSql = "SELECT Dir_Survey_Station.Survey_Depth, Dir_Survey_Station.Local_Y " + _
        "FROM  Dir_Survey_Hdr INNER JOIN Dir_Survey_Station " + _
        "ON Dir_Survey_Hdr.Dir_Survey_ID = Dir_Survey_Station.Dir_Survey_ID " + _
        "WHERE Dir_Survey_Hdr.Hole_Id = '" + SqlUtil.SqlSafe(HoleId) + "' And Dir_Survey_Hdr.Definitive_Survey = 1"
    If Not Config.AllDepths Then
        MakeSql = MakeSql + " And " + SqlUtil.MakeDepthFilter("Dir_Survey_Station.Survey_Depth") + " Order By Dir_Survey_Station.Survey_Depth Asc "
    End If

'    MakeSql = "SELECT Dir_Survey_Station.TVDRT, Dir_Survey_Station.Local_Y " + _
'        "FROM  Dir_Survey_Hdr INNER JOIN Dir_Survey_Station " + _
'        "ON Dir_Survey_Hdr.Dir_Survey_ID = Dir_Survey_Station.Dir_Survey_ID " + _
'        "WHERE Dir_Survey_Hdr.Hole_Id = '" + SqlUtil.SqlSafe(HoleId) + "' And Dir_Survey_Hdr.Definitive_Survey = 1"
'    If Not Config.AllDepths Then
'        MakeSql = MakeSql + " And " + SqlUtil.MakeDepthFilter("Dir_Survey_Station.TVDRT") + " Order By Dir_Survey_Station.TVDRT Asc "
'    End If
        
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
    objArray(0, 1) = "Northing"
    
    MakeNewArray = objArray
    
End Function



