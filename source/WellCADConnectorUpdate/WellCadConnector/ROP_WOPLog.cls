VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ROP_WOPLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements ILogGenerator

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean
    ILogGenerator_CanDrawLog = (Log.Type = 6) 'Structure log
End Function

Private Sub ILogGenerator_ClearLog(ByVal Log As Object)
    
    Dim objEmptyArray()
    objEmptyArray = MakeNewArray(0)
    Log.DataTable = objEmptyArray
    
End Sub

Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)
    
    'Get bit, casing, and plug data
    Dim strSql As String
    strSql = MakeSqlBitData(HoleId)
    
    Dim adrBitData As ADODB.Recordset
    Set adrBitData = SqlUtil.GetRecordset(Connection, strSql)
    
    'Can't draw log if everything are empty
    If SqlUtil.IsRecordsetNullOrEmpty(adrBitData) Then
        Exit Sub
    End If
    
    'Calculate total rows
    Dim intRowCount As Integer
    If Not adrBitData Is Nothing Then
        intRowCount = intRowCount + adrBitData.RecordCount
    End If
    
    'Define array for WellCAD's log
    Dim objArray()
'    ReDim objArray(0 To intRowCount, 0 To 6)
'
'    objArray(0, 0) = "Item"
'    objArray(0, 1) = "Top Depth"
'    objArray(0, 2) = "Bot Depth"
'    objArray(0, 3) = "Position"
'    objArray(0, 4) = "Ext. Diam"
'    objArray(0, 5) = "Int. Diam"
'    objArray(0, 6) = "Inj. Depth"
    
    Dim intRow As Integer
    intRow = 1
    objArray = MakeArray(Log, intRowCount, intRow)
    
    'Populate array
    Dim dblBitSizeMax As Double
    If Not adrBitData Is Nothing Then
        Do While Not adrBitData.EOF
            objArray(intRow, 4) = UnitUtil.ToCurrentUnitSystem("BitRunData", adrBitData.Fields("Max_ROP"))
            objArray(intRow, 5) = UnitUtil.ToCurrentUnitSystem("BitRunData", adrBitData.Fields("Min_ROP"))
            objArray(intRow, 6) = UnitUtil.ToCurrentUnitSystem("BitRunData", adrBitData.Fields("Avg_ROP"))
            
            objArray(intRow, 7) = UnitUtil.ToCurrentUnitSystem("BitRunData", adrBitData.Fields("Max_WOB"))
            objArray(intRow, 8) = UnitUtil.ToCurrentUnitSystem("BitRunData", adrBitData.Fields("Min_WOB"))
            objArray(intRow, 9) = UnitUtil.ToCurrentUnitSystem("BitRunData", adrBitData.Fields("Avg_WOB"))
            
            adrBitData.MoveNext
            intRow = intRow + 1
        Loop
    End If
    
    
    
    Log.DataTable = objArray
    
    'TODO: create comments
    
    'Clean up
    SqlUtil.DestroyRecordset adrBitData
    
    
End Sub

Private Function MakeSqlBitData(ByVal HoleId As String) As String
    
    MakeSqlBitData = "SELECT Min_ROP, Max_ROP, Avg_ROP, Min_WOB, Max_WOB, Avg_WOB, DepthIn, DepthOut " + _
        "From BitRunData Where Hole_ID = '" + SqlUtil.SqlSafe(HoleId) + "' "
    If Not Config.AllDepths Then
        MakeSqlBitData = MakeSqlBitData + " And " + SqlUtil.MakeDepthFilter("DepthIn", "DepthOut")
    End If
    MakeSqlBitData = MakeSqlBitData + " Order By BitRunNo"
    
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
    ReDim objArr(0 To (UBound(objExistingData, 1) + RecordCount), 0 To 9)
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
    ReDim objArray(0 To RecordCount, 0 To 9)
    
    objArray(0, 0) = "Depth"
    objArray(0, 1) = "Azimuth"
    objArray(0, 2) = "Dip"
    objArray(0, 3) = "Aperture"
    objArray(0, 4) = "MinROP"
    objArray(0, 5) = "MaxROP"
    objArray(0, 6) = "AvgROP"
    objArray(0, 7) = "MinWOB"
    objArray(0, 8) = "MaxWOB"
    objArray(0, 9) = "AvgWOB"
    
    MakeNewArray = objArray
    
End Function



