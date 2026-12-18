VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TotalGasLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'Abstract   : Gas log generator
'Author     : Dany Irawan

Option Explicit

Implements ILogGenerator

Private Const FieldNameDepth As String = "Gas_Top_Depth"
Private Const FieldNameValue As String = "C1"
Private Const TableName As String = "Gas_Table"

Private objLog As WellCAD.Log 'TODO: change this to object when compiling
'

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean

    ILogGenerator_CanDrawLog = (Log.Type = 1)
    
End Function

Private Sub ILogGenerator_ClearLog(ByVal Log As Object)
    
    LogUtil.ClearLog Log
    
End Sub

'Abstract   : Generate WellCad's log for gas data
Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)
    
    'Set objLog = Log
    
    'Make sure scale mode is linear - 0
    Log.ScaleMode = 0
    
    'TODO: do we need these to be populated??
    'objLog.TopDepth = 0
    'objLog.BottomDepth = 0
    Log.LogUnit = UnitUtil.GetCurrentUnit(TableName, FieldNameValue)
    'objlog.M
    'Define header
    
    Dim adrGas As ADODB.Recordset
    Set adrGas = GetData(Connection, HoleId, DepthType)
    
    'Do nothing if there is no data
    If adrGas Is Nothing Then
        Exit Sub
    End If
    
    If adrGas.RecordCount = 0 Then
        Exit Sub
    End If
    
    'Create two dimensional array to hold our log data
    Dim objArrayOfData()
    
    Dim dblDepth As Double, dblValue As Double, intRow As Integer
    objArrayOfData = MakeArray(Log, adrGas.RecordCount, intRow)
    
    Do While Not adrGas.EOF
        
        'Plot log
'        objLog.InsertDataAtDepth dblDepth, dblValue
        objArrayOfData(intRow, 0) = UnitUtil.ToCurrentUnitSystem(TableName, adrGas.Fields(FieldNameDepth))
        objArrayOfData(intRow, 1) = UnitUtil.ToCurrentUnitSystem(TableName, adrGas(FieldNameValue))
        intRow = intRow + 1
        adrGas.MoveNext
    Loop
    
    'Assign array to log so it will be plotted
    If Not Config.NewDocument Then
        ILogGenerator_ClearLog Log
    End If
    Log.DataTable = objArrayOfData
    
    'Set minimum and maximum
    Log.ScaleLow = Log.DataMin
    Log.ScaleHigh = Log.DataMax
    
    'Clean up references
    adrGas.Close
    Set adrGas = Nothing
    
End Sub

'Abstract   : Get data from R-WEB database as Recordset object
Private Function GetData(ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType) As ADODB.Recordset

    'Define SQL
    Dim strSql As String
    strSql = MakeSql(HoleId, DepthType)
    
    'Get data
    Dim adr As ADODB.Recordset
    Set adr = SqlUtil.GetRecordset(Connection, strSql)
    
    'Return
    Set GetData = adr
    
End Function

'Abstract   : Define SQL to get gas data from R-WEB database
Private Function MakeSql(ByVal HoleId As String, ByVal DepthType As String) As String

    'TODO: Ask Brett how the DepthType affects the query??
    Dim strSql As String
'    strSql = "Select Gas_Table.Gas_Top_Depth, Isnull(Gas_Table.C1, 0) as C1 " + _
'        "From Gas_Table Inner Join Morning_Report_Table " + _
'        "On Gas_Table.MRAuto = Morning_Report_Table.MRAuto " + _
'        "Where Morning_Report_Table.HoleId = '" + SqlSafe(HoleId) + "'"
        
    strSql = "Select Gas_Table.Gas_Top_Depth, Isnull(Gas_Table.Total_Gas, 0) as C1 " + _
        "From Gas_Table Inner Join Morning_Report_Table " + _
        "On Gas_Table.MRAuto = Morning_Report_Table.MRAuto " + _
        "Where Morning_Report_Table.HoleId = '" + SqlSafe(HoleId) + "'"
        
    If Not Config.AllDepths Then
        strSql = strSql + " And " + SqlUtil.MakeDepthFilter("Gas_Table.Gas_Top_Depth") + " Order By Gas_Table.Gas_Top_Depth Asc "
    End If
    
    'Return
    MakeSql = strSql
    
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
    
    
    MakeNewArray = objArray
    
End Function
