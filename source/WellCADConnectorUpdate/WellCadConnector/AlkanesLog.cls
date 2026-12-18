VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "AlkanesLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'Abstract   : Draw C1-C5 Alkanes log in percentage

Option Explicit

Implements ILogGenerator

Private Const FieldNameGasTopDepth As String = "Gas_Top_Depth"
Private Const FieldNameRatioC1Total As String = "Ratio_C1_Total"
Private Const FieldNameRatioC2Total As String = "Ratio_C2_Total"
Private Const FieldNameRatioC3Total As String = "Ratio_C3_Total"
Private Const FieldNameRatioiC4nC4Total As String = "Ratio_iC4nC4_Total"
Private Const FieldNameRatioiC5nC5Total As String = "Ratio_iC5nC5_Total"
Private Const TableName As String = "Gas_Table"
'

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean

    ILogGenerator_CanDrawLog = (Log.Type = 15) 'Percent log
    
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
    
    Dim objArrayOfData()
    
    
'    objArrayOfData(0, 0) = "Depth"
'    objArrayOfData(0, 1) = "C1"
'    objArrayOfData(0, 2) = "C2"
'    objArrayOfData(0, 3) = "C3"
'    objArrayOfData(0, 4) = "C4"
'    objArrayOfData(0, 5) = "C5"
    
    Dim intRow As Integer
'    intRow = 1
    objArrayOfData = MakeArray(Log, adrData.RecordCount, intRow)
    Do While Not adrData.EOF
        objArrayOfData(intRow, 0) = UnitUtil.ToCurrentUnitSystem(TableName, adrData.Fields(FieldNameGasTopDepth))
        objArrayOfData(intRow, 1) = SqlUtil.GetDoubleValue(adrData(FieldNameRatioC1Total))
        objArrayOfData(intRow, 2) = SqlUtil.GetDoubleValue(adrData(FieldNameRatioC2Total))
        objArrayOfData(intRow, 3) = SqlUtil.GetDoubleValue(adrData(FieldNameRatioC3Total))
        objArrayOfData(intRow, 4) = SqlUtil.GetDoubleValue(adrData(FieldNameRatioiC4nC4Total))
        objArrayOfData(intRow, 5) = SqlUtil.GetDoubleValue(adrData(FieldNameRatioiC5nC5Total))
        
        intRow = intRow + 1
        adrData.MoveNext
    Loop
    
    If Not Config.NewDocument Then
        ILogGenerator_ClearLog Log
    End If
    
    Log.DataTable = objArrayOfData
    Log.ComponentName 0, "C1"
    Log.ComponentName 1, "C2"
    Log.ComponentName 2, "C3"
    Log.ComponentName 3, "C4"
    Log.ComponentName 4, "C5"
    
    
    adrData.Close
    Set adrData = Nothing
    
End Sub

Private Function MakeSql(ByVal HoleId As String, ByVal DepthType As DepthType) As String
    
    Dim strSql As String
    strSql = "Select Gas_Table.Gas_Top_Depth, Gas_Table.Ratio_C1_Total, Gas_Table.Ratio_C2_Total, Gas_Table.Ratio_C3_Total, " + _
        "Gas_Table.Ratio_iC4nC4_Total , Gas_Table.Ratio_iC5nC5_Total " + _
        "From Gas_Table Inner Join Morning_Report_Table " + _
        "On Gas_Table.MRAuto = Morning_Report_Table.MRAuto " + _
        "Where Morning_Report_Table.HoleID = '" + SqlUtil.SqlSafe(HoleId) + "'"
        
    If Not Config.AllDepths Then
        strSql = strSql + " And " + _
            SqlUtil.MakeDepthFilter("Gas_Table.Gas_Top_Depth") + " Order By Gas_Table.Gas_Top_Depth Asc"
    End If
    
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
    
    Dim objArr()
    ReDim objArr(0 To RecordCount, 0 To 5)
    objArr(0, 0) = "Depth"
    objArr(0, 1) = "C1"
    objArr(0, 2) = "C2"
    objArr(0, 3) = "C3"
    objArr(0, 4) = "C4"
    objArr(0, 5) = "C5"
    
    MakeNewArray = objArr
    
End Function
