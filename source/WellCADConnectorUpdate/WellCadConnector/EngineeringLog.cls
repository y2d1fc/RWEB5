VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EngineeringLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements ILogGenerator

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean
    ILogGenerator_CanDrawLog = (Log.Type = 9) 'Engineering log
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
    
    strSql = MakeSqlCasingData(HoleId)
    Dim adrCasingData As ADODB.Recordset
    Set adrCasingData = SqlUtil.GetRecordset(Connection, strSql)
    
    strSql = MakeSqlPlugData(HoleId)
    Dim adrPlugData As ADODB.Recordset
    Set adrPlugData = SqlUtil.GetRecordset(Connection, strSql)
    
    'Can't draw log if everything are empty
    If SqlUtil.IsRecordsetNullOrEmpty(adrBitData) And SqlUtil.IsRecordsetNullOrEmpty(adrCasingData) And SqlUtil.IsRecordsetNullOrEmpty(adrPlugData) Then
        Exit Sub
    End If
    
    'Calculate total rows
    Dim intRowCount As Integer
    If Not adrBitData Is Nothing Then
        intRowCount = intRowCount + adrBitData.RecordCount
    End If
    
    If Not adrCasingData Is Nothing Then
        intRowCount = intRowCount + adrCasingData.RecordCount
    End If
    
    If Not adrPlugData Is Nothing Then
        intRowCount = intRowCount + adrPlugData.RecordCount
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
            objArray(intRow, 0) = "Drill"
            objArray(intRow, 1) = UnitUtil.ToCurrentUnitSystem("BitRunData", adrBitData.Fields("DepthIn"))
            objArray(intRow, 2) = UnitUtil.ToCurrentUnitSystem("BitRunData", adrBitData.Fields("DepthOut"))
            objArray(intRow, 4) = UnitUtil.ToCurrentUnitSystem("BitRunData", adrBitData.Fields("BitSize"))
            
            If intRow = 1 Then
                dblBitSizeMax = CDbl(objArray(intRow, 4))
            End If
            
            adrBitData.MoveNext
            intRow = intRow + 1
        Loop
    End If
    
    Dim dblLastInternalDiameter As Double
    If Not adrCasingData Is Nothing Then
        Do While Not adrCasingData.EOF
            objArray(intRow, 0) = "PlainCasing"
            objArray(intRow, 1) = UnitUtil.ToCurrentUnitSystem("Well_Casing_Table", adrCasingData.Fields("Casing_Top_Depth"))
            objArray(intRow, 2) = UnitUtil.ToCurrentUnitSystem("Well_Casing_Table", adrCasingData.Fields("Shoe"))
            objArray(intRow, 3) = 0
            objArray(intRow, 4) = UnitUtil.ToCurrentUnitSystem("Well_Casing_Table", adrCasingData.Fields("Casing_OD"))
            objArray(intRow, 5) = UnitUtil.ToCurrentUnitSystem("Well_Casing_Table", adrCasingData.Fields("Hole_Size"))
            
            dblLastInternalDiameter = CDbl(objArray(intRow, 5)) 'Save last casing size for plug
            adrCasingData.MoveNext
            intRow = intRow + 1
        Loop
    End If
    
    If Not adrPlugData Is Nothing Then
        Do While Not adrPlugData.EOF
            objArray(intRow, 0) = "Plug"
            objArray(intRow, 1) = UnitUtil.ToCurrentUnitSystem("Well_Abandonment_Plug_Table", adrPlugData.Fields("Top_Plug"))
            objArray(intRow, 2) = UnitUtil.ToCurrentUnitSystem("Well_Abandonment_Plug_Table", adrPlugData.Fields("Bottom"))
            objArray(intRow, 3) = 0
            objArray(intRow, 4) = dblLastInternalDiameter
            adrPlugData.MoveNext
            intRow = intRow + 1
        Loop
    End If
    
    Log.DataTable = objArray
    
    'TODO: create comments
    
    'Set minimum and maximum
    Log.DiameterHigh = dblBitSizeMax * 2
    Log.LogUnit = UnitUtil.GetCurrentUnit("BitRunData", "BitSize")
    
    'Clean up
    SqlUtil.DestroyRecordset adrBitData
    SqlUtil.DestroyRecordset adrCasingData
    SqlUtil.DestroyRecordset adrPlugData
    
End Sub

Private Function MakeSqlBitData(ByVal HoleId As String) As String
    
    MakeSqlBitData = "SELECT BitRunNo, BitSize, DepthIn, DepthOut " + _
        "From BitRunData Where Hole_ID = '" + SqlUtil.SqlSafe(HoleId) + "' "
    If Not Config.AllDepths Then
        MakeSqlBitData = MakeSqlBitData + " And " + SqlUtil.MakeDepthFilter("DepthIn", "DepthOut")
    End If
    MakeSqlBitData = MakeSqlBitData + " Order By BitRunNo"
    
End Function

Private Function MakeSqlCasingData(ByVal HoleId As String) As String

    MakeSqlCasingData = "Select Shoe, Isnull(Casing_Top_Depth,0) as Casing_Top_Depth, Casing_OD, Hole_Size " + _
        "From Well_Casing_Table Where HoleID = '" + SqlUtil.SqlSafe(HoleId) + "' "
    If Not Config.AllDepths Then
        MakeSqlCasingData = MakeSqlCasingData + " And " + SqlUtil.MakeDepthFilter("Casing_Top_Depth", "Shoe")
    End If
    MakeSqlCasingData = MakeSqlCasingData + " Order By Seq"
        
End Function

Private Function MakeSqlPlugData(ByVal HoleId As String) As String
    
    MakeSqlPlugData = "SELECT Bottom, Top_Plug " + _
        "From Well_Abandonment_Plug_Table Where HoleID = '" + SqlUtil.SqlSafe(HoleId) + "' "
    If Not Config.AllDepths Then
        MakeSqlPlugData = MakeSqlPlugData + " And " + SqlUtil.MakeDepthFilter("Top_Plug", "Bottom")
    End If
    MakeSqlPlugData = MakeSqlPlugData + " Order By Seq"
    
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
    ReDim objArray(0 To RecordCount, 0 To 6)
    
    objArray(0, 0) = "Item"
    objArray(0, 1) = "Top Depth"
    objArray(0, 2) = "Bot Depth"
    objArray(0, 3) = "Position"
    objArray(0, 4) = "Ext. Diam"
    objArray(0, 5) = "Int. Diam"
    objArray(0, 6) = "Inj. Depth"
    
    MakeNewArray = objArray
    
End Function

