VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Modifier"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements ILogGenerator

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean
    ILogGenerator_CanDrawLog = (Log.Type = 7) ' Lithology log
End Function

Private Sub ILogGenerator_ClearLog(ByVal Log As Object)
    LogUtil.ClearLog Log
End Sub

Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)
    'Get data
    Dim strSql As String
    Dim strCDAuto As String
    Dim dblLithoPC As Double
    
    Dim adrDataFinal As ADODB.Recordset
    Set adrDataFinal = New ADODB.Recordset
    
    With adrDataFinal
        .Fields.Append "CDAuto", adVarChar, 100
        .Fields.Append "Interval_Top_Depth", adDecimal
        .Fields.Append "Interval_Bottom_Depth", adDecimal
        .Fields.Append "Lithology", adInteger
        .Fields.Append "Lithology_pc", adDecimal
    End With
    adrDataFinal.Open
    
    Dim adrDataHeader As ADODB.Recordset
    Dim adrDataDetail As ADODB.Recordset
    Dim intI As Integer
    Dim intJ As Integer
    Dim decLithoPC As Double
    Dim intLitho As Integer
    
    strSql = MakeSqlHeader(HoleId)
    Set adrDataHeader = SqlUtil.GetRecordset(Connection, strSql)
    
    If SqlUtil.IsRecordsetNullOrEmpty(adrDataHeader) Then
        Exit Sub
    End If
    
    adrDataHeader.MoveFirst
    For intI = 0 To adrDataHeader.RecordCount - 1
        With adrDataFinal
           .AddNew
           .Fields.Item("CDAuto").Value = adrDataHeader.Fields("CDAuto").Value
           .Fields.Item("Interval_Top_Depth").Value = CDbl(adrDataHeader.Fields("Interval_Top_Depth").Value)
           .Fields.Item("Interval_Bottom_Depth").Value = CDbl(adrDataHeader.Fields("Interval_Bottom_Depth").Value)
           
           decLithoPC = 0
           intLitho = 0
           strSql = ""
           strSql = MakeSqlDetail(HoleId, adrDataHeader.Fields("CDAuto").Value)
           Set adrDataDetail = SqlUtil.GetRecordset(Connection, strSql)
           
           adrDataDetail.MoveFirst
           For intJ = 0 To adrDataDetail.RecordCount - 1
                If decLithoPC < adrDataDetail.Fields("Lithology_pc") Then
                    decLithoPC = CDbl(adrDataDetail.Fields("Lithology_pc").Value)
                    If IsNull(adrDataDetail.Fields("Lithology").Value) Then
                        intLitho = -999
                    Else
                        intLitho = CInt(adrDataDetail.Fields("Lithology").Value)
                    End If
                End If
                
                adrDataDetail.MoveNext
           Next
           
           .Fields.Item("Lithology_pc").Value = decLithoPC
           If intLitho <> -999 Then
                .Fields.Item("Lithology").Value = intLitho
           End If
           
           .Update
        End With
    
        adrDataHeader.MoveNext
    Next
    
    
'    Dim objArray()
'    Dim intRow As Integer
'    objArray = MakeArray(Log, adrDataFinal.RecordCount, intRow)
    
        
    
    Dim dblTopDepth As Double, dblBottomDepth As Double
    Dim intLithology As Integer
    
    adrDataFinal.Sort = "Interval_Top_Depth ASC"
    adrDataFinal.MoveFirst
    
    Do While Not adrDataFinal.EOF
        dblTopDepth = UnitUtil.ToCurrentUnitSystem("Cuttings_Description_Header_Table", adrDataFinal.Fields("Interval_Top_Depth"))
        dblBottomDepth = UnitUtil.ToCurrentUnitSystem("Cuttings_Description_Header_Table", adrDataFinal.Fields("Interval_Bottom_Depth"))
        
        If adrDataFinal.Fields.Item("Lithology").Value <> Empty Then
            Log.InsertNewLithoBed dblTopDepth, dblBottomDepth, CStr(adrDataFinal.Fields("Lithology").Value), 0.75, 0.5
        End If
           
'        objArray(intRow, 0) = dblTopDepth
'        objArray(intRow, 1) = dblBottomDepth
'        objArray(intRow, 2) = adrDataFinal.Fields("Lithology").Value
'        objArray(intRow, 3) = 0.75
'
'        intRow = intRow + 1
        adrDataFinal.MoveNext
    Loop
    
'    If Not Config.NewDocument Then
'        ILogGenerator_ClearLog Log
'    End If
    'Log.DataTable = objArray
    
    SqlUtil.DestroyRecordset adrDataFinal
    SqlUtil.DestroyRecordset adrDataDetail
    SqlUtil.DestroyRecordset adrDataHeader
    
End Sub

Private Function MakeSqlDetail(ByVal HoleId As String, ByVal CDAuto As String) As String
    
    MakeSqlDetail = "SELECT " + _
        "Cuttings_Lithology_Table.Lithology_Qualifier As Lithology, Cuttings_Lithology_Table.Lithology_pc " + _
        "FROM Cuttings_Description_Header_Table INNER JOIN " + _
        "Cuttings_Lithology_Table ON Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto " + _
        "Where Cuttings_Description_Header_Table.HoleId = '" + SqlUtil.SqlSafe(HoleId) + "' And Cuttings_Description_Header_Table.CDAuto = '" + SqlUtil.SqlSafe(CDAuto) + "' "

    If Not Config.AllDepths Then
        MakeSqlDetail = MakeSqlDetail + " And " + SqlUtil.MakeDepthFilter("Cuttings_Description_Header_Table.Interval_Top_Depth", "Cuttings_Description_Header_Table.Interval_Bottom_Depth")
    End If
        
    MakeSqlDetail = MakeSqlDetail + " ORDER BY Cuttings_Description_Header_Table.CDAuto, Cuttings_Lithology_Table.Seq"
        
End Function

Private Function MakeSqlHeader(ByVal HoleId As String) As String
    
    MakeSqlHeader = "SELECT Cuttings_Description_Header_Table.CDAuto, Cuttings_Description_Header_Table.Interval_Top_Depth, Cuttings_Description_Header_Table.Interval_Bottom_Depth, Cuttings_Lithology_Table.Seq " + _
        "FROM Cuttings_Description_Header_Table INNER JOIN " + _
        "Cuttings_Lithology_Table ON Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto " + _
        "Where Cuttings_Description_Header_Table.HoleId = '" + HoleId + "' "

    If Not Config.AllDepths Then
        MakeSqlHeader = MakeSqlHeader + " And " + SqlUtil.MakeDepthFilter("Cuttings_Description_Header_Table.Interval_Top_Depth", "Cuttings_Description_Header_Table.Interval_Bottom_Depth")
    End If
        
    MakeSqlHeader = MakeSqlHeader + " ORDER BY Cuttings_Description_Header_Table.CDAuto"
        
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
    ReDim objArray(0 To RecordCount, 0 To 5)
    objArray(0, 0) = "Top depth"
    objArray(0, 1) = "Bot depth"
    objArray(0, 2) = "Lithology"
    objArray(0, 3) = "Hardness"
    objArray(0, 4) = "Top contact"
    objArray(0, 5) = "Bot contact"
    
    MakeNewArray = objArray
    
End Function
