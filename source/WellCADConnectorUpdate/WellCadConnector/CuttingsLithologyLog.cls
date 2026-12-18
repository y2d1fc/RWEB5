VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CuttingsLithologyLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements ILogGenerator

Private Function ILogGenerator_CanDrawLog(ByVal Log As Object) As Boolean
    ILogGenerator_CanDrawLog = (Log.Type = 15) ' Percent log
    'ILogGenerator_CanDrawLog = (Log.Type = 14) ' Analysis log
End Function

Private Sub ILogGenerator_ClearLog(ByVal Log As Object)
    LogUtil.ClearLog Log
End Sub

Private Sub ILogGenerator_GenerateLog(ByVal Log As Object, ByVal Connection As ADODB.Connection, ByVal HoleId As String, ByVal DepthType As DepthType)
    
    'Define query
    Dim strSql As String
    strSql = MakeSql(HoleId)
    
    'Get data
    Dim adrData As ADODB.Recordset
    Set adrData = SqlUtil.GetRecordset(Connection, strSql)
    
    If SqlUtil.IsRecordsetNullOrEmpty(adrData) Then
        Exit Sub
    End If
    
    Dim objLithologyIndex As Dictionary
    Set objLithologyIndex = New Dictionary 'Represents lithology and index in array value
    
    'Populate dictionary with existing lithology
    Dim objExistingData()
    Dim blnIsExistingDataValid As Boolean
    blnIsExistingDataValid = False
    If Not Config.NewDocument Then
        objExistingData = Log.DataTable
        If IsArray(objExistingData) Then
            Dim k As Integer
            For k = 1 To UBound(objExistingData, 2)
                objLithologyIndex.Add CStr(objExistingData(0, k)), k
            Next k
            
            blnIsExistingDataValid = True
        End If
    End If
    
    'First parse, get all lithology and row count for array
    Dim i As Integer, intLithology As Integer
    Dim strCurrentHeaderId As String, intRow As Integer
    i = 1 '0: Depth, 1 and so on: Lithology
    Do While Not adrData.EOF
        intLithology = CInt(adrData("Lithology"))
        If Not objLithologyIndex.Exists(CStr(intLithology)) Then 'Make sure it only appears one in dictionary
            objLithologyIndex.Add CStr(intLithology), i
            i = i + 1
        End If
        
        If strCurrentHeaderId = "" Or strCurrentHeaderId <> Trim$(adrData("CDAuto")) Then
            intRow = intRow + 1
            strCurrentHeaderId = Trim$(adrData("CDAuto"))
        End If
        adrData.MoveNext
    Loop
    
    'Define array
    Dim objArray(), lngExistingRowCount As Long, j As Integer
    If Config.NewDocument Or Not blnIsExistingDataValid Then
        ReDim objArray(0 To intRow * 2, 0 To objLithologyIndex.Count) 'One row in recordset will appear twice in log
        objArray(0, 0) = "Depth" ' [" + UnitUtil.GetCurrentUnit("Cuttings_Description_Header_Table", "Interval_Top_Depth") + "]"
    Else
        lngExistingRowCount = UBound(objExistingData, 1) + 1
        ReDim objArray(0 To (intRow * 2 + lngExistingRowCount + 1), 0 To objLithologyIndex.Count)
        For i = 1 To UBound(objArray, 1)
            For j = 0 To UBound(objArray, 2)
                objArray(i, j) = 0#
            Next j
        Next
        LogUtil.CopyArray objExistingData, objArray
    End If
    
    'Make sure the header is up to date
    For i = 0 To objLithologyIndex.Count - 1
        objArray(0, i + 1) = CStr(objLithologyIndex.Keys(i))  'Dictionary is zero based collection
    Next i
    
    'Second parse, build our log
    Dim intColumnIndex As Integer
    strCurrentHeaderId = ""
    
    'TODO: assign i equals last index
    i = IIf(Config.NewDocument, 0, lngExistingRowCount - 1)
    adrData.MoveFirst
    Dim dblLastBottomDepth As Double
    Do While Not adrData.EOF
        If strCurrentHeaderId <> Trim$(adrData("CDAuto")) Then
            i = i + 1
            
            If i > 1 Then
                'Create one row exactly as the previous row but uses bottom depth - 0.01
                objArray(i, 0) = dblLastBottomDepth - 0.01
                
                For j = 1 To objLithologyIndex.Count
                    objArray(i, j) = objArray(i - 1, j)
                Next j
                
                'Move to next row
                i = i + 1
            End If
            
            'Initialize array elements with zero
            For j = 1 To objLithologyIndex.Count
                objArray(i, j) = 0#
            Next j
            
            strCurrentHeaderId = Trim$(adrData("CDAuto"))
            dblLastBottomDepth = UnitUtil.ToCurrentUnitSystem("Cuttings_Description_Header_Table", adrData.Fields("Interval_Bottom_Depth"))
        End If
        
        objArray(i, 0) = UnitUtil.ToCurrentUnitSystem("Cuttings_Description_Header_Table", adrData.Fields("Interval_Top_Depth"))
        intLithology = CInt(adrData("Lithology"))
        intColumnIndex = CInt(objLithologyIndex(CStr(intLithology)))
        objArray(i, intColumnIndex) = objArray(i, intColumnIndex) + SqlUtil.GetDoubleValue(adrData("Lithology_pc"))
        
        adrData.MoveNext
    Loop
    
    'Create one row exactly as the previous row but uses bottom depth - 0.01
    i = i + 1
    objArray(i, 0) = dblLastBottomDepth - 0.01
    
    For j = 1 To objLithologyIndex.Count
        objArray(i, j) = objArray(i - 1, j)
    Next j
        
    'Validate
'    Dim dblTotal As Double
'    For i = 1 To UBound(objArray, 1)
'        dblTotal = 0
'        For j = 1 To UBound(objArray, 2)
'            dblTotal = dblTotal + CDbl(objArray(i, j))
'        Next j
'
'        If dblTotal <> 100 Then
'           ' MsgBox "Sum is not equals 100%", vbInformation
'           Debug.Print "total is " & CStr(dblTotal)
'        End If
'    Next i
    
    'Assign litho name
    For i = 0 To objLithologyIndex.Count - 1
        Log.ComponentName i, CStr(objLithologyIndex.Keys(i))
    Next i
    
    'Show in log
    If Not Config.NewDocument Then
        ILogGenerator_ClearLog Log
    End If
    Log.DataTable = objArray
    
    'Clean up
    SqlUtil.DestroyRecordset adrData
    
End Sub

Private Function MakeSql(ByVal HoleId As String) As String
    
    MakeSql = "SELECT Cuttings_Description_Header_Table.CDAuto, Cuttings_Description_Header_Table.Interval_Top_Depth, " + _
        "Cuttings_Description_Header_Table.Interval_Bottom_Depth, " + _
        "Cuttings_Lithology_Table.Seq, Cuttings_Lithology_Table.Lithology, Cuttings_Lithology_Table.Lithology_pc " + _
        "FROM Cuttings_Description_Header_Table INNER JOIN " + _
        "Cuttings_Lithology_Table ON Cuttings_Description_Header_Table.CDAuto = Cuttings_Lithology_Table.CDAuto " + _
        "Where Cuttings_Description_Header_Table.HoleId = '" + HoleId + "'"

    If Not Config.AllDepths Then
        MakeSql = MakeSql + " And " + SqlUtil.MakeDepthFilter("Cuttings_Description_Header_Table.Interval_Top_Depth", "Cuttings_Description_Header_Table.Interval_Bottom_Depth")
    End If
        
    MakeSql = MakeSql + " ORDER BY Cuttings_Description_Header_Table.CDAuto, Cuttings_Lithology_Table.Seq"
        
End Function
