Attribute VB_Name = "LogUtil"
Option Explicit

'Abstract   : Generic way to clear log
Public Sub ClearLog(ByVal Log As Object)
    
    Dim objArray()
    ReDim objArray(0 To 0, 0 To 1)
    objArray(0, 0) = "Depth"
    objArray(0, 1) = "Value"
    Log.DataTable = objArray
    
'    While Log.NbOfData < 0
'        'Log.RemoveData 0
'    Wend
    
End Sub

'Abstract   : Clear a comment log - type = 8.
Public Sub ClearCommentLog(ByVal Log As Object)
    
    While Log.NbOfData > 0
        Log.RemoveCommentBox 0
    Wend
    
End Sub

Public Sub ClearEngineeringLog(ByVal Log As Object)
    
'    While Log.NbDrillItem > 0
'        Log.RemoveDrillItem 0
'    Wend
    
End Sub

Public Function ConvertToArray(ByVal Data As ADODB.Recordset, ByVal ColumnCount As Integer) As Variant
    
    Dim objArray()
    ReDim objArray(0 To Data.RecordCount - 1, 0 To ColumnCount - 1)
    
    Dim intRow As Integer, intColumn As Integer
    intRow = 0
    While Not Data.EOF
        For intColumn = 0 To ColumnCount - 1
            objArray(intRow, intColumn) = Data(intColumn)
        Next intColumn
        
        Data.MoveNext
        intRow = intRow + 1
    Wend
    
    ConvertToArray = objArray
    
End Function

Public Function GetLogByTitle(ByVal objBoreHole As Object, ByVal Title As String) As Object

    Dim intLogCount As Integer
    intLogCount = objBoreHole.NbOfLogs
    
    Dim i As Integer, objLog As Object
    'Iterate through logs in document
    For i = 0 To intLogCount - 1
        
        'Get reference to log object
        Set objLog = objBoreHole.Log(i)
        
        If UCase$(objLog.Name) = UCase$(Title) Then
            Set GetLogByTitle = objLog
            Exit Function
        End If
    
    Next i
    
    Set GetLogByTitle = Nothing

End Function

'Check whether Depth is in selected ranges
'Param Depth is in selected unit system
Public Function IsDepthInRange(ByVal Depth As Double) As Boolean
    
    If Config.AllDepths Then
        IsDepthInRange = True
        Exit Function
    End If
    
    IsDepthInRange = (Depth >= Config.StartDepth) And (Depth <= Config.EndDepth)
    
End Function

Public Sub CopyArray(ByRef SourceArray(), ByRef TargetArray())

    Dim i As Long, j As Long
    Dim intRow As Long, intColumn As Long
    For i = LBound(SourceArray, 1) To UBound(SourceArray, 1)
        If intRow > UBound(TargetArray, 1) Then
            Exit For
        End If
        
        intColumn = 0
        For j = LBound(SourceArray, 2) To UBound(SourceArray, 2)
            If intColumn > UBound(TargetArray, 2) Then
                Exit For
            End If
            TargetArray(intRow, intColumn) = SourceArray(i, j)
            intColumn = intColumn + 1
        Next j
        intRow = intRow + 1
    Next i
    
End Sub

Public Sub PrintArray(ByRef objArray())
    
    Dim i As Long, j As Long
    Dim lngStartRow As Long, lngEndRow As Long
    Dim lngStartColumn As Long, lngEndColumn As Long
    lngStartRow = LBound(objArray, 1)
    lngEndRow = UBound(objArray, 1)
    
    lngStartColumn = LBound(objArray, 2)
    lngEndColumn = UBound(objArray, 2)
    
    For i = lngStartRow To lngEndRow
        Dim strToPrint As String
        strToPrint = ""
        For j = lngStartColumn To lngEndColumn
            If strToPrint <> "" Then
                strToPrint = strToPrint & vbTab
            End If
            strToPrint = strToPrint & objArray(i, j)
        Next j
        
        Debug.Print strToPrint
    Next i
    
End Sub



'Private Sub ClearLogData(ByVal Log As Object)
'
'    Dim obj
'    Dim i As Integer
'    For i = Log.NbOfData To 1 Step -1
'        Log.RemoveData i
'    Next i
'
'End Sub

'Private Function CreateLogByTitle(ByVal Title As String) As WellCAD.Log
'
'    Dim objLog As WellCAD.Log
'
'    Select Case Title
'        Case "Gas"
'            Set objLog = objBoreHole.InsertNewLog(15)
'        'TODO: write all other log
'
'    End Select
'
'    Set CreateLogByTitle = objLog
'
'End Function
