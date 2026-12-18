VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Export"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

'Class          : Export
'Abstract       : Export an ExportReader into various format
'Author         : Dany Irawan
'Created        : June 14, 2005
'Dependency     : ExportFormatInterface, ExportWriterInterface
'Modifications  :

Option Explicit

Private Const ERROR_BASE As Long = 200000

Private WithEvents mvarData As ADODB.Recordset
Attribute mvarData.VB_VarHelpID = -1
Private mvarView As View
Private mvarIsHeader As Boolean
Private mvarIsUnit As Boolean
Private mvarExportFormat As ExportFormatInterface
Private mvarExportWriter As ExportWriterInterface

Public Event RowExported(ByRef Cancel As Boolean)

Public Sub Init(ByRef Data As ADODB.Recordset, ByRef View As View, ByVal IsHeader As Boolean, ByVal IsUnit As Boolean)
        
    Set mvarData = Data
    Set mvarView = View
    mvarIsHeader = IsHeader
    mvarIsUnit = IsUnit
    
End Sub

Public Sub SetExportFormat(ByRef ExportFormat As ExportFormatInterface)
    Set mvarExportFormat = ExportFormat
End Sub

Public Sub SetExportWriter(ByRef ExportWriter As ExportWriterInterface)
    Set mvarExportWriter = ExportWriter
End Sub

Private Function getConvertUnit(ByRef objView As View, ByRef tableName As String, ByRef FieldName As String) As String
   Dim intFieldCount As Integer
   Dim intNumberField As Integer
   Dim strUnitName As String
   Dim varValue As String
   Dim i As Integer
   Dim objViewFields As Collection
   
   intFieldCount = objView.GetViewFields.count
   Set objViewFields = objView.GetViewFields
   ReDim arrViewFields(intFieldCount)
   intNumberField = 0
   For i = 1 To (intFieldCount)
      If objViewFields(i).UnitName = "" Then
          If tableName = objViewFields(i).ViewTable.SQLTableName And FieldName = objViewFields(i).ViewTableField.SQLFieldName Then
               strUnitName = objViewFields(i).ViewTableField.DefaultUnit
               Exit For
          End If
      Else
          strUnitName = objViewFields(i).UnitName
      End If
   Next i
   
   getConvertUnit = strUnitName
End Function

Private Function ConvertPivotCuttings(ByRef dataSource As ADODB.Recordset, ByRef objView As View) As ADODB.Recordset
   Const Interval_Top_Depth As String = "Interval_Top_Depth"
   Const Interval_Bottom_Depth As String = "Interval_Bottom_Depth"
   Const Sample_Interval As String = "Sample_Interval"
   Const Cuttings_Lithology_pc As String = "Cuttings_Lithology_pc"
   Const Cuttings_Lithology_Qualifier As String = "Cuttings_Lithology_Qualifier"
   Const Cuttings_Lithology As String = "Cuttings_Lithology"
   Const Count_Cuttings As String = "Count_Cuttings"
   Const Remark_Cuttings As String = "Remark_Cuttings"
   Const Value_Cuttings As String = "Value_Cuttings"
   'Const Id As String = "Id"
 
   Dim recInterval As ADODB.Recordset
   Dim recDataSource As ADODB.Recordset
   Dim recCuttings As ADODB.Recordset
   Dim recResult As ADODB.Recordset
   Dim strSQL As String
   
   dataSource.Sort = Interval_Top_Depth & " Asc"
   
   strSQL = "Create Table #Interval (" & _
             "" & Interval_Top_Depth & " float ," & _
             "" & Interval_Bottom_Depth & " float," & _
             "" & Sample_Interval & " float" & _
             ");"
   SQLConnectionQuery.Execute strSQL
   
   Dim key As Double
   Dim i As Integer
   Dim j As Integer
   key = -1
   Set recDataSource = New ADODB.Recordset
   Set recDataSource = dataSource.Clone
   recDataSource.Sort = Interval_Top_Depth & " Asc"
   recDataSource.MoveFirst
   For i = 0 To recDataSource.RecordCount - 1
      If key = -1 Or key <> CDec(recDataSource.Fields("" & Interval_Top_Depth & "")) Then
         key = CDec(recDataSource.Fields("Interval_Top_Depth"))
         
         strSQL = "Insert Into #Interval (" & Interval_Top_Depth & ", " & Interval_Bottom_Depth & ", " & Sample_Interval & ") " & _
                  "Values (" & CDec(recDataSource.Fields("" & Interval_Top_Depth & "")) & "," & CDec(recDataSource.Fields("" & Interval_Bottom_Depth & "")) & ", " & CDec(recDataSource.Fields("" & Sample_Interval & "")) & ")"
         
         SQLConnectionQuery.Execute strSQL
      End If
      recDataSource.MoveNext
   Next i
   
   strSQL = "Create Table #Cuttings (" & _
             "" & Interval_Top_Depth & " float ," & _
             "" & Count_Cuttings & " int," & _
             "" & Remark_Cuttings & " nvarchar(225)," & _
             "" & Value_Cuttings & " nvarchar(225)" & _
            ");"
   SQLConnectionQuery.Execute strSQL
   
   Set recInterval = New ADODB.Recordset
   Dim count As Integer
   Dim Max As Integer
   Dim first As Boolean
   strSQL = "Select " & Interval_Top_Depth & ", " & Interval_Bottom_Depth & ", " & Sample_Interval & " From #Interval Order By " & Interval_Top_Depth & " Asc "
   recInterval.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
   If recInterval.RecordCount > 0 Then
      key = -1
      count = 0
      Max = 0
      recInterval.MoveFirst
      For i = 0 To recInterval.RecordCount - 1
         count = 1
         If key = -1 Or key <> CDec(recInterval.Fields("" & Interval_Top_Depth & "")) Then
            key = CDec(recInterval.Fields("" & Interval_Top_Depth & ""))
            Set recDataSource = New ADODB.Recordset
            Set recDataSource = dataSource.Clone
            recDataSource.Sort = Interval_Top_Depth & " Asc"
            If recDataSource.RecordCount > 0 Then
               first = True
               recDataSource.MoveFirst
               For j = 0 To recDataSource.RecordCount - 1
                  If CStr(key) = CStr(recDataSource.Fields("" & Interval_Top_Depth & "")) Then
                     strSQL = "Insert Into #Cuttings (" & Interval_Top_Depth & ", " & Count_Cuttings & ", " & Remark_Cuttings & ", " & Value_Cuttings & ") " & _
                              "Values (" & key & "," & count & ", '" & Cuttings_Lithology_pc & CStr(count) & "', '" & recDataSource.Fields(5) & "')"
                     SQLConnectionQuery.Execute strSQL
      
                     strSQL = "Insert Into #Cuttings (" & Interval_Top_Depth & ", " & Count_Cuttings & ", " & Remark_Cuttings & ", " & Value_Cuttings & ") " & _
                              "Values (" & key & "," & count & ", '" & Cuttings_Lithology_Qualifier & CStr(count) & "', '" & recDataSource.Fields(4) & "')"
                     SQLConnectionQuery.Execute strSQL
      
                     strSQL = "Insert Into #Cuttings (" & Interval_Top_Depth & ", " & Count_Cuttings & ", " & Remark_Cuttings & ", " & Value_Cuttings & ") " & _
                              "Values (" & key & "," & count & ", '" & Cuttings_Lithology & CStr(count) & "', '" & recDataSource.Fields(3) & "')"
                     SQLConnectionQuery.Execute strSQL
                  
                     If Max < count Then
                        Max = count
                     End If
                     
                     count = count + 1
                     
                     first = False
                  Else
                     If first = False Then
                        Exit For
                     End If
                  End If
                  
                  
                  recDataSource.MoveNext
               Next j
            End If
         End If
         
         recInterval.MoveNext
      Next i
   End If

   
   Dim strSQLField As String
   Dim strSQLValues As String
   Dim strSQLFieldQuery As String
   Dim strSQLResult As String
   Dim CountField As Integer
   
   strSQLField = ""
   strSQLValues = ""
   strSQLFieldQuery = ""
   CountField = 2
   strSQL = "Create Table #Result (" & _
             "" & Interval_Top_Depth & " float " & _
             ", " & Interval_Bottom_Depth & " float" & _
             ", " & Sample_Interval & " float"
   strSQLFieldQuery = Interval_Top_Depth & ", " & Interval_Bottom_Depth & ", " & Sample_Interval
   
   For i = 1 To Max
      strSQL = strSQL & ", " & Cuttings_Lithology & CStr(i) & " nvarchar(255)"
      strSQLFieldQuery = strSQLFieldQuery & ", " & Cuttings_Lithology & CStr(i)
      CountField = CountField + 1
   Next i

   For i = 1 To Max
      strSQL = strSQL & ", " & Cuttings_Lithology_Qualifier & CStr(i) & " nvarchar(255)"
      strSQLFieldQuery = strSQLFieldQuery & ", " & Cuttings_Lithology_Qualifier & CStr(i)
      CountField = CountField + 1
   Next i

   For i = 1 To Max
      strSQL = strSQL & ", " & Cuttings_Lithology_pc & CStr(i) & " nvarchar(255)"
      strSQLFieldQuery = strSQLFieldQuery & ", " & Cuttings_Lithology_pc & CStr(i)
      CountField = CountField + 1
   Next i

   strSQL = strSQL & ");"
   SQLConnectionQuery.Execute strSQL
   
   Dim K As Integer
   Dim field() As String
   field = Split(strSQLFieldQuery, ",")
   
   
   Dim colName As String
   Dim col As Variant
   Dim strUnit As String
   Dim objUnit As New Unit
   Dim valueConvertUnit As Variant
   colName = ""
   key = -1
   recInterval.MoveFirst
   For i = 0 To recInterval.RecordCount - 1
      key = CDec(recInterval.Fields("" & Interval_Top_Depth & ""))
      
      strSQLField = "Insert Into #Result ( " & Interval_Top_Depth & ", " & Interval_Bottom_Depth & ", " & Sample_Interval & " "
      strUnit = getConvertUnit(objView, "Cuttings_Description_Header_Table", "" & Interval_Top_Depth & "")
      valueConvertUnit = objUnit.ConvertFromSI("Cuttings_Description_Header_Table", "" & Interval_Top_Depth & "", key, strUnit)
      strSQLValues = " Values ( " & CDec(valueConvertUnit) & ""
      
      strUnit = getConvertUnit(objView, "Cuttings_Description_Header_Table", "" & Interval_Bottom_Depth & "")
      valueConvertUnit = objUnit.ConvertFromSI("Cuttings_Description_Header_Table", "" & Interval_Bottom_Depth & "", recInterval.Fields("" & Interval_Bottom_Depth & ""), strUnit)
      strSQLValues = strSQLValues & " , " & CDec(valueConvertUnit) & ""
      
      strUnit = getConvertUnit(objView, "Cuttings_Description_Header_Table", "" & Sample_Interval & "")
      valueConvertUnit = objUnit.ConvertFromSI("Cuttings_Description_Header_Table", "" & Sample_Interval & "", recInterval.Fields("" & Sample_Interval & ""), strUnit)
      strSQLValues = strSQLValues & ", " & CDec(valueConvertUnit)
      
      
      Set recCuttings = New ADODB.Recordset
      strSQL = "Select " & Interval_Top_Depth & ", " & Count_Cuttings & ", " & Remark_Cuttings & ", " & Value_Cuttings & " From #Cuttings Where " & Interval_Top_Depth & " = " & key & " Order By " & Interval_Top_Depth & " Asc "
      recCuttings.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
      If recCuttings.RecordCount > 0 Then
         recCuttings.MoveFirst

         For j = 0 To recCuttings.RecordCount - 1
            If Not IsNull(recCuttings.Fields("" & Remark_Cuttings & "")) Then
               colName = recCuttings.Fields("" & Remark_Cuttings & "")
               strSQLField = strSQLField & ", " & colName
            End If

            For K = 0 To CountField
               If LTrim(RTrim(field(K))) = LTrim(RTrim(colName)) Then
                  strSQLValues = strSQLValues & ", '" & CStr(recCuttings.Fields("" & Value_Cuttings & "")) & "'"
                  Exit For
               End If
            Next K
            
            recCuttings.MoveNext
         Next j
      End If
      
      strSQLResult = strSQLField & ") " & strSQLValues & ") "
      SQLConnectionQuery.Execute strSQLResult
      
      recInterval.MoveNext
   Next i
   
   
   strSQL = "Select " & strSQLFieldQuery & " From #Result Order By " & Interval_Top_Depth & " Asc"
   Set recResult = New ADODB.Recordset
   recResult.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
   
   strSQL = "Drop Table #Interval"
   SQLConnectionQuery.Execute strSQL
   strSQL = "Drop Table #Cuttings"
   SQLConnectionQuery.Execute strSQL
   strSQL = "Drop Table #Result"
   SQLConnectionQuery.Execute strSQL
   
   recInterval.Close
   Set recInterval = Nothing
   
   recDataSource.Close
   Set recDataSource = Nothing
   
   recCuttings.Close
   Set recCuttings = Nothing
   
   Set ConvertPivotCuttings = recResult
End Function

Public Function RecordsetToCSV(rsData As ADODB.Recordset, Optional ShowColumnNames As Boolean = True, Optional NULLStr As String = "") As String
    Dim K As Long, RetStr As String
    
    If ShowColumnNames Then
        For K = 0 To rsData.Fields.count - 1
            RetStr = RetStr & ",""" & rsData.Fields(K).Name & """"
        Next K
        
        RetStr = Mid(RetStr, 2) & vbNewLine
    End If
    
    RetStr = RetStr & """" & rsData.GetString(adClipString, -1, """,""", """" & vbNewLine & """", NULLStr)
    RetStr = Left(RetStr, Len(RetStr) - 3)
    
    RecordsetToCSV = RetStr
End Function

Private Sub ExportToCSV(sourceData As ADODB.Recordset, path As String)
   Dim CSVData As String
    CSVData = RecordsetToCSV(sourceData, True)

    Open path For Binary Access Write As #1
        Put #1, , CSVData
    Close #1
End Sub

Private Sub ExportToExcel(sourceData As ADODB.Recordset, path As String)
'   Dim XLS As Object
'   Set XLS = CreateObject("Excel.Application")
'   XLS.Visible = True
'   XLS.Workbooks.Add
'   XLS.range("A2").CopyFromRecordset sourceData
   
'   Dim oExcel As Object
'   Dim oBook As Object  'Excel.Workbook
'   Dim oSheet As Object ' Excel.Worksheet
'   Dim iCol As Integer
'
'   Set oExcel = CreateObject("Excel.Application")
'   oExcel.Visible = True
'   Set oBook = oExcel.Workbooks.Add
'   Set oSheet = oBook.Worksheets(1)
'
'   For iCol = 0 To sourceData.Fields.count - 1
'        oSheet.Cells(1, iCol + 1).Value = sourceData.Fields(iCol).Name
'    Next iCol
'
'    oExcel.range("A2").CopyFromRecordset sourceData
'
''    oBook.SaveAs FileName:=Replace(path, ".xls", ".csv", , , vbTextCompare), FileFormat:=xlCSVMSDOS, CreateBackup:=False
''    oExcel.Quit
'
'    Set oSheet = Nothing
'    Set oBook = Nothing
'    Set oExcel = Nothing

   ExportToCSV sourceData, path
End Sub

Public Sub ExportPrivot(path As String)
   Set mvarData = ConvertPivotCuttings(mvarData, mvarView)
   ExportToExcel mvarData, path
End Sub

'Abstract   : Export data to certain format
Public Sub Export()
    
    Dim blnIsCancel As Boolean
    
    'define reader and formatter
    Dim objReader As ExportReader
    Set objReader = New ExportReader
    
    objReader.Init mvarData, mvarView
    mvarExportFormat.Init objReader, mvarView, mvarIsHeader, mvarIsUnit
    
    mvarExportWriter.OpenWriter
    Do While Not mvarExportFormat.EOF
    
        mvarExportWriter.WriteString mvarExportFormat.ReadLine
        RaiseEvent RowExported(blnIsCancel)
        DoEvents
        
        If blnIsCancel Then
            Exit Do
        End If
        
    Loop
    
    mvarExportWriter.CloseWriter
    
End Sub

Private Sub Class_Terminate()
    
    Set mvarData = Nothing
    Set mvarView = Nothing
    
End Sub


