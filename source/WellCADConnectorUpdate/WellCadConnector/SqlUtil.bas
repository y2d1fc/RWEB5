Attribute VB_Name = "SqlUtil"
Option Explicit

Public Function SqlSafe(ByVal Sql As String) As String
    SqlSafe = Replace(Sql, "'", "''")
End Function

Public Function GetRecordset(ByVal Connection As ADODB.Connection, ByVal Sql As String) As ADODB.Recordset

    'Get data
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open Sql, Connection, adOpenStatic, adLockReadOnly
    Set adr.ActiveConnection = Nothing
    
    Set GetRecordset = adr
    
End Function

Public Function GetDoubleValue(ByVal Value As Variant) As Double
    
    If IsNull(Value) Then
        GetDoubleValue = 0
        Exit Function
    End If
    
    GetDoubleValue = CDbl(Value)
    
End Function

Public Function GetIntegerValue(ByVal Value As Variant) As Integer
    
    If IsNull(Value) Then
        GetIntegerValue = 0
        Exit Function
    End If
    
    GetIntegerValue = CInt(Value)
    
End Function

Public Function FormatDate(ByVal Value As Variant) As String
    
    If IsNull(Value) Then
        FormatDate = ""
        Exit Function
    End If
    
    FormatDate = Format$(Value, "dd MMM yyyy")
    
End Function

Public Function IsRecordsetNullOrEmpty(ByVal Value As ADODB.Recordset) As Boolean
    
    IsRecordsetNullOrEmpty = True
    
    If Value Is Nothing Then
        Exit Function
    End If
    
    If Value.RecordCount = 0 Then
        Exit Function
    End If
    
    IsRecordsetNullOrEmpty = False
        
End Function

Public Sub DestroyRecordset(ByVal Value As ADODB.Recordset)
    
    If Value Is Nothing Then
        Exit Sub
    End If
    
    'Value.Close
    Set Value = Nothing
    
End Sub

Public Sub DestroyConnection(ByVal Connection As ADODB.Connection)
    
    If Not Connection Is Nothing Then
        If Connection.State <> adStateClosed Then
            Connection.Close
        End If
        Set Connection = Nothing
    End If
    
End Sub

Public Function SqlChar(ByVal sTxt As String) As String
    
'   If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
'      If Left$(sTxt, 1) = "{" And Right$(sTxt, 1) = "}" Then
'         SqlChar = sTxt
'      Else
'         SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
'      End If
'   Else
      SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
'   End If
End Function

Public Function MakeDepthFilter(ByVal FieldName As String, Optional ByVal FieldName2 As String = "")
    
    MakeDepthFilter = "(" + FieldName + " >= " + CStr(Config.StartDepthInSI) + " And " + IIf(FieldName2 = "", FieldName, FieldName2) + " <= " + CStr(Config.EndDepthInSI) + ")"
    
End Function

