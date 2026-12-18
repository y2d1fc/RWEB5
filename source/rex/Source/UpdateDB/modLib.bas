Attribute VB_Name = "modLib"
Option Explicit

Private Const SQL_DATE_FORMAT As String = "yyyyMMdd hh:mm:ss"
Private strSQL As String

Public Sub ExecuteFile(adc As ADODB.Connection, FileName As String)
    
    If Dir$(App.Path & "\" & FileName) = "" Then
        Err.Raise 10, "ExecuteFile", "File " & FileName & " could not be found."
    End If
    
    Dim intFile As Integer
    intFile = FreeFile
    Open App.Path & "\" & FileName For Input As #intFile
    
    Dim strSQL As String, strLine As String
    While Not EOF(intFile)
        Line Input #intFile, strLine
        If strSQL <> "" Then
            strSQL = strSQL & vbCrLf
        End If
        If Trim$(UCase$(strLine)) <> "GO" Then
            strSQL = strSQL & strLine
        Else
            strSQL = strSQL & ";"
        End If
    Wend
    
    adc.Execute strSQL
    
    Close #intFile
        
End Sub

Public Function GetStringFromFile(ByVal FileName As String) As String
        
    If Dir$(App.Path & "\" & FileName) = "" Then
        Err.Raise 10, "GetStringFromFile", "File " & FileName & " could not be found."
    End If
    
    Dim intFile As Integer
    intFile = FreeFile
    Open App.Path & "\" & FileName For Input As #intFile
    
    Dim strLines As String, strLine As String
    While Not EOF(intFile)
        Line Input #intFile, strLine
        If strLines <> "" Then
            strLines = strLines & vbCrLf
        End If
        strLines = strLines & strLine
    Wend
    Close #intFile
    
    GetStringFromFile = strLines
    
End Function

Public Sub PopulateQueryGroup(adc As ADODB.Connection, FileName As String)
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    adr.Open App.Path & "\" & FileName
    Dim strParentGroupID As String
    Do While Not adr.EOF
        
        If IsNull(adr(3)) Then
            strParentGroupID = "NULL"
        Else
            strParentGroupID = "'" & adr(3) & "'"
        End If
        
        strSQL = "Insert Into " & _
            "[QUERY_GROUPS](QRY_GROUPID, GROUP_NAME, SEQ, PARENT_GROUPID, " & _
            "INTERNAL, USER_ID, PRIVATE) " & _
            "Values('" & adr(0) & "', '" & Replace(adr(1), "'", "''") & "', " & CStr(adr(2)) & ", " & strParentGroupID & ", " & _
            IIf(adr(4), "1", "0") & ", '" & CStr(adr(5)) & "', " & IIf(adr(6), "1", "0") & ")"
        adc.Execute strSQL
        
        adr.MoveNext
        
    Loop
    
    adr.Close
    Set adr = Nothing

End Sub

Public Sub PopulateQueryTemplate(adc As ADODB.Connection, FileName As String)
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    adr.Open App.Path & "\" & FileName
    Dim strParentGroupID As String
    
    Do While Not adr.EOF
        strSQL = "INSERT INTO QUERY_TEMPLATES(" & _
            "QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, " & _
            "BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, " & _
            "INTERNAL, PRIVATE, " & _
            "XML_FILE, RECORD_TYPE, " & _
            "CREATED_BY, CREATE_DATE, " & _
            "MODIFIED_BY, MODIFIED_DATE) " & _
            "Values('" & adr(0) & "', '" & adr(1) & "', '" & Replace(Trim$(adr(2) & ""), "'", "''") & "', " & _
            "'" & Replace(adr(3), "'", "''") & "', '" & adr(4) & "', '" & Replace(adr(5), "'", "''") & "', " & _
            IIf(adr(6), "1", "0") & ", " & IIf(adr(7), "1", "0") & ", " & _
            "'" & Replace(adr(8), "'", "''") & "', " & _
            "'" & Trim$(adr(9)) & "', " & _
            "'" & adr(10) & "', '" & Format$(adr(11), SQL_DATE_FORMAT) & "', " & _
            "'" & adr(12) & "', '" & Format$(adr(13), SQL_DATE_FORMAT) & "')"
            
        adc.Execute strSQL
        
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing
    
End Sub

Public Sub PopulateTableNames(ByRef adc As ADODB.Connection, FileName As String)
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    adr.Open App.Path & "\" & FileName
    Dim strUserAlias As String
    Do While Not adr.EOF
        If IsNull(adr(3)) Then
            strUserAlias = "NULL"
        Else
            strUserAlias = "'" & Replace(adr(3), "'", "''") & "'"
        End If
        strSQL = "INSERT INTO TABLE_NAMES " & _
           "Values('" & adr(0) & "', '" & adr(1) & "', '" & Trim$(adr(2)) & "', " & _
            strUserAlias & ", '" & adr(4) & "', '" & Replace(adr(5), "'", "''") & "', " & _
            "'" & Format$(adr(6), SQL_DATE_FORMAT) & "', " & _
            "'" & Format$(adr(7), SQL_DATE_FORMAT) & "')"
        adc.Execute strSQL
        
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing

End Sub

Public Sub PopulateFieldNames(ByRef adc As ADODB.Connection, FileName As String)
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    adr.Open App.Path & "\" & FileName
    Dim strUserAlias As String
    Do While Not adr.EOF
        If IsNull(adr(5)) Then
            strUserAlias = "NULL"
        Else
            strUserAlias = "'" & Replace(adr(5), "'", "''") & "'"
        End If
        strSQL = "INSERT INTO FIELD_NAMES " & _
           "Values('" & adr(0) & "', '" & adr(1) & "', " & CStr(adr(2)) & ", " & _
            "'" & Replace(adr(3), "'", "''") & "', '" & adr(4) & "', " & strUserAlias & ", " & _
            CStr(adr(6)) & ", " & CStr(adr(7)) & ", " & IIf(adr(8), "1", "0") & ", " & _
            " " & _
            "'" & Trim$(adr(9) & "") & "', " & _
            "'" & Trim$(adr(10) & "") & "', " & _
            "'" & Format$(adr(11), SQL_DATE_FORMAT) & "', " & _
            "'" & Format$(adr(12), SQL_DATE_FORMAT) & "')"
        adc.Execute strSQL
        
        adr.MoveNext
        
    Loop
    
    adr.Close
    Set adr = Nothing

End Sub

Public Sub PopulateTableLinks(adc As ADODB.Connection, FileName As String)
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    adr.Open App.Path & "\" & FileName
    Dim strParentGroupID As String
    
    Do While Not adr.EOF
        strSQL = "INSERT INTO TABLE_LINKS(LINK_ID, SEQ, PRIMARY_FIELD_ID, FOREIGN_FIELD_ID) " & _
            "Values('" & adr(0) & "', '" & adr(1) & "', '" & adr(2) & "', '" & adr(3) & "')"
        adc.Execute strSQL
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing
    
End Sub

