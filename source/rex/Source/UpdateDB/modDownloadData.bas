Attribute VB_Name = "modDownloadData"
Option Explicit

Public Sub DownloadTableData(ByRef adc As ADODB.Connection, ByVal TableName As String)
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    
    Dim strSQL As String
    strSQL = "Select * From " & TableName
    
    adr.Open strSQL, adc, adOpenStatic, adLockReadOnly
    adr.ActiveConnection = Nothing
    
    Dim strFile As String
    strFile = App.Path & "\" & TableName & ".DAT"
        
    If Dir(strFile) <> "" Then
        Kill strFile
    End If
    
    adr.Save strFile
    
    adr.Close
    Set adr = Nothing
    
End Sub
