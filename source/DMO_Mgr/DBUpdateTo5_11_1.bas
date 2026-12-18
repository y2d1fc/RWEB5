Attribute VB_Name = "DBUpdateTo5_11_1"
Option Explicit

Private Const SQL_UPDATE_TBL_ADMIN As String = "Update tblAdmin Set DBVer_Minor = 11, DBVer_Build = 1 Where DBVer_Minor = 11 And DBVer_Build = 0"
'

Public Sub UpgradeDatabase(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)

    'Get database version
    Dim ver As Version
    ver = RWEBDBUtility.GetRWEBDatabaseVersion(Database)
    
    If ver.Major = 5 Then
        If ver.Minor = 11 Then
            If ver.Build = 1 Then
                Err.Raise vbObjectError + 100, "UpgradeDatabase", "Database doesn't need an upgrade."
            End If
        End If
    End If
    
    'This update only create new entry in LU_Reports for security report
    UpdateDatabaseContents Server, Database
    
    modMain.AddToStatus ("-- Upgraded to version 5.11.1 successfully --")
End Sub

   
'This routine will add:
'1. Report definition in LU_REPORTS for security report
'
'2. New table and field definition in TABLE_NAMES and FIELD_NAMES table:
'2.1 Well_Formation_Tops_Table_From_Sidetrack
'2.2 LU_UserSet_From_Sidetrack
'2.3 LU_Formations_From_Sidetrack
'
'3. New links in TABLE_LINKS:
'3.1 From tblSideTrack to Well_Formation_Tops_Table_From_Sidetrack
'3.2 From LU_UserSet_From_Sidetrack To Well_Formation_Tops_Table_From_Sidetrack
'3.3 From LU_Formations_From_Sidetrack to Well_Formation_Tops_Table_From_Sidetrack
'
Private Sub UpdateDatabaseContents(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)
       
    On Error GoTo ErrorHandler
    
    'Create connection and insert new report template information
    Dim adc As ADODB.Connection
    Set adc = CreateADOConnection(Server, Database)
    
    adc.BeginTrans
    
    'Create new entry in report template definition for RWEB Security report
    Dim strSQL As String
    strSQL = "Insert Into LU_Reports(ReportName, LogoID, LogoObject1Top, LogoObject1Left, LogoObject1_X_Aspect_Ratio, LogoObject1_Y_Aspect_Ratio, " & _
        "LogoObject2Top, LogoObject2Left, LogoObject2_X_Aspect_Ratio, LogoObject2_Y_Aspect_Ratio) " & _
        "Values('security.rpt', '{E403EB46-B1C6-11D5-A285-000039DC3080}', 300, 100, 100, 100, " & _
        "250, 50,  30,  30)"
    adc.Execute strSQL


    UpdateTable adc, "TABLE_NAMES", "TABLE_ID"
    UpdateTable adc, "FIELD_NAMES", "FIELD_ID"
    UpdateTable adc, "TABLE_LINKS", "LINK_ID"
    UpdateTable adc, "QUERY_TEMPLATES", "QRY_TEMPLATEID"
    
    'Update database version
    adc.Execute SQL_UPDATE_TBL_ADMIN
    
    adc.CommitTrans
    
    'Clean up
    adc.Close
    Set adc = Nothing
    
    Exit Sub
    
ErrorHandler:

    adc.RollbackTrans
    Err.Raise vbObjectError + 200, "DBUpdateTo5_11_1.UpdateDatabaseContents", "Cannot update database content: " + vbCrLf + Err.Description
    
End Sub

Private Sub UpdateTable(ByRef adc As ADODB.Connection, ByRef TableName As String, ByRef KeyFieldName As String)
    
    'Create cursor for destination database
    Dim adrDest As ADODB.Recordset, strSQL As String
    strSQL = "Select * From " & TableName
    Set adrDest = New ADODB.Recordset
    adrDest.Open strSQL, adc, adOpenStatic, adLockOptimistic
    
    'Open source from binary file
    Dim adrSource As ADODB.Recordset
    Set adrSource = New ADODB.Recordset
    adrSource.Open App.Path & "\" & TableName & ".DAT"
    
    'Iterate through source and perform insert/update
    Dim f As ADODB.Field
    Do While Not adrSource.EOF
          
        'Check whether exist
        adrDest.MoveFirst
        adrDest.Find KeyFieldName & " = '" & adrSource.Fields(KeyFieldName).Value & "'"
        If adrDest.EOF Then
            adrDest.AddNew
        End If
        
        'Assign each field value from source
        For Each f In adrSource.Fields
            adrDest.Fields(f.Name) = f.Value
        Next f
        adrDest.Update
        
        adrSource.MoveNext
    Loop
    
    'Clean up
    adrDest.Close
    adrSource.Close
    Set adrDest = Nothing
    Set adrSource = Nothing
    
End Sub


