Attribute VB_Name = "DBUpdateTo5_18_5"
Option Explicit

Private Const UPGRADE_SCRIPT_FILENAME As String = "RWeb_5_18_4_to_5_18_5.sql"
'Private Const UPGRADE_SCRIPT_FOLDERNAME As String = "Scripts\5.18.5\Update_Data_MorningReportTable_DailyCost_5_18_5.sql"

Public Sub UpgradeDatabase(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)
    'Get database version
    Dim ver As Version
    ver = RWEBDBUtility.GetRWEBDatabaseVersion(Database)
    
    If ver.Major = 5 Then
        If ver.Minor = 18 Then
            If ver.Build = 5 Then
                Err.Raise vbObjectError + 100, "UpgradeDatabase", "Database doesn't need an upgrade."
            End If
        End If
    End If
    
    'This update only create new entry in LU_Reports for security report
    UpdateDatabaseContents Server, Database
    
    modMain.AddToStatus ("-- Upgraded to version 5.18.5 successfully --")
End Sub

Private Sub UpdateDatabaseContents(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)
   Dim fso As New FileSystemObject
   Dim ts As TextStream
   Dim SQLUpgradeScript As String
   Dim SQLTransactedQuery() As String
   Dim splitter As String
   Dim i As Integer
   Dim path As String
  
   SQLUpgradeScript = ""
   splitter = Trim(vbCrLf & "GO" & vbCrLf)
  
   path = App.path
  
   If (Not fso.FileExists(App.path & "\" & UPGRADE_SCRIPT_FILENAME)) Then
      Err.Raise 551, , "Error: Unable to locate upgrade script file. Upgrade fails."
   End If
  
   Set ts = fso.OpenTextFile(App.path & "\" & UPGRADE_SCRIPT_FILENAME, ForReading, False)
  
   SQLUpgradeScript = ts.ReadAll
  
   ts.Close
   Set ts = Nothing
   Set fso = Nothing

   If (SQLUpgradeScript <> "") Then
      Dim adc As ADODB.Connection
      Set adc = CreateADOConnection(Server, Database)
      
      SQLTransactedQuery = Split(SQLUpgradeScript, splitter, , vbTextCompare)

      On Error GoTo Upgrade_Fails
      For i = 0 To UBound(SQLTransactedQuery)
       
         Debug.Print i & "/" & UBound(SQLTransactedQuery)
       
         If InStr(SQLTransactedQuery(i), "BEGIN TRANSACTION") > 0 Or InStr(SQLTransactedQuery(i), "BEGIN TRAN") > 0 Then
               adc.BeginTrans
               adc.Execute Replace(SQLTransactedQuery(i), "GO", "")
               adc.CommitTrans
         Else
               adc.Execute Replace(SQLTransactedQuery(i), "GO", "")
         End If
      Next
      
      adc.Close
      Set adc = Nothing
      On Error GoTo 0
   End If
  
   'ExecuteAdditionalScripts Server, Database

   GoTo exit_sub

Upgrade_Fails:
   adc.RollbackTrans
   adc.Close
   Set adc = Nothing
   
   Err.Raise 550, , "Unable to upgrade database. There is a problem with the upgrade script." & vbCrLf & "Detail Error: " & Err.Number & ", " & Err.Description
  
   GoTo exit_sub
  
exit_sub:

End Sub

'Private Sub ExecuteAdditionalScripts(ByVal Server As SQLDMO.SQLServer2, ByVal Database As SQLDMO.Database2)
'   Dim fso As New FileSystemObject
'   Dim ts As TextStream
'   Dim SQLUpgradeScript As String
'   Dim SQLTransactedQuery() As String
'   Dim splitter As String
'   Dim i As Integer
'
'   SQLUpgradeScript = ""
'   splitter = Trim(vbCrLf & "GO" & vbCrLf)
'
'   If (Not fso.FileExists(App.path & "\" & UPGRADE_SCRIPT_FOLDERNAME)) Then
'      Err.Raise 551, , "Error: Unable to locate upgrade script file. Upgrade fails."
'   End If
'
'   Set ts = fso.OpenTextFile(App.path & "\" & UPGRADE_SCRIPT_FOLDERNAME, ForReading, False)
'
'   SQLUpgradeScript = ts.ReadAll
'
'   ts.Close
'   Set ts = Nothing
'   Set fso = Nothing
'
'   If (SQLUpgradeScript <> "") Then
'      Dim adc As ADODB.Connection
'      Set adc = CreateADOConnection(Server, Database)
'
'      SQLTransactedQuery = Split(SQLUpgradeScript, splitter, , vbTextCompare)
'
'      On Error GoTo Upgrade_Fails
'
'      For i = 0 To UBound(SQLTransactedQuery)
'
'         Debug.Print i & "/" & UBound(SQLTransactedQuery)
'
'         If InStr(SQLTransactedQuery(i), "BEGIN TRANSACTION") > 0 Or InStr(SQLTransactedQuery(i), "BEGIN TRAN") > 0 Then
'               adc.BeginTrans
'               adc.Execute Replace(SQLTransactedQuery(i), "GO", "")
'               adc.CommitTrans
'         Else
'               adc.Execute Replace(SQLTransactedQuery(i), "GO", "")
'         End If
'      Next
'
'      adc.Close
'      Set adc = Nothing
'
'      On Error GoTo 0
'  End If
'
'  GoTo exit_sub
'
'Upgrade_Fails:
'  adc.RollbackTrans
'  adc.Close
'  Set adc = Nothing
'
'  Err.Raise 550, , "Unable to upgrade database. There is a problem with the upgrade script." & vbCrLf & "Detail Error: " & Err.Number & ", " & Err.Description
'
'  GoTo exit_sub
'
'exit_sub:
'
'End Sub



