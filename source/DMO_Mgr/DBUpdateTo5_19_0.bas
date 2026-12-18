Attribute VB_Name = "DBUpdateTo5_19_0"
Option Explicit

Private Const UPGRADE_SCRIPT_FILENAME As String = "RWeb_5_18_10_to_5_19_0.sql"
Private Const UPGRADE_SCRIPT_FILENAMEADD1 As String = "Scripts\5.19.0\CREATE VIEW VM_Run_Full.sql"
Private Const UPGRADE_SCRIPT_FILENAMEADD2 As String = "Scripts\5.19.0\CREATE_VIEW_VM_Run_Full_Publisher.sql"

Public Sub UpgradeDatabase(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)
    'Get database version
    Dim ver As Version
    ver = RWEBDBUtility.GetRWEBDatabaseVersion(Database)
    
    If ver.Major = 5 Then
        If ver.Minor = 19 Then
            If ver.Build = 0 Then
                Err.Raise vbObjectError + 100, "UpgradeDatabase", "Database doesn't need an upgrade."
            End If
        End If
    End If
    
    'This update only create new entry in LU_Reports for security report
    UpdateDatabaseContents Server, Database
    
    modMain.AddToStatus ("-- Upgraded to version 5.19.0 successfully --")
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
      Err.Raise 551, , "Error: Unable to locate upgrade script file. Upgrade fails. " & ", Path " & App.path & "\" & UPGRADE_SCRIPT_FILENAME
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
  
'   ExecuteAdditionalScripts1 Server, Database
'   ExecuteAdditionalScripts2 Server, Database
   
   GoTo exit_sub

Upgrade_Fails:
   adc.RollbackTrans
   adc.Close
   Set adc = Nothing
   
   Err.Raise 550, , "Unable to upgrade database. There is a problem with the upgrade script." & vbCrLf & "Detail Error: " & Err.Number & ", " & Err.Description & ", Path " & App.path & "\" & UPGRADE_SCRIPT_FILENAME
  
   GoTo exit_sub
  
exit_sub:

End Sub

'Private Sub UpdateDatabaseContents(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)
'   Dim fso As New FileSystemObject
'   Dim ts As TextStream
'   Dim SQLUpgradeScript As String
'   Dim SQLTransactedQuery() As String
'   Dim splitter As String
'   Dim i As Integer
'   Dim path As String
'
'   SQLUpgradeScript = ""
'   splitter = Trim(vbCrLf & "GO" & vbCrLf)
'
'   path = App.path
'
'   If (Not fso.FileExists(App.path & "\" & UPGRADE_SCRIPT_FILENAME)) Then
'      Err.Raise 551, , "Error: Unable to locate upgrade script file. Upgrade fails. " + App.path & "\" & UPGRADE_SCRIPT_FILENAME
'   End If
'
'   Set ts = fso.OpenTextFile(App.path & "\" & UPGRADE_SCRIPT_FILENAME, ForReading, False)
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
'      On Error GoTo 0
'   End If
'
'   ExecuteAdditionalScripts1 Server, Database
'   ExecuteAdditionalScripts2 Server, Database
'
'
'   GoTo exit_sub
'
'Upgrade_Fails:
'   adc.RollbackTrans
'   adc.Close
'   Set adc = Nothing
'
'   Err.Raise 550, , "Unable to upgrade database. There is a problem with the upgrade script." & vbCrLf & "Detail Error: " & Err.Number & ", " & Err.Description
'
'   GoTo exit_sub
'
'exit_sub:
'
'End Sub

Private Sub ExecuteAdditionalScripts2(ByVal Server As SQLDMO.SQLServer2, ByVal Database As SQLDMO.Database2)
   Dim fso As New FileSystemObject
   Dim ts As TextStream
   Dim SQLUpgradeScript As String
   Dim SQLTransactedQuery() As String
   Dim splitter As String
   Dim i As Integer

   SQLUpgradeScript = ""
   splitter = Trim(vbCrLf & "GO" & vbCrLf)

   If (Not fso.FileExists(App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD2)) Then
      Err.Raise 551, , "Error: Unable to locate upgrade script file. Upgrade fails." & ", Path " & App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD2
   End If

   Set ts = fso.OpenTextFile(App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD2, ForReading, False)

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

  GoTo exit_sub

Upgrade_Fails:
  adc.RollbackTrans
  adc.Close
  Set adc = Nothing

  Err.Raise 550, , "Unable to upgrade database. There is a problem with the upgrade script." & vbCrLf & "Detail Error: " & Err.Number & ", " & Err.Description & ", Path " & App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD2

  GoTo exit_sub

exit_sub:

End Sub

Private Sub ExecuteAdditionalScripts1(ByVal Server As SQLDMO.SQLServer2, ByVal Database As SQLDMO.Database2)
   Dim fso As New FileSystemObject
   Dim ts As TextStream
   Dim SQLUpgradeScript As String
   Dim SQLTransactedQuery() As String
   Dim splitter As String
   Dim i As Integer

   SQLUpgradeScript = ""
   splitter = Trim(vbCrLf & "GO" & vbCrLf)

   If (Not fso.FileExists(App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD1)) Then
      Err.Raise 551, , "Error: Unable to locate upgrade script file. Upgrade fails." & ", Path " & App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD1
   End If

   Set ts = fso.OpenTextFile(App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD1, ForReading, False)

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

  GoTo exit_sub

Upgrade_Fails:
  adc.RollbackTrans
  adc.Close
  Set adc = Nothing

  Err.Raise 550, , "Unable to upgrade database. There is a problem with the upgrade script." & vbCrLf & "Detail Error: " & Err.Number & ", " & Err.Description & ", Path " & App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD1

  GoTo exit_sub

exit_sub:

End Sub

'
'
'
'
'Private Sub ExecuteAdditionalScripts(adc As ADODB.Connection)
'   Dim fso As New FileSystemObject
'   Dim fld As Folder
'   Dim fl As File
'   Dim ts As TextStream
'   Dim content As String
'   Dim splitter As String
'   Dim i As Integer
'   Dim SQLTransactedQuery() As String
'
'   splitter = Trim(vbCrLf & "GO" & vbCrLf)
'
'   If (Not fso.FolderExists(App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD1)) Then
'     Err.Raise 551, , "Error: Unable to locate additional script. Upgrade fails."
'   End If
'
'   On Error GoTo Upgrade_Fails
'
'   Dim strPath As String
'   'UPGRADE_SCRIPT_FILENAMEADD1 untuk Create View
'   strPath = App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD1
'   Set fld = fso.GetFolder(strPath)
'
'   For Each fl In fld.Files
'
'      Set ts = fso.OpenTextFile(fl, ForReading, False)
'      content = ts.ReadAll
'
'      If Len(content) > 0 Then
'
'         SQLTransactedQuery = Split(content, splitter, , vbTextCompare)
'
'         For i = 0 To UBound(SQLTransactedQuery)
'            adc.Execute Replace(SQLTransactedQuery(i), "GO", "")
'         Next
'
'      End If
'
'   Next
'
'   'UPGRADE_SCRIPT_FILENAMEADD2 untuk Create View in Publisher
'   strPath = App.path & "\" & UPGRADE_SCRIPT_FILENAMEADD2
'   Set fld = fso.GetFolder(strPath)
'
'   For Each fl In fld.Files
'
'      Set ts = fso.OpenTextFile(fl, ForReading, False)
'      content = ts.ReadAll
'
'      If Len(content) > 0 Then
'
'         SQLTransactedQuery = Split(content, splitter, , vbTextCompare)
'
'         For i = 0 To UBound(SQLTransactedQuery)
'            adc.Execute Replace(SQLTransactedQuery(i), "GO", "")
'         Next
'
'      End If
'
'   Next
'
'  GoTo exit_sub
'
'Upgrade_Fails:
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



