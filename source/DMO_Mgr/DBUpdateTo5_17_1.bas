Attribute VB_Name = "DBUpdateTo5_17_1"
Option Explicit

Private Const UPGRADE_SCRIPT_FILENAME As String = "RWeb_5_16_1_to_5_17_1.sql"
'Private Const UPGRADE_SCRIPT_UPDATE_FTIR_OTHER As String = "RWeb_5_17_1_Upd_Ftir_Other.sql"
Private Const UPGRADE_SCRIPT_FOLDERNAME As String = "Scripts\5.17.1\RWeb_5_17_1_Upd_Ftir_Other.sql"
'Private Const UPGRADE_SCRIPT_FOLDERNAME As String = "Scripts\5.17.1"   ' extra scripts for adding new db functions

Public Sub UpgradeDatabase(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)

    'Get database version
    Dim ver As Version
    ver = RWEBDBUtility.GetRWEBDatabaseVersion(Database)
    
    If ver.Major = 5 Then
        If ver.Minor = 17 Then
            If ver.Build = 1 Then
                Err.Raise vbObjectError + 100, "UpgradeDatabase", "Database doesn't need an upgrade."
            End If
        End If
    End If
    
    'This update only create new entry in LU_Reports for security report
    UpdateDatabaseContents Server, Database
    
    
    
    modMain.AddToStatus ("-- Upgraded to version 5.17.1 successfully --")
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
        
'    adc.BeginTrans
'    On Error GoTo Upgrade_Fails
'    adc.Execute SQLUpgradeScript
'    adc.CommitTrans

    'ExecuteAdditionalScripts adc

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
  
  ExecuteAdditionalScripts Server, Database

  GoTo exit_sub

Upgrade_Fails:
  adc.RollbackTrans
  adc.Close
  Set adc = Nothing
   
  Err.Raise 550, , "Unable to upgrade database. There is a problem with the upgrade script." & vbCrLf & "Detail Error: " & Err.Number & ", " & Err.Description
  
  GoTo exit_sub
  
exit_sub:

End Sub

Private Sub ExecuteAdditionalScripts(ByVal Server As SQLDMO.SQLServer2, ByVal Database As SQLDMO.Database2)
  Dim fso As New FileSystemObject
  Dim ts As TextStream
  Dim SQLUpgradeScript As String
  Dim SQLTransactedQuery() As String
  Dim splitter As String
  Dim i As Integer

  SQLUpgradeScript = ""
  splitter = Trim(vbCrLf & "GO" & vbCrLf)

  If (Not fso.FileExists(App.path & "\" & UPGRADE_SCRIPT_FOLDERNAME)) Then
    Err.Raise 551, , "Error: Unable to locate upgrade script file. Upgrade fails."
  End If

  Set ts = fso.OpenTextFile(App.path & "\" & UPGRADE_SCRIPT_FOLDERNAME, ForReading, False)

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

  Err.Raise 550, , "Unable to upgrade database. There is a problem with the upgrade script." & vbCrLf & "Detail Error: " & Err.Number & ", " & Err.Description

  GoTo exit_sub

exit_sub:
End Sub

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
'   If (Not fso.FolderExists(App.path & "\" & UPGRADE_SCRIPT_FOLDERNAME)) Then
'     Err.Raise 551, , "Error: Unable to locate additional script. Upgrade fails."
'   End If
'
'   On Error GoTo Upgrade_Fails
'
'   Dim strPath As String
'   strPath = App.path & "\" & UPGRADE_SCRIPT_FOLDERNAME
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


