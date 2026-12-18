Attribute VB_Name = "modSettingsFile"
Option Explicit

Private Const SETTING_FILE_NAME As String = "RWEBConfig.adtg"
Private Const SETTING_FILE_NAME_OLD As String = "Settings.adtg"

Private Type set_ShortItemId
   cb As Long
   abID As Byte
End Type

Private Type set_ITEMIDLIST
   mkid As set_ShortItemId
End Type

Private Const set_CSIDL_LOCAL_APPDATA = &H1C
Private Const set_CSIDL_APPDATA = &H1A

Private Declare Function set_SHGetSpecialFolderLocation Lib "shell32.dll" Alias "SHGetSpecialFolderLocation" (ByVal hwndOwner As Long, ByVal nFolder As Long, pidl As set_ITEMIDLIST) As Long
Private Declare Function set_SHGetPathFromIDList Lib "shell32.dll" Alias "SHGetPathFromIDList" (ByVal pidl As Long, ByVal pszPath As String) As Long

Private rsSettings As ADODB.Recordset
Private sSettingsPath As String

Public Sub OpenSettingsRS(Optional ByVal sPath As String = "")
Dim strPathToSettings As String
Dim oFSO As Object 'Scripting.FileSystemObject

   If sPath = "" Then
      sSettingsPath = set_GetSpecialFolder(set_CSIDL_APPDATA)
      strPathToSettings = GetConfigFilePath()
   Else
      'sSettingsPath = sPath
      strPathToSettings = sPath
   End If
   
   'strPathToSettings = GetConfigFilePath()
   
   If Dir(strPathToSettings) = "" Then  'if setting doesnt exist, try to migrate from the old one
      Dim strOldSetting As String
      strOldSetting = GetOldConfigFilePath()
      If Dir(strOldSetting) <> "" Then
         MigrateSetting strOldSetting, strPathToSettings
      End If
   End If
    
   Set rsSettings = New ADODB.Recordset
   On Error Resume Next
   rsSettings.Open Source:=strPathToSettings, _
                     LockType:=adLockBatchOptimistic, _
                     Options:=adCmdFile
                     
   'If open settings failed, create new one
   If Err <> 0 Then
      Err.Clear
      Set rsSettings = CreateNewSettingFile()
      
      'If error then try to copy from Application path
      If Err.Number <> 0 Then
         If InStr(1, strPathToSettings, "RWEB", vbTextCompare) > 0 Then
            Err.Clear
            MkDir sSettingsPath
            Err.Clear
            Set rsSettings = CreateNewSettingFile()
            If Err.Number = 0 Then
               'Copy from app.path
               If StrComp(sSettingsPath, App.Path & "\", vbTextCompare) <> 0 Then
                  CloseSettingsRS

                  Set oFSO = CreateObject("Scripting.FileSystemObject") 'New FileSystemObject
                  oFSO.CopyFile App.Path & "\Settings.adtg", strPathToSettings, True
               End If
            End If
         End If
      
        Else
           'Copy from app.path
           If StrComp(sSettingsPath, App.Path & "\", vbTextCompare) <> 0 Then
              CloseSettingsRS
              Set oFSO = CreateObject("Scripting.FileSystemObject") 'New FileSystemObject
              oFSO.CopyFile App.Path & "\Settings.adtg", strPathToSettings, True
           End If
      End If

      Set rsSettings = New ADODB.Recordset
      On Error Resume Next
      rsSettings.Open Source:=strPathToSettings, _
                        LockType:=adLockBatchOptimistic, _
                        Options:=adCmdFile
   End If
   On Error GoTo 0
   
   DecryptConnectionString rsSettings
   rsSettings.Filter = adFilterNone
   
   'Release oFSO
   If Not (oFSO Is Nothing) Then
      Set oFSO = Nothing
   End If
   
'   Dim i As Integer
'   Debug.Print rsSettings.Fields(0).Name, rsSettings.Fields(1).Name, rsSettings.Fields(2).Name, rsSettings.Fields(3).Name
'   Do While Not rsSettings.EOF
'        Debug.Print rsSettings.Fields(0).Value, rsSettings.Fields(1).Value, rsSettings.Fields(2).Value, rsSettings.Fields(3).Value
'        rsSettings.MoveNext
'    Loop

End Sub

Public Sub CloseSettingsRS()
    If Not (rsSettings Is Nothing) Then
        If rsSettings.State <> adStateClosed Then
            rsSettings.Close
        End If
        Set rsSettings = Nothing
    End If
End Sub

Public Sub SaveSettingsRS(Optional ByVal FilePath As String = "")

    Dim strPathToSettings As String
    If FilePath = "" Then
      strPathToSettings = GetConfigFilePath()
    Else
      strPathToSettings = FilePath
    End If
    
    On Error Resume Next
    Kill strPathToSettings
    If Err.Number <> 0 Then
        Err.Clear
    End If
   
    EncryptConnectionString rsSettings
    rsSettings.Filter = adFilterNone
    rsSettings.Save strPathToSettings, adPersistADTG
    DecryptConnectionString rsSettings
    On Error GoTo 0
    
End Sub

Public Function GetSettingsFromRS(AppName As String, Optional Section As String, Optional Key As String) As Variant
    Dim aSettings As Variant
    Dim intCounter As Integer
    Dim strFilter As String
    
    strFilter = "AppName='" & AppName & "'"
    If Len(Section) > 0 Then
        strFilter = strFilter & " AND Section='" & Section & "'"
    End If
    If Len(Key) > 0 Then
        strFilter = strFilter & " AND Key='" & Key & "'"
    End If
    
    With rsSettings
        .Filter = strFilter
        If .RecordCount > 0 Then
            .MoveFirst
            aSettings = .GetRows
        End If
        .Filter = adFilterNone
    End With
    
    GetSettingsFromRS = aSettings
    
End Function

'TODO:
Public Sub UpdateSettingsInRS(Settings As Variant, AppName As String, Optional Section As String, Optional Key As String)
    Dim aSettings As Variant
    Dim intCounter As Integer, intNumSettings As Integer
    Dim strFilter As String
    
    strFilter = "AppName='" & AppName & "'"
    If Len(Section) > 0 Then
        strFilter = strFilter & " AND Section='" & Section & "'"
    End If
    If Len(Key) > 0 Then
        strFilter = strFilter & " AND Key='" & Key & "'"
    End If
    
    aSettings = Settings
    
    With rsSettings
        .Filter = strFilter
        If .RecordCount > 0 Then
            Do While Not .EOF
                .Delete
                .MoveNext
            Loop
        End If
        
        On Error Resume Next
        intNumSettings = UBound(aSettings, 2)
        Dim bytTemp() As Byte
        If Err.Number = 0 Then
            For intCounter = 0 To intNumSettings
'                .AddNew Array("AppName", "Section", "Key", "Setting"), _
'                        Array(aSettings(0, intCounter), aSettings(1, intCounter), aSettings(2, intCounter), aSettings(3, intCounter))
                
                If Trim$(aSettings(3, intCounter)) <> "" Then
                    .AddNew
                    .Fields("AppName") = aSettings(0, intCounter)
                    .Fields("Section") = aSettings(1, intCounter)
                    .Fields("Key") = aSettings(2, intCounter)
                    bytTemp = Trim$(aSettings(3, intCounter))
                    .Fields("Setting").AppendChunk bytTemp
                    .Update
                End If
            Next intCounter
        Else
            Err.Clear
        End If
        On Error GoTo 0
        
        .Filter = adFilterNone
    End With
End Sub

Public Function GetSettingFromRS(AppName As String, Optional Section As String, Optional Key As String, Optional Default As Variant) As Variant
    Dim strFilter As String
    
    strFilter = "AppName='" & AppName & "'"
    If Not IsMissing(Section) Then
        strFilter = strFilter & " AND Section='" & Section & "'"
    End If
    If Not IsMissing(Key) Then
        strFilter = strFilter & " AND Key='" & Key & "'"
    End If
    
    With rsSettings
        If .RecordCount > 0 Then
            .Filter = strFilter
        End If
        If .RecordCount > 0 Then
            'GetSettingFromRS = !Setting
            If .Fields("Setting").ActualSize > 0 Then
                Dim bytTemp() As Byte
                bytTemp = .Fields("Setting").GetChunk(.Fields("Setting").ActualSize)
                Dim strTemp As String
                strTemp = bytTemp
                GetSettingFromRS = strTemp
            Else
                If IsMissing(Default) Then
                    GetSettingFromRS = Empty
                Else
                    GetSettingFromRS = Default
                End If
            End If
        Else
            If IsMissing(Default) Then
                GetSettingFromRS = Empty
            Else
                GetSettingFromRS = Default
            End If
        End If
        .Filter = adFilterNone
    End With
End Function
Public Function GetUnitFromRS(AppName As String, Optional Section As String, Optional Key As String) As Collection
    Dim strFilter As String
    Dim unitCollection As New Collection
        
    strFilter = "AppName='" & AppName & "'"
    If Not IsMissing(Section) Then
        strFilter = strFilter & " AND Section='" & Section & "'"
    End If
    If Not IsMissing(Key) Then
        strFilter = strFilter & " AND Key LIKE '" & Key & "%'"
    End If
    
    With rsSettings
        If .RecordCount > 0 Then
            .Filter = strFilter
        End If
        If .RecordCount > 0 Then
            While Not .EOF
                'GetSettingFromRS = !Setting
                If .Fields("Setting").ActualSize > 0 Then
                    Dim bytTemp() As Byte
                    bytTemp = .Fields("Setting").GetChunk(.Fields("Setting").ActualSize)
                    Dim strTemp As String
                    strTemp = bytTemp
                    'GetUnitFromRS = strTemp
                    unitCollection.Add strTemp
                Else
                    unitCollection.Add ""
                End If
                .MoveNext
            Wend
        Else
            unitCollection.Add ""
        End If
        .Filter = adFilterNone
    End With
    Set GetUnitFromRS = unitCollection
End Function


Public Sub UpdateSettingInRS(AppName As String, Section As String, Key As String, Setting As String)
    Dim strFilter As String
    
    strFilter = "AppName='" & AppName & "' AND " & _
                "Section='" & Section & "' AND " & _
                "Key='" & Key & "'"
    With rsSettings
        If .RecordCount > 0 Then
            .Filter = strFilter
        End If
        If .RecordCount > 0 Then
            Do While Not .EOF
                .Delete
                .MoveNext
            Loop
        End If
'        .AddNew Array("AppName", "Section", "Key", "Setting"), _
'                Array(AppName, Section, Key, Setting)

        .AddNew
        .Fields("AppName").Value = AppName
        .Fields("Section").Value = Section
        .Fields("Key").Value = Key
        Dim bytTemp() As Byte
        bytTemp = Setting
        .Fields("Setting").AppendChunk bytTemp
        .Update

        .Filter = adFilterNone
    End With
End Sub

Public Sub DeleteSettingsInRS(AppName As String, Optional Section As String, Optional Key As String)
    Dim strFilter As String
    
    strFilter = "AppName='" & AppName & "'"
    If Not IsMissing(Section) Then
        strFilter = strFilter & " AND Section='" & Section & "'"
    End If
    If Not IsMissing(Key) Then
        strFilter = strFilter & " AND Section='" & Section & "'"
    End If
    
    With rsSettings
        .Filter = strFilter
        If .RecordCount > 0 Then
            Do While Not .EOF
                .Delete
                .MoveNext
            Loop
        End If
        .Filter = adFilterNone
    End With
End Sub

Private Function CreateNewSettingFile()
    
    Dim strPathToSettings As String
    strPathToSettings = GetConfigFilePath()
    
    If Dir(strPathToSettings) <> "" Then
        Kill strPathToSettings
    End If
    
    Dim adr As ADODB.Recordset
    Set adr = CreateSettingsRS()
    adr.Save strPathToSettings, adPersistADTG
    
End Function

Private Function CreateSettingsRS() As ADODB.Recordset
    
    Set CreateSettingsRS = New ADODB.Recordset
    
    With CreateSettingsRS
        'Create the recordset by populating the Fields collection
        .Fields.Append "AppName", adVarChar, 64
        .Fields.Append "Section", adVarChar, 64
        .Fields.Append "Key", adVarChar, 64
        '.Fields.Append "Setting", adVarChar, 255
        .Fields.Append "Setting", adLongVarBinary, 600
    
        'Open the new recordset
        .Open
    End With
    
End Function

Private Function set_GetSpecialFolder(CSIDL As Long, Optional ByVal RWeb6 As Boolean = False) As String

Dim idlstr As Long
Dim sPath As String
Dim IDL As set_ITEMIDLIST
Dim sReturnFolder As String

Const NOERROR = 0
Const MAX_LENGTH = 260

   On Error GoTo err_handler

   sReturnFolder = App.Path & "\"
   
   ' Fill the idl structure with the specified folder item.
   idlstr = set_SHGetSpecialFolderLocation(0&, CSIDL, IDL)

   If idlstr = NOERROR Then

      ' Get the path from the idl list, and return
      ' the folder with a slash at the end.
      sPath = Space$(MAX_LENGTH)
      idlstr = set_SHGetPathFromIDList(ByVal IDL.mkid.cb, ByVal sPath)

      If idlstr Then
         sReturnFolder = Left$(sPath, InStr(sPath, Chr$(0)) - 1) & "\"
         If RWeb6 Then
            sReturnFolder = sReturnFolder & "R-WEB Limited\"
         Else
            sReturnFolder = sReturnFolder & "RWEB\"
         End If
      End If
      
   End If

exit_function:
   set_GetSpecialFolder = sReturnFolder
   Exit Function
           
err_handler:
   MsgBox Err.Description, vbCritical Or vbOKOnly
'   LogError Err.Number, Err.Description, "modSettingsFile.set_GetSpecialFolder()"
   Resume exit_function

End Function

'Abstract   : Setting file path uses by R-WEB version 5.11.x
Private Function GetConfigFilePath() As String
    GetConfigFilePath = sSettingsPath & SETTING_FILE_NAME
End Function

'Abstract   : Setting file path uses by R-WEB version older than 5.11.0
Private Function GetOldConfigFilePath() As String
    GetOldConfigFilePath = sSettingsPath & SETTING_FILE_NAME_OLD
End Function

'Abstract   : Migrate old file setting
Private Sub MigrateSetting(ByVal OldSettingFilePath As String, ByVal NewSettingFilePath As String)
   
   On Error GoTo ErrorHandler
   
   Dim adr As ADODB.Recordset
   Set adr = New ADODB.Recordset
   adr.Open OldSettingFilePath, LockType:=adLockBatchOptimistic, Options:=adCmdFile
   
   'EncryptConnectionString adr
   Dim adrNew As ADODB.Recordset
   Set adrNew = CreateSettingsRS()
   
   Dim bytTemp() As Byte
   Do While Not adr.EOF
        adrNew.AddNew
        adrNew.Fields("AppName") = adr.Fields("AppName")
        adrNew.Fields("Section") = adr.Fields("Section")
        adrNew.Fields("Key") = adr.Fields("Key")
        
        If Trim$(adr.Fields("Setting") & "") <> "" Then
            bytTemp = Trim$(adr.Fields("Setting"))
            adrNew.Fields("Setting").AppendChunk bytTemp
        End If
        adrNew.Update
        adr.MoveNext
    Loop
    
    EncryptConnectionString adrNew
    
   'save new settings
   adrNew.Filter = adFilterNone
   adrNew.Save NewSettingFilePath
   
   'Object clean up
   adr.Close
   Set adr = Nothing
   
   Kill OldSettingFilePath
   
   Exit Sub
   
ErrorHandler:
      
End Sub

Private Sub EncryptConnectionString(ByRef Settings As ADODB.Recordset)
      
   Dim objEncryption As Object ' PDSISecurity2.clsEncryption
   Set objEncryption = CreateObject("PDSISecurity2.clsEncryption")
   
   'encrypt connection string
   FilterRecordsetSettings Settings, "Settings", "Connection String"
   If Settings.RecordCount > 0 Then
        Settings("Setting").AppendChunk objEncryption.EncryptDecryptSameSize(Trim$(Settings("Setting") & ""))
        Settings.Update
   End If
   
   'encrypt last connection string
   FilterRecordsetSettings Settings, "Settings", "Last Connection String"
   If Settings.RecordCount > 0 Then
        Settings("Setting").AppendChunk objEncryption.EncryptDecryptSameSize(Trim$(Settings("Setting") & ""))
        Settings.Update
   End If
   
End Sub

Private Sub DecryptConnectionString(ByRef Settings As ADODB.Recordset)
   EncryptConnectionString Settings
End Sub

Private Sub FilterRecordsetSettings(ByRef Settings As ADODB.Recordset, ByVal Section As String, ByVal Key As String)
    Settings.Filter = adFilterNone
    Settings.Filter = "AppName = '" + App.Title + "' And Section = '" + Replace(Section, "'", "''") + "' And Key = '" + Replace(Key, "'", "''") + "'"
End Sub

Public Function GetAllSettings() As Recordset
    
    Set GetAllSettings = rsSettings
    
End Function

Public Function GetUserApplicationFolder(Optional ByVal RWeb6 As Boolean = False)
   
   GetUserApplicationFolder = set_GetSpecialFolder(set_CSIDL_APPDATA, RWeb6)
   
End Function

Public Function GetPressureExplorerConfigFilePath()

    GetPressureExplorerConfigFilePath = GetUserApplicationFolder(True) + "Pressure Explorer\RWeb6Config.adtg"
    
End Function
