Attribute VB_Name = "modSettingsFile"
Option Explicit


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

   'strPathToSettings = App.Path & "\Settings.adtg"
   If sPath = "" Then
      sSettingsPath = set_GetSpecialFolder(set_CSIDL_APPDATA)
   Else
      sSettingsPath = sPath
   End If
   
   strPathToSettings = sSettingsPath & "Settings.adtg"
    
   Set rsSettings = New ADODB.Recordset
   On Error Resume Next
   rsSettings.Open Source:=strPathToSettings, _
                     LockType:=adLockBatchOptimistic, _
                     Options:=adCmdFile
   If Err <> 0 Then
      Err.Clear
      Set rsSettings = CreateSettingsRS()
      If Err.Number <> 0 Then
         If InStr(1, strPathToSettings, "RWEB", vbTextCompare) > 0 Then
            Err.Clear
            MkDir sSettingsPath
            Err.Clear
            Set rsSettings = CreateSettingsRS()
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

   'Release oFSO
   If Not (oFSO Is Nothing) Then
      Set oFSO = Nothing
   End If

End Sub

Public Sub CloseSettingsRS()
    If Not (rsSettings Is Nothing) Then
        If rsSettings.State <> adStateClosed Then
            rsSettings.Close
        End If
        Set rsSettings = Nothing
    End If
End Sub

Public Sub SaveSettingsRS()
    Dim strPathToSettings As String
    
    'strPathToSettings = App.Path & "\Settings.adtg"
    strPathToSettings = sSettingsPath & "Settings.adtg"
    
    On Error Resume Next
    Kill strPathToSettings
    If Err.Number <> 0 Then
        Err.Clear
    End If
        
    rsSettings.Save strPathToSettings, adPersistADTG
    On Error GoTo 0
    
End Sub

Public Function GetSettingsFromRS(AppName As String, Optional Section As String, Optional Key As String) As Variant
    Dim aSettings As Variant
    Dim intCounter As Integer
    Dim strFilter As String
    
    strFilter = "AppName=" & SqlChar(AppName)
    If Len(Section) > 0 Then
        strFilter = strFilter & " AND Section=" & SqlChar(Section)
    End If
    If Len(Key) > 0 Then
        strFilter = strFilter & " AND Key=" & SqlChar(Key)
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

Public Sub UpdateSettingsInRS(Settings As Variant, AppName As String, Optional Section As String, Optional Key As String)
    Dim aSettings As Variant
    Dim intCounter As Integer, intNumSettings As Integer
    Dim strFilter As String
    
    strFilter = "AppName=" & SqlChar(AppName)
    If Len(Section) > 0 Then
        strFilter = strFilter & " AND Section=" & SqlChar(Section)
    End If
    If Len(Key) > 0 Then
        strFilter = strFilter & " AND Key=" & SqlChar(Key)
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
        If Err.Number = 0 Then
            For intCounter = 0 To intNumSettings
                .AddNew Array("AppName", "Section", "Key", "Setting"), _
                        Array(aSettings(0, intCounter), aSettings(1, intCounter), aSettings(2, intCounter), aSettings(3, intCounter))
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
    
    strFilter = "AppName=" & SqlChar(AppName)
    If Not IsMissing(Section) Then
        strFilter = strFilter & " AND Section=" & SqlChar(Section)
    End If
    If Not IsMissing(Key) Then
        strFilter = strFilter & " AND Key=" & SqlChar(Key)
    End If
    
    With rsSettings
        If .RecordCount > 0 Then
            .Filter = strFilter
        End If
        If .RecordCount > 0 Then
            GetSettingFromRS = !Setting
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

Public Sub UpdateSettingInRS(AppName As String, Section As String, Key As String, Setting As String)
    Dim strFilter As String
    
    strFilter = "AppName=" & SqlChar(AppName) & " AND " & _
                "Section=" & SqlChar(Section) & " AND " & _
                "Key=" & SqlChar(Key)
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
        .AddNew Array("AppName", "Section", "Key", "Setting"), _
                Array(AppName, Section, Key, Setting)
        .Filter = adFilterNone
    End With
End Sub

Public Sub DeleteSettingsInRS(AppName As String, Optional Section As String, Optional Key As String)
    Dim strFilter As String
    
    strFilter = "AppName=" & SqlChar(AppName)
    If Not IsMissing(Section) Then
        strFilter = strFilter & " AND Section=" & SqlChar(Section)
    End If
    If Not IsMissing(Key) Then
        strFilter = strFilter & " AND Section=" & SqlChar(Section)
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

Private Function CreateSettingsRS() As ADODB.Recordset
    Dim strPathToSettings As String
    
    Set CreateSettingsRS = New ADODB.Recordset
    
    'strPathToSettings = App.Path & "\Settings.adtg"
    'strPathToSettings = sLocalPath & "Settings.adtg"
    strPathToSettings = sSettingsPath & "Settings.adtg"
    
    With CreateSettingsRS
        'Create the recordset by populating the Fields collection
        .Fields.Append "AppName", adVarChar, 64
        .Fields.Append "Section", adVarChar, 64
        .Fields.Append "Key", adVarChar, 64
        .Fields.Append "Setting", adVarChar, 255
    
        'Open the new recordset
        .Open
        .Save strPathToSettings, adPersistADTG
    End With
End Function


Private Function set_GetSpecialFolder(CSIDL As Long) As String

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
         sReturnFolder = sReturnFolder & "RWEB\"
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



