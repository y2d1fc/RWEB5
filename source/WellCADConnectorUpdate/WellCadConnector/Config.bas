Attribute VB_Name = "Config"
'Abstract   : Represents configuration for WellCAD Connector

Option Explicit

Private Const set_CSIDL_APPDATA = &H1A

Private Type set_ShortItemId
   cb As Long
   abID As Byte
End Type

Private Type set_ITEMIDLIST
   mkid As set_ShortItemId
End Type

Private Declare Function set_SHGetSpecialFolderLocation Lib "shell32.dll" Alias "SHGetSpecialFolderLocation" (ByVal hwndOwner As Long, ByVal nFolder As Long, pidl As set_ITEMIDLIST) As Long
Private Declare Function set_SHGetPathFromIDList Lib "shell32.dll" Alias "SHGetPathFromIDList" (ByVal pidl As Long, ByVal pszPath As String) As Long


Private Const SettingKeyAllDepths As String = "AllDepths"

Private Const SettingKeyStartDepth As String = "StartDepth"

Private Const SettingKeyEndDepth As String = "EndDepth"

Private Const SettingKeyNewDocument As String = "NewDocument"

Private Const SettingKeyLastTemplateUsed As String = "LastTemplateUsed"

Private Const SettingKeyLastDocumentUsed As String = "LastDocumentUsed"

Private Const SettingKeyImportLasFile As String = "ImportLasFile"

Private Const SettingKeyImportAsciiFile As String = "ImportAsciiFile"

Private Const SettingKeyAsciiFile As String = "AsciiFile"

Private Const SettingKeyLasFiles As String = "LasFiles"

'add YFC 20120605
Private Const SettingKeyAliasFiles As String = "AliasFilePath"

Private strTemplateDirectory As String

Private adrSettings As ADODB.Recordset

Private dblStartDepth As Double

Private dblStartDepthInSI As Double

Private dblEndDepth As Double

Private dblEndDepthInSI As Double

Private blnNewDocument As Boolean

Private blnAllDepths As Boolean

Private strLastTemplateUsed As String

Private strAliasFileUsed As String

Private strLastDocumentUsed As String

Private colLasFiles As Collection

Private blnImportLasFile As Boolean

Private blnImportAsciiFile As Boolean

Private strAsciiFile As String

Public Property Get AllDepths() As Boolean
    AllDepths = blnAllDepths
End Property

Public Property Let AllDepths(ByVal Value As Boolean)
    blnAllDepths = Value
End Property

Public Property Get StartDepth() As Double
    StartDepth = dblStartDepth
End Property

Public Property Let StartDepth(ByVal Value As Double)

    dblStartDepth = Value
    
    '// Also calculate start depth in SI
    dblStartDepthInSI = UnitUtil.ToSI("Interval_Table", "Top_Depth", Value)
    
End Property

Public Property Get StartDepthInSI() As Double
    StartDepthInSI = dblStartDepthInSI
End Property

Public Property Get EndDepth() As Double
    EndDepth = dblEndDepth
End Property

Public Property Let EndDepth(ByVal Value As Double)
    
    dblEndDepth = Value
    
    '// Also calcculate end depth in SI
    dblEndDepthInSI = UnitUtil.ToSI("Interval_Table", "Top_Depth", Value)
    
End Property

Public Property Get EndDepthInSI() As Double
    EndDepthInSI = dblEndDepthInSI
End Property

'Flag indicates whether user create new document or update an existing one
Public Property Get NewDocument() As Boolean
    NewDocument = blnNewDocument
End Property

Public Property Let NewDocument(ByVal Value As Boolean)
    blnNewDocument = Value
End Property

Public Property Get TemplateDirectory() As String
    TemplateDirectory = GetSetting("TemplateDirectory")
End Property

Public Property Let TemplateDirectory(ByVal Value As String)
    SetSetting "TemplateDirectory", Value
End Property

Public Property Get LastTemplateUsed() As String
    LastTemplateUsed = strLastTemplateUsed
End Property

Public Property Let LastTemplateUsed(ByVal Value As String)
    strLastTemplateUsed = Value
End Property

'add YFC 20120605
Public Property Get AliasFileUsed() As String
    AliasFileUsed = strAliasFileUsed
End Property

Public Property Let AliasFileUsed(ByVal Value As String)
    strAliasFileUsed = Value
End Property

Public Property Get LastDocumentUsed() As String
    LastDocumentUsed = strLastDocumentUsed
End Property

Public Property Let LastDocumentUsed(ByVal Value As String)
    strLastDocumentUsed = Value
End Property

Public Property Get LasFiles() As Collection
    Set LasFiles = colLasFiles
End Property

Public Property Get ImportLasFile() As Boolean
    ImportLasFile = blnImportLasFile
End Property

Public Property Let ImportLasFile(ByVal Value As Boolean)
    blnImportLasFile = Value
End Property

Public Property Get ImportAsciiFile() As Boolean
    ImportAsciiFile = blnImportAsciiFile
End Property

Public Property Let ImportAsciiFile(ByVal Value As Boolean)
    blnImportAsciiFile = Value
End Property

Public Property Get AsciiFile() As String
    AsciiFile = strAsciiFile
End Property

Public Property Let AsciiFile(ByVal Value As String)
    strAsciiFile = Value
End Property

Public Sub Load()

    On Error GoTo ErrorHandler
    
    Dim strSettingPath As String
    strSettingPath = GetSettingFilePath()
    
    If Dir(strSettingPath) = "" Then
        Set adrSettings = GetDefaultSetting()
        'adrSettings.Save strSettingPath
        Exit Sub
    End If
    
    If adrSettings Is Nothing Then
        Set adrSettings = New ADODB.Recordset
    End If
    
    If adrSettings.State = adStateOpen Then
        adrSettings.Close
    End If
    
    adrSettings.Open strSettingPath
    
    blnAllDepths = CBool(GetSetting(SettingKeyAllDepths))
    blnNewDocument = CBool(GetSetting(SettingKeyNewDocument))
    dblStartDepth = CDbl(GetSetting(SettingKeyStartDepth))
    dblEndDepth = CDbl(GetSetting(SettingKeyEndDepth))
    strLastTemplateUsed = GetSetting(SettingKeyLastTemplateUsed)
    strLastDocumentUsed = GetSetting(SettingKeyLastDocumentUsed)
    blnImportAsciiFile = CBool(GetSetting(SettingKeyImportAsciiFile))
    strAsciiFile = GetSetting(SettingKeyAsciiFile)
    blnImportLasFile = CBool(GetSetting(SettingKeyImportLasFile))
    'add YFC 20120605
    strAliasFileUsed = GetSetting(SettingKeyAliasFiles)
    LoadLasFilesFromSetting
    
    Exit Sub
    
ErrorHandler:
    Set adrSettings = GetDefaultSetting()
    
End Sub

Private Sub LoadLasFilesFromSetting()
    
    On Error GoTo ErrorHandler
    
    Set colLasFiles = New Collection
    
    Dim strLasFiles As Variant
    strLasFiles = Split(GetSetting(SettingKeyLasFiles), Chr(0))
    Dim i As Integer
    For i = 0 To UBound(strLasFiles)
        colLasFiles.Add (CStr(strLasFiles(i)))
    Next i
    Exit Sub
    
ErrorHandler:
    
    
End Sub

Public Sub Save()
    
    If adrSettings Is Nothing Then
        Exit Sub
    End If
    
    Dim strSettingPath As String
    strSettingPath = GetSettingFilePath()
    
    If Dir(strSettingPath) <> "" Then
        Kill strSettingPath
    End If
    
    SetSetting SettingKeyAllDepths, CStr(blnAllDepths)
    SetSetting SettingKeyNewDocument, CStr(blnNewDocument)
    SetSetting SettingKeyStartDepth, CStr(dblStartDepth)
    SetSetting SettingKeyEndDepth, CStr(dblEndDepth)
    SetSetting SettingKeyLastTemplateUsed, strLastTemplateUsed
    SetSetting SettingKeyLastDocumentUsed, strLastDocumentUsed
    SetSetting SettingKeyImportAsciiFile, CStr(blnImportAsciiFile)
    SetSetting SettingKeyAsciiFile, strAsciiFile
    SetSetting SettingKeyImportLasFile, CStr(blnImportLasFile)
    SetSetting SettingKeyLasFiles, ConvertLastFilesToString()
    
    'add YFC 20120605
    SetSetting SettingKeyAliasFiles, strAliasFileUsed
    
    adrSettings.Save strSettingPath
    
End Sub

Private Function ConvertLastFilesToString()

    If colLasFiles Is Nothing Then
        ConvertLastFilesToString = ""
        Exit Function
    End If
    
    Dim strLasFiles As String
    Dim strFile
    For Each strFile In colLasFiles
        If strLasFiles <> "" Then
            strLasFiles = strLasFiles + Chr(0)
        End If
        strLasFiles = strLasFiles + CStr(strFile)
    Next
    
    ConvertLastFilesToString = strLasFiles
    
End Function

Private Function GetDefaultSetting() As ADODB.Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Fields.Append "Key", adChar, 255
    adr.Fields.Append "Value", adChar, 1000 ', 255 'TODO: increase size so we can store multiple las
    adr.Open
    
    AddSetting adr, "TemplateDirectory", App.Path
    AddSetting adr, SettingKeyAllDepths, CStr(True)
    AddSetting adr, SettingKeyNewDocument, CStr(True)
    AddSetting adr, SettingKeyStartDepth, "0"
    AddSetting adr, SettingKeyEndDepth, "0"
    AddSetting adr, SettingKeyImportAsciiFile, CStr(False)
    AddSetting adr, SettingKeyImportLasFile, CStr(False)
    'add YFC 20120605
    AddSetting adr, SettingKeyAliasFiles, "C:\Program Files\Advanced Logic Technology\WellCAD\Program\Alias.ini"
    
    Set GetDefaultSetting = adr
    
End Function

Public Function GetSetting(ByVal Key As String) As String
    
    If SqlUtil.IsRecordsetNullOrEmpty(adrSettings) Then
        Exit Function
    End If
    
    adrSettings.MoveFirst
    
    Do While Not adrSettings.EOF
        If UCase$(Trim$(adrSettings("Key") & "")) = UCase$(Key) Then
            GetSetting = Trim$(adrSettings("Value") & "")
            Exit Function
        End If
        adrSettings.MoveNext
    Loop
    
End Function

Public Sub SetSetting(ByVal Key As String, ByVal Value As String)
    
    If adrSettings Is Nothing Then
        Set adrSettings = GetDefaultSetting()
    End If
    
    adrSettings.MoveFirst
    Do While Not adrSettings.EOF
        If UCase$(Trim$(adrSettings("Key") & "")) = UCase$(Key) Then
            adrSettings("Value") = Value
            adrSettings.Update
            Exit Sub
        End If
        adrSettings.MoveNext
    Loop
    
    AddSetting adrSettings, Key, Value
    
End Sub

Public Sub ClearLasFiles()
    Set colLasFiles = New Collection
End Sub

Private Sub AddSetting(ByVal Settings As ADODB.Recordset, ByVal Key As String, ByVal Value As String)
    
    Settings.AddNew
    Settings(0) = Key
    Settings(1) = Value
    Settings.Update
    
End Sub

Private Function GetSettingFilePath() As String

    Dim strUserFolder As String
    strUserFolder = set_GetSpecialFolder(set_CSIDL_APPDATA)
    
    If strUserFolder = "" Then
        strUserFolder = App.Path + "\"
    End If
    
    GetSettingFilePath = strUserFolder & "WellCADConnector.settings"
        
    
End Function

Private Function set_GetSpecialFolder(CSIDL As Long) As String

Dim idlstr As Long
Dim sPath As String
Dim IDL As set_ITEMIDLIST
Dim sReturnFolder As String

Const NOERROR = 0
Const MAX_LENGTH = 260

   On Error GoTo err_handler

   sReturnFolder = App.Path
   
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
   'MsgBox Err.Description, vbCritical Or vbOKOnly
'   LogError Err.Number, Err.Description, "modSettingsFile.set_GetSpecialFolder()"
   Resume exit_function

End Function
