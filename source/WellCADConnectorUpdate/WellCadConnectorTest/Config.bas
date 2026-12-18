Attribute VB_Name = "Config"
Option Explicit

Private strTemplateDirectory As String

Private adrSettings As ADODB.Recordset

Public Property Get ConnectionString() As String
    ConnectionString = GetSetting("ConnectionString")
End Property

Public Property Let ConnectionString(ByVal Value As String)
    SetSetting "ConnectionString", Value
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
    
    Exit Sub
    
ErrorHandler:

    Set adrSettings = GetDefaultSetting()
    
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
    adrSettings.Save strSettingPath
    
End Sub

Private Function GetDefaultSetting() As ADODB.Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Fields.Append "Key", adChar, 255
    adr.Fields.Append "Value", adChar, 255
    adr.Open
    
    AddSetting adr, "ConnectionString", "Provider=SQLOLEDB;Data Source=WINDEV\RWEB;Initial Catalog=RWEB;Integrated Security=SSPI"
    
    Set GetDefaultSetting = adr
    
End Function

Public Function GetSetting(ByVal Key As String) As String
    
    If adrSettings Is Nothing Then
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

Private Sub AddSetting(ByVal Settings As ADODB.Recordset, ByVal Key As String, ByVal Value As String)
    
    Settings.AddNew
    Settings(0) = Key
    Settings(1) = Value
    Settings.Update
    
End Sub

Private Function GetSettingFilePath() As String
    GetSettingFilePath = App.Path & "\WellCADConnectorTest.settings"
End Function

