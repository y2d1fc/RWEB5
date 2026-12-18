Attribute VB_Name = "ActiveDirectoryLib"
Option Explicit

'Abstract   : Returns a fully qualified user name.
Public Function GetCurrentFullyQualifiedUser() As String

    On Error GoTo ErrorHandler
    
    GetCurrentFullyQualifiedUser = GetCurrentDomain + "\" + GetCurrentUser
    
    Exit Function
    
ErrorHandler:
    
End Function

Public Function GetCurrentDomain() As String
    
    On Error GoTo ErrorHandler
    
    Dim objAD As ActiveDs.WinNTSystemInfo
    Set objAD = New ActiveDs.WinNTSystemInfo
    GetCurrentDomain = objAD.DomainName
    
    Exit Function
    
ErrorHandler:

End Function

Public Function GetCurrentUser() As String
    
    On Error GoTo ErrorHandler
    
    Dim objAD As ActiveDs.WinNTSystemInfo
    Set objAD = New ActiveDs.WinNTSystemInfo
    GetCurrentUser = objAD.UserName
    
    Exit Function
    
ErrorHandler:

End Function
