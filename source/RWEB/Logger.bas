Attribute VB_Name = "Logger"
Option Explicit

Public Const LOG_LEVEL_ERROR As Integer = 2
Public Const LOG_LEVEL_WARNING As Integer = 1
Public Const LOG_LEVEL_VERBOSE As Integer = 0

Public LogLevel As Integer

Private LogDirectoryPath As String

Public Sub Init()
   LogDirectoryPath = ""
   On Error Resume Next
   
   LogDirectoryPath = set_GetSpecialFolder(set_CSIDL_APPDATA)
   Debug.Print "Log directory: " + LogDirectoryPath
   
   LogLevel = LOG_LEVEL_ERROR
   Debug.Print "Log level: " & LogLevel
End Sub

Public Sub WriteLog(ByVal Message As String, Optional ByVal Level = 0, Optional ByVal LogFile As String = "R-WEB.log")
   If Level < LogLevel Then
      Exit Sub
   End If
   
   If LogDirectoryPath = "" Then
      Exit Sub
   End If
   
   Dim f As Integer
   f = FreeFile
   On Error Resume Next
   Open LogDirectoryPath & LogFile For Append As #f
   Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " - " & Message
   Close #f
   On Error GoTo 0
End Sub
