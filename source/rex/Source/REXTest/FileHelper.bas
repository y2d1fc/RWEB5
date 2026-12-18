Attribute VB_Name = "FileHelper"
Option Explicit

'Abstract   : Return file names (with path) inside a folder as an array of string
Public Function GetFileNames(ByVal PathName As String, Optional ByVal Extension As String = "*.*") As String()
    
    'clean up pathname
    PathName = Trim$(Replace(PathName, "\", "/"))
    If Right$(PathName, 1) <> "/" Then
        PathName = PathName & "/"
    End If
    
    'scan files in folder and put the result in an array
    Dim FileNames() As String
    ReDim FileNames(0)
    Dim strResult As String, i As Integer
    strResult = Dir(PathName & Extension)
    While strResult <> ""
        If i > 0 Then
            ReDim Preserve FileNames(i)
        End If
        FileNames(i) = PathName & strResult
        i = i + 1
        strResult = Dir
    Wend
    
    GetFileNames = FileNames
    
End Function

Public Function StripOutPath(ByVal FileName As String) As String
    
    FileName = Replace(FileName, "\", "/")
    Dim strFileName() As String
    strFileName = Split(FileName, "/")
    StripOutPath = strFileName(UBound(strFileName))
    
End Function

