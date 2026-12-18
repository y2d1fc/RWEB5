Attribute VB_Name = "IOUtil"
Option Explicit

Public Function CombinePath(ByVal Path1 As String, ByVal Path2 As String) As String
    'TODO:
    Dim strPath1 As String, strPath2 As String
    strPath1 = Trim$(Path1)
    strPath2 = Trim$(Path2)
    
    If Right$(strPath1, 1) <> "/" And Right$(strPath1, 1) <> "\" Then
        If Left$(strPath2, 1) <> "/" And Left$(strPath2, 1) <> "\" Then
            CombinePath = strPath1 & "\" & strPath2
        Else
            CombinePath = strPath1 & strPath2
        End If
    Else
        If Left$(strPath2, 1) <> "/" And Left$(strPath2, 1) <> "\" Then
            CombinePath = strPath1 & strPath2
        Else
            CombinePath = strPath1 & Mid$(strPath2, 2, Len(strPath2) - 1)
        End If
    End If
End Function

Public Function GetFolderPath(ByVal FilePath As String) As String

    Dim intLastBackSlashLoc As Integer
    intLastBackSlashLoc = InStrRev(FilePath, "\")
    
    Dim strFolderPath As String
    strFolderPath = Mid$(FilePath, 1, intLastBackSlashLoc - 1)
    
    GetFolderPath = strFolderPath
    
End Function

Public Function GetFileName(ByVal FilePath As String) As String
    
    Dim intLastBackSlashLoc As Integer
    intLastBackSlashLoc = InStrRev(FilePath, "\")
    
    Dim strFileNameWithExtension As String
    strFileNameWithExtension = Mid$(FilePath, intLastBackSlashLoc + 1, Len(FilePath) - intLastBackSlashLoc)
    
    Dim intExtensionLoc As Integer
    intExtensionLoc = InStrRev(strFileNameWithExtension, ".")
    
    GetFileName = Mid$(strFileNameWithExtension, 1, intExtensionLoc - 1)
    
End Function
