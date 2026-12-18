Attribute VB_Name = "modLicenseReader"
'Abstract   : Simple license reader for R-WEB installed on 64 bit machine
'Dependency : Microsoft Scripting Object, PDSISecurity2
'Creator    : Dany Irawan
'Date       : September 18, 2007

Option Explicit

Private Const LicenseFileName As String = "RWEB.lic"
Private Const ErrorBase As Long = 2000 '
Private Const ErrorSource As String = "LicenseReader"
'

'Abstract   : Get expiry date from license file in "yyyyMMdd" format
Public Function GetExpiryDate(Optional ByRef LicenseFolder As String = "") As String
   
   On Error GoTo ErrorHandler
   
   'Define file path
   Dim strFilePath As String
   strFilePath = GetLicenseFilePath(LicenseFolder)
   
   'Check file existence
   If Dir(strFilePath) = "" Then
      Err.Raise ErrorBase + 10, "LicenseReader", "License cannot be found."
   End If
   
   'Read file content
   Dim objFSO As FileSystemObject, objStream As TextStream
   Set objFSO = New FileSystemObject
   Set objStream = objFSO.OpenTextFile(strFilePath, ForReading, False, TristateTrue)
   
   If objStream.AtEndOfStream() Then
      Err.Raise ErrorBase + 20, ErrorSource, "License file does not contain valid information."
   End If
   
   'Get expiry date and decrypt it
   Dim strExpiryDate As String, objCrypto As PDSIUtility.clsEncryption
   strExpiryDate = objStream.ReadLine()
   Set objCrypto = New PDSIUtility.clsEncryption
   GetExpiryDate = objCrypto.EncryptDecryptSameSize(strExpiryDate)
   
   'Clean up
   objStream.Close
   Set objStream = Nothing
   Set objFSO = Nothing
   Set objCrypto = Nothing
   
   Exit Function
   
ErrorHandler:
   
   Err.Raise ErrorBase + 20, ErrorSource, "Failed reading license file:" + vbNewLine + Err.Description
   
End Function

'Abstract   : Check whether license for 64 bit is still valid
Public Function IsLicenseStillValid() As Boolean
   
  On Error GoTo ErrorHandler
     
   'Compare expiry date with system date
   
   Dim dt As String
   dt = GetExpiryDate()
   IsLicenseStillValid = (dt >= Format$(Date, "yyyyMMdd"))
   
   If (IsLicenseStillValid = False) Then
    Err.Raise ErrorBase + 20, ErrorSource, "License has expired."
   End If
      
   Exit Function
   
ErrorHandler:
  MsgBox Err.Number & " " & Err.Description, vbCritical, "License Error (x64)"
  IsLicenseStillValid = False
  
  
End Function

'Abstract   : Return file path for license file
Private Function GetLicenseFilePath(Optional ByRef LicenseFolder As String = "") As String
   
   Dim strFolder As String
   strFolder = Trim$(IIf(LicenseFolder = "", App.Path, LicenseFolder))
   If Right$(strFolder, 1) <> "\" Then
      strFolder = strFolder & "\"
   End If
   
   GetLicenseFilePath = strFolder & LicenseFileName
   
End Function
