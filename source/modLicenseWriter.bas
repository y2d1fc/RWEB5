Attribute VB_Name = "modLicenseWriter"
'Abstract   : License writer for 64 bit OS
'Dependency : Microsoft Scripting Object, PDSISecurity2
'Creator    : Dany Irawan
'Date       : September 18, 2007

Option Explicit

Public Sub WriteLicense(ByVal ExpiryDate As Date, ByRef FilePath As String)

   'Convert date to string and add "noise" into it
   Dim strDate As String
   strDate = Format$(ExpiryDate, "yyyyMMdd")
   strDate = AddNoise(strDate)
   
   'Encrypt string
   Dim objCrypto As PDSIUtility.clsEncryption, strEncrypted As String
   Set objCrypto = New PDSIUtility.clsEncryption
   strEncrypted = objCrypto.EncryptDecryptSameSize(strDate)
   
   'Write to file
   Dim objFSO As FileSystemObject
   Set objFSO = New FileSystemObject
   
   Dim objStream As TextStream
   Set objStream = objFSO.CreateTextFile(FilePath, True, True)
   objStream.WriteLine strEncrypted
   
   'Clean up
   objStream.Close
   Set objStream = Nothing
   Set objFSO = Nothing
   Set objCrypto = Nothing
   
End Sub

Private Function AddNoise(ByRef Value As String) As String
   AddNoise = Value
End Function
