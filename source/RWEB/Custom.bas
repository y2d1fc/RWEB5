Attribute VB_Name = "modCustom"
Option Explicit

'this line is
'only for trigerring autobuild

'Customization module created by AS (20120212)

'------------------------------------------------------------------------------------
'CUSTOMIZATION note:
'If ISCUSTOM parameter in Conditional Compilation Parameter was set to 1,
'then application will consider the other customization parameter (eq: ISAPACHE=1).
'But if ISCUSTOM parameter not exist or was set to 0,
'all other customization parameter will be ignored
'
'------------------------------------------------------------------------------------


'----- APACHE CUSTOM VARIABLE DECLARATION //ARS-20120210 -----
'this module is special custom build for Apache's RWeb
'note:
'1. Build this application using flag: ISAPACHE=1
'2. Need a reference to Crypkey activeX object
'3. No need Crypkey license service installed
'4. Custom license expiry date will be stored in sApache_ExpiryDate variable

'----- APACHE LICENSING CHANGES //ARS-20140821
'because we have to rebuild R-Web everytime Apache's license is expired,
'now we change the licensing mechanism by put the license expiry date into Apache.lic file.
'To renew expiry date, just generate new Apache.lic file and replace the old file.

Private Const csApache_LicenseString As String = "This copy of R-Web is licensed for the exclusive use of Apache and will expire on"
Private Const csApache_ExpiryDate As String = "2014-10-01"

Private sApache_LicenseString As String '= "This copy of R-Web is licensed for the exclusive use of Apache and will expire on October 1st, 2014"
Private sApache_ExpiryDate As String '= "2014-10-01"

Private bApache_Installation As Boolean
Private bApache_Expired As Boolean
'----- end of APACHE CUSTOM VARIABLE DECLARATION //ARS-20120210 -----


' GENERAL CUSTOMIZATION METHODS

Private sLastExecDate As String
Private bIsBackDated As Boolean

Private bInitialized As Boolean
Private objEnc As New clsEncryption

Private Property Get CustomInstallation() As Boolean
    #If ISCUSTOM Then
        CustomInstallation = True
    #Else
        CustomInstallation = False
    #End If
End Property

Public Sub Customization_Init()

    If CustomInstallation Then
        #If ISAPACHE Then
            apacheInit
        #End If
    End If
End Sub

Public Sub Customization_ExpiryValidation()
    If CustomInstallation Then
        #If ISAPACHE Then
            apacheExpiryValidation
        #End If
    End If
End Sub

Public Function Customization_IsNeedCrypkey() As Boolean
    Customization_IsNeedCrypkey = True  'default value
    
    If CustomInstallation Then
        #If ISAPACHE Then
            Customization_IsNeedCrypkey = apacheIsUseCrypkey
        #End If
    End If
End Function

Public Sub Customization_CustomizeSplashScreen(frm As frmSplash)
    If CustomInstallation Then
        #If ISAPACHE Then
            apacheCustomSplashScreen frm
        #End If
    End If
End Sub

Private Function isSystemClockTampered() As Boolean
    sLastExecDate = GetSetting(App.EXEName, "General", "LE")
    If Trim(sLastExecDate) = "" Then
        sLastExecDate = objEnc.EncryptDecryptSameSize(Format(Now, "yyyy-MM-dd hh:mm:ss"))
    End If
    
    Dim sLastExecDateDecrypted As String
    sLastExecDateDecrypted = objEnc.EncryptDecryptSameSize(sLastExecDate)
    If CDate(sLastExecDateDecrypted) > Now Then
        MsgBox "System time has beed modified, this application will be closed." & vbNewLine & "Please contact RWEB for support.", vbExclamation
        isSystemClockTampered = True
    Else
        sLastExecDate = objEnc.EncryptDecryptSameSize(Format(Now, "yyyy-MM-dd hh:mm:ss"))
        SaveSetting App.EXEName, "General", "LE", sLastExecDate
        isSystemClockTampered = False
    End If
End Function

' End of GENERAL CUSTOMIZATION METHODS


'----- METHODS FOR APACHE CUSTOM -----
Private Sub apacheInit()
    bApache_Installation = True
    
'    bApache_Expired = (Date > CDate(sApache_ExpiryDate))
    
    Dim dtExpired As Date
    Dim strTemp As String
    
    strTemp = readLicenseExpiryDate()
    
    If strTemp = vbNullString Then
      bApache_Expired = True
    Else
      dtExpired = DateSerial(CInt(Left(strTemp, 4)), CInt(Mid(strTemp, 5, 2)), CInt(Right(strTemp, 2)))
      bApache_Expired = (Date > dtExpired)
    End If
    
    sApache_LicenseString = csApache_LicenseString & " " & FormatDateTime(dtExpired, vbLongDate)
    sApache_ExpiryDate = Format(dtExpired, "YYYY-MM-DD")
    
End Sub

Private Function readLicenseExpiryDate() As String
   'Apache.lic merupakan file adtg berisi expiry date yang akan didecrypt menggunakan objEnc.EncryptDecryptSameSize.
   'Isi dari Apache.lic ditulis menggunakan function writeLicenseExpiryDate.
   
   Dim licenseFile As String
   
   licenseFile = App.Path & "\Apache.lic"
   If (Dir(licenseFile, vbNormal)) = "" Then
      readLicenseExpiryDate = vbNullString
      Exit Function
   End If
   
   Dim adr As ADODB.Recordset
   Set adr = New ADODB.Recordset
   adr.open licenseFile, , , , adCmdFile
   If (adr.RecordCount = 0) Then
      readLicenseExpiryDate = vbNullString
      Exit Function
   End If
   
   adr.MoveFirst
   readLicenseExpiryDate = objEnc.EncryptDecryptSameSize(adr("Data"))
   
   adr.Close
   Set adr = Nothing
End Function

Private Sub writeLicenseExpiryDate(expiryDateYYYYMMDD As String)
   'function ini menulis isi dari expiryDateYYYYMMDD yang merupakan string tanggal berformat YYYYMMDD,
   'yang akan diecnrypt menggunakan objEnc.EncryptDecryptSameSize dan disave ke dalam file Apache.lic
   Dim licenseFile As String
   Dim intFileNbr As Integer
   Dim strData As String
   
   licenseFile = App.Path & "\Apache.lic"
   If (Dir(licenseFile, vbNormal)) <> "" Then
      Kill licenseFile
   End If
   
   Dim adr As ADODB.Recordset
   Set adr = New ADODB.Recordset
   adr.fields.Append "Data", adVarWChar, 20
   adr.open
   
   adr.AddNew
   adr("Data") = objEnc.EncryptDecryptSameSize(expiryDateYYYYMMDD)
   adr.Update
   adr.Save licenseFile, adPersistADTG
   
   adr.Close
   Set adr = Nothing
End Sub

Private Sub apacheExpiryValidation()
   If bApache_Installation And bApache_Expired Then
        MsgBox "RWeb license is already expired, this application will be closed", vbExclamation + vbOKOnly
        End
   End If
   
   If isSystemClockTampered Then
        End
   End If
End Sub

Private Function apacheIsUseCrypkey() As Boolean
    apacheIsUseCrypkey = False  'Not (bApache_Installation Or bApache_Expired)
End Function

Private Sub apacheCustomSplashScreen(frm As frmSplash)
    frm.lblCustomLicense.Caption = sApache_LicenseString
    frm.lblCustomLicense.BorderStyle = 0
    frm.lblCustomLicense.Visible = True
End Sub
'----- End of METHODS FOR APACHE CUSTOM -----
