Attribute VB_Name = "modMain"
Option Explicit

'Turning this constant on (True) will cause the output to show lots
'of debugging information. When deploying turn this constant off (False)
'to improve speed and performance.
Public Const DEBUG_ON = False

Public Const sAppShortName = "R-WEB SQL"
   
Global bIsExportLoggedIn As Boolean
Global bIsImportLoggedIn As Boolean
Public lngSuperRowCount As Long
Public blnRetryImport As Boolean
Public blnAlwaysUpdate As Boolean
Public blnAllowThisUpdate As Boolean
Public blnSpecialCaseInsert As Boolean
Public blnBasinNameMatch As Boolean
Public strImportFileName As String

'3 collections used only when updating lookups to help
'ops geo with side by side comparisons.
Public colFieldNames As New Collection
Public colXMLValues As New Collection
Public colDBValues As New Collection
Public colSpecialCaseBasins As New Collection

Global bLoginOps As Boolean
Global bUseAppPath As Boolean
Global sLocalPath As String
Global sCurrPath As String
Global cnRweb As ADODB.Connection
Global cnImp As ADODB.Connection
Global sDBPath As String
Global gUserName As String

Global WellID As String
Global HoleID As String
Global Cur_DisplayUnit As String
Global Cur_DataSource As String
Global Cur_UserSet As String

Global Sec_Level As Integer         ' controls access to different modules.
'Global gUserName As String
Global gUserID As String

Global SecLevel_ImportUser As Integer
Global gUserID_ImportUser As String

Public oFS As Scripting.FileSystemObject
Public oTS As Scripting.TextStream

'Public Const FILE_ONLY = 1          'parameters for ParsePath function
'Public Const PATH_ONLY = 2          '
'Public Const DRIVE_ONLY = 3         '
'Public Const FILEEXT_ONLY = 4       '

Public Const General_User = 4              ' read-only access
Public Const Admin_User = 1                ' can set passwords but no other access
Public Const WellSite_User = 3             ' read and write, except reference and passwords
Public Const Ops_User = 2                  ' read and write, except passwords
Public Const Programmer = 99

Public bWriteOK As Boolean          ' user can write if Sec_Level <> 1 or 4

Public Type ShortItemId
   cb As Long
   abID As Byte
End Type

Public Type ITEMIDLIST
   mkid As ShortItemId
End Type


Global Const CSIDL_LOCAL_APPDATA = &H1C
Global Const CSIDL_APPDATA = &H1A

'Public Declare Function SHGetSpecialFolderLocation Lib "shell32.dll" (ByVal hwnd As Long, ByVal folderid As Long, shidl As ITEMIDLIST) As Long
Public Declare Function SHGetSpecialFolderLocation Lib "shell32.dll" (ByVal hwndOwner As Long, ByVal nFolder As Long, pidl As ITEMIDLIST) As Long

'Public Declare Function SHGetPathFromIDList Lib "shell32.dll" Alias "SHGetPathFromIDListA" (ByVal shidl As Long, ByVal shPath As String) As Long
Public Declare Function SHGetPathFromIDList Lib "shell32.dll" (ByVal pidl As Long, ByVal pszPath As String) As Long
Public InitialLogin As clsLogin
'
   
'ARS-20121001
Public selectedConnectionString As String

'AS-20150725 agar dapat dipakai oleh geomin
Public Const ALLOW_SET_CONNECTION = True
Dim f_Settings As frmSetupOptionsNew


'==========================================================================
' PROGRAM STARTS HERE
'
'Desc: This is basically the entry point for the program when running.
'==========================================================================
Public Sub Main()
Dim sMsg As String
Dim i As Integer
Dim bBomb As Boolean
Dim dExpire As Date
Dim sLogPath As String
Dim lLogMode As Long
Dim strConn As String
Dim LoginUser As PDSISecurity2.clsLogin 'Login
Dim ModuleName As String
Dim sSql As String
Dim rs As ADODB.Recordset
Dim TempSetting As Variant
'Dim f_Settings As frmSetupOptions

Dim cn As ADODB.Connection
Dim objDataLinks As MSDASC.DataLinks

Dim sCommand As String
Dim hInst As Long

   On Error GoTo err_handler
   Screen.MousePointer = vbHourglass
   
   ModuleName = "Main"
   
'   RegisterPDSIComponents
   
'    ReDim ParentHoles(1 To 5, 0)
      
   
   
   'Get Command-Line arguments
   '---------------------------
   bLoginOps = False
   bUseAppPath = False
    
   App.Title = sAppShortName
   
   sCommand = Command()
    
   'MsgBox sCommand
    
   'LogMode=0 - Source
   'LogMode=1 - EXE
   If App.LogMode = 0 Then
      If InStr(sCommand, "/LoginOps") > 0 Then
         bLoginOps = True
      End If
   End If
    
   If InStr(sCommand, "/AppPath") > 0 Then
      bUseAppPath = True
   End If
    
   sLocalPath = App.Path & "\"
   
   'If FileExist(sLocalPath & "Settings.adtg") Then
   If Not bUseAppPath Then
      sLocalPath = GetSpecialFolder(CSIDL_APPDATA)
   End If
   'End If
   
   
   
'This part opened the settings and closed them again seemingly for nothing,
'so I have commented out the first and fourth lines for now and will probably
'delete this section entirely. (RF)
'   modSettingsFile.OpenSettingsRS sLocalPath
'   UpdateSettingInRS App.Title, "Settings", "Application", sLocalPath
'   SaveSettingsRS
'  modSettingsFile.CloseSettingsRS
   
      
   sCurrPath = sLocalPath


   '  Get database connection string.  Can build a connection string here, if not found.
   Set cnRweb = New ADODB.Connection
   cnRweb.CursorLocation = adUseClient
'   cnRweb.ConnectionTimeout = 60
   
   modSettingsFile.OpenSettingsRS sLocalPath
   'Load mdiGeois
   
   strConn = GetSettingFromRS(App.Title, "Settings", "Connection String", "")
   sDBPath = GetSettingFromRS(App.Title, "Settings", "Crystal Reports", "")
'   If sDBPath = "" Then
'      UpdateSettingInRS App.Title, "Settings", "Crystal Reports", App.Path & "\Reports\"
'      SaveSettingsRS
'   End If
   
   If strConn = "" Then
'      If Dir(App.Path & "\RWEBDemo.mdb") <> "" Then
'            RWEB_Close
'         End If
'      Else
         sMsg = "There is no connection established for the R-WEB database." '& vbCr & vbCr _
'           & "The following form will prompt for connection details " & vbCr _
'           & "and to locate the directory where the Crystal Report files are installed."
         
         MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing"
         
         CloseSettingsRS
         
'x         Set f_Settings = New frmSetupOptions
'x         f_Settings.Show vbModal
         'frmSetupOptions.Show vbModal    'Connection will be established by form.
                                         'Form will close application if not established.
'x         Set f_Settings = Nothing
'      End If


         If ALLOW_SET_CONNECTION Then
            
            Set f_Settings = New frmSetupOptionsNew
            f_Settings.Show vbModal
            'frmSetupOptions.Show vbModal    'Connection will be established by form.
                                            'Form will close application if not established.
            Set f_Settings = Nothing
         
         End If

   Else
        RWEB_Close
        cnRweb.ConnectionString = strConn
        On Error Resume Next
        RWEB_Open
        If Err.Number <> 0 Then
          'UpdateSettingInRS App.Title, "Settings", "Connection String", ""
          'SaveSettingsRS
          If cnRweb.Properties("Data Provider").Value = "SQLOLEDB" Then
             
          End If
          sMsg = "There is a problem connecting to the R-WEB database." & vbCr & vbCr _
            & "The following form will prompt for connection details " & vbCr _
            & "and to locate the directory where the Crystal Report files are installed."
          MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing"
          CloseSettingsRS
'x          frmSetupOptions.Show vbModal  'Connection will be established by form
                                        'Form will close application if not established.
        Else
          RWEB_Close
        End If
   End If
   
   'Increase the Timeout
   cnRweb.ConnectionTimeout = 60       'Default is 15
   'Increase the Timeout
   cnRweb.CommandTimeout = 120      'Default is 30
   
   'Why is this closing the settings here and then opening them up as almost the very next
   'functional line of code? Why are we resuming on error? (RF)
   On Error Resume Next
   modSettingsFile.CloseSettingsRS
   On Error GoTo err_handler
        
   OpenSettingsRS sLocalPath
        
Dim bContinue As Boolean
Dim bKeepChecking As Boolean

   
User_Log_In:
   'Log in!
   '========
   Screen.MousePointer = vbDefault
   On Error Resume Next
'   Set LoginUser = New PDSISecurity2.clsLogin
'   If Err.Number <> 0 Then
'      MsgBox "Unable to Login." & vbCr & vbCr & "Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Login Error"
'      End
'   End If
   
   On Error GoTo err_handler
   OpenSettingsRS sLocalPath
   gUserName = GetSettingFromRS(App.Title, "Settings", "UserName", "")
   CloseSettingsRS
   
    'bAuthorizedDemo = True
    'bAuthorizedFull = False
    
'    If bAuthorizedDemo Then
'      gUserName = "General"
'      Sec_Level = General_User
'      gUserID = CreateGUID '"Unknown"
'
'      sSQL = "SELECT Sec_User FROM tblSecurity_User WHERE Sec_UserName='General'"
'      Set rs = New ADODB.Recordset
'      rs.CursorLocation = adUseClient
'      RWEB_Open
'      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set rs.ActiveConnection = Nothing
'      RWEB_Close
'      If rs.RecordCount <> 0 Then
'          gUserID = rs.Fields("Sec_User").Value
'      End If
'
'    ElseIf bLoginOps Then
    If bLoginOps Then
      gUserName = "Operations"
      Sec_Level = Ops_User
      gUserID = "" 'CreateGUID '"Unknown"
      
      sSql = "SELECT Sec_User FROM tblSecurity_User WHERE Sec_UserName='Operations'"
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      RWEB_Open
      rs.Open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      If rs.RecordCount <> 0 Then
          gUserID = rs.Fields("Sec_User").Value
      End If
    Else
        On Error Resume Next
        Dim objSecFacade As PDSISecurity2.clsSecurityFacade
        Set objSecFacade = New PDSISecurity2.clsSecurityFacade
        objSecFacade.Init cnRweb.ConnectionString
        Set LoginUser = objSecFacade.Login(gUserName)
       ' LoginUser.ConnectionString = cnRweb.ConnectionString
        'LoginUser.User = gUserName
       ' LoginUser.Login
        
'   sSQL = "SELECT sec_User, sec_Level, sec_UserName, sec_Password " _
        & " FROM tblSecurity_User " _
        & " WHERE sec_Username = " & sqlchar("Operations") _
        & " AND sec_Password = " & sqlchar("ops")
           
'    Set rs = New ADODB.Recordset
'    rs.CursorLocation = adUseClient
'    RWEB_Open
'    rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'    Set rs.ActiveConnection = Nothing
'    RWEB_Close
'    If rs.RecordCount = 0 Then
'        Err.Raise vbObjectError, , "tblDatasource is empty"
'    End If
'       if loginuser is nothing then

        If LoginUser Is Nothing Then
            End
        End If
        
        On Error GoTo err_handler
        
        If LoginUser.LoginSucceeded Then
            Sec_Level = LoginUser.UserLevel
            gUserName = LoginUser.User
            gUserID = LoginUser.UserID
            
            'ARS-20121001
            selectedConnectionString = cnRweb.ConnectionString
            
        Else
            MsgBox LoginUser.ErrorMsg
'            EndCrypKey
'            Unload frmSplash
            End
        End If
        
        Set InitialLogin = LoginUser
        '//InitialLogin.GetPermissionsForAllWells
        
    End If
    
    
    
    'mdiGeois.StatusBar1.Panels("pnlLogin").Text = gUserName
    
    bWriteOK = Sec_Level <> General_User And Sec_Level <> Admin_User
'    mdiGeois.mnuAddUser.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
'    mdiGeois.mnuWellSecurity.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
'    mdiGeois.mnuDailyReportPeriod.Enabled = (Sec_Level = Ops_User)
'    mdiGeois.mnuUnitsOfMeasure.Enabled = (Sec_Level = Ops_User)
'    mdiGeois.mnuLookup.Enabled = (Sec_Level = Ops_User)
'    mdiGeois.mnuAdminLogo.Enabled = (Sec_Level = Ops_User) Or (Sec_Level = WellSite_User)
'    mdiGeois.mnuNewProject.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
'    mdiGeois.mnuEditProject.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
'    mdiGeois.mnuNewPlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
'    mdiGeois.mnuEditPlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    'mdiGeois.mnuEditSurvey.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)

    ReleaseObject LoginUser
    
    bIsExportLoggedIn = True
    
   'Log in to Import also (Automatic)
   Set cnImp = New ADODB.Connection
   cnImp.CursorLocation = adUseClient
   cnImp.ConnectionString = cnRweb.ConnectionString
   cnImp.ConnectionTimeout = cnRweb.ConnectionTimeout
   cnImp.CommandTimeout = cnRweb.CommandTimeout
   bIsImportLoggedIn = True
   SecLevel_ImportUser = Sec_Level
   gUserID_ImportUser = gUserID
    
    
    'Opening up the settings file again!!! Why? (RF)
   OpenSettingsRS sLocalPath
    
    'Retrieve last well and sidetrack accessed
    WellID = GetSettingFromRS(App.Title, "Settings", "Current Well", "")
    HoleID = GetSettingFromRS(App.Title, "Settings", "Current Hole", "")
    
  ' Get current output units display setting
    Cur_DisplayUnit = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
    If Cur_DisplayUnit = "" Then
        Cur_DisplayUnit = "MetricUnits_Id"
        UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
    End If
    
'    UpdateUnitsMenu
    
    
          
        
    
   
  ' Retrieve current reference datasource
    Cur_DataSource = GetSettingFromRS(App.Title, "Settings", "DataSource", "")
    sSql = "Select DataSourceID from tblDataSource"
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.Open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    If rs.RecordCount = 0 Then
        Err.Raise vbObjectError, , "tblDatasource is empty"
    End If
    If Cur_DataSource <> "" Then
        On Error Resume Next
        rs.Filter = "[DataSourceID]=" & SqlChar(Cur_DataSource)
        If Err.Number = 0 Then
            If rs.RecordCount = 0 Then
                rs.Filter = ""
                Cur_DataSource = rs!DataSourceID
                UpdateSettingInRS App.Title, "Settings", "DataSource", Cur_DataSource
            End If
         Else
            Cur_DataSource = rs!DataSourceID
            UpdateSettingInRS App.Title, "Settings", "DataSource", Cur_DataSource
         End If
        On Error GoTo err_handler
        
    Else
        Cur_DataSource = rs!DataSourceID
        UpdateSettingInRS App.Title, "Settings", "DataSource", Cur_DataSource
    End If
    rs.Close
    Set rs = Nothing
    
   
'  Retrieve current formation tops dataset
    TempSetting = GetSettingFromRS(App.Title, "Settings", "UserSet", "")
    sSql = "SELECT UserSetID FROM LU_UserSet " _
        & " Where DataSourceID = " & SqlGUID(Cur_DataSource)
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.Open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    If rs.RecordCount = 0 Then
        Err.Raise vbObjectError, , "Table LU_UserSet is empty"
    End If
   
    If TempSetting <> "" Then
        rs.Filter = "[UserSetID]=" & TempSetting
        If rs.RecordCount = 0 Then
            rs.Filter = ""
            Cur_UserSet = rs!UserSetID
'            UpdateSettingInRS App.Title, "Settings", "UserSet", Trim(Str(Cur_UserSet))
        Else
            Cur_UserSet = TempSetting
        End If
    Else
        Cur_UserSet = rs!UserSetID
'        UpdateSettingInRS App.Title, "Settings", "UserSet", Trim(Str(Cur_UserSet))
    End If
   
   
   rs.Close
   Set rs = Nothing
   
'   SaveSettingsRS
   CloseSettingsRS
   
   'RemoveSplashScreen
   Screen.MousePointer = vbDefault
    
exit_sub:
    'Close the connection to the database
    RWEB_Close
    
    'Display the initial form to the user
    frmLauncher.Show
    
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, ModuleName, 1
    Resume Next
    End 'Does this line ever get reached??? (RF)
  
End Sub



'==========================================================================
'LogError
'Desc: This subroutine will not actually log anything despite its name. It
'appears to simply produce a message box to the user indicating the error
'information.
'==========================================================================
Public Sub LogError(err_no As Long, err_desc As String, module_name As String, Optional err_severity As Integer = -777)
Dim Msg As String
  
   If Not err_severity = -777 Then
      Select Case err_severity
         Case 1
            Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "A fatal error has occurred.  This application will close." _
               & vbCr & vbCr & "Error " & err_no & " from " & module_name & ": " & err_desc
            MsgBox Msg, vbCritical + vbOKOnly, "Unexpected Error"
         Case Else
            Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & err_no & " from " & module_name & ": " & err_desc
            MsgBox Msg, vbOKOnly, "Unexpected Error"
      End Select
   Else
      Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & err_no & " from " & module_name & ": " & err_desc
      MsgBox Msg, vbOKOnly, "Unexpected Error"
   End If
    
   Screen.MousePointer = vbDefault
End Sub


'==========================================================================
'GetSpecialFolder
'Desc: This function will set the string for the local working folder. If
'an error occurs then it will revert to using the application path.
'==========================================================================
Function GetSpecialFolder(CSIDL As Long) As String

Dim idlstr As Long
Dim sPath As String
Dim IDL As ITEMIDLIST
Dim sReturnFolder As String

Const NOERROR = 0
Const MAX_LENGTH = 260

   On Error GoTo err_handler

   sReturnFolder = App.Path & "\"
   
   ' Fill the idl structure with the specified folder item.
   idlstr = SHGetSpecialFolderLocation(0&, CSIDL, IDL)

   If idlstr = NOERROR Then

      ' Get the path from the idl list, and return
      ' the folder with a slash at the end.
      sPath = Space$(MAX_LENGTH)
      idlstr = SHGetPathFromIDList(ByVal IDL.mkid.cb, ByVal sPath)

      If idlstr Then
         sReturnFolder = Left$(sPath, InStr(sPath, Chr$(0)) - 1) & "\"
         sReturnFolder = sReturnFolder & "RWEB\"
      End If
      
   End If

exit_function:
   GetSpecialFolder = sReturnFolder
   Exit Function
           
err_handler:
   MsgBox Err.Description, vbCritical Or vbOKOnly
   LogError Err.Number, Err.Description, "modMain.GetSpecialFolder()"
   Resume exit_function

End Function


Public Sub RWEB_Open()
    If cnRweb.State <> adStateOpen Then
    
        If Trim(selectedConnectionString) <> "" Then
            cnRweb.ConnectionString = selectedConnectionString  'ARS-20121001
        End If
        
        cnRweb.Open
    End If
End Sub


Public Sub RWEB_Close()
    If cnRweb.State <> adStateClosed Then
        cnRweb.Close
    End If
End Sub

Public Sub ConnectionOpen(oCon As ADODB.Connection)
   On Error GoTo err_handler
   
   If oCon.State <> adStateOpen Then
        
      If Trim(selectedConnectionString) <> "" Then
          oCon.ConnectionString = selectedConnectionString  'ARS-20121001
      End If
        
      oCon.Open
   End If
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Public Sub ConnectionClose(oCon As ADODB.Connection)
   On Error GoTo err_handler
   
   If oCon.State <> adStateClosed Then
      oCon.Close
   End If

exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Public Sub ReleaseObject(obj)
   If Not (obj Is Nothing) Then
      Set obj = Nothing
   End If
End Sub


Public Function SqlChar(ByVal sTxt As String) As String
    
   If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
      If Left$(sTxt, 1) = "{" And Right$(sTxt, 1) = "}" Then
         SqlChar = sTxt
      Else
         SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
      End If
   Else
      SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
   End If
End Function


Public Function SqlGUID(ByVal sTxt As String) As String
    If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
        SqlGUID = sTxt
    ElseIf InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
        SqlGUID = sTxt
    Else
        sTxt = Replace(sTxt, "{", "")
        SqlGUID = "'" & Replace(sTxt, "}", "") & "'"
    End If
End Function


Public Sub EnableControls(oForm As Form, ByVal bEnable As Boolean)
Dim oCtrl As VB.Control
   
   For Each oCtrl In oForm.Controls
      If TypeName(oCtrl) = "CommandButton" Or TypeName(oCtrl) = "Frame" Or TypeName(oCtrl) = "OptionButton" Or TypeName(oCtrl) = "TextBox" Or TypeName(oCtrl) = "CheckBox" Or TypeName(oCtrl) = "ComboBox" Then 'Or TypeName(oCtrl) = "Label" Then
         oCtrl.Enabled = bEnable
      Else
         Debug.Print TypeName(oCtrl)
      End If
   Next
   oForm.Enabled = bEnable
End Sub


'//ARS-ENCODING-20110825
'//This function only for test, do not use in any actual code
Public Function ReadTextFile(strFilePath As String) As String
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim strFileContent As String

    Set oFS = New Scripting.FileSystemObject
    Set oTS = oFS.OpenTextFile(strFilePath, IOMode.ForReading)
    strFileContent = oTS.ReadAll
    
    
    Debug.Print Left(strFileContent, 100)
    
    oTS.Close
    Set oFS = Nothing
    ReadTextFile = strFileContent
End Function

'AS-20150725
Public Sub EndCrypKey()
   'biarkan kosong, karena tidak dipakai di RWEBXML
End Sub

'AS-20150725
Public Function InitializeCrypKey() As Boolean
   'biarkan kosong, karena tidak dipakai di RWEBXML
   InitializeCrypKey = False
End Function

'AS-20150725
Public Function RWebAuthorized() As Boolean
   RWebAuthorized = True
End Function
