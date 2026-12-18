VERSION 5.00
Begin VB.Form frmSetupOptions 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Setup Options"
   ClientHeight    =   4185
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5325
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   66
   Icon            =   "frmSetupOptions.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4185
   ScaleWidth      =   5325
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   720
      TabIndex        =   1
      Top             =   3720
      Width           =   1215
   End
   Begin VB.PictureBox picDelete 
      Enabled         =   0   'False
      Height          =   495
      Left            =   300
      Picture         =   "frmSetupOptions.frx":0442
      ScaleHeight     =   435
      ScaleWidth      =   435
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   3630
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.PictureBox picCheck 
      Enabled         =   0   'False
      Height          =   495
      Left            =   0
      Picture         =   "frmSetupOptions.frx":074C
      ScaleHeight     =   435
      ScaleWidth      =   435
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   3630
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Item to Change:"
      Height          =   3495
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   5055
      Begin VB.PictureBox picCrystalDir 
         Height          =   495
         Left            =   4200
         ScaleHeight     =   435
         ScaleWidth      =   435
         TabIndex        =   11
         Top             =   2520
         Width           =   495
      End
      Begin VB.PictureBox picConnection 
         Height          =   495
         Left            =   4200
         ScaleHeight     =   435
         ScaleWidth      =   435
         TabIndex        =   10
         Top             =   1080
         Width           =   495
      End
      Begin VB.TextBox txtCrystalDir 
         BackColor       =   &H00C0FFFF&
         Height          =   735
         Left            =   1080
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   9
         Text            =   "frmSetupOptions.frx":1016
         Top             =   2400
         Width           =   2775
      End
      Begin VB.TextBox txtConnection 
         BackColor       =   &H00C0FFFF&
         Height          =   735
         Left            =   1080
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   8
         Top             =   960
         Width           =   2775
      End
      Begin VB.OptionButton optCrystalDir 
         Height          =   375
         Left            =   480
         TabIndex        =   5
         Top             =   1950
         Width           =   585
      End
      Begin VB.OptionButton optConnection 
         Height          =   375
         Left            =   480
         TabIndex        =   4
         Top             =   480
         Width           =   585
      End
      Begin VB.Label Label2 
         Caption         =   "Crystal Reports Directory"
         Height          =   255
         Left            =   1080
         TabIndex        =   7
         Top             =   2040
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Database Connection"
         Height          =   255
         Left            =   1080
         TabIndex        =   6
         Top             =   570
         Width           =   1695
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Finish"
      Height          =   375
      Left            =   4080
      TabIndex        =   2
      Top             =   3720
      Width           =   1095
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Next >>"
      Height          =   375
      Left            =   2400
      TabIndex        =   0
      Top             =   3720
      Width           =   1215
   End
End
Attribute VB_Name = "frmSetupOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

#If False Then
   Dim Fields
#End If

Private bConnection As Boolean
Private bCrystalDir  As Boolean


Private Sub CancelButton_Click()
    
    If bConnection And bCrystalDir Then
        Unload Me
    Else
        MsgBox "Application will close.", vbOKOnly + vbExclamation
        End
    End If
  
End Sub


Private Sub cmdClose_Click()
Dim strConn As String
Dim sMsg As String
Dim f_Settings As frmSetupOptions
Dim rs As ADODB.Recordset
'Dim LoginUser As PDSISecurity.Login
Dim sSql As String
Dim TempSetting As Variant

    If Len(Current.Well.ID) = 0 Then
      'LogMode=0 - Source
      'LogMode=1 - EXE
      If App.LogMode <> 0 Then
         MsgBox "This application will now close.  Please restart and log in."
         OpenSettingsRS sLocalPath
         UpdateSettingInRS App.Title, "Settings", "LicenseServer", g_LicenseServer
         SaveSettingsRS
         CloseSettingsRS
         EndCrypKey
         End
      End If
        
'      EndCrypKey
        
      ReDim ParentHoles(1 To 5, 0)
      If bUseCrypKey Then
         OpenSettingsRS sLocalPath
         g_LicenseServer = GetSettingFromRS(App.Title, "Settings", "LicenseServer", "")
        
         If Not InitializeCrypKey Then
            EndCrypKey
            End
         End If

         UpdateSettingInRS App.Title, "Settings", "LicenseServer", g_LicenseServer
         SaveSettingsRS
         'CloseSettingsRS
         
         If Not RWebAuthorized Then
            'Dim frmAuth As frmCrypKeyAuthorize
            'Set frmAuth = New frmCrypKeyAuthorize
            
            'frmAuth.Show vbModal
            
            'ReleaseObject frmAuth
            objLicenseManager.Authorize
            
            OpenSettingsRS sLocalPath
            g_LicenseServer = GetSettingFromRS(App.Title, "Settings", "LicenseServer", "")
            
            If Not InitializeCrypKey Then
               EndCrypKey
               End
            End If
            
            'If Not RWebAuthorized Then
            If objLicenseManager.GetAuthorization(0) <> CKAuthOk Then   'Use 0 as decrement
               EndCrypKey
               End
            Else
               RWebAuthorized
            End If
            
         End If
        
        If objLicense.LevelType = levFull Then
            bAuthorizedFull = True
        Else
            bAuthorizedDemo = True
            MsgBox "This copy of R-WEB is licensed for Evaluation usage only.", vbInformation
        End If

      End If
      
      Set cnRweb = New ADODB.Connection
      cnRweb.CursorLocation = adUseClient
      cnRweb.ConnectionTimeout = 60
      
      OpenSettingsRS sLocalPath
   'MsgBox "Load mdiGeois"
      Load mdiGeois
      
      strConn = GetSettingFromRS(App.Title, "Settings", "Connection String", "")
      sDBPath = GetSettingFromRS(App.Title, "Settings", "Crystal Reports", "")
      
      If sDBPath = "" Then
         UpdateSettingInRS App.Title, "Settings", "Crystal Reports", App.Path & "\Reports\"
         SaveSettingsRS
      End If
      
   If strConn = "" Then
      If Dir(App.Path & "\RWEBDemo.mdb") <> "" Then
         
         strConn = "Provider=MSDataShape.1;"
         strConn = strConn & "Data Source=" & App.Path & "\RWEBDemo.mdb" & ";"
         strConn = strConn & "Data Provider=Microsoft.Jet.OLEDB.4.0;"
         strConn = strConn & "Persist Security Info=True;"
         strConn = strConn & "Jet OLEDB:Database Password=power;"
         RWEB_Close
         cnRweb.connectionString = strConn
         On Error Resume Next
         RWEB_Open
         If Err.Number <> 0 Then
           'YFC20250115 Update Remark -- Hilangkan Kalimat Crystall
           sMsg = "There is no connection established for the R-WEB database." & vbCr & vbCr _
             & "The following form will prompt for connection details " & vbCr _
             & "and to locate the directory where the Report files are installed."
           
           MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing"
           
           CloseSettingsRS
           Set f_Settings = New frmSetupOptions
           f_Settings.Show vbModal
           'frmSetupOptions.Show vbModal    'Connection will be established by form.
                                           'Form will close application if not established.
           Set f_Settings = Nothing
         Else
            UpdateSettingInRS App.Title, "Settings", "Connection String", cnRweb.connectionString
            UpdateSettingInRS App.Title, "Settings", "Current Well", Current.Well.ID
            UpdateSettingInRS App.Title, "Settings", "Current Hole", Current.Well.HoleID
            SaveSettingsRS
            Current.Well.ID = ""
            Current.Well.HoleID = ""
            
            Set rs = New ADODB.Recordset
            rs.open "SELECT Seq FROM Well_Table WHERE Well LIKE " & SqlChar("%EXAMPLE WELL%"), cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            If rs.State <> adStateClosed Then
               If Not rs.EOF Then
                  Current.Well.ID = rs.Fields("Seq").value
               End If
            End If
            If Current.Well.ID <> "" Then
               Set rs = New ADODB.Recordset
               rs.open "SELECT HoleID FROM tblSidetrack WHERE WellID=" & SqlChar(Current.Well.ID) & " AND WellType=" & SqlChar("Main"), cnRweb, adOpenStatic, adLockReadOnly, adCmdText
               If rs.State <> adStateClosed Then
                  If Not rs.EOF Then
                     Current.Well.HoleID = rs.Fields("HoleID").value
                  End If
               End If
            End If
            UpdateSettingInRS App.Title, "Settings", "Current Well", Current.Well.ID
            UpdateSettingInRS App.Title, "Settings", "Current Hole", Current.Well.HoleID
            SaveSettingsRS
            
            RWEB_Close
         End If
      Else
         'YFC20250115 Update Remark -- Hilangkan Kalimat Crystall
         sMsg = "There is no connection established for the R-WEB database." & vbCr & vbCr _
           & "The following form will prompt for connection details " & vbCr _
           & "and to locate the directory where the Report files are installed."
         
         MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing"
         
         CloseSettingsRS
         Set f_Settings = New frmSetupOptions
         f_Settings.Show vbModal
         'frmSetupOptions.Show vbModal    'Connection will be established by form.
                                         'Form will close application if not established.
         Set f_Settings = Nothing
      End If
   Else
        RWEB_Close
        cnRweb.connectionString = strConn
        On Error Resume Next
        RWEB_Open
        If Err.Number <> 0 Then
          'UpdateSettingInRS App.Title, "Settings", "Connection String", ""
          'SaveSettingsRS
          If cnRweb.Properties("Data Provider").value = "SQLOLEDB" Then
             
          End If
          'YFC20250115 Update Remark -- Hilangkan Kalimat Crystall
          sMsg = "There is a problem connecting to the R-WEB database." & vbCr & vbCr _
            & "The following form will prompt for connection details " & vbCr _
            & "and to locate the directory where the Report files are installed."
          MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing"
          CloseSettingsRS
          frmSetupOptions.Show vbModal  'Connection will be established by form
                                        'Form will close application if not established.
        Else
          RWEB_Close
        End If
   End If
   
   'Increase the Timeout
   cnRweb.ConnectionTimeout = 60       'Default is 15
   'Increase the Timeout
   cnRweb.CommandTimeout = 120      'Default is 30
   
   On Error Resume Next
   CloseSettingsRS
   On Error GoTo err_handler
        
'  Get Crystal Reports directory.  Can prompt here, if not found.
   OpenSettingsRS sLocalPath
   sDBPath = GetSettingFromRS(App.Title, "Settings", "Crystal Reports", "")
   If sDBPath = "" Then
      UpdateSettingInRS App.Title, "Settings", "Crystal Reports", App.Path & "\Reports\"
      SaveSettingsRS
   End If
      
Dim bContinue As Boolean
Dim bKeepChecking As Boolean

    bContinue = CheckDBVersion
    bKeepChecking = True
    
    Do While (bContinue = False) And (bKeepChecking = True)
        sMsg = "The R-WEB database version you have connected to is not compatible with this version of the R-WEB software." & vbCr & vbCr _
          & vbTab & "Database Version: " & vbTab & Format(DBVer_Major) & "." & Format(DBVer_Minor) & "." & Format(DBVer_Build) & vbCr _
          & vbTab & "R-WEB Version: " & vbTab & Format(App.Major) & "." & Format(App.Minor) & "." & Format(App.Revision) & vbCr & vbCr _
          & "Do you want to set up a new connection?"
        
        If MsgBox(sMsg, vbQuestion + vbYesNo, "Incompatible Database Version") = vbNo Then
            CheckReplicationSubscriber
            If bReplSubscription = True Then
               If MsgBox("Do you want to synchronize the R-WEB database now?", vbQuestion + vbYesNo, "Incompatible Database Version") = vbNo Then
                  bKeepChecking = False
               Else
                  DoSynchronize
                  bContinue = CheckDBVersion
               End If
            Else
               bKeepChecking = False
            End If
        Else
            CloseSettingsRS
            Set f_Settings = New frmSetupOptions
            f_Settings.Show vbModal
            'frmSetupOptions.Show vbModal    'Connection will be established by form.
                                            'Form will close application if not established.
            Set f_Settings = Nothing
                    
            bContinue = CheckDBVersion
        End If
        
    Loop
    
    If bKeepChecking = False Then
        EndCrypKey
        End
    End If
      
   'Check Schema
   Call CheckSchema
      
   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") <> 0 Then
      Dim oJRO As Object 'JRO.JetEngine
      Dim sDBFile As String
      Dim sTempDBFile As String
      
         Screen.MousePointer = vbHourglass
         
         On Error Resume Next
         
         Set oJRO = CreateObject("JRO.JetEngine")
         If Err.Number <> 0 Then
            On Error GoTo err_handler
            GoTo User_Log_In
         End If
         
         sDBFile = cnRweb.Properties("Data Source").value
         sTempDBFile = sDBFile & "XX"
         
         If Dir(sTempDBFile) <> "" Then
            Kill sTempDBFile
         End If
      
         ' Compact the database
         'On Error GoTo 0
         On Error Resume Next
         Dim sSrcCon As String
         Dim sDstCon As String
         
         'strConn = "Provider=MSDataShape.1;"
         'strConn = strConn & "Data Source=" & App.Path & "\RWEBDemo.mdb" & ";"
         'strConn = strConn & "Data Provider=Microsoft.Jet.OLEDB.4.0;"
         'strConn = strConn & "Persist Security Info=True;"
         'strConn = strConn & "Jet OLEDB:Database Password=power;"
         
         sSrcCon = "Provider=MSDataShape.1;"
         'Persist Security Info=True;Jet OLEDB:Database Password=power;"
         sSrcCon = sSrcCon & "Data Provider=Microsoft.Jet.OLEDB.4.0;"
         
         sSrcCon = "Provider=Microsoft.Jet.OLEDB.4.0;"
         sSrcCon = sSrcCon & "Data Source=" & sDBFile & ";"
         sSrcCon = sSrcCon & "Persist Security Info=False;"
         'sSrcCon = sSrcCon & "Jet OLEDB:Database Password=power;"
         'sSrcCon = sSrcCon & "Extended Properties=" & Chr$(34) & "Jet OLEDB:Database Password=power;" & Chr$(34)
         sSrcCon = sSrcCon & "Jet OLEDB:Database Password=power"
         
         sDstCon = "Provider=MSDataShape.1;"
         'Persist Security Info=True;Jet OLEDB:Database Password=power;"
         sDstCon = sDstCon & "Data Provider=Microsoft.Jet.OLEDB.4.0;"
         sDstCon = "Provider=Microsoft.Jet.OLEDB.4.0;"
         sDstCon = sDstCon & "Data Source=" & sTempDBFile & ";"
         sDstCon = "Data Source=" & sTempDBFile & ";"
         'sDstCon = sDstCon & "Persist Security Info=False;"
         'sDstCon = sDstCon & "Extended Properties=" & Chr$(34) & "Jet OLEDB:Database Password=power;" & Chr$(34)
         'sDstCon = sDstCon & "Jet OLEDB:Database Password=power"
         
         oJRO.CompactDatabase sSrcCon, sDstCon
         
         ' Delete the original database
         If Dir(sTempDBFile) <> "" Then
            Kill sDBFile
         End If
         
         ' Rename the file back to the original name
         Name sTempDBFile As sDBFile
         On Error GoTo err_handler
   End If
      
User_Log_In:
         'Log in!
   '========
   Screen.MousePointer = vbDefault
   On Error Resume Next
   'Set LoginUser = New PDSISecurity.Login
   If Err.Number <> 0 Then
      MsgBox "Unable to Login." & vbCr & vbCr & "Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Login Error"
      EndCrypKey
      End
   End If
   
   On Error GoTo err_handler
   OpenSettingsRS sLocalPath
   gUserName = GetSettingFromRS(App.Title, "Settings", "UserName", "")
   
    'bAuthorizedDemo = True
    'bAuthorizedFull = False
    
    If bAuthorizedDemo Then
      gUserName = "General"
      Sec_Level = General_User
      gUserID = CreateGUID '"Unknown"
      
      sSql = "SELECT Sec_User FROM tblSecurity_User WHERE Sec_UserName='General'"
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      RWEB_Open
      rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      If rs.RecordCount <> 0 Then
          gUserID = rs.Fields("Sec_User").value
      End If
        
    ElseIf bLoginOps Then
      gUserName = "Operations"
      Sec_Level = Ops_User
      gUserID = CreateGUID '"Unknown"
      
      sSql = "SELECT Sec_User FROM tblSecurity_User WHERE Sec_UserName='Operations'"
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      RWEB_Open
      rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      If rs.RecordCount <> 0 Then
          gUserID = rs.Fields("Sec_User").value
      End If
    Else
        
'        LoginUser.ConnectionString = cnRweb.ConnectionString
'        LoginUser.User = gUserName
'        LoginUser.Login

'        If LoginUser.LoginSucceeded Then
'            Sec_Level = LoginUser.UserLevel
'            gUserName = LoginUser.User
'            gUserID = LoginUser.UserID
        Dim strLoginResult As String
        strLoginResult = DoLogin(gUserName)
        If strLoginResult <> "" Or objCurrentUser Is Nothing Then 'login failed
            MsgBox strLoginResult
            EndCrypKey
'            Unload frmSplash
            End
        End If
    End If
    
    mdiGeois.StatusBar1.Panels("pnlLogin").Text = gUserName

    bWriteOK = Sec_Level <> General_User And Sec_Level <> Admin_User
    mdiGeois.mnuAddUser.Enabled = (Sec_Level = Admin_User) 'Or (Sec_Level = Ops_User)
    mdiGeois.mnuWellSecurity.Enabled = (Sec_Level = Admin_User) 'Or (Sec_Level = Ops_User)
    mdiGeois.mnuDailyReportPeriod.Enabled = (Sec_Level = Ops_User)
    mdiGeois.mnuUnitsOfMeasure.Enabled = (Sec_Level = Ops_User)
    mdiGeois.mnuLookup.Enabled = (Sec_Level = Ops_User)
    mdiGeois.mnuAdminLogo.Enabled = (Sec_Level = Ops_User) 'Or (Sec_Level = WellSite_User)
    mdiGeois.mnuNewProject.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    mdiGeois.mnuEditProject.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    mdiGeois.mnuNewPlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    'mdiGeois.mnuEditPlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    'mdiGeois.mnuEditSurvey.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)

'If Not bUsingSurvey Then
'   mdiGeois.mnuNewPlatform.Enabled = False
'   mdiGeois.mnuEditSurvey.Enabled = False
'   mdiGeois.mnuNewPlatform.Visible = False
'   mdiGeois.mnuEditPlatform.Visible = False
'End If

    'ReleaseObject LoginUser
    
    If Not bAuthorizedDemo Then
        UpdateSettingInRS App.Title, "Settings", "UserName", gUserName
    End If
    
    ' ## This message box is no longer required with the introduction of module level
    ' ## security at the user level. Commenting out. (Rob 15 June 2006)
    'If Not bWriteOK Then MsgBox "You have restricted access to this application.", vbInformation
  
    'App.StartLogging App.Path & "\Error.log", vbLogToFile Or vbLogOverwrite
    
    If Not (objTextStream Is Nothing) Then
        objTextStream.WriteLine Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " R-WEB version " & App.Major & "." & App.Minor & "." & App.Revision & " connected"
    End If
    
    'Retrieve last well and sidetrack accessed
    Current.Well.ID = GetSettingFromRS(App.Title, "Settings", "Current Well", "")
    Current.Well.HoleID = GetSettingFromRS(App.Title, "Settings", "Current Hole", "")
    
  ' Get current output units display setting
    Cur_DisplayUnit = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
    If Cur_DisplayUnit = "" Then
        Cur_DisplayUnit = "MetricUnits_Id"
        UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
    End If
    
    UpdateUnitsMenu

  ' Retrieve current reference datasource
    Cur_DataSource = GetSettingFromRS(App.Title, "Settings", "DataSource", "")
    sSql = "Select DataSourceID from tblDataSource"
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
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
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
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
            UpdateSettingInRS App.Title, "Settings", "UserSet", Trim(Str(Cur_UserSet))
        Else
            Cur_UserSet = TempSetting
        End If
    Else
        Cur_UserSet = rs!UserSetID
        UpdateSettingInRS App.Title, "Settings", "UserSet", Trim(Str(Cur_UserSet))
    End If
   
   
   rs.Close
   Set rs = Nothing
   
   SaveSettingsRS
   CloseSettingsRS
   
  
   bPEOpen = True
   bWellOpen = False
   bDeleteWell = False

   CheckReplicationSubscriber
    
   mdiGeois.WellSelected (False)

    ShowDBServer

    ShowStatus ("")
     
     
'   Screen.MousePointer = vbHourglass
'   mdiGeois.mnuFileOpen_Click
'   DoEvents
      If IsFormLoaded("frmWellSketch") Then
         Unload frmWellSketch
      End If
      
      If mdiGeois.tbrMain.Buttons("btnOpenWell").value = tbrPressed Then
         frmSelectWell.ReLoad
      Else
         ShowWellPanel
      End If

'   Screen.MousePointer = vbHourglass
'   mdiGeois.mnuFileViewWellSketch_Click
'   DoEvents
      
   Screen.MousePointer = vbDefault
    
   
    

'============================================
'    Else
'        Unload Me
    End If

exit_sub:
   'ReleaseObject LoginUser
   ReleaseObject rs
   ReleaseObject f_Settings
   RWEB_Close
   mdiGeois.Enabled = True
   mdiGeois.ZOrder
   
   If bUseCrypKey Then
      mdiGeois.TimerPollCrypKey.Enabled = True
   Else
      mdiGeois.TimerPollCrypKey.Enabled = False
   End If
   
   Unload Me

   Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".cmdClose_Click()", 1
    Resume Next
    End

End Sub


Private Sub Form_Load()
    
    'txtConnection.BackColor = vbInfoBackground
    'txtConnection.ForeColor = vbInfoText
    'txtCrystalDir.BackColor = vbInfoBackground
    'txtCrystalDir.ForeColor = vbInfoText
    
    OpenSettingsRS sLocalPath
    
    bConnection = False
    bCrystalDir = False
    Screen.MousePointer = vbDefault
  
    'test connection string
    If Not (cnRweb Is Nothing) Then
        On Error Resume Next
        RWEB_Open
        If Err.Number = 0 Then
            picConnection.Picture = picCheck.Picture 'LoadPicture(App.Path & "\CHECKMRK.ICO")
            'txtConnection = cnRweb.ConnectionString
            txtConnection.Text = "Server: " & cnRweb.Properties("Data Source") & vbCrLf
            txtConnection.Text = txtConnection.Text & "Database: " & cnRweb.Properties("Initial Catalog")
            
            
            bConnection = True
            RWEB_Close
        Else
            picConnection.Picture = picDelete.Picture 'LoadPicture(App.Path & "\DELETE.ICO")
            txtConnection = ""
            optConnection.value = True
            bConnection = False
        End If
    Else
        picConnection.Picture = picDelete.Picture 'LoadPicture(App.Path & "\DELETE.ICO")
        txtConnection = ""
        optConnection.value = True
        bConnection = False
    End If

    If Len(sDBPath) > 0 Then
        picCrystalDir.Picture = picCheck.Picture 'LoadPicture(App.Path & "\CHECKMRK.ICO")
        txtCrystalDir = sDBPath
        bCrystalDir = True
    Else
        picCrystalDir.Picture = picDelete.Picture 'LoadPicture(App.Path & "\DELETE.ICO")
        txtCrystalDir = ""
    If Not optConnection Then optCrystalDir.value = True
        bCrystalDir = False
    End If
    
    cmdClose.Enabled = bConnection And bCrystalDir
    OKButton.Enabled = optConnection Or optCrystalDir
  
  'xCentre Me
    
End Sub


Private Sub Form_Unload(Cancel As Integer)
    CloseSettingsRS
End Sub


Private Sub Label1_Click()
    optConnection.value = True
    'Call optConnection_Click
End Sub

Private Sub Label2_Click()
    optCrystalDir.value = True
    'Call optCrystalDir_Click
End Sub


Private Sub OKButton_Click()
  
Dim objDataLinks As MSDASC.DataLinks    'Object
Dim i As Integer
Dim cn As ADODB.Connection
   
Dim frmDBConn As frmSetupDBConnection
Dim frmAccessConn As frmSetupAccessConnection
'xxDim frmDBConType As frmSetupConnectionType

Dim bUseSQLDMO As Boolean
Dim bUseMSAccess As Boolean
Dim objDMO As Object
Dim sLastConnectionString As String

    Select Case optConnection
        Case True
'xx            Set frmDBConType = New frmSetupConnectionType
'xx            Load frmDBConType
'xx            frmDBConType.Show vbModal, Me
            
'xx            If frmDBConType.bOK Then
               
'xx               If frmDBConType.bMSAccess Then
'xx                  bUseMSAccess = True
'xx               End If
               
               bUseSQLDMO = False
    If Not bNoDMO Then
'xx               If frmDBConType.bSQLServer Then
                  On Error Resume Next
                  ReleaseObject objDMO
                  Set objDMO = Nothing
                  'If Not bAllDataSources Then
                     Set objDMO = CreateObject("SQLDMO.Application")
                  'End If
                  If Not (objDMO Is Nothing) Then
                      bUseSQLDMO = True
                  End If
                  ReleaseObject objDMO
'xx               End If
    End If
   'Set cn = New ADODB.Connection
   'cn.Provider = "SQLOLEDB"
   'cn.Properties("Prompt") = adPromptComplete
   'cn.ConnectionString = "Data Source=;Initial Catalog=;"
   'cn.ConnectionString = "SERVER"
   'cn.Open , "RWEB_Login", "power"  ', adPromptComplete
   '
   'Dim oADO As ADOX.Catalog
   'Set oADO = New ADOX.Catalog
   
   '                cn.ConnectionString = "Provider=MSDataShape;Data " & cn.ConnectionString
               If bUseSQLDMO Then
                   Set frmDBConn = New frmSetupDBConnection
                   Load frmDBConn
                   frmDBConn.Show vbModal, Me
                   
                   If frmDBConn.bOK Then
                     If frmDBConn.TryLastUsed = True Then
                        'Retrieve last
                        sLastConnectionString = GetSettingFromRS(App.Title, "Settings", "Last Connection String", cnRweb.connectionString)
                        Set cn = New ADODB.Connection
                        cn.connectionString = sLastConnectionString
                        
                        'Save current as temp
                        sLastConnectionString = cnRweb.connectionString
                        
                     Else
                        'Save last used
                        sLastConnectionString = cnRweb.connectionString
                     
                        Set cn = New ADODB.Connection
                        cn.connectionString = "Provider=MSDataShape;Data Provider=SQLOLEDB;" _
                         & "Data Source=" & frmDBConn.ServerName & ";" _
                         & "Initial Catalog=" & frmDBConn.DatabaseName & ";"
                         '& "User ID=RWEB_Login;Password=power;"
                        cn.connectionString = cn.connectionString & "User ID=" & frmDBConn.sLoginName & ";Password=" & frmDBConn.sLoginPassword & ";"
                     End If
                   End If
                   
                   ReleaseObject frmDBConn
               ElseIf bUseMSAccess Then
                   Set frmAccessConn = New frmSetupAccessConnection
                   On Error Resume Next
                   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") <> 0 Then
                     frmAccessConn.DatabaseName = cnRweb.Properties("Data Source").value
                   Else
                     frmAccessConn.DatabaseName = ""
                   End If
                   Load frmAccessConn
                   frmAccessConn.Show vbModal, Me
                   If frmAccessConn.bOK Then
                  
                        Set cn = New ADODB.Connection
                        cn.connectionString = "Provider=MSDataShape;"
                        cn.connectionString = cn.connectionString & "Data Provider=Microsoft.Jet.OLEDB.4.0;"
                        cn.connectionString = cn.connectionString & "Data Source=" & frmAccessConn.DatabaseName & ";"
                        cn.connectionString = cn.connectionString & "Persist Security Info=True;"
                        cn.connectionString = cn.connectionString & "Jet OLEDB:Database Password=power;"
                        'cn.ConnectionString = cn.ConnectionString & "Persist Security Info=False"
                        'cn.ConnectionString = cn.ConnectionString & "User ID=Admin;"
                        'cn.ConnectionString = cn.ConnectionString & "Password=power;"
                        'cn.ConnectionString = cn.ConnectionString & "Jet OLEDB:System database=" & "D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\System.mdw" & ";" 'frmAccessConn.DatabaseName & ";"
                        '.Properties("Jet OLEDB:Database Password") = strPwd

                   End If
                   ReleaseObject frmAccessConn
               Else
                   'Set objDataLinks = CreateObject("MSDASC.DataLinks") 'New MSDASC.DataLinks
                   Set objDataLinks = New MSDASC.DataLinks
                   Set cn = objDataLinks.PromptNew
               End If
               
'xx            End If
            
'xx            ReleaseObject frmDBConType
            
            If Not (cn Is Nothing) Then
                If (Not bUseSQLDMO) And (Not bUseMSAccess) Then
                    cn.connectionString = "Provider=MSDataShape;Data " & cn.connectionString
                    ' cn.ConnectionString = cn.ConnectionString
                End If
                On Error Resume Next
                
                cn.open
                If Err.Number <> 0 Then
                    MsgBox "Unable to connect." & vbCrLf & Err.Description
                    Set cnRweb = Nothing
                    picConnection.Picture = LoadPicture()
                    bConnection = False
                    picConnection.Picture = picDelete.Picture 'LoadPicture(App.Path & "\DELETE.ICO")
                    txtConnection = ""
                    GoTo FinishUp
                End If
                Set cnRweb = cn
                'txtConnection = cnRweb.ConnectionString
               txtConnection.Text = "Server: " & cnRweb.Properties("Data Source") & vbCrLf
               txtConnection.Text = txtConnection.Text & "Database: " & cnRweb.Properties("Initial Catalog")
                
                picConnection.Picture = picCheck.Picture 'LoadPicture(App.Path & "\CHECKMRK.ICO")
                UpdateSettingInRS App.Title, "Settings", "Connection String", cnRweb.connectionString
                UpdateSettingInRS App.Title, "Settings", "Last Connection String", sLastConnectionString
                Current.Well.ID = ""
                Current.Well.HoleID = ""
                UpdateSettingInRS App.Title, "Settings", "Current Well", Current.Well.ID
                UpdateSettingInRS App.Title, "Settings", "Current Hole", Current.Well.HoleID
                SaveSettingsRS
                bConnection = True
                'txtConnection = cnRweb.ConnectionString
               txtConnection.Text = "Server: " & cnRweb.Properties("Data Source") & vbCrLf
               txtConnection.Text = txtConnection.Text & "Database: " & cnRweb.Properties("Initial Catalog")
                RWEB_Close
            Else
                'MsgBox "No connection string entered."
                MsgBox "No connection entered."
                '  bConnection = False
                '  txtConnection = ""
                '  picConnection.Picture = LoadPicture(App.Path & "\DELETE.ICO")
                GoTo FinishUp
            End If
            Set cn = Nothing
    
    Case False
        MsgBox "Please locate the Crystal Reports directory and click on any file", vbOKOnly
        mdiGeois.CommonDialog1.InitDir = App.Path
        mdiGeois.CommonDialog1.Filter = "Crystal Reports (*.rpt)|*.rpt|"
        mdiGeois.CommonDialog1.DialogTitle = "Locate R-Web Crystal Reports Directory and select any file"
        '   mdiGeois.CommonDialog1.FilterIndex = 2
        mdiGeois.CommonDialog1.Flags = cdlOFNHideReadOnly
        mdiGeois.CommonDialog1.Flags = cdlOFNLongNames
        '   Display the Open dialog box.
        mdiGeois.CommonDialog1.ShowOpen
        If Len(mdiGeois.CommonDialog1.FileName) = 0 Then
            If Len(sDBPath) = 0 Then
                MsgBox "Application cannot start without this directory."
                bCrystalDir = False
                picCrystalDir.Picture = picDelete.Picture 'LoadPicture(App.Path & "\DELETE.ICO")
                GoTo FinishUp
            End If
        Else
            sDBPath = mdiGeois.CommonDialog1.FileName
            i = InStrRev(mdiGeois.CommonDialog1.FileName, "\", -1)
            If i > 0 Then sDBPath = Mid(mdiGeois.CommonDialog1.FileName, 1, i)
            txtCrystalDir = sDBPath
            UpdateSettingInRS App.Title, "Settings", "Crystal Reports", sDBPath
            SaveSettingsRS
            bCrystalDir = True
            picCrystalDir.Picture = picCheck.Picture 'LoadPicture(App.Path & "\CHECKMRK.ICO")
        End If
        
    End Select
    
  
FinishUp:
    If Not bConnection Then optConnection = True
    If Not bCrystalDir And bConnection Then optCrystalDir = True
    
    cmdClose.Enabled = bConnection 'And bCrystalDir
    If cmdClose.Enabled Then cmdClose.SetFocus
   RWEB_Close
  
End Sub


Private Sub optConnection_Click()
    OKButton.Enabled = optConnection Or optCrystalDir
End Sub


Private Sub optCrystalDir_Click()
    OKButton.Enabled = optConnection Or optCrystalDir
End Sub
