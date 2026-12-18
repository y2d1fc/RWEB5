VERSION 5.00
Begin VB.Form frmSetupOptionsNew 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Setup Options"
   ClientHeight    =   4350
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6465
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4350
   ScaleWidth      =   6465
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton OKButton 
      Caption         =   "Next >>"
      Height          =   375
      Left            =   1620
      TabIndex        =   14
      Top             =   3750
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Finish"
      Height          =   375
      Left            =   5295
      TabIndex        =   13
      Top             =   3690
      Width           =   1095
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3945
      TabIndex        =   12
      Top             =   3690
      Width           =   1215
   End
   Begin VB.PictureBox picCheck 
      Enabled         =   0   'False
      Height          =   495
      Left            =   135
      Picture         =   "frmSetupOptionsNew.frx":0000
      ScaleHeight     =   435
      ScaleWidth      =   435
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   3675
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.PictureBox picDelete 
      Enabled         =   0   'False
      Height          =   495
      Left            =   870
      Picture         =   "frmSetupOptionsNew.frx":04BD
      ScaleHeight     =   435
      ScaleWidth      =   435
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   3675
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Item to Change:"
      Height          =   3510
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6420
      Begin VB.CommandButton cmdChangeLithologyDictionary 
         Caption         =   "Change"
         Height          =   330
         Left            =   4800
         TabIndex        =   9
         Top             =   2490
         Width           =   1125
      End
      Begin VB.TextBox txtLithoDict 
         BackColor       =   &H00C0FFFF&
         Height          =   330
         Left            =   180
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   7
         Text            =   "frmSetupOptionsNew.frx":09B8
         Top             =   2505
         Width           =   4590
      End
      Begin VB.CommandButton cmdChangeCRDirectory 
         Caption         =   "Change"
         Height          =   330
         Left            =   4785
         TabIndex        =   6
         Top             =   1770
         Width           =   1125
      End
      Begin VB.CommandButton cmdChangeConnection 
         Caption         =   "Change"
         Height          =   330
         Left            =   4800
         TabIndex        =   5
         Top             =   960
         Width           =   1125
      End
      Begin VB.TextBox txtConnection 
         BackColor       =   &H00C0FFFF&
         Height          =   570
         Left            =   180
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   2
         Top             =   840
         Width           =   4575
      End
      Begin VB.TextBox txtCrystalDir 
         BackColor       =   &H00C0FFFF&
         Height          =   330
         Left            =   165
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   1
         Text            =   "frmSetupOptionsNew.frx":09BA
         Top             =   1785
         Width           =   4590
      End
      Begin VB.Image picLithoDict 
         Height          =   345
         Left            =   5955
         Stretch         =   -1  'True
         Top             =   2475
         Width           =   345
      End
      Begin VB.Image picCrystalDir 
         Height          =   345
         Left            =   5940
         Stretch         =   -1  'True
         Top             =   1755
         Width           =   345
      End
      Begin VB.Image picConnection 
         Height          =   345
         Left            =   5955
         Stretch         =   -1  'True
         Top             =   945
         Width           =   345
      End
      Begin VB.Label Label3 
         Caption         =   "Lithology Dictionary File"
         Height          =   255
         Left            =   180
         TabIndex        =   8
         Top             =   2250
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Database Connection"
         Height          =   255
         Left            =   180
         TabIndex        =   4
         Top             =   570
         Width           =   1695
      End
      Begin VB.Label Label2 
         Caption         =   "Reports Directory"
         Height          =   255
         Left            =   165
         TabIndex        =   3
         Top             =   1530
         Width           =   2175
      End
   End
End
Attribute VB_Name = "frmSetupOptionsNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'ARS-20130414

#If False Then
   Dim Fields
   Dim Options
#End If

Private bConnection As Boolean
Private bCrystalDir  As Boolean
Private bLithoDict As Boolean

Private isNeedRefreshWellSketch As Boolean

Private Sub CancelButton_Click()
    
    If bConnection And bCrystalDir And bLithoDict Then
        Unload Me
    Else
        MsgBox "Application will close.", vbOKOnly + vbExclamation
        End
    End If
  
End Sub


Private Sub cmdChangeConnection_Click()
    DoAction 1
End Sub

Private Sub cmdChangeCRDirectory_Click()
    DoAction 2
End Sub

Private Sub cmdChangeLithologyDictionary_Click()
    DoAction 3
End Sub

Private Sub cmdClose_Click()
Dim strConn As String
Dim sMsg As String
Dim f_Settings As frmSetupOptionsNew
Dim rs As ADODB.Recordset
'Dim LoginUser As PDSISecurity.Login
Dim sSql As String
Dim TempSetting As Variant


'   sDBPath = GetSettingFromRS(App.Title, "Settings", "Crystal Reports", "")
'   UpdateSettingInRS App.Title, "Settings", "Crystal Reports", sDBPath
'   SaveSettingsRS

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
      
      
      'Remark karena untuk koneksi report dipindah ke aplikasi reporting v46
      Set cnRweb = New ADODB.Connection
      cnRweb.CursorLocation = adUseClient
      cnRweb.ConnectionTimeout = 60

      OpenSettingsRS sLocalPath
   'MsgBox "Load mdiGeois"
      Load mdiGeois

      strConn = GetSettingFromRS(App.Title, "Settings", "Connection String", "")
      sDBPath = GetSettingFromRS(App.Title, "Settings", "Crystal Reports", "")
      sLithoDictFile = GetSettingFromRS(App.Title, "Settings", "Lithology Dictionary", "")

      If sDBPath = "" Then
         UpdateSettingInRS App.Title, "Settings", "Crystal Reports", DefaultPathReport
         SaveSettingsRS
      End If
      'Remark karena untuk koneksi report dipindah ke aplikasi reporting v46
      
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
           Set f_Settings = New frmSetupOptionsNew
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
         Set f_Settings = New frmSetupOptionsNew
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
          frmSetupOptionsNew.Show vbModal  'Connection will be established by form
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
            Set f_Settings = New frmSetupOptionsNew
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
    mdiGeois.mnuWellSecurity.Enabled = (Sec_Level = Admin_User)  'Or (Sec_Level = Ops_User)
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
   
   'ARS-20130415
   If isNeedRefreshWellSketch Then
        If IsFormLoaded("frmWellSketch") Then
           RefreshLithoDictionary
           frmWellSketch.DrawSketch frmWellSketch.picSketch
        End If
   End If
   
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
    
    'Variable Path Reporting di remark karena setting di pindah ke aplikasi reporting versi 46
'    Label2.Visible = False
'    txtCrystalDir.Visible = False
'    cmdChangeCRDirectory.Visible = False
'    picCrystalDir.Visible = False
    'Variable Path Reporting di remark karena setting di pindah ke aplikasi reporting versi 46
    
    OpenSettingsRS sLocalPath
    
    bConnection = False
    bCrystalDir = False
    bLithoDict = False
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
            bConnection = False
        End If
    Else
        picConnection.Picture = picDelete.Picture 'LoadPicture(App.Path & "\DELETE.ICO")
        txtConnection = ""
        bConnection = False
    End If

      'Remark Karena setting Path Report ada di reporting aplikasi versi 46
    If Len(sDBPath) > 0 Then
        picCrystalDir.Picture = picCheck.Picture 'LoadPicture(App.Path & "\CHECKMRK.ICO")
        txtCrystalDir = sDBPath
''        If Right(txtCrystalDir.Text, 1) = "\" Then
''         txtCrystalDir.Text = Left(txtCrystalDir.Text, Len(txtCrystalDir.Text) - 1)
''        End If
        bCrystalDir = True
    Else
        picCrystalDir.Picture = picCheck.Picture 'picDelete.Picture 'LoadPicture(App.Path & "\DELETE.ICO")
        txtCrystalDir = DefaultPathReport 'YFC20250115 Set Default Path Reporting
        bCrystalDir = False
    End If
    'Remark Karena setting Path Report ada di reporting aplikasi versi 46
    
    If Len(sLithoDictFile) > 0 Then
        picLithoDict.Picture = picCheck.Picture 'LoadPicture(App.Path & "\CHECKMRK.ICO")
        txtLithoDict = sLithoDictFile
        bLithoDict = True
    Else
        picLithoDict.Picture = picCheck.Picture 'LoadPicture(App.Path & "\DELETE.ICO")
        sLithoDictFile = sCommonPath & DEFAULT_LITHODICTIONARY_FILENAME
        txtLithoDict = sLithoDictFile
        
        UpdateSettingInRS App.Title, "Settings", "Lithology Dictionary", sLithoDictFile
        SaveSettingsRS
            
        bLithoDict = True
    End If
    
    cmdClose.Enabled = bConnection And bCrystalDir And bLithoDict
    'OKButton.Enabled = optConnection Or optCrystalDir
  
  'xCentre Me
    
End Sub

Private Function getDefaultLithoDictFileLocation() As String
'AS-20130626
'for fresh install, set default to [AppDataFolder]\default.ltd

End Function

Private Sub Form_Unload(Cancel As Integer)
    CloseSettingsRS
End Sub


'Private Sub Label1_Click()
''    optConnection.value = True
'    'Call optConnection_Click
'End Sub
'
'Private Sub Label2_Click()
'    optCrystalDir.value = True
'    'Call optCrystalDir_Click
'End Sub


Private Sub DoAction(Options As Integer)
  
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

    Select Case Options
        Case 1  'Database Connection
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
    
    Case 2  'Crystal Report Directory
    
''        MsgBox "Please locate the Crystal Reports directory and click on any file", vbOKOnly
''        mdiGeois.CommonDialog1.InitDir = App.Path
''        mdiGeois.CommonDialog1.Filter = "Crystal Reports (*.rpt)|*.rpt|"
''        mdiGeois.CommonDialog1.DialogTitle = "Locate R-Web Crystal Reports Directory and select any file"
''        '   mdiGeois.CommonDialog1.FilterIndex = 2
''        mdiGeois.CommonDialog1.Flags = cdlOFNHideReadOnly
''        mdiGeois.CommonDialog1.Flags = cdlOFNLongNames
''        '   Display the Open dialog box.
''        mdiGeois.CommonDialog1.ShowOpen
        
        
        'Remark Karena setting Path Report ada di reporting aplikasi versi 46
        Dim selectedFolder As String
        'selectedFolder = GetFolder(Me.hwnd, App.Path)
        selectedFolder = GetFolder(Me.hwnd, DefaultPathReport)

        If Len(selectedFolder) = 0 Then
            If Len(sDBPath) = 0 Then
                MsgBox "Application cannot start without this directory."
                bCrystalDir = False
                picCrystalDir.Picture = picDelete.Picture 'LoadPicture(App.Path & "\DELETE.ICO")
                GoTo FinishUp
            End If
        Else
            sDBPath = selectedFolder
''            i = InStrRev(mdiGeois.CommonDialog1.FileName, "\", -1)
''            If i > 0 Then sDBPath = Mid(mdiGeois.CommonDialog1.FileName, 1, i)

            'AS-20130809
            If Trim(sDBPath) <> "" Then
               If Right(sDBPath, 1) <> "\" Then
                  sDBPath = sDBPath & "\"
               End If
            End If

            txtCrystalDir = sDBPath
            UpdateSettingInRS App.Title, "Settings", "Crystal Reports", sDBPath
            SaveSettingsRS



            bCrystalDir = True
            picCrystalDir.Picture = picCheck.Picture 'LoadPicture(App.Path & "\CHECKMRK.ICO")
        End If
         'Remark Karena setting Path Report ada di reporting aplikasi versi 46
         
    Case 3  'Lithology Dictionary file
        Dim currentPath As String
        If Trim(sLithoDictFile) = "" Then
            currentPath = sCommonPath
        Else
            Dim fso As New FileSystemObject
            currentPath = fso.GetParentFolderName(sLithoDictFile)
        End If
        
        mdiGeois.CommonDialog1.InitDir = currentPath
        mdiGeois.CommonDialog1.Filter = "R-Web Lithology Dictionary (*.ltd)|*.ltd|"
        mdiGeois.CommonDialog1.DialogTitle = "Select R-Web Lithology Dictionary file"
        mdiGeois.CommonDialog1.Flags = cdlOFNHideReadOnly
        mdiGeois.CommonDialog1.Flags = cdlOFNLongNames
        '   Display the Open dialog box.
        mdiGeois.CommonDialog1.ShowOpen
    
        If Len(mdiGeois.CommonDialog1.FileName) = 0 Then
            If Len(sLithoDictFile) = 0 Then
                MsgBox "Lithology log will not showed correctly"
                bLithoDict = False
                picLithoDict.Picture = picDelete.Picture 'LoadPicture(App.Path & "\DELETE.ICO")
                GoTo FinishUp
            End If
        Else
            sLithoDictFile = mdiGeois.CommonDialog1.FileName
'            i = InStrRev(mdiGeois.CommonDialog1.FileName, "\", -1)
'            If i > 0 Then sDBPath = Mid(mdiGeois.CommonDialog1.FileName, 1, i)
            txtLithoDict = sLithoDictFile
            UpdateSettingInRS App.Title, "Settings", "Lithology Dictionary", sLithoDictFile
            SaveSettingsRS
            bLithoDict = True
            isNeedRefreshWellSketch = True
            picLithoDict.Picture = picCheck.Picture 'LoadPicture(App.Path & "\CHECKMRK.ICO")
        End If
    End Select
    
  
FinishUp:
'    If Not bConnection Then optConnection = True
'    If Not bCrystalDir And bConnection Then optCrystalDir = True
    
    cmdClose.Enabled = bConnection 'And bCrystalDir
    If cmdClose.Enabled Then cmdClose.SetFocus
   RWEB_Close
  
End Sub


'Private Sub optConnection_Click()
'    OKButton.Enabled = optConnection Or optCrystalDir
'End Sub
'
'
'Private Sub optCrystalDir_Click()
'    OKButton.Enabled = optConnection Or optCrystalDir
'End Sub


