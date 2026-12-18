VERSION 5.00
Begin VB.Form frmProject 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6435
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   10005
   ControlBox      =   0   'False
   HelpContextID   =   64
   Icon            =   "frmProject.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6435
   ScaleWidth      =   10005
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnWellSecurity 
      Caption         =   "Well Security"
      Height          =   375
      Left            =   3000
      TabIndex        =   15
      Top             =   5835
      Width           =   1275
   End
   Begin VB.ListBox lstProject 
      Height          =   5130
      ItemData        =   "frmProject.frx":000C
      Left            =   180
      List            =   "frmProject.frx":000E
      TabIndex        =   0
      Top             =   450
      Width           =   2925
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   8550
      TabIndex        =   18
      Top             =   5835
      Width           =   1245
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Ok"
      Height          =   375
      Left            =   7170
      TabIndex        =   16
      Top             =   5835
      Width           =   1245
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "Delete Project"
      Height          =   375
      Left            =   1650
      TabIndex        =   14
      Top             =   5835
      Width           =   1275
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "Add Project"
      Height          =   375
      Left            =   270
      TabIndex        =   13
      Top             =   5835
      Width           =   1275
   End
   Begin VB.Frame Frame1 
      Caption         =   "Project Details"
      Height          =   5175
      Left            =   3180
      TabIndex        =   17
      Top             =   450
      Width           =   6585
      Begin VB.CommandButton cmdAdvanced 
         Caption         =   "Set Field Decimal Digit"
         Height          =   570
         Left            =   4050
         TabIndex        =   29
         Top             =   1665
         Width           =   2175
      End
      Begin VB.TextBox TxtProject 
         Height          =   315
         Index           =   3
         Left            =   2385
         MaxLength       =   50
         TabIndex        =   4
         Top             =   1080
         Width           =   3855
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   465
         Left            =   2400
         ScaleHeight     =   465
         ScaleWidth      =   3855
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   660
         Width           =   3855
         Begin VB.OptionButton optUtmZone 
            Caption         =   "Local Grid"
            Height          =   285
            Index           =   1
            Left            =   1275
            TabIndex        =   3
            Top             =   75
            Width           =   1170
         End
         Begin VB.OptionButton optUtmZone 
            Caption         =   "UTM"
            Height          =   285
            Index           =   0
            Left            =   60
            TabIndex        =   2
            Top             =   75
            Width           =   795
         End
      End
      Begin VB.ComboBox CboLogo 
         Height          =   315
         Left            =   2400
         TabIndex        =   9
         Top             =   2940
         Width           =   3870
      End
      Begin VB.TextBox TxtRemarks 
         Height          =   855
         Index           =   1
         Left            =   2400
         MultiLine       =   -1  'True
         TabIndex        =   12
         Top             =   4110
         Width           =   3855
      End
      Begin VB.TextBox TxtProject 
         Height          =   315
         Index           =   2
         Left            =   2400
         TabIndex        =   11
         Top             =   3720
         Width           =   3855
      End
      Begin VB.TextBox TxtProject 
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   10
         Top             =   3330
         Width           =   3855
      End
      Begin VB.OptionButton OptUOM 
         Caption         =   "API Units"
         Height          =   195
         Index           =   2
         Left            =   2460
         TabIndex        =   7
         Top             =   2295
         Width           =   2385
      End
      Begin VB.OptionButton OptUOM 
         Caption         =   "Custom Units"
         Height          =   195
         Index           =   3
         Left            =   2460
         TabIndex        =   8
         Top             =   2580
         Width           =   2385
      End
      Begin VB.OptionButton OptUOM 
         Caption         =   "Imperial Units"
         Height          =   255
         Index           =   1
         Left            =   2460
         TabIndex        =   6
         Top             =   1965
         Width           =   2385
      End
      Begin VB.OptionButton OptUOM 
         Caption         =   "Metric Units"
         Height          =   195
         Index           =   0
         Left            =   2460
         TabIndex        =   5
         Top             =   1680
         Width           =   2385
      End
      Begin VB.TextBox TxtProject 
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   1
         Top             =   300
         Width           =   3855
      End
      Begin VB.Label Label1 
         Caption         =   "Zone"
         Height          =   315
         Index           =   7
         Left            =   945
         TabIndex        =   28
         Top             =   750
         Width           =   1245
      End
      Begin VB.Label Label1 
         Caption         =   "Local Grid Name"
         Height          =   315
         Index           =   6
         Left            =   945
         TabIndex        =   27
         Top             =   1080
         Width           =   1245
      End
      Begin VB.Label Label1 
         Caption         =   "Logo"
         Height          =   375
         Index           =   5
         Left            =   960
         TabIndex        =   24
         Top             =   2940
         Width           =   1245
      End
      Begin VB.Label Label1 
         Caption         =   "Project Remarks"
         Height          =   315
         Index           =   4
         Left            =   960
         TabIndex        =   23
         Top             =   4110
         Width           =   1245
      End
      Begin VB.Label Label1 
         Caption         =   "Account Code"
         Height          =   315
         Index           =   3
         Left            =   960
         TabIndex        =   22
         Top             =   3720
         Width           =   1245
      End
      Begin VB.Label Label1 
         Caption         =   "Project Owner"
         Height          =   315
         Index           =   2
         Left            =   960
         TabIndex        =   21
         Top             =   3330
         Width           =   1245
      End
      Begin VB.Label Label1 
         Caption         =   "Project Unit System"
         Height          =   315
         Index           =   1
         Left            =   510
         TabIndex        =   20
         Top             =   1620
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Project Name"
         Height          =   315
         Index           =   0
         Left            =   960
         TabIndex        =   19
         Top             =   330
         Width           =   1245
      End
   End
   Begin VB.Label Label2 
      Caption         =   "Projects"
      Height          =   225
      Left            =   240
      TabIndex        =   25
      Top             =   180
      Width           =   1245
   End
End
Attribute VB_Name = "frmProject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mbAddMode As Boolean
Private mbDataChanged As Boolean
Private mbDelete As Boolean
Private mbWellSecurity As Boolean
Private mbProjectNameChanged As Boolean

Private miRecordAdd As Integer
Private miRecordDelete As Integer
Private miCurrent_Display_Units_Index As Integer
Private miCurrent_Display_Units_Index_Click As Integer
Private miListIndex As Integer


Private msProject_ID As String      'hold the current Project_ID
Private msProjectName As String     'hold the current ProjectName

Private msProject_Units_ID As String
Private msCurrent_Display_Units As String
Private msUOM As String
Private msLogo_ID As String

Private mrs_Projects As ADODB.Recordset
Private mrs_Logo As ADODB.Recordset

'Private Const C_NODE_PRIMARY = "PR_"
Private Const C_NODE_MAIN = "MA_"
'Private Const C_NODE_MINOR = "MI_"
Private Const C_ROOT_NODE = "RT_"

Private Const C_IMAGE_CLOSED = "closed"
Private Const C_IMAGE_OPEN = "open"
'Private Const C_IMAGE_OPEN_SELECTED = "open_selected"
'Private Const C_IMAGE_CLOSED_SELECTED = "closed_selected"

'AS-20150818: add UTM Zone and Local Grid

Private Sub btnAdd_Click()

Dim iIndex As Integer

   'clear project details
   Me.Caption = "Add Project"
   
   For iIndex = 0 To 3
      TxtProject(iIndex).Text = ""
   Next
   
   optUtmZone(0).value = True    'default
   optUtmZone(1).value = False
   
   TxtRemarks(1).Text = ""
   CboLogo.Text = ""
   
   
   miCurrent_Display_Units_Index = -1
   OptUOM.Item(0).value = True   'default
   For iIndex = 1 To 3
      OptUOM.Item(iIndex).value = False
   Next
   
   
   btnAdd.Enabled = False
   btnDelete.Enabled = False
   btnWellSecurity.Enabled = False
   lstProject.Enabled = False
   lstProject.BackColor = &H8000000F
   mbAddMode = True
   TxtProject(0).SetFocus
   
End Sub

Private Sub btnCancel_Click()
Dim sMsg As String
Dim iReturn As Integer
    
On Error Resume Next
    
    If bWriteOK Or Sec_Level = 1 Then
   'If mbDataChanged = True Then
      sMsg = "Current changes made will be lost" & vbCrLf & "Proceed?"
      iReturn = MsgBox(sMsg, vbExclamation + vbYesNo, "Confirm Cancel?")
      If (iReturn = vbYes) Then
        Unload Me
      End If
    Else
      Unload Me
   'End If
    End If
End Sub

Private Sub btnDelete_Click()

Dim rs_Recordset As ADODB.Recordset
Dim sSql As String
    
On Error GoTo err_handler
    
   'mbDataChanged = False
   'mbRecordDelete = False
   
   'get selected project.
   If UCase(msProjectName) = "UNASSIGNED" Then
      MsgBox "Sorry you cannot delete this project!", vbExclamation, "Delete Project"
   ElseIf (MsgBox("Delete this Project?" + vbNewLine + msProjectName, vbYesNo + vbExclamation, "Delete Project") = vbYes) Then
      If (MsgBox("Are you ABSOLUTELY sure you want to Continue?", vbYesNo + vbQuestion, "Delete Project") = vbYes) Then
          
          Screen.MousePointer = vbHourglass
          ShowStatus ("Deleting Project...")
          
          'check project has no well then delete.
          'mrs_Projects.Filter = adFilterNone
          'mrs_Projects.Filter = "Project_ID = '{" & msProject_ID & "}'"
          'mrs_Projects.Filter = "Project_ID = '" & msProject_ID & "'"
          
          Set rs_Recordset = db_Load_Projects_Well(msProject_ID)

          If rs_Recordset.RecordCount >= 1 Then
            'Project has more than one Well
            'Cannot remove Project until link of Well is removed.
            MsgBox "There are Wells related to this project, this project cannot be deleted.", vbOKOnly, "Delete Project"
          Else
            'If IsNull(mrs_Projects.Fields("Well").Value) = False Then
            '   MsgBox "There are Wells related to this project, this project cannot be deleted.", vbOKOnly, "Delete Project"
            'Else
                sSql = "DELETE FROM tbl_Decimal_Digits WHERE Project_ID = " & SqlChar(msProject_ID)

                RWEB_Open
                cnRweb.Execute sSql
                RWEB_Close
                
                sSql = "DELETE FROM Well_Projects WHERE Project_ID = " & SqlChar(msProject_ID)

                RWEB_Open
                cnRweb.Execute sSql
                RWEB_Close
                
                'refresh treeview
                'SetupTreeView
                'need to refresh listbox
                If lstProject.ListCount = lstProject.ListIndex + 1 Then
                  miListIndex = lstProject.ListIndex - 1
                Else
                  miListIndex = lstProject.ListIndex
                End If
                
                lstProject.Clear
                db_Load_Projects
                setupProjectList "DELETE"
                LoadProjectDetails
                'lstProject.Selected(lstProject.ListIndex) = True
                lstProject.SetFocus
                
            'End If
          End If
          
          'mrs_Projects.Filter = adFilterNone
          'mbDataChanged = True
          'mbRecordDelete = True
          miRecordDelete = miRecordDelete + 1
          Screen.MousePointer = vbDefault
          ShowStatus ("Ready")
      End If
   End If
    
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
    'mbDataChanged = False
    'mbRecordDelete = False
    Resume exit_sub

End Sub

Private Sub btnOK_Click()

Dim bValidation As Boolean
    
   If btnAdd.Enabled = False Then
      If bWriteOK Or Sec_Level = 1 Then
         
         'Validate Project field
         bValidation = Validation()
         If bValidation = True Then
            'Saving new project
            SaveNewProject
            cmdAdvanced.Enabled = True
         End If
      End If
   Else
      'Save existing Project
      If bWriteOK Or Sec_Level = 1 Then
         'Validate Project field
         bValidation = Validation()
         If bValidation = True Then
            'SaveProject
            UpdateProject
            Unload Me
         End If
      End If
   End If
   
End Sub

Private Sub btnWellSecurity_Click()
    
    On Error GoTo err_handler
    
    'Screen.MousePointer = vbHourglass
    ShowStatus ""
    MousePointer = vbHourglass
    Dim objFacade As clsSecurityFacade
    Set objFacade = New clsSecurityFacade
    objFacade.Init cnRweb.connectionString
    objFacade.ShowWellSecurityDialog
    
    objCurrentUser.GetPermissionsForAllWells
    frmSelectWell.ReLoad
    mbWellSecurity = True
    
    Set objFacade = Nothing
    MousePointer = vbDefault
    'TODO:
    Exit Sub
    
'Dim WS As Object ' clsWellSecurity
''Dim frm_WellSecurity As WellSecurity
'
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("") 'Loading Well Security...")
'
'  ' Set WS = New clsWellSecurity
'
'   WS.ConnectionString = cnRweb.ConnectionString
'   WS.UserLevel = Sec_Level
'
'   WS.WellSecurity
'
'   If WS.ErrorNumber <> 0 Then
'      LogError WS.ErrorNumber, WS.errorMsg, Me.Name & ".btnWellSecurity"
'   End If
'
'   If WS.RefreshWellSecurity = True Then
'      frmSelectWell.ReLoad
'   End If
'
'    mbWellSecurity = True
'
'
'exit_sub:
'    'Set frm_WellSecurity = Nothing
'    ReleaseObject WS
'    Screen.MousePointer = vbDefault
'    ShowStatus ""
'    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnWellSecurity"
   ' Resume exit_sub

End Sub

Private Sub cmdAdvanced_Click()
   frmDecimalDigit.ProjectID = msProject_ID
   frmDecimalDigit.Show vbModal
   
   setupProjectList
End Sub

Private Sub Form_Activate()
   
   If mbWellSecurity = False Then
      If mbAddMode = False Then
         setupProjectList 'sProjectID
         LoadProjectDetails
         If lstProject.ListCount <> 0 Then
         
            lstProject.Selected(0) = True
         End If
      Else
         setupProjectList "ADD"
      End If
   End If
   
   mbWellSecurity = False
End Sub

Private Sub Form_Initialize()
   db_Load_Logo
   db_Load_Projects
   If Sec_Level = Ops_User Or Sec_Level = WellSite_User Or Sec_Level = General_User Then
        Me.btnWellSecurity.Enabled = False
   ElseIf Sec_Level = Admin_User Then
        Me.btnWellSecurity.Enabled = True
   End If
End Sub

Private Sub Form_Load()
   
   FontFormControls Me
   
   miRecordAdd = 0
   miRecordDelete = 0
   mbProjectNameChanged = False
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
  
End Sub


Private Sub Form_Unload(Cancel As Integer)
   'If mbDataChanged = True Or miRecordAdd > 0 Or miRecordDelete > 0 Then
   If mbProjectNameChanged = True Or miRecordAdd > 0 Or miRecordDelete > 0 Then
      frmSelectWell.ReLoad
   End If
End Sub

Private Sub lstProject_Click()
Dim bValidation As Boolean
Dim iIndex As Integer
Dim iPos As Integer

   bValidation = False
   If bWriteOK Or Sec_Level = 1 Then
      'Validate Project field
      bValidation = Validation()
      If bValidation = True Then
         If mbDelete = False Then
            'SaveProject
            UpdateProject
         End If
      End If
   End If
      
   If bValidation = True Then
      
      iPos = lstProject.ListIndex + 1
      miListIndex = lstProject.ListIndex
      'Debug.Print "Click: " & iPos
      
      mrs_Projects.AbsolutePosition = iPos
      msProject_ID = mrs_Projects.fields("Project_Id").value
      
      LoadProjectDetails
      
      If btnAdd.Enabled = True Then
         lstProject.SetFocus
      End If
   Else
      lstProject.Selected(miListIndex) = True
      lstProject.SetFocus
   End If
   
End Sub

Private Sub lstProject_KeyUp(KeyCode As Integer, Shift As Integer)
Dim bValidation As Boolean
Dim iIndex As Integer
Dim iPos As Integer

   If KeyCode = 38 Or KeyCode = 40 Then
      bValidation = False
      If bWriteOK Or Sec_Level = 1 Then
         'Validate Project field
         bValidation = Validation()
         If bValidation = True Then
            If mbDelete = False Then
               'SaveProject
               UpdateProject
            End If
         End If
      End If
   
      If bValidation = True Then
         iPos = lstProject.ListIndex + 1
         miListIndex = lstProject.ListIndex
         'Debug.Print "key: " & iPos
         mrs_Projects.AbsolutePosition = iPos
         msProject_ID = mrs_Projects.fields("Project_Id").value
         LoadProjectDetails
      End If
   End If
   
   lstProject.SetFocus
   
End Sub

Private Sub OptUOM_Click(index As Integer)
Dim sUOM As String
   miCurrent_Display_Units_Index_Click = index
   If index <> miCurrent_Display_Units_Index Then
      Select Case index
         Case 0:
            msUOM = "MetricUnits_Id"
         Case 1:
            msUOM = "ImperialUnits_Id"
         Case 2:
            msUOM = "API_Units_Id"
         Case 3:
            msUOM = "CustomUnits_Id"
      End Select
   End If
End Sub



Private Sub ChangeSelectedNode(newnode As Node)

   If newnode.Key = C_ROOT_NODE Then
      If newnode.Image = C_IMAGE_CLOSED Then
         newnode.Image = C_IMAGE_OPEN
      Else
         newnode.Image = C_IMAGE_CLOSED
      End If
      
   End If
End Sub

Private Sub LoadProjectDetails()
'Loads current selected node from the Project tree.

Dim iIndex As Integer

On Error GoTo err_handler
   
   If Not (mrs_Projects.EOF And mrs_Projects.BOF) Then
      mrs_Projects.Filter = adFilterNone
      mrs_Projects.Filter = "Project_ID = '" & msProject_ID & "'"
      
      TxtProject(0).Text = mrs_Projects.fields("Project_Name").value
      msProjectName = mrs_Projects.fields("Project_Name").value
      TxtProject(1).Text = mrs_Projects.fields("Project_Owner").value
      TxtProject(2).Text = mrs_Projects.fields("Account_Code").value
      TxtRemarks(1).Text = "" & mrs_Projects.fields("Project_Remarks").value
      msCurrent_Display_Units = mrs_Projects.fields("Project_Units_ID").value
      msLogo_ID = mrs_Projects.fields("LogoID").value
      
      'AS-20150818
      If IsNull(mrs_Projects("UTMZone").value) Then
         optUtmZone(0).value = True    'UTM Zone
      Else
         If mrs_Projects("UTMZone").value Then
            optUtmZone(0).value = True    'UTM Zone
         Else
            optUtmZone(1).value = True    'Local Grid
         End If
      End If
      TxtProject(3).Text = "" & mrs_Projects.fields("GridName").value
      
   Else
      TxtProject(0).Text = ""
      msProjectName = ""
      TxtProject(1).Text = ""
      TxtProject(2).Text = ""
      TxtRemarks(1).Text = ""
      msCurrent_Display_Units = -1
      msLogo_ID = -1
      
      'AS-20150818
      optUtmZone(0).value = True
      TxtProject(3).Text = ""
   End If
      
   Select Case UCase(msCurrent_Display_Units)
      Case "METRICUNITS_ID"
         OptUOM.Item(0).SetFocus
         miCurrent_Display_Units_Index = 0
         miCurrent_Display_Units_Index_Click = 0
      Case "IMPERIALUNITS_ID"
         OptUOM.Item(1).SetFocus
         miCurrent_Display_Units_Index = 1
         miCurrent_Display_Units_Index_Click = 1
      Case "API_UNITS_ID"
         OptUOM.Item(2).SetFocus
         miCurrent_Display_Units_Index = 2
         miCurrent_Display_Units_Index_Click = 2
      Case "CUSTOMUNITS_ID"
         OptUOM.Item(3).SetFocus
         miCurrent_Display_Units_Index = 3
         miCurrent_Display_Units_Index_Click = 3
      Case Else
         'none selected
         OptUOM.Item(0).value = False
         OptUOM.Item(1).value = False
         OptUOM.Item(2).value = False
         OptUOM.Item(3).value = False
   End Select
   
   mrs_Logo.MoveFirst
   Do While Not (mrs_Logo.EOF)
      If StrComp(mrs_Logo.fields("LogoID").value, msLogo_ID) = 0 Then
         If mrs_Logo.AbsolutePosition - 1 <= CboLogo.ListCount Then
            CboLogo.ListIndex = mrs_Logo.AbsolutePosition - 1
            Exit Do
         End If
      Else
         CboLogo.ListIndex = -1
      End If
      mrs_Logo.MoveNext
   Loop
   
   'Set datachange to false
   TxtProject(0).DataChanged = False
   TxtProject(1).DataChanged = False
   TxtProject(2).DataChanged = False
   TxtRemarks(1).DataChanged = False
   CboLogo.DataChanged = False
   mbDataChanged = False
   
   'AS-20150818
   TxtProject(3).DataChanged = False
   
   
exit_sub:
    mrs_Projects.Filter = adFilterNone
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".LoadProjectDetails"
    TxtProject(0).DataChanged = False
    TxtProject(1).DataChanged = False
    TxtProject(2).DataChanged = False
    TxtRemarks(1).DataChanged = False
    CboLogo.DataChanged = False
    mbDataChanged = False
    
    'AS-20150818
    TxtProject(3).DataChanged = False
    Resume exit_sub
'    Resume

End Sub

Private Sub db_Load_Logo()

Dim sSql As String
Dim rs_Recordset As ADODB.Recordset

On Error GoTo err_handler

   'Clear Recordset if it is already set
   Set mrs_Logo = Nothing
  
   sSql = "Select LogoID, LogoObjectComments " _
         & "From Logos " _
         & "order by logoObjectComments "
  
   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   While Not rs_Recordset.EOF
      CboLogo.AddItem rs_Recordset.fields("LogoObjectComments").value
      rs_Recordset.MoveNext
   Wend
   
   Set mrs_Logo = rs_Recordset
   
   Set rs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Logo"
    Resume exit_sub

End Sub

Private Sub SaveNewProject()

'Dim bValidation As Boolean
Dim iPos As Integer

Dim sGUID As String
Dim sLogoID As String
Dim sSql As String

On Error GoTo err_handler

   Screen.MousePointer = vbHourglass
   ShowStatus ("Saving Project ...")
   
   'mbDataChanged = False
   'mbRecordAdd = False
   iPos = CboLogo.ListIndex
   
   mrs_Logo.AbsolutePosition = iPos + 1
   sLogoID = mrs_Logo.fields("LogoID").value
   
   'Get new key for project
   sGUID = CreateGUID
   
   sSql = "Insert into Well_Projects " _
         & "(Project_ID, Project_Name, Project_Units_ID, logoID, " _
         & "Project_Owner, Project_Datum_ID, Project_Spheriod_ID, Account_code, " _
         & "Project_Remarks, Date_Created, Date_Modified, Created_By, " _
         & "Modified_By, UTMZone, GridName) " _
         & "Values (" _
         & SqlChar(sGUID) & ", " _
         & SqlChar(TxtProject(0).Text) & ", " _
         & SqlChar(msUOM) & ", " _
         & SqlChar(sLogoID) & ", " _
         & SqlChar(TxtProject(1).Text) & ", " _
         & "null, " _
         & "null, " _
         & SqlChar(TxtProject(2).Text) & ", " _
         & SqlChar(TxtRemarks(1).Text) & ", " _
         & " null, " _
         & " null, " _
         & " null, " _
         & " null, " _
         & CInt(optUtmZone(0).value) & ", " _
         & SqlChar(TxtProject(3).Text) & ")"

   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
                
   SaveNewDecimalDigit sGUID
   
   'if no errors
   
   'refresh treeview
   'SetupTreeView
   'need to refresh listbox
   lstProject.Clear
   db_Load_Projects
   setupProjectList (sGUID)
   LoadProjectDetails
   'mbDataChanged = True
   'mbRecordAdd = True
   btnAdd.Enabled = True
   btnDelete.Enabled = True
   If Sec_Level = Ops_User Or Sec_Level = WellSite_User Or Sec_Level = General_User Then
        btnWellSecurity.Enabled = False
   ElseIf Sec_Level = Admin_User Then
        btnWellSecurity.Enabled = True
   End If
   lstProject.Enabled = True
   lstProject.BackColor = &H80000005
   Me.Caption = "Edit Project"
   mbAddMode = False
   lstProject.SetFocus
   
   miRecordAdd = miRecordAdd + 1
   
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SaveNewProject"
    'mbDataChanged = False
    'mbRecordAdd = False
    Resume exit_sub

End Sub

Private Sub db_Load_Projects()
'Load Projects from the database
Dim sSql As String
Dim rs_Recordset As ADODB.Recordset

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
   'sSQL = "Select b.Project_ID, b.Project_Name, " _
         & "b.Project_Units_ID, b.logoID, b.Project_Owner, b.Project_Datum_ID, " _
         & "b.Project_Spheriod_ID, b.Account_code, b.Project_Remarks, " _
         & "b.Date_Created, b.Date_Modified, b.Created_By, b.Modified_By, " _
         & "a.Well " _
         & "From Well_Table a right join Well_Projects b " _
         & "on a.Project_ID = b.Project_ID " _
         & "order by b.Project_Name, a.Well"
  
  sSql = "Select b.Project_ID, b.Project_Name, " _
         & "b.Project_Units_ID, b.logoID, b.Project_Owner, b.Project_Datum_ID, " _
         & "b.Project_Spheriod_ID, b.Account_code, b.Project_Remarks, " _
         & "b.Date_Created, b.Date_Modified, b.Created_By, b.Modified_By, b.UTMZone, b.GridName " _
         & "From Well_Projects b " _
         & "order by b.Project_Name"
         
   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   'rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   Set mrs_Projects = rs_Recordset
   Set rs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
    Resume exit_sub

End Sub

Private Sub setupProjectList(Optional psGUID As String)

Dim rs_Recordset As ADODB.Recordset
Dim iIndex As Integer

On Error GoTo err_handler

   mbDelete = False
   Set rs_Recordset = mrs_Projects

   lstProject.Clear
   While Not rs_Recordset.EOF
      If StrComp(psGUID, rs_Recordset.fields("Project_ID").value) = 0 Then
         iIndex = rs_Recordset.AbsolutePosition - 1
         miListIndex = iIndex
      End If
      lstProject.AddItem rs_Recordset.fields("Project_Name").value, rs_Recordset.AbsolutePosition - 1
      rs_Recordset.MoveNext
   Wend

   If psGUID = "" Then
      'Default to first record on the tree
      If Not (rs_Recordset.EOF And rs_Recordset.BOF) Then
         rs_Recordset.MoveFirst
         msProject_ID = rs_Recordset.fields("Project_ID").value
         msProjectName = rs_Recordset.fields("Project_Name").value
         msProject_Units_ID = rs_Recordset.fields("Project_Units_ID").value
         msLogo_ID = rs_Recordset.fields("LogoID").value
         'lstProject.Selected(0) = True
      End If
   ElseIf psGUID = "DELETE" Then
      If Not (rs_Recordset.EOF And rs_Recordset.BOF) Then
         rs_Recordset.AbsolutePosition = miListIndex + 1
         msProject_ID = rs_Recordset.fields("Project_ID").value
         msProjectName = rs_Recordset.fields("Project_Name").value
         msProject_Units_ID = rs_Recordset.fields("Project_Units_ID").value
         msLogo_ID = rs_Recordset.fields("LogoID").value
         mbDelete = True
         lstProject.Selected(miListIndex) = True
      End If
   ElseIf psGUID = "ADD" Then
      btnAdd_Click
   Else
      rs_Recordset.Filter = adFilterNone
      rs_Recordset.Filter = "Project_ID = '" & psGUID & "'"
      msProject_ID = rs_Recordset.fields("Project_ID").value
      msProjectName = rs_Recordset.fields("Project_Name").value
      msProject_Units_ID = rs_Recordset.fields("Project_Units_ID").value
      msLogo_ID = rs_Recordset.fields("LogoID").value
      rs_Recordset.Filter = adFilterNone
      mbAddMode = False
      lstProject.Selected(iIndex) = True
   End If
   

exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupProjectsList"
    Resume exit_sub

End Sub

Private Sub SaveNewDecimalDigit(ByVal ProjectID As String)
   Dim sSql As String
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('funcAutoCalc', '6AMDOL', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('funcAutoCalc', '6AMDFS', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'Survey_Depth', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
            
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'Inclination', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'Azimuth', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'TVDRT', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'TVDSS', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'Local_X', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'Local_Y', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'UTM_X', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'UTM_Y', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'Build_Rate', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'Walk_Rate', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'DLS', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   sSql = "INSERT INTO tbl_Decimal_Digits(TableName, FieldName, Project_ID, Metric, Imperial, API, Custom) " _
            & "VALUES('Dir_Survey_Station', 'Vert_Section', " & SqlChar(ProjectID) & ", 2, 2, 2, 2) "
   
   RWEB_Open
   cnRweb.Execute sSql
   RWEB_Close
   
   
End Sub


Private Function Validation() As Boolean

Dim rs_Recordset As ADODB.Recordset
Dim bOptUOMSelected As Boolean
Dim bValidation As Boolean
Dim iIndex As Integer
Dim sProjectName As String

On Error GoTo err_handler

   bValidation = True
   
   If Len(TxtProject(0).Text) = 0 Then
      MsgBox "Please enter the Project Name.", vbOKOnly
      TxtProject(0).SetFocus
      bValidation = False
   ElseIf Len(TxtProject(0).Text) > 50 Then
      MsgBox "Project Name too long.", vbOKOnly
      TxtProject(0).SetFocus
      bValidation = False
   ElseIf optUtmZone(0).value = False And optUtmZone(1).value = False Then
      MsgBox "Please select Zone.", vbOKOnly
      bValidation = False
   ElseIf optUtmZone(1).value = True And Len(Trim(TxtProject(3).Text)) = 0 Then
      MsgBox "Please enter Local Grid Name.", vbOKOnly
      TxtProject(3).SetFocus
      bValidation = False
   ElseIf Len(TxtProject(1).Text) > 50 Then
      MsgBox "Project Owner too long.", vbOKOnly
      TxtProject(1).SetFocus
      bValidation = False
   ElseIf Len(TxtProject(2).Text) > 25 Then
      MsgBox "Account Code too long.", vbOKOnly
      TxtProject(2).SetFocus
      bValidation = False
   
   ElseIf Len(TxtProject(1).Text) = 0 Then
      MsgBox "Please enter the Project Owner.", vbOKOnly
      TxtProject(1).SetFocus
      bValidation = False
   ElseIf Len(TxtProject(2).Text) = 0 Then
      MsgBox "Please enter the Account Code.", vbOKOnly
      TxtProject(2).SetFocus
      bValidation = False
   ElseIf CboLogo.ListIndex = -1 Then
      MsgBox "Please select a logo type.", vbOKOnly
      CboLogo.SetFocus
      bValidation = False
   Else
      bOptUOMSelected = False
      For iIndex = 0 To 3
         If OptUOM.Item(iIndex).value = True Then
            'At least one is selected
            bOptUOMSelected = True
         End If
      Next
      If bOptUOMSelected = False Then
         MsgBox "Please select a unit.", vbOKOnly
         bValidation = False
      End If
   End If

   If bValidation = True And mbAddMode = True Then
      sProjectName = TxtProject(0).Text
      Set rs_Recordset = mrs_Projects
      rs_Recordset.Filter = adFilterNone
      rs_Recordset.Filter = "Project_Name = '" & sProjectName & "'"
      
      If Not (rs_Recordset.EOF And rs_Recordset.BOF) Then
         MsgBox "Project Name already exist in the database.", vbOKOnly
         TxtProject(0).SetFocus
         bValidation = False
      End If
   End If
   
'   'AS-20150818
'   If (optUtmZone(1).Value) Then
'      If Len(TxtProject(3).Text) = 0 Then
'         MsgBox "Please enter the Grid Name.", vbOKOnly
'         bValidation = False
'      End If
'   End If
   
   
   Validation = bValidation
exit_sub:
    'RWEB_Close
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".Validation"
    Resume exit_sub

End Function

Private Sub UpdateProject()

On Error GoTo err_handler

   mbDataChanged = False
   RWEB_Open
   'Set mrs_Projects
   With mrs_Projects
      .ActiveConnection = cnRweb
      .Filter = adFilterNone
      .Filter = "Project_ID = '" & msProject_ID & "'"
   
      If TxtProject(0).DataChanged = True Then
         .fields("Project_Name") = TxtProject(0)
         lstProject.List(miListIndex) = TxtProject(0)
         mbDataChanged = True
         mbProjectNameChanged = True
      End If
      
      If TxtProject(1).DataChanged = True Then
         .fields("Project_Owner") = TxtProject(1)
         mbDataChanged = True
      End If
      
      If TxtProject(2).DataChanged = True Then
         .fields("Account_Code") = TxtProject(2)
         mbDataChanged = True
      End If
      
      If TxtRemarks(1).DataChanged = True Then
         .fields("Project_Remarks") = TxtRemarks(1)
         mbDataChanged = True
      End If
      
      If CboLogo.DataChanged = True Then
         mrs_Logo.AbsolutePosition = CboLogo.ListIndex + 1
         .fields("LogoID") = mrs_Logo.fields("LogoID").value
         mbDataChanged = True
      End If
      
      If miCurrent_Display_Units_Index <> miCurrent_Display_Units_Index_Click Then
         .fields("Project_Units_ID") = msUOM
         mbDataChanged = True
         mbProjectNameChanged = True
      End If
      
      'AS-20150818
      .fields("UTMZone") = optUtmZone(0).value
      mbDataChanged = True
      
      If TxtProject(3).DataChanged = True Then
         .fields("GridName") = TxtProject(3)
         mbDataChanged = True
      End If
      
      If mrs_Projects.fields("Project_ID") = Current.Project.ID Then
         Current.Project.Name = mrs_Projects.fields("Project_Name").value
         Current.Project.UTMZone = mrs_Projects.fields("UTMZone").value
         Current.Project.GridName = "" & mrs_Projects.fields("GridName").value
      End If
            
      If mbDataChanged Then
             '.UpdateBatch
             .Update
      End If
      .ActiveConnection = Nothing
      .Filter = adFilterNone
   End With
   
   
exit_sub:
    RWEB_Close
    mrs_Projects.Filter = adFilterNone
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".UpdateProject"
    mbDataChanged = False
    Resume exit_sub

End Sub

Public Function InitForm(psMode As String) As Boolean

Dim bAllOK As Boolean

On Error GoTo err_handler
    psMode = UCase(psMode)
    
    If psMode = "ADD" Then
       mbAddMode = True
       cmdAdvanced.Enabled = False
    Else
       mbAddMode = False
       cmdAdvanced.Enabled = True
    End If
   
    bAllOK = True
exit_sub:
    'RWEB_Close
    InitForm = bAllOK
    
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitForm"
    bAllOK = False
    Resume exit_sub

End Function
Private Function db_Load_Projects_Well(psProject_ID As String) As ADODB.Recordset
'Load Projects' wells from the database
Dim sSql As String
Dim rs_Recordset As ADODB.Recordset

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
  sSql = "Select Project_ID, Well " _
         & "From Well_Table " _
         & "Where Project_ID = " & SqlChar(psProject_ID)
         
   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   Set db_Load_Projects_Well = rs_Recordset.Clone
   Set rs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects_Well"
    Resume exit_sub

End Function


Private Sub optUtmZone_Click(index As Integer)
   'Grid Name will not be removed even the UTM Zone is selected
   If (optUtmZone(0).value) Then
      TxtProject(3).Text = ""
      TxtProject(3).Enabled = False    'UTM Zone
      TxtProject(3).BackColor = vbButtonFace
   Else
      TxtProject(3).Enabled = True    'Local Grid
      TxtProject(3).BackColor = vbWindowBackground
   End If
End Sub

