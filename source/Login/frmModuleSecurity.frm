VERSION 5.00
Begin VB.Form frmModuleSecurity 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Module Level Security"
   ClientHeight    =   8760
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5340
   Icon            =   "frmModuleSecurity.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8760
   ScaleWidth      =   5340
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Left            =   300
      Top             =   8100
   End
   Begin VB.CommandButton btnBrowse 
      Caption         =   "..."
      Height          =   375
      Left            =   4500
      TabIndex        =   53
      Top             =   735
      Width           =   450
   End
   Begin VB.CheckBox chkWriteSelectAll 
      Height          =   225
      Left            =   4335
      TabIndex        =   49
      Top             =   7695
      Width           =   210
   End
   Begin VB.CheckBox chkReadSelectAll 
      Height          =   225
      Left            =   3420
      TabIndex        =   48
      Top             =   7695
      Width           =   210
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "Apply"
      Height          =   360
      Left            =   3900
      TabIndex        =   29
      Top             =   8190
      Width           =   1245
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   360
      Left            =   1170
      TabIndex        =   27
      Top             =   8190
      Width           =   1245
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   360
      Left            =   2535
      TabIndex        =   28
      Top             =   8190
      Width           =   1245
   End
   Begin VB.ComboBox cboUser 
      Height          =   315
      Left            =   1260
      Style           =   2  'Dropdown List
      TabIndex        =   30
      Top             =   210
      Width           =   3090
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFFF&
      Height          =   5460
      Left            =   -15
      ScaleHeight     =   5400
      ScaleWidth      =   5175
      TabIndex        =   31
      Top             =   2025
      Width           =   5235
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   11
         Left            =   3420
         TabIndex        =   23
         Top             =   4645
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   11
         Left            =   4335
         TabIndex        =   24
         Top             =   4645
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   12
         Left            =   4335
         TabIndex        =   26
         Top             =   5055
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   12
         Left            =   3420
         TabIndex        =   25
         Top             =   5055
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   9
         Left            =   3420
         TabIndex        =   19
         Top             =   3825
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   9
         Left            =   4335
         TabIndex        =   20
         Top             =   3825
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   10
         Left            =   4335
         TabIndex        =   22
         Top             =   4235
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   225
         Index           =   10
         Left            =   3420
         TabIndex        =   21
         Top             =   4235
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   6
         Left            =   3420
         TabIndex        =   13
         Top             =   2595
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   8
         Left            =   3420
         TabIndex        =   17
         Top             =   3415
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   6
         Left            =   4335
         TabIndex        =   14
         Top             =   2595
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   7
         Left            =   4335
         TabIndex        =   16
         Top             =   3005
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   8
         Left            =   4335
         TabIndex        =   18
         Top             =   3415
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   7
         Left            =   3420
         TabIndex        =   15
         Top             =   3005
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   3
         Left            =   3420
         TabIndex        =   7
         Top             =   1365
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   5
         Left            =   3420
         TabIndex        =   11
         Top             =   2185
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   3
         Left            =   4335
         TabIndex        =   8
         Top             =   1365
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   4
         Left            =   4335
         TabIndex        =   10
         Top             =   1775
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   5
         Left            =   4335
         TabIndex        =   12
         Top             =   2185
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   4
         Left            =   3420
         TabIndex        =   9
         Top             =   1775
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   1
         Left            =   3420
         TabIndex        =   3
         Top             =   545
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   2
         Left            =   4335
         TabIndex        =   6
         Top             =   955
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   1
         Left            =   4335
         TabIndex        =   4
         Top             =   545
         Width           =   300
      End
      Begin VB.CheckBox chkWrite 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   0
         Left            =   4335
         TabIndex        =   2
         Top             =   135
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   2
         Left            =   3420
         TabIndex        =   5
         Top             =   955
         Width           =   300
      End
      Begin VB.CheckBox chkRead 
         BackColor       =   &H00FFFFFF&
         Height          =   225
         Index           =   0
         Left            =   3420
         TabIndex        =   1
         Top             =   135
         Width           =   300
      End
      Begin VB.Label Label17 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Bit Data"
         Height          =   270
         Left            =   510
         TabIndex        =   47
         Top             =   120
         Width           =   2265
      End
      Begin VB.Label Label16 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Wireline Logging"
         Height          =   270
         Left            =   510
         TabIndex        =   46
         Top             =   4685
         Width           =   2265
      End
      Begin VB.Label Label15 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Well Maintenance"
         Height          =   270
         Left            =   510
         TabIndex        =   45
         Top             =   4270
         Width           =   2265
      End
      Begin VB.Label Label14 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Surveys"
         Height          =   270
         Left            =   510
         TabIndex        =   44
         Top             =   3855
         Width           =   2265
      End
      Begin VB.Label Label13 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Rotary SWC"
         Height          =   270
         Left            =   510
         TabIndex        =   43
         Top             =   3440
         Width           =   2265
      End
      Begin VB.Label Label12 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Percussion SWC"
         Height          =   270
         Left            =   510
         TabIndex        =   42
         Top             =   3025
         Width           =   2265
      End
      Begin VB.Label Label11 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Morning Report"
         Height          =   270
         Left            =   510
         TabIndex        =   41
         Top             =   2610
         Width           =   2265
      End
      Begin VB.Label Label10 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Logging While Drilling"
         Height          =   270
         Left            =   510
         TabIndex        =   40
         Top             =   2195
         Width           =   2265
      End
      Begin VB.Label Label9 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Lessons Learned"
         Height          =   270
         Left            =   510
         TabIndex        =   39
         Top             =   1780
         Width           =   2265
      End
      Begin VB.Label Label8 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Discussions"
         Height          =   270
         Left            =   510
         TabIndex        =   38
         Top             =   1365
         Width           =   2265
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   12
         Left            =   60
         Stretch         =   -1  'True
         Top             =   5055
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   11
         Left            =   60
         Stretch         =   -1  'True
         Top             =   4637
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   10
         Left            =   60
         Stretch         =   -1  'True
         Top             =   4225
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   9
         Left            =   60
         Stretch         =   -1  'True
         Top             =   3813
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   8
         Left            =   60
         Stretch         =   -1  'True
         Top             =   3401
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   7
         Left            =   60
         Stretch         =   -1  'True
         Top             =   2989
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   6
         Left            =   60
         Stretch         =   -1  'True
         Top             =   2577
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   5
         Left            =   60
         Stretch         =   -1  'True
         Top             =   2165
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   4
         Left            =   60
         Stretch         =   -1  'True
         Top             =   1753
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   3
         Left            =   60
         Stretch         =   -1  'True
         Top             =   1341
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   2
         Left            =   60
         Stretch         =   -1  'True
         Top             =   929
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   1
         Left            =   60
         Stretch         =   -1  'True
         Top             =   517
         Width           =   315
      End
      Begin VB.Image imgBCase 
         Height          =   285
         Index           =   0
         Left            =   60
         Picture         =   "frmModuleSecurity.frx":000C
         Stretch         =   -1  'True
         Top             =   105
         Width           =   315
      End
      Begin VB.Label Label7 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Cuttings"
         Height          =   270
         Left            =   510
         TabIndex        =   37
         Top             =   950
         Width           =   2265
      End
      Begin VB.Label Label6 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Coring"
         Height          =   270
         Left            =   510
         TabIndex        =   36
         Top             =   535
         Width           =   2265
      End
      Begin VB.Line Line3 
         BorderColor     =   &H8000000C&
         X1              =   2910
         X2              =   2910
         Y1              =   0
         Y2              =   5400
      End
      Begin VB.Label Label2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Wireline Pressures"
         Height          =   270
         Left            =   510
         TabIndex        =   32
         Top             =   5100
         Width           =   2265
      End
   End
   Begin VB.Label lblWell 
      BorderStyle     =   1  'Fixed Single
      Height          =   360
      Left            =   1245
      TabIndex        =   52
      Top             =   750
      Width           =   3090
   End
   Begin VB.Label Label19 
      Alignment       =   1  'Right Justify
      Caption         =   "Selected Well:"
      Height          =   285
      Left            =   60
      TabIndex        =   51
      Top             =   840
      Width           =   1050
   End
   Begin VB.Label lblSelectAll 
      Alignment       =   1  'Right Justify
      Caption         =   "Select/Deselect All:"
      Height          =   225
      Left            =   1515
      TabIndex        =   50
      Top             =   7695
      Width           =   1680
   End
   Begin VB.Line Line4 
      BorderColor     =   &H80000000&
      X1              =   0
      X2              =   5235
      Y1              =   6870
      Y2              =   6870
   End
   Begin VB.Label Label5 
      Caption         =   "Write"
      Height          =   255
      Left            =   4305
      TabIndex        =   35
      Top             =   1740
      Width           =   1155
   End
   Begin VB.Label Label4 
      Caption         =   "Read"
      Height          =   270
      Left            =   3405
      TabIndex        =   34
      Top             =   1740
      Width           =   675
   End
   Begin VB.Label Label3 
      Caption         =   "Module"
      Height          =   225
      Left            =   105
      TabIndex        =   33
      Top             =   1740
      Width           =   1785
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00C0C0C0&
      X1              =   330
      X2              =   4860
      Y1              =   1440
      Y2              =   1440
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      X1              =   330
      X2              =   4860
      Y1              =   1425
      Y2              =   1425
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   4500
      Picture         =   "frmModuleSecurity.frx":0CD6
      Top             =   105
      Width           =   480
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "User:"
      Height          =   285
      Left            =   345
      TabIndex        =   0
      Top             =   240
      Width           =   765
   End
End
Attribute VB_Name = "frmModuleSecurity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ##MODULE_SUMMARY This form is for setting module level security for an individual user.
' ##MODULE_EXAMPLEINTRO None
' ##MODULE_REMARKS The modules are hard-coded onto the form and not dynamically listed.
' ##MODULE_REMARKS The main interface is stored in Picture1 which is used not for storing a
' ##MODULE_REMARKS picture but rather as a container of other controls. It is the VB6 equivalent
' ##MODULE_REMARKS of a .NET panel control (if a poor man's version).

Option Explicit

' ## Public declarations
Public mstrDatabaseConnection As String
Public mstrCurrentWell As String               ' ## The currently selected well (in R-WEB)
Public mstrCurrentWellID As String             ' ## The currently selected well ID (in R-WEB)

' ## Declare a variable for holding the currently selected user name
Private mstrCurrentUser As String
Private mstrLoggedInUserID As String
Private mblnChanged As Boolean
Private colUserIDs As New Collection
Private colUserType As New Collection
Private colModuleIDs As New Collection
Private mblnIgnoreCheckBoxEvent As Boolean
Private mstrWellID As String

' ## Declare our dynamically created controls
Private WithEvents lblModules As Label
Attribute lblModules.VB_VarHelpID = -1

' ## Set a constant for the number of our hard coded modules
Const NUM_OF_MODULES = 13

' ## SPECIAL CONDITION for Well Maintenance to always be Read Access
Const cWELLMAINT As Integer = 10




' ##SUMMARY Handles the event of clicking on a browse (for a well) button.
' ##RETURNS Nothing
' ##REMARKS The code actually loads another form for the user to select a well from.
' ##REMARKS It checks global variables in modMain for success and well details.
' ##EXAMPLEINTRO None
' ##PARAM Index The index of the button clicked on. Supplied by operating system.
Private Sub btnBrowse_Click()
Dim strSelectedWell As String
    ' ## Display the list of wells to choose from
    Load frmSelectWell
    frmSelectWell.mstrDatabaseConnection = Me.mstrDatabaseConnection
    frmSelectWell.Show vbModal, Me
    
    ' ## Check if a selection was made
    If modMain.blnSelectedWellSuccess Then
        ' ## Assign the WELL values
        mstrWellID = modMain.strSelectedWellID
        strSelectedWell = modMain.strSelectedWell
        lblWell.Caption = strSelectedWell
        
        ' ## Enable the checkboxes and buttons
        SetControlEnable True
        
        ' ## Get the security settings for this user
        DisplaySecuritySettings
    End If
End Sub


' ##SUMMARY This is called whenever a new user is selected from the dropdown box.
' ##RETURNS Nothing
' ##REMARKS Will check for changes before loading in the new user information.
Private Sub cboUser_Click()
Dim mbrResult As VbMsgBoxResult

    ' ## Detect if settings have changed and prevent user from losing them inadvertantly.
    ' ## Also make sure that changes are enabled.
    If mblnChanged And Picture1.Enabled Then
        ' ## Ask user about saving.
        mbrResult = MsgBox("Save changes to user " & mstrCurrentUser & "?", vbQuestion + vbYesNo, "Save")
        
        ' ## Check the user response.
        If mbrResult = vbYes Then ApplySecuritySettings
    End If
    
    ' ## Restore default settings and set user name
    mblnChanged = False
    cmdApply.Enabled = False
    If cboUser <> "" Then SetCurrentUser cboUser
    
    ' ## Get the security settings for this user
    DisplaySecuritySettings
    
End Sub


' ##SUMMARY This subroutine will display the current module security settings for the user.
' ##RETURNS Nothing
' ##REMARKS The first thing is to filter the results from the database so as to only get
' ##REMARKS relevant security records for this user and now associated with a particular well.
Private Sub DisplaySecuritySettings()
Dim strReadStatus As String
Dim strWriteStatus As String
Dim strUserID As String
Dim objEncrypt As New clsEncryption

    ' ## Check that a well and well ID are present else exit.
    ' ## Note that we don't display a message at this point because it may be shown
    ' ## at strange times. Simply exiting the subroutine quietly is best.
    If mstrWellID = "" And Me.lblWell.Caption = "" Then Exit Sub
    
    ' ## Get selected user id
    strUserID = colUserIDs(mstrCurrentUser)
                    
    ' ## Open connection
    modMain.RWEB_Open
    
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = cnRweb
    cmd.CommandText = "Select * From tblSecurity_Module Where Sec_User = ? AND WellID = ? Order By ModuleID"
    cmd.CommandType = adCmdText
    cmd.Parameters.Append cmd.CreateParameter("sec_user", adGUID, adParamInput, , strUserID)
    cmd.Parameters.Append cmd.CreateParameter("WellID", adGUID, adParamInput, , mstrWellID)
    
    Dim rsSecurityModule As ADODB.Recordset
    Set rsSecurityModule = New ADODB.Recordset
    Set rsSecurityModule = cmd.Execute
    
    If rsSecurityModule.BOF And rsSecurityModule.EOF Then
        ' ## Empty recordset returned. No results for this user/well combination.
        AddSecurityModuleForUser strUserID
    Else
        'display it on user interface
        Do While Not rsSecurityModule.EOF
            
            strReadStatus = objEncrypt.DecryptBit(rsSecurityModule.Fields("ModuleUserID"), "READ", rsSecurityModule.Fields("ModuleRead"))
            strWriteStatus = objEncrypt.DecryptBit(rsSecurityModule.Fields("ModuleUserID"), "WRITE", rsSecurityModule.Fields("ModuleWrite"))
            
            Select Case rsSecurityModule.Fields("ModuleID").Value
                Case "{B449E3C8-4E1D-4491-BEAB-39D5363A0483}" 'Bit Data
                    SetCheckBoxStatus chkRead(0), chkWrite(0), strReadStatus, strWriteStatus
                Case "{F6B40F94-49AB-4734-92AE-5EBCC1CF522A}" 'Coring
                    SetCheckBoxStatus chkRead(1), chkWrite(1), strReadStatus, strWriteStatus
                Case "{E222F086-87F1-45E7-9386-71E7B62E95BB}" 'Cuttings
                    SetCheckBoxStatus chkRead(2), chkWrite(2), strReadStatus, strWriteStatus
                Case "{B3366174-C58D-4EA0-AC86-829802D1F159}" 'Discussions
                    SetCheckBoxStatus chkRead(3), chkWrite(3), strReadStatus, strWriteStatus
                Case "{32F3ABAA-F281-4C76-B568-A2A8B03334C6}" 'Lessons Learned
                    SetCheckBoxStatus chkRead(4), chkWrite(4), strReadStatus, strWriteStatus
                Case "{61C9FF57-E045-4B07-BEEC-5F568312B031}" 'Logging While Drilling
                    SetCheckBoxStatus chkRead(5), chkWrite(5), strReadStatus, strWriteStatus
                Case "{90DBA7E0-173E-4FDF-8C8F-C9574EB7CCFC}" 'Morning Report
                    SetCheckBoxStatus chkRead(6), chkWrite(6), strReadStatus, strWriteStatus
                Case "{B2C14E76-486A-47BD-A5D7-40961A551D1C}" 'Percussion SWC
                    SetCheckBoxStatus chkRead(7), chkWrite(7), strReadStatus, strWriteStatus
                Case "{D872A5A8-63B1-4E18-BE86-DEE1264DD240}" 'Rotary SWC
                    SetCheckBoxStatus chkRead(8), chkWrite(8), strReadStatus, strWriteStatus
                Case "{1DD77954-DC15-4BB7-9F97-87C1A396B851}" 'Surveys
                    SetCheckBoxStatus chkRead(9), chkWrite(9), strReadStatus, strWriteStatus
                Case "{ABBD76CD-A0A6-43E9-BD0D-F9B0FF538AA6}" 'Well Maintenance *** SPECIAL CASE ***
                    SetCheckBoxStatus chkRead(10), chkWrite(10), "1", strWriteStatus
                Case "{77D23478-8003-4606-A993-E0CDA8AA0DAB}" 'Wireline Logging
                    SetCheckBoxStatus chkRead(11), chkWrite(11), strReadStatus, strWriteStatus
                Case "{E36D6E75-46E1-4615-8724-C90D25989B96}"  'Wireline Pressures
                    SetCheckBoxStatus chkRead(12), chkWrite(12), strReadStatus, strWriteStatus
                
            End Select
            rsSecurityModule.MoveNext
        Loop
            
        ' ## Clean up
        rsSecurityModule.Close
        Set rsSecurityModule = Nothing
        modMain.RWEB_Close
    End If
    
    
            
End Sub

Private Sub SetCheckBoxStatus(ByRef CheckBox1 As CheckBox, ByRef CheckBox2 As CheckBox, ByVal strReadStatus As String, ByVal strWriteStatus As String)

    mblnIgnoreCheckBoxEvent = True
    If strReadStatus <> "1" Then strReadStatus = "0"
    If strWriteStatus <> "1" Then strWriteStatus = "0"
    CheckBox1.Value = IIf(CInt(strReadStatus), vbChecked, vbUnchecked)
    CheckBox2.Value = IIf(CInt(strWriteStatus), vbChecked, vbUnchecked)

    mblnIgnoreCheckBoxEvent = False
End Sub


Private Sub chkRead_Click(Index As Integer)
    If mblnIgnoreCheckBoxEvent Then Exit Sub
    
    If Index = cWELLMAINT Then
        MsgBox "Well Maintenance must always be at least read access.", vbInformation
    Else
        If chkRead(Index).Value = vbUnchecked Then chkWrite(Index).Value = vbUnchecked
        mblnChanged = True
        cmdApply.Enabled = True
    End If
End Sub


' ##SUMMARY Checks or unchecks all the Read permission checkboxes.
' ##RETURNS Nothing
' ##REMARKS Avoid changing the well maintenance as this must always be read.
Private Sub chkReadSelectAll_Click()
Dim intCount As Integer

    ' ## Loop through all of the Read permission checkboxes.
    For intCount = chkRead.LBound To chkRead.UBound
        ' ## Avoid changing the well maintenance as this must always be read.
        If Not intCount = cWELLMAINT Then
            ' ## Set the checkbox value
            chkRead(intCount).Value = chkReadSelectAll.Value
        End If
    Next
End Sub


' ##SUMMARY Checks or unchecks all the Write permission checkboxes.
' ##RETURNS Nothing
' ##REMARKS Only allow all the write checkboxes to be ticked when the user is not
' ##REMARKS Admin or General. If the user is deselecting all the Write checkboxes
' ##REMARKS then it doesn't matter what user type the account is.
Private Sub chkWriteSelectAll_Click()
Dim strUserType As String
Dim intCount As Integer

    ' ## Make sure the user is allowed to write
    strUserType = colUserType(mstrCurrentUser)
    If (strUserType = "ADMIN" Or strUserType = "GENERAL") And chkWriteSelectAll.Value = vbChecked Then
        ' ## Give the user feedback
        If strUserType = "ADMIN" Then strUserType = "Administrator"
        If strUserType = "GENERAL" Then strUserType = "General User"
        MsgBox "Users of type " & strUserType & " should not have write access to the data.", vbInformation, "User Type is Read Only"
    Else
        ' ## Loop through all of the Write permission checkboxes.
        For intCount = chkWrite.LBound To chkWrite.UBound
            ' ## Set the checkbox value
            chkWrite(intCount).Value = chkWriteSelectAll.Value
        Next
    End If
End Sub


Private Sub chkWrite_Click(Index As Integer)
Dim strUserType As String
Dim intCount As Integer
Static blnSilentMessage As Boolean
    If mblnIgnoreCheckBoxEvent Then Exit Sub
    ' ## Make sure the user is allowed to write
    strUserType = colUserType(mstrCurrentUser)
    If (strUserType = "ADMIN" Or strUserType = "GENERAL") And Not blnSilentMessage Then
        ' ## Give the user feedback
        If strUserType = "ADMIN" Then strUserType = "Administrator"
        If strUserType = "GENERAL" Then strUserType = "General User"
        MsgBox "Users of type " & strUserType & " should not have write access to the data.", vbInformation, "User Type is Read Only"
        
        ' ## Make sure all write checkboxes are unchecked for this user type
        blnSilentMessage = True
        For intCount = 0 To chkWrite.Count - 1
            chkWrite(intCount).Value = vbUnchecked
        Next
        blnSilentMessage = False
        Exit Sub
    End If
    
    ' ## User account type has access to write
    If chkWrite(Index).Value = vbChecked Then chkRead(Index).Value = vbChecked
    mblnChanged = True
    cmdApply.Enabled = True
End Sub



Private Sub cmdApply_Click()
    ApplySecuritySettings
    mblnChanged = False
    cmdApply.Enabled = False
End Sub

Private Sub cmdCancel_Click()
    mblnChanged = False
    Unload Me
End Sub

Private Sub cmdOK_Click()
    ApplySecuritySettings
    mblnChanged = False
    cmdApply.Enabled = False
    Unload Me
End Sub

Private Sub Form_Click()
    If Picture1.Enabled = False And mstrWellID = "" Then
        MsgBox "Please select a well first.", vbInformation, "Select a Well"
    End If
End Sub



' ##SUMMARY Initializes settings when the form loads
' ##RETURNS Nothing
' ##REMARKS None
Private Sub Form_Load()
Dim intCount As Integer
    ' ## Set the icon (doesn't use bitmap data until runtime making dll size smaller)
    Me.Icon = frmWellSecurity.Icon
    
    ' ## Set the positioning of the divider lines
    Me.Line1.X1 = Me.Left
    Me.Line1.X2 = Me.Width
    Me.Line2.X1 = Me.Left
    Me.Line2.X2 = Me.Width
    
    ' ## Assign the well if any
    If Me.mstrCurrentWell <> "" And Me.mstrCurrentWellID <> "" Then
        Me.lblWell.Caption = Me.mstrCurrentWell
        mstrWellID = Me.mstrCurrentWellID
        SetControlEnable True
    Else
        ' ## Disable most of the controls
        SetControlEnable False
        DoEvents
        
        ' ## Set a timer to load the select well form after this Form_Load event has completed
        Timer1.Interval = 1000
        Timer1.Enabled = True
    End If
    
    ' ## Clear all collections first
    ClearModuleIDs
    ClearUserIDs
    ClearUserType
    
    ' ## Get the user data
    GetUsers
    GetModules
    SetModuleIcons
    
    ' ## Make sure that a security module entry exists for all users
    For intCount = 1 To colUserIDs.Count
        AddSecurityModuleForUser colUserIDs(intCount)
    Next
        
    ' ## Set the defaults
    mblnChanged = False
    cmdApply.Enabled = False
End Sub

Private Sub SetModuleIcons()
Dim intCount As Integer
    For intCount = 1 To 12
        imgBCase(intCount).Picture = imgBCase(0).Picture
    Next
End Sub

Public Sub SetCurrentUser(ByVal strUser As String)
    mstrCurrentUser = strUser
End Sub

Public Sub SetLoggedInUserID(ByVal strUserID As String)
    mstrLoggedInUserID = strUserID
End Sub

Private Sub GetUsers()
Dim strName As String
Dim strSQL As String
Dim objRS As ADODB.Recordset
Dim blnUserMatch As Boolean
Dim intCount As Integer

    ' ## Clear Recordset if it is already set
    Set objRS = Nothing
    
    
    strSQL = "SELECT sec_UserName, Sec_User, Sec_Type FROM tblSecurity_User ORDER BY sec_UserName"
    
    modMain.RWEB_Open
    Set objRS = Nothing
    Set objRS = New ADODB.Recordset
    objRS.CursorLocation = adUseClient
    objRS.Open strSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set objRS.ActiveConnection = Nothing
    modMain.RWEB_Close
    
    ' ## Clear the user ID collection
    ClearUserIDs
    
    ' ## Flag that no match for the current user has been made
    blnUserMatch = False
    
    objRS.MoveFirst
    For intCount = 1 To objRS.RecordCount
        ' ## Get the user name and add it to the combo box
        strName = CStr(objRS.Fields.Item(0).Value)
        cboUser.AddItem strName
        
        ' ## Get the user ID and add it to the collection
        colUserIDs.Add objRS.Fields.Item(1).Value, strName
        
        ' ## Get the user's account type and add it to the collection
        colUserType.Add objRS.Fields.Item(2).Value, strName
                
        ' ## Set a default user
        If strName = mstrCurrentUser Then
            cboUser.Text = strName
            blnUserMatch = True
        End If
                
        ' ## Go to the next record
        objRS.MoveNext
    Next
    
    ' ## If no match for current user then set to the first user (and get settings)
    If Not blnUserMatch Then cboUser.Text = cboUser.List(0)
    
    ' ## Cleanup
    objRS.Close
End Sub


Private Sub GetModules()
Dim strName As String
Dim strSQL As String
Dim objRS As ADODB.Recordset
Dim intCount As Integer

    ' ## Clear Recordset if it is already set
    Set objRS = Nothing
    
    ' ## Note that the alphabetical ordering is used and is IMPORTANT!
    strSQL = "SELECT ModuleID, ModuleName FROM LU_MODULE_NAME ORDER BY ModuleName"
    
    modMain.RWEB_Open
    Set objRS = Nothing
    Set objRS = New ADODB.Recordset
    objRS.CursorLocation = adUseClient
    objRS.Open strSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set objRS.ActiveConnection = Nothing
    modMain.RWEB_Close
    
    ' ## Clear the module ID collection
    ClearModuleIDs
    
    objRS.MoveFirst
    For intCount = 1 To objRS.RecordCount
        ' ## Get the module ID and add it to the collection using its name in uppercase as the key
        colModuleIDs.Add objRS.Fields.Item("ModuleID").Value, UCase(objRS.Fields.Item("ModuleName").Value)
                
        ' ## Started working on dynamically adding the modules
        'AddAModuleDynamically objRS.Fields.Item("ModuleID").Value, objRS.Fields.Item("ModuleName").Value, intCount
        
        ' ## Go to the next record
        objRS.MoveNext
    Next
    objRS.Close
End Sub



' ##SUMMARY AddAModuleDynamically
' ##RETURNS Nothing
' ##REMARKS Commented out until we decide to do dynamic loading of modules.
Private Sub AddAModuleDynamically(ByVal strModuleID As String, ByVal strModuleName As String, ByVal intPos As Integer)
'    Set lblObj = Picture1.Container.Controls.Add("VB.Label", "lblModule" & intPos)
'    With lblObj
'        .Visible = True
'        .Caption = strModuleName
'        .Top = 300 + (400 * intPos)
'        .Left = 320
'        .Width = 2175
'        .ZOrder (0)
'    End With
    
    
End Sub






Private Sub ClearModuleIDs()
Dim intCount As Integer
    For intCount = colModuleIDs.Count To 1 Step -1
        colModuleIDs.Remove intCount
    Next
End Sub


Private Sub ClearUserIDs()
Dim intCount As Integer
    For intCount = colUserIDs.Count To 1 Step -1
        colUserIDs.Remove intCount
    Next
End Sub


Private Sub ClearUserType()
Dim intCount As Integer
    For intCount = colUserType.Count To 1 Step -1
        colUserType.Remove intCount
    Next
End Sub


Private Sub ApplySecuritySettings()
Dim strUserID As String
Dim strUserName As String
Dim strModuleID As String
Dim strSQL As String
Dim strRead As String
Dim strWrite As String
Dim strModuleUserGUID As String
Dim lngRowsChanged As Long, intCount As Integer
Dim objEncrypt As New clsEncryption

    ' ## Get the user name and ID
    strUserName = mstrCurrentUser
    strUserID = colUserIDs.Item(strUserName)
    
    ' ## Check that the database connection is open
    modMain.RWEB_Open
    
    ' ## Loop through all of the modules
    For intCount = 0 To NUM_OF_MODULES - 1
        ' ## Get the module ID
        strModuleID = colModuleIDs.Item(intCount + 1)
        
        ' ## Get module settings
'        strRead = "0"
'        strWrite = "0"
'        If chkRead(intCount).Value = vbChecked Then strRead = "1"
'        If chkWrite(intCount).Value = vbChecked Then strWrite = "1"
        strModuleUserGUID = GetModuleUserWellID(strModuleID, strUserID, mstrWellID)
        If chkRead(intCount).Value = vbChecked Then
            strRead = objEncrypt.EncryptBit(strModuleUserGUID, 1, "READ")
        Else
            strRead = objEncrypt.EncryptBit(strModuleUserGUID, 0, "READ")
        End If
        
        If chkWrite(intCount).Value = vbChecked Then
            strWrite = objEncrypt.EncryptBit(strModuleUserGUID, 1, "WRITE")
        Else
            strWrite = objEncrypt.EncryptBit(strModuleUserGUID, 0, "WRITE")
        End If
        

        
        ' ## Create the SQL UPDATE statement
        strSQL = "UPDATE tblSecurity_Module SET "
        strSQL = strSQL & "ModuleRead = '" & strRead & "', "
        strSQL = strSQL & "ModuleWrite = '" & strWrite & "' "
        strSQL = strSQL & " WHERE Sec_User = '" & strUserID & "' "
        strSQL = strSQL & " AND WellID = '" & mstrWellID & "' "
        strSQL = strSQL & " AND ModuleID = '" & strModuleID & "' "
        
        ' ## Enter the changes in the database
        cnRweb.Execute strSQL
        Debug.Print strSQL
    Next
    
    ' ## Close the database connection
    modMain.RWEB_Close
End Sub



' ## Add a default entry for each module for the indicated user
Private Sub AddSecurityModuleForUser(ByVal strUserID As String)
Dim strModuleID As String
Dim strModuleName As String
Dim strSQL As String
Dim strRead As String
Dim strWrite As String
Dim strBuffer As String
Dim intCount As Integer
Dim colUserMods As New Collection

    ' ## Possibly need to check if mstrWellID is empty string and exit sub
    
    ' ## Get a list of all existing module entries for this user (AND this well)
    GetExistingSecurityModules strUserID, colUserMods, mstrWellID
    
    ' ## Check that the database connection is open
    modMain.RWEB_Open
    
    ' ## Loop through all of the modules
    For intCount = 0 To NUM_OF_MODULES - 1
        ' ## Get module settings
        strRead = "0"
        strWrite = "0"
        If chkRead(0).Value = vbChecked Then strRead = "1"
        If chkWrite(0).Value = vbChecked Then strRead = "1"
        
        ' ## Get the module ID
        strModuleID = colModuleIDs.Item(intCount + 1)
        
        ' ## Make sure that an entry does not already exist
        On Error Resume Next
        strBuffer = colUserMods.Item(strModuleID)
        If Not strBuffer = strModuleID Then
        
            ' ## Create the SQL UPDATE statement
            strSQL = "INSERT INTO tblSecurity_Module VALUES ("
            strSQL = strSQL & "NEWID(), "                       ' ## ModuleUserID
            strSQL = strSQL & "'" & strUserID & "', "           ' ## Sec_User
            strSQL = strSQL & "'" & strModuleID & "', "         ' ## ModuleID
            strSQL = strSQL & "'" & mstrWellID & "', "          ' ## WellID
            strSQL = strSQL & "'0', "                           ' ## ModuleRead
            strSQL = strSQL & "'0', "                           ' ## ModuleWrite
            strSQL = strSQL & "GetDate(), "                     ' ## DateCreated
            strSQL = strSQL & "GetDate(), "                     ' ## DateModified
            strSQL = strSQL & "'" & mstrLoggedInUserID & "', "  ' ## ModifiedBy
            strSQL = strSQL & "'" & mstrLoggedInUserID & "')"   ' ## CreatedBy
            
            ' ## Enter the row in the database
            On Error Resume Next
            cnRweb.Execute strSQL
        End If
    Next
    
    ' ## Close the database connection
    modMain.RWEB_Close
End Sub


Private Sub GetExistingSecurityModules(ByVal strUserID As String, ByRef colUM As Collection, ByVal strWellID As String)
Dim strSQL As String
Dim objRS As ADODB.Recordset
    
    ' ## If no wellID is passed then exit sub (empty collection of matching records)
    If strWellID = "" Then Exit Sub
    
    ' ## Create the SQL query
    strSQL = "SELECT * FROM tblSecurity_Module WHERE Sec_User = '" & strUserID & "' AND WellID = '" & strWellID & "'"
    
    modMain.RWEB_Open
    ' ## Create a new instance of Recordset
    Set objRS = New ADODB.Recordset
    objRS.CursorLocation = adUseClient
    objRS.Open strSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set objRS.ActiveConnection = Nothing
    modMain.RWEB_Close
    
    ' ## Check the result
    While Not objRS.EOF
        colUM.Add CStr(objRS.Fields("ModuleID")), CStr(objRS.Fields("ModuleID"))
        objRS.MoveNext
    Wend
       
    ' ## Cleanup
    objRS.Close

End Sub


'As this is a nested function we do not explicitly open or close the connection to the database
Private Function GetModuleUserWellID(ByVal strModuleGUID As String, ByVal strUserGUID As String, ByVal strWellGUID As String) As String
Dim strSQL As String
Dim objRS As ADODB.Recordset
Dim strResult As String
       
    ' ## Create the SQL query
    strSQL = "SELECT ModuleUserID FROM tblSecurity_Module WHERE " & _
    "ModuleID = '" & strModuleGUID & "' AND " & _
    "WellID = '" & strWellGUID & "' AND " & _
    "Sec_User = '" & strUserGUID & "'"
    
    ' ## Create a new instance of Recordset
    Set objRS = New ADODB.Recordset
    objRS.CursorLocation = adUseClient
    objRS.Open strSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set objRS.ActiveConnection = Nothing

    ' ## Check the result
    If objRS.RecordCount > 0 Then
        strResult = objRS.Fields.Item(0).Value
    Else
        strResult = ""
    End If
       
    ' ## Cleanup
    objRS.Close

    ' ## Return the result
    GetModuleUserWellID = strResult
End Function


' ##SUMMARY Set many of the controls to be enabled or disabled.
' ##RETURNS Nothing
' ##REMARKS Designed to be used when there is no well selected. This subroutine provides a
' ##REMARKS central point of reference for easily enabling (or disabling) multiple controls
' ##REMARKS with a single call.
' ##REMARKS As the Apply button is supposed to be enabled only when settings have been changed
' ##REMARKS it should only be disabled in this function but not enabled.
Private Sub SetControlEnable(ByVal blnEnable As Boolean)
    ' ## Set the Enabled value for the controls
    Me.cmdOK.Enabled = blnEnable
    Me.lblSelectAll.Enabled = blnEnable
    Me.chkReadSelectAll.Enabled = blnEnable
    Me.chkWriteSelectAll.Enabled = blnEnable
    Me.Picture1.Enabled = blnEnable
    
    ' ## Special condition for Apply button.
    If blnEnable = False Then Me.cmdApply.Enabled = False
End Sub


Private Sub Timer1_Timer()
    ' ## Don't continue firing this event
    Timer1.Enabled = False
    
    ' ## Set the checkboxes to mostly be unchecked
    chkReadSelectAll_Click
    chkWriteSelectAll_Click
    cmdApply.Enabled = False ' ## Specifically disable this button
        
    ' ## Prompt user to select a well
    btnBrowse_Click
End Sub
