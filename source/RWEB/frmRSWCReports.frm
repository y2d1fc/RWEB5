VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmRSWCReports 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-SWC Report Options"
   ClientHeight    =   2040
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3780
   ClipControls    =   0   'False
   Icon            =   "frmRSWCReports.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2040
   ScaleWidth      =   3780
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   2550
      TabIndex        =   5
      Top             =   1200
      Width           =   1095
   End
   Begin VB.CommandButton btnPreview 
      Caption         =   "Pre&view"
      Height          =   375
      Left            =   2550
      TabIndex        =   4
      Top             =   240
      Width           =   1095
   End
   Begin VB.Frame Frame5 
      Caption         =   "Selection"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2295
      Begin VB.OptionButton optSWC 
         Caption         =   "Rotary Descriptions"
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   2
         Top             =   840
         Width           =   2085
      End
      Begin VB.OptionButton optSWC 
         Caption         =   "Rotary Report"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   1725
      End
   End
   Begin MSComctlLib.ProgressBar prgBar 
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   1680
      Width           =   3525
      _ExtentX        =   6218
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
End
Attribute VB_Name = "frmRSWCReports"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Private Sub PrintRCoreReport(bPreview As Boolean)
End Sub


Private Sub PrintRCoreDescriptionsReport(bPreview As Boolean)
End Sub

Private Function SplitConnectionString(ByVal connectionString As String, ByVal Key As String) As String
    Dim keyLocation As Integer
    Dim valueLocation As Integer
    Dim semicolonLocation As Integer
    
    keyLocation = InStr(connectionString, Key)
    valueLocation = InStr(keyLocation, connectionString, "=") + 1
    semicolonLocation = InStr(valueLocation, connectionString, ";")
    SplitConnectionString = Mid(connectionString, valueLocation, semicolonLocation - valueLocation)
End Function

Private Sub btnPreview_Click()

On Error GoTo err_handler

   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   Dim lCurrentLoggingRun As String
   
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
         
   If optSWC(0).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""RunId=" & LCase(frmRSWCMain.lCurrentLoggingRun) & """ ""DefaultReport=Default_Rotary_Core_Summary_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=RotaryShots"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   ElseIf optSWC(1).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""RunId=" & LCase(frmRSWCMain.lCurrentLoggingRun) & """ ""DefaultReport=Default_Rotary_Core_Description_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=RotaryDescription"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   End If
   
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault

'Dim i As Integer
'Dim sMsg As String
'Dim rsCheckData As ADODB.Recordset
'Dim sSql As String
'Dim lCurrentLoggingRun As String
'Dim lCurrentLoggingSuite As String
'Dim sRepFile As String
'
'    On Error GoTo err_handler
'
'   'Define the currently selected logging suite and Run_Number.
'    If frmRSWCMain.rs_RSWCLoggingSuite.RecordCount > 0 Then
'      lCurrentLoggingSuite = frmRSWCMain.lCurrentLoggingSuite
'      lCurrentLoggingRun = frmRSWCMain.lCurrentLoggingRun
'    Else
'      i = MsgBox("No Records to preview!", vbExclamation + vbOKOnly, "Print Preview")
'      Exit Sub
'    End If
'
'
'   'check if any core samples exist
'    sSql = "SELECT COUNT(coreno) AS CountOfCore From tblMcores WHERE (WRAUto = " _
'      & SqlChar(lCurrentLoggingRun) & ")"
'    Set rsCheckData = New ADODB.Recordset
'    rsCheckData.CursorLocation = adUseClient
'    RWEB_Open
'    rsCheckData.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'    rsCheckData.ActiveConnection = Nothing
'    RWEB_Close
'
'    If rsCheckData!CountOfCore = 0 Then
'        i = MsgBox("No Rotary Core Data to Preview." & vbCrLf _
'           & "Enter SWC data first.", vbOKOnly + vbExclamation, "No Rotary Cores")
'        prgBar.Visible = False
'    ElseIf optSWC(0).value = True Then
'
'        'Check if report exists
'        '=======================
'        sRepFile = "RSWCData.rpt"
'        If Not FileExist(sDBPath & sRepFile) Then
'            MsgBox "Couldn't find " & sRepFile & ".  Reinstall this application", _
'                vbOKOnly + vbExclamation, "Missing Distribution File"
'            Exit Sub
'        End If
'
'        prgBar.Visible = True
'        prgBar.value = 10
'        ShowStatus ("Loading Rotary Sidewall Core Report...")
'        Screen.MousePointer = vbHourglass
'        sSql = ""
'        sSql = "({Wireline_Header_Table.HoleID}=" & SqlReportChar(Current.Well.HoleID) & ") " _
'                & "AND ({Wireline_Run_Table.WHAuto}= " & SqlReportChar(lCurrentLoggingSuite) & ") " _
'                & "AND ({tblMCores.WRAuto} = " & SqlReportChar(lCurrentLoggingRun) & ") "
'        prgBar.value = 30
'        frmRSWCReports.Enabled = False
'        frmCRViewer.ReportName = "RSWCData.rpt"
'        frmCRViewer.RecordSelectionFormula = sSql
'        frmCRViewer.Caption = "Crystal Reports - Rotary Sidewall Core Data Report"
'        prgBar.value = 50
'        Load frmCRViewer
'        prgBar.value = 90
'        If frmCRViewer.Retval = ok Then
'            prgBar.value = 100
'            frmCRViewer.Show vbModal
'        End If
'        ShowStatus ("Ready")
'        Screen.MousePointer = vbDefault
'        Unload frmCRViewer
'        frmRSWCReports.Enabled = True
'        prgBar.Visible = False
'    ElseIf optSWC(1).value = True Then
'
'        'Check if report exists
'        '=======================
'        sRepFile = "RSWCDesc.rpt"
'        If Not FileExist(sDBPath & sRepFile) Then
'            MsgBox "Couldn't find " & sRepFile & ".  Reinstall this application", _
'                vbOKOnly + vbExclamation, "Missing Distribution File"
'            Exit Sub
'        End If
'
'        prgBar.Visible = True
'        prgBar.value = 10
'        ShowStatus ("Loading Rotary Sidewall Core Descriptions Report...")
'        Screen.MousePointer = vbHourglass
'        sSql = ""
'        sSql = "({Wireline_Header_Table.HoleID}=" & SqlReportChar(Current.Well.HoleID) & ") " _
'             & "AND ({Wireline_Run_Table.WHAuto}= " & SqlReportChar(lCurrentLoggingSuite) & ") " _
'             & "AND ({tblMCores.WRAuto} = " & SqlReportChar(lCurrentLoggingRun) & ") "
''        sSQL = "([Wireline_Header_Table.HoleID]=" & SqlChar(HoleId) & ") "
''        sSQL = sSQL & " AND ([Wireline_Run_Table.WHAuto]= " & SqlChar(lCurrentLoggingSuite) & ") "
''        sSQL = sSQL & " AND ([tblMCores.WRAuto] = " & SqlChar(lCurrentLoggingRun) & ") "
'        prgBar.value = 30
'        frmRSWCReports.Enabled = False
'        frmCRViewer.ReportName = "RSWCDesc.rpt"
'        frmCRViewer.RecordSelectionFormula = sSql
'        frmCRViewer.Caption = "Crystal Reports - Rotary Sidewall Core Data Report"
'        prgBar.value = 50
'        Load frmCRViewer
'        prgBar.value = 90
'        If frmCRViewer.Retval = ok Then
'            prgBar.value = 100
'            frmCRViewer.Show vbModal
'        End If
'        ShowStatus ("Ready")
'        Screen.MousePointer = vbDefault
'        Unload frmCRViewer
'        frmRSWCReports.Enabled = True
'        prgBar.Visible = False
'    End If
'
'    rsCheckData.Close
'    Set rsCheckData = Nothing
    
    
exit_sub:
   ReleaseObject frmCRViewer
   RWEB_Close
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnPreview_Click"
   Resume exit_sub
  
End Sub

Private Sub btnPrint_Click()
    Dim i As Integer
    Dim sMsg As String
    Dim rsCheckData As ADODB.Recordset
  ' Dim dbDummy As DAO.Database
    Dim sSql As String
    Dim lCurrentLoggingRun As String
    Dim lCurrentLoggingSuite As String
    
    On Error GoTo err_handler
    
   'Define the currently selected logging suite and Run_Number.
    If frmRSWCMain.rs_RSWCLoggingSuite.RecordCount > 0 Then
      lCurrentLoggingSuite = frmRSWCMain.lCurrentLoggingSuite
      lCurrentLoggingRun = frmRSWCMain.lCurrentLoggingRun
    Else
      i = MsgBox("No Records to print!", vbInformation + vbOKOnly, "Print")
      Exit Sub
    End If
    
    
   'check if any core samples exist
    sSql = "SELECT COUNT(coreno) AS CountOfCore From tblMcores WHERE (WRAUto = " _
      & SqlChar(lCurrentLoggingRun) & ")"
    Set rsCheckData = New ADODB.Recordset
    rsCheckData.CursorLocation = adUseClient
    RWEB_Open
    rsCheckData.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    rsCheckData.ActiveConnection = Nothing
    RWEB_Close

    If rsCheckData!CountOfCore = 0 Then
      i = MsgBox("No Rotary Core Data to Preview." & vbCrLf _
        & "Enter Rotary Core data first.", vbOKOnly + vbInformation, "No Rotary Cores")
      prgBar.Visible = False
    ElseIf optSWC(0).value = True Then
      prgBar.Visible = True
      prgBar.value = 10
      PrintRCoreReport (False)
    ElseIf optSWC(1).value = True Then
      prgBar.Visible = True
      prgBar.value = 10
      PrintRCoreDescriptionsReport (False)
    End If
   
    
    rsCheckData.Close
    Set rsCheckData = Nothing
    
  ' If optSWC(0).Value = True Then
  '     'Check to see if any SWC Shots exist
  '     sSQL = " SELECT [tblMCores].* FROM (Wireline_Header_Table INNER JOIN " _
  '                 & " Wireline_Run_Table ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto)" _
  '                 & " INNER JOIN [tblMCores] ON Wireline_Run_Table.WRAuto = [tblMCores].WRAuto " _
  '                 & " WHERE (((Wireline_Header_Table.[Well Sequence])= " & WellID & ")" _
  '                 & " AND ((Wireline_Run_Table.WHAuto)= " & lCurrentLoggingSuite & ")" _
  '                 & " AND (([tblMCores].WRAuto)= " & lCurrentLoggingRun & "))"
  '     Set dbDummy = Workspaces(0).OpenDatabase(sdbpathname)
  '     Set rsCheckData = dbDummy.OpenRecordset(sSQL)
  '     prgBar.Value = 10
  '     If rsCheckData.EOF Then
  '         i = MsgBox("No Rotary Core Data to Preview." & vbcrlf _
  '             & "Enter Rotary Core data first.", vbOKOnly + vbExclamation, "No Rotary Cores")
  '     Else
  '         PrintRCoreReport (False)
  '     End If
  '     Set rsCheckData = Nothing
  '     Exit Sub
  ' End If
    
 '  If optSWC(1).Value = True Then
 '      'Check to see if any SWC descriptions exist for this Run.
 '      sSQL = " SELECT [tblMCores].* FROM (Wireline_Header_Table INNER JOIN " _
 '                  & " Wireline_Run_Table ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto)" _
 '                  & " INNER JOIN [tblMCores] ON Wireline_Run_Table.WRAuto = [tblMCores].WRAuto " _
 '                  & " WHERE (((Wireline_Header_Table.[Well Sequence])= " & WellID & ")" _
 '                  & " AND ((Wireline_Run_Table.WHAuto)= " & lCurrentLoggingSuite & ")" _
 '                  & " AND (([tblMCores].WRAuto)= " & lCurrentLoggingRun & "))"
 '      Debug.Print sSQL
 '      Set dbDummy = Workspaces(0).OpenDatabase(sdbpathname)
 '      Set rsCheckData = dbDummy.OpenRecordset(sSQL)
 '      prgBar.Value = 10
 '
 '      If rsCheckData.EOF Then
 '          i = MsgBox("No Rotary Core Descriptions to Preview." & vbcrlf _
 '              & "Enter SWC data first.", vbOKOnly + vbExclamation, "No Rotary Core Descriptions")
 '      Else
 '          '.Enabled = False
 '          PrintRCoreDescriptionsReport (False)
 '      End If
 '
 '      Set rsCheckData = Nothing
 '      Exit Sub
 '  End If
    
    
exit_sub:
   RWEB_Close
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnPrint_Click"
   Resume exit_sub
  
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub Form_Load()
  
   FontFormControls Me
   
   prgBar.Visible = False
   prgBar.Max = 100
   
   btnPreview.Enabled = True
   'btnPrint.Enabled = True
   
   optSWC(1).value = True
   optSWC(0).value = False
   'xCentre Me
End Sub

Private Sub optSWC_Click(index As Integer)
  prgBar.Visible = False
End Sub


