VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmWLPressureReports 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Wireline Pressure - Reports"
   ClientHeight    =   2655
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4185
   ClipControls    =   0   'False
   Icon            =   "WLPressureReports.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2655
   ScaleWidth      =   4185
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.OptionButton optReports 
      Caption         =   "Sampling Report Detailed"
      Height          =   375
      Index           =   1
      Left            =   300
      TabIndex        =   6
      Top             =   1440
      Width           =   2415
   End
   Begin VB.OptionButton optReports 
      Caption         =   "Pressure Report (Data Only)"
      Height          =   375
      Index           =   0
      Left            =   300
      TabIndex        =   5
      Top             =   480
      Value           =   -1  'True
      Width           =   2415
   End
   Begin VB.OptionButton optReports 
      Caption         =   "Sampling Report Summary"
      Height          =   375
      Index           =   2
      Left            =   300
      TabIndex        =   4
      Top             =   930
      Width           =   2415
   End
   Begin MSComctlLib.ProgressBar prgBar 
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   2280
      Width           =   3945
      _ExtentX        =   6959
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   2970
      TabIndex        =   2
      Top             =   1800
      Width           =   1095
   End
   Begin VB.CommandButton btnPreview 
      Caption         =   "P&review.."
      Height          =   375
      Left            =   2970
      TabIndex        =   1
      Top             =   240
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Report"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2715
   End
End
Attribute VB_Name = "frmWLPressureReports"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim lCurrentLoggingRun As String
Dim lCurrentLoggingSuite As String

Private Sub btnClose_Click()
  Unload Me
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
   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   
   'lCurrentLoggingRun = frmWLPressureHeader.lCurrentLoggingRun
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   
   If optReports(0).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""SuiteId=" & LCase(frmWLPressureHeader.lCurrentLoggingSuite) & """ ""RunId=" & LCase(frmWLPressureHeader.lCurrentLoggingRun) & """ ""DefaultReport=Default_Wireline_Pressure_Data_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=PressureReport"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   ElseIf optReports(1).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""RunId=" & LCase(frmWLPressureHeader.lCurrentLoggingRun) & """ ""DefaultReport=Default_Wireline_Sampling_Record_Detailed_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=SamplingReportDetail"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   ElseIf optReports(2).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""RunId=" & LCase(frmWLPressureHeader.lCurrentLoggingRun) & """ ""DefaultReport=Default_Wireline_Sampling_Record_Summary_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=SamplingReportSummary"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   End If
   
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault
  
  
  
'  Dim Retval As Boolean
'
'  If optReports(0).value = True Or optReports(2).value = True Or optReports(1).value = True Then
'    Screen.MousePointer = vbHourglass
'    ShowStatus ("Checking for valid data...")
'    prgBar.Visible = True
'    If CheckForData() Then
'      prgBar.value = 10
'      DoPrint (True)
'      'PrintPressureData (True)
'    End If
'    Screen.MousePointer = vbDefault
'    ShowStatus ("Ready")
'  End If
  
End Sub
Private Function CheckForData() As Boolean
On Error GoTo err_handler
    
    Dim i As Integer
    Dim sMsg As String
    Dim rsCheckData As ADODB.Recordset
  ' Dim dbDummy As DAO.Database
    Dim sSql As String
    
   'Define the currently selected logging suite and Run_Number.
    lCurrentLoggingSuite = frmWLPressureHeader.lCurrentLoggingSuite
    lCurrentLoggingRun = frmWLPressureHeader.lCurrentLoggingRun
    
   'Check to see if any Pressure Data exists
    
    If optReports(0).value = True Then
        sSql = "SELECT COUNT(Pretest_Number) as CountOfNumber " _
          & " FROM Wireline_Pressure_Data_Table WHERE (WRAuto = " _
          & SqlGUID(lCurrentLoggingRun) & ")"
        
    '   Set dbDummy = Workspaces(0).OpenDatabase(sdbpathname)
        Set rsCheckData = New ADODB.Recordset   '.OpenRecordset(ssql, dbOpenForwardOnly)
        rsCheckData.CursorLocation = adUseClient
        RWEB_Open
        rsCheckData.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
        Set rsCheckData.ActiveConnection = Nothing
        RWEB_Close
        
        If rsCheckData.EOF Or IsNull(rsCheckData!CountOfNumber) Then
            i = MsgBox("No Pressure Data to Preview." & vbCrLf _
                & "Enter Pressure and Header data first.", vbOKOnly + vbExclamation, "No Pressure Data")
            CheckForData = False
        Else
            CheckForData = True
        End If
        rsCheckData.Close
        Set rsCheckData = Nothing
        
    ElseIf optReports(2).value = True Or optReports(1).value = True Then
        'Check to see if any Wireline Pressure Samples exist for this Run.
        sSql = " SELECT Count(Wireline_Sample_Table.SampleNumber) as CountOfNumber " _
                & " FROM (Wireline_Header_Table INNER JOIN Wireline_Run_Table " _
                & " ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto) " _
                & " INNER JOIN (Wireline_Pressure_Data_Table INNER JOIN " _
                & " Wireline_Sample_Table ON Wireline_Pressure_Data_Table.WPDAuto = " _
                & " Wireline_Sample_Table.WPDAuto) ON Wireline_Run_Table.WRAuto = " _
                & " Wireline_Pressure_Data_Table.WRAuto" _
                & " Where (((Wireline_Pressure_Data_Table.WRAuto) = " & SqlChar(lCurrentLoggingRun) & "))"
       'Set dbDummy = Workspaces(0).OpenDatabase(sdbpathname)
       
        Set rsCheckData = New ADODB.Recordset 'dbDummy.OpenRecordset(ssql, dbOpenForwardOnly)
        rsCheckData.CursorLocation = adUseClient
        RWEB_Open
        rsCheckData.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
        Set rsCheckData.ActiveConnection = Nothing
        RWEB_Close
        
        
        If rsCheckData.EOF Or IsNull(rsCheckData!CountOfNumber) Then
            i = MsgBox("No Wireline Pressure Sample_Data to Preview." & vbCrLf _
                & "Enter Sample_Data first.", vbOKOnly + vbExclamation, "No Samples")
            CheckForData = False
        Else
            CheckForData = True
        End If
        rsCheckData.Close
        Set rsCheckData = Nothing
        
    End If
     
  
exit_function:
  Exit Function
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".CheckForData"
    Resume exit_function
  
End Function



Private Sub PrintPressureData(bPreview As Boolean)

'Dim i  As Integer
'Dim sMsg As String
'Dim sCrysFile As String
'Dim iJobNo As Integer
'Dim bError As Boolean
'Dim hWndCrystal As Integer
'Dim lCurrentLoggingSuite As Long
'Dim lCurrentLoggingRun As Long
'Dim xlWorkBk As Excel.Workbook''

'    On Error GoTo err_handler


'    lCurrentLoggingSuite = frmWLPressureHeader.lCurrentLoggingSuite
'    lCurrentLoggingRun = frmWLPressureHeader.lCurrentLoggingRun
    
'    If bPreview Then
'        crReports.Destination = 0
'    Else
'        crReports.Destination = 1
'    End If
    
    'Set location of tables for the reports.
    'For i = 0 To 4 'There are 5 tables used in the report.
    '    crReports.DataFiles(i) = sDBPathName
    'Next i

'    If optReports(0).Value = True Then
'        ShowStatus ("Initialising Excel objects...")
'        Set xlWorkBk = GetObject(sDBPath & "\WLPressures.xls")
'        prgBar.Value = 20
'        ShowStatus ("Loading Wireline Pressure data report....")
'        crReports.LastErrorNumber = 0
'        sMsg = ""
'        sCrysFile = sDBPath & "WLPressures.rpt"
'        If FileExist(sCrysFile) Then
'            crReports.ReportFileName = sCrysFile
'            sMsg = "{Wireline_Pressure_Data_Table.WRAuto} = " & lCurrentLoggingRun
'            crReports.SelectionFormula = sMsg
'            crReports.WindowTitle = "Wireline Pressure Data Report Preview"
'            crReports.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
'            crReports.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
'            crReports.WindowLeft = 25
'            crReports.WindowTop = 25
'            crReports.WindowShowCloseBtn = True
'            crReports.WindowShowCancelBtn = True
'            crReports.WindowShowExportBtn = True
'            crReports.WindowShowNavigationCtls = True
'            crReports.WindowShowPrintBtn = True
'            crReports.WindowShowPrintSetupBtn = True
'            crReports.WindowShowProgressCtls = True
'            crReports.WindowShowZoomCtl = True
'            prgBar.Value = 50
'        Else
'            sMsg = "Can't find file 'WLPressures.RPT' - should be in " & sShortName & " directory"
'            i = MsgBox(sMsg, vbOKOnly & vbExclamation, "Error")
'        End If
'    ElseIf optReports(2) = True Then
'        ShowStatus ("Loading Wireline Pressure Sample_Data report....")
'        crReports.LastErrorNumber = 0
'        sMsg = ""
'        sCrysFile = sDBPath & "WPSample.rpt"
'        prgBar.Value = 20
'        If FileExist(sCrysFile) Then
'            crReports.ReportFileName = sCrysFile
'            sMsg = "{Wireline_Pressure_Data_Table.WRAuto} = " & lCurrentLoggingRun
'            crReports.SelectionFormula = sMsg
'            crReports.WindowTitle = "Wireline Pressure Data Report Preview"
'            crReports.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
'            crReports.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
'            crReports.WindowLeft = 25
'            crReports.WindowTop = 25
'            crReports.WindowAllowDrillDown = True
'            crReports.WindowShowGroupTree = True
'            crReports.WindowShowCloseBtn = True
'            crReports.WindowShowCancelBtn = True
'            crReports.WindowShowExportBtn = True
'            crReports.WindowShowNavigationCtls = True
'            crReports.WindowShowPrintBtn = True
'            crReports.WindowShowPrintSetupBtn = True
'            crReports.WindowShowProgressCtls = True
'            crReports.WindowShowZoomCtl = True
'            prgBar.Value = 50
'        Else
'            sMsg = "Can't find file 'WPSample.RPT' - should be in " & sShortName & " directory"
'            i = MsgBox(sMsg, vbOKOnly & vbExclamation, "Error")
'        End If
'    End If'

    'Reset Formulas
'    For i = 0 To 20
'         crReports.Formulas(i) = ""
'    Next i
'    prgBar.Value = 100

    'Send Current Date to Formation Tops Report, Crystal keeps printing the wrong date!!
    'crReports.Formulas(1) = "Date= Date (" & Str$(Year(Date)) & "," & Str$(Month(Date)) & "," & Str$(Day(Date)) & ")"
'    i = crReports.PrintReport
'    If (i <> 0) Then
'        i = MsgBox("Print Engine Error : " & crReports.LastErrorString, _
'                vbOKOnly + vbExclamation, "Print Engine Error")
'    End If
'    If crReports.LastErrorNumber <> 0 Then
'        crReports.LastErrorNumber = 0
'        i = MsgBox("Print Engine Error : " & crReports.LastErrorString, _
'              vbOKOnly + vbExclamation, "Print Engine Error")
'        Screen.MousePointer = vbDefault
'    Else
'        ShowStatus ("")
'        'Wait here for the user to close the Window
'        If bPreview Then
'            hWndCrystal = GetActiveWindow()
'            While (IsWindow(hWndCrystal))
'                DoEvents
'            Wend
'            crReports.ReportFileName = ""
'            'crReports.DataSource = ""
''            crReports.SelectionFormula = ""
'            crReports.Reset
'        End If
'    End If

'    prgBar.Visible = False
  
'exit_sub:
'    Exit Sub
    
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".PrintPressureData"
'    Resume exit_sub
  
End Sub


Private Sub btnPrint_Click()
Dim Retval As Boolean

    On Error GoTo err_handler
    
    If optReports(0).value = True Or optReports(2).value = True Then
        Screen.MousePointer = vbHourglass
        ShowStatus ("Checking for valid data...")
        prgBar.Visible = True
        If CheckForData() Then
            prgBar.value = 10
            PrintPressureData (False)
        End If
            Screen.MousePointer = vbDefault
            ShowStatus ("Ready")
    End If
    
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".btnPrint_Click"
    Resume exit_sub
  
End Sub

 
Private Sub Form_Load()
  
   FontFormControls Me
   
  prgBar.Visible = False
  prgBar.Max = 100
  prgBar.min = 0
  prgBar.value = 0
End Sub

Private Sub DoPrint(PrintPreview As Boolean)
Dim i As Integer
Dim sMsg As String
Dim rsCheckData As ADODB.Recordset
Dim sSql As String
On Error GoTo err_handler
    
prgBar.Visible = True
If optReports(0).value = True Then
    Screen.MousePointer = vbHourglass
    ShowStatus ("Loading Wireline Pressure Data Report...")
    prgBar.Visible = True
    prgBar.value = 10
    sSql = ""
    'sMsg = "{Wireline_Pressure_Data_Table.WRAuto} = " & lCurrentLoggingRun
    'sSQL = "({Wireline_Header_Table.HoleId}=" & SqlChar(HoleId) & ") " _
           & " AND ({Wireline_Run_Table.WHAuto}= " & SqlChar(lCurrentLoggingSuite) & ") " _
           & " AND ({Wireline_Pressure_Data_Table.WRAuto} = " & SqlChar(lCurrentLoggingRun) & ") "
    sSql = "({Wireline_Header_Table.HoleId}=" & SqlReportChar(Current.Well.HoleID) & ") "
    sSql = sSql & " AND ({Wireline_Run_Table.WHAuto}= " & SqlReportChar(lCurrentLoggingSuite) & ") "
    sSql = sSql & " AND ({Wireline_Pressure_Data_Table.WRAuto} = " & SqlReportChar(lCurrentLoggingRun) & ") "
    prgBar.value = 30
    frmWLPressureReports.Enabled = False
    frmCRViewer.ReportName = "WLPressures.rpt"
    frmCRViewer.RecordSelectionFormula = sSql
    frmCRViewer.SuppressPressureGraph = True
    prgBar.value = 50
    Load frmCRViewer
    frmCRViewer.Caption = "Crystal Reports - Wireline Pressure Data Report"
    prgBar.value = 90
    If frmCRViewer.Retval = ok Then
        prgBar.value = 100
        frmCRViewer.Show vbModal
    End If
    'ShowStatus ("Ready")
    'Screen.MousePointer = vbDefault
    Unload frmCRViewer
    'frmWLPressureReports.Enabled = True
    'prgBar.Visible = False
ElseIf optReports(2).value = True Then
    prgBar.Visible = True
    prgBar.value = 10
    ShowStatus ("Loading Wireline Sampling Data Report...")
    Screen.MousePointer = vbHourglass
    sSql = ""
    sSql = "{Wireline_Pressure_Data_Table.WRAuto} = " & SqlReportChar(lCurrentLoggingRun)
    prgBar.value = 30
    frmWLPressureReports.Enabled = False
    frmCRViewer.ReportName = "WPSample.rpt"
    frmCRViewer.RecordSelectionFormula = sSql
    prgBar.value = 50
    Load frmCRViewer
    frmCRViewer.Caption = "Crystal Reports - Wireline Pressure Sample Report"
    prgBar.value = 90
    If frmCRViewer.Retval = ok Then
        prgBar.value = 100
        frmCRViewer.Show vbModal
    End If
    'ShowStatus ("Ready")
    'Screen.MousePointer = vbDefault
    Unload frmCRViewer
    'frmWLPressureReports.Enabled = True
    'prgBar.Visible = False
ElseIf optReports(1).value = True Then
    prgBar.Visible = True
    prgBar.value = 10
    ShowStatus ("Loading Wireline Sampling Detailed Data Report...")
    Screen.MousePointer = vbHourglass
    sSql = ""
    sSql = "{Wireline_Pressure_Data_Table.WRAuto} = " & SqlReportChar(lCurrentLoggingRun)
    prgBar.value = 30
    frmWLPressureReports.Enabled = False
    frmCRViewer.ReportName = "WPSample_Detailed.rpt"
    frmCRViewer.RecordSelectionFormula = sSql
    prgBar.value = 50
    Load frmCRViewer
    frmCRViewer.Caption = "Crystal Reports - Wireline Pressure Sample Detailed Report"
    prgBar.value = 90
    If frmCRViewer.Retval = ok Then
        prgBar.value = 100
        frmCRViewer.Show vbModal
    End If
    'ShowStatus ("Ready")
    'Screen.MousePointer = vbDefault
    Unload frmCRViewer
    'frmWLPressureReports.Enabled = True
    'prgBar.Visible = False

End If
 
exit_sub:
   ReleaseObject frmCRViewer
   frmWLPressureReports.Enabled = True
   prgBar.Visible = False
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoPrint"
   Resume exit_sub
End Sub

