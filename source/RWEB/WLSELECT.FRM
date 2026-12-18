VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmLQCSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Print / Preview LQC Reports"
   ClientHeight    =   1710
   ClientLeft      =   3015
   ClientTop       =   2175
   ClientWidth     =   4455
   Icon            =   "WLSELECT.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   1710
   ScaleWidth      =   4455
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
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
      Height          =   1125
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2895
      Begin VB.OptionButton optLQC 
         Caption         =   "Operations Diary (Landscape)"
         Height          =   495
         Index           =   2
         Left            =   240
         TabIndex        =   6
         Top             =   525
         Visible         =   0   'False
         Width           =   2475
      End
      Begin VB.OptionButton optLQC 
         Caption         =   "Logging Report"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Width           =   1935
      End
      Begin VB.OptionButton optLQC 
         Caption         =   "Operations Diary"
         Height          =   495
         Index           =   1
         Left            =   240
         TabIndex        =   4
         Top             =   540
         Value           =   -1  'True
         Width           =   1575
      End
   End
   Begin MSComctlLib.ProgressBar prgBar 
      Height          =   255
      Left            =   105
      TabIndex        =   2
      Top             =   1350
      Visible         =   0   'False
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   3240
      TabIndex        =   1
      Top             =   690
      Width           =   1095
   End
   Begin VB.CommandButton btnPreview 
      Caption         =   "Pre&view..."
      Height          =   375
      Left            =   3240
      TabIndex        =   0
      Top             =   240
      Width           =   1095
   End
End
Attribute VB_Name = "frmLQCSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private lCurrentLoggingSuite As String
Public sCasingFilter As String
Public fLastCasing As Double



Private Sub btnClose_Click()
    Hide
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
   
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   
   If optLQC(0).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""SuiteId=" & LCase(lCurrentLoggingSuite) & """ ""DefaultReport=Default_Wireline_Logging_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=LoggingReport"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   ElseIf optLQC(1).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""SuiteId=" & LCase(lCurrentLoggingSuite) & """ ""DefaultReport=Default_Wireline_Observer_Log_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=OperationalDiary"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   End If
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault

'Dim i As Integer
'Dim sMsg As String
''Dim rsOpsDiary As DAO.Recordset
''Dim dbOpsDiary As DAO.Database
'Dim sSql As String
''Dim lCurrentLoggingSuite As Long
'Dim lCurrentLoggingRun As Long
'
'Dim lOldOrientation As Long
'Dim lOldColorMode As Long
'
'prgBar.Visible = True
'    prgBar.value = 10
'    'Define the currently selected logging suite and Run_Number.
'    If Len(lCurrentLoggingSuite) = 0 Then
'        i = MsgBox("No Records to preview!", vbExclamation + vbOKOnly, "Print Preview")
'        Exit Sub
'    End If
'
'    If optLQC(0).value = True Then
'        'Print LQC Report
'        prgBar.Visible = True
'        prgBar.value = 10
'        ShowStatus ("Loading Wireline Logging Report...")
'        Screen.MousePointer = vbHourglass
'        fLastCasing = IIf(IsNull(frmLoggingSuite.Dr_Shoe_Depth), 0, frmLoggingSuite.Dr_Shoe_Depth)
'        sSql = ""
'
'        sCasingFilter = ""
'        If UBound(ParentHoles, 2) > 0 Then
'            For i = 1 To UBound(ParentHoles, 2)
'                sCasingFilter = sCasingFilter _
'                    & " OR {Well_Casing_Table.HoleID} = " & SqlReportChar(ParentHoles(1, i)) _
'                    '& " AND {Well_Casing_Table.Shoe} <= " & fLastCasing & ")"
'            Next
'        End If
'        sCasingFilter = sCasingFilter & " AND {Well_Casing_Table.Shoe} <= " & fLastCasing
'
'        If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
'            sSql = "({Wireline_Header_Table.HoleId}=" & SqlReportChar(Current.Well.HoleID) & ") " _
'                    & "AND ({Wireline_Header_Table.WHAuto}= " & SqlReportChar(lCurrentLoggingSuite) & ") "
'        Else
'            sSql = "({Wireline_Header_Table.HoleId}=" & SqlReportChar(Current.Well.HoleID) & ") "
'            sSql = sSql & " AND ({Wireline_Header_Table.WHAuto}= " & SqlReportChar(lCurrentLoggingSuite) & ") "
'        End If
'        prgBar.value = 30
'        frmLQCSelect.Enabled = False
'        frmCRViewer.ReportName = "LQC.rpt"
'        frmCRViewer.RecordSelectionFormula = sSql
'        prgBar.value = 50
'        Load frmCRViewer
'        'xxfrmCRViewer.fLastCasing = fLastCasing
'        frmCRViewer.Caption = "Crystal Reports - Wireline Logging Report"
'        prgBar.value = 90
'        If frmCRViewer.Retval = ok Then
'            prgBar.value = 100
'            frmCRViewer.Show vbModal
'        End If
'        ShowStatus ("Ready")
'        Screen.MousePointer = vbDefault
'        Unload frmCRViewer
'        frmLQCSelect.Enabled = True
'        prgBar.Visible = False
'    End If
'
'   If (optLQC(1).value = True) Or (optLQC(2).value = True) Then
'      prgBar.Visible = True
'      prgBar.value = 10
'      ShowStatus ("Loading Wireline Operations Report...")
'      Screen.MousePointer = vbHourglass
'      sSql = "({Wireline_Header_Table.HoleID}=" & SqlReportChar(Current.Well.HoleID) & ") " _
'                & "AND ({Wireline_Header_Table.WHAuto}= " & SqlReportChar(lCurrentLoggingSuite) & ") "
'      prgBar.value = 30
'      frmLQCSelect.Enabled = False
'      If (optLQC(1).value = True) Then
'         frmCRViewer.ReportName = "OpsDiary.rpt"
'      Else
'         frmCRViewer.ReportName = "OpsDiary_LS.rpt"
'      End If
'      frmCRViewer.RecordSelectionFormula = sSql
'      prgBar.value = 50
'
'      'Get default printer properties
'      'xlOldOrientation = Printer.Orientation
'      'xlOldColorMode = Printer.ColorMode
'
'      Load frmCRViewer
'      frmCRViewer.Caption = "Crystal Reports - Wireline Logging Operations Report"
'      prgBar.value = 90
'      If frmCRViewer.Retval = ok Then
'         prgBar.value = 100
'         frmCRViewer.Show vbModal
'      End If
'
'      'Restore Printer properties
'      'xPrinter.Orientation = lOldOrientation
'      'xPrinter.ColorMode = lOldColorMode
'
'      ShowStatus ("Ready")
'      Screen.MousePointer = vbDefault
'      Unload frmCRViewer
'      frmLQCSelect.Enabled = True
'      prgBar.Visible = False
'   End If
'
'   ReleaseObject frmCRViewer

End Sub


Private Sub PrintWirelineLQCReport(bPreview As Boolean)
'Dim i  As Integer
'Dim sMsg As String
'Dim sGeos As String
'Dim sCrysFile As String
'Dim iJobNo As Integer
'Dim bError As Boolean
'Dim hWndCrystal As Integer
''Dim rcSet As DAO.Recordset
''Dim dbDummy As DAO.Database
'Dim BM As Variant
''Dim iRunNumber As Integer
'Dim lCurrentLoggingRun As Long
'Dim bFine As Boolean

    
    
'    Screen.MousePointer = vbHourglass

'    If bPEOpen Then
'         crReport.LastErrorNumber = 0
'        If bPreview Then
'             crReport.Destination = 0
'             ShowStatus ("Loading Wireline Logging Report...")
'        Else
'             crReport.Destination = 1
'             ShowStatus ("Printing Report to Printer...")
'        End If
        'Set location of tables for the report
        'For i = 0 To 4 ' There are 5 tables used in the report
        '    crReport.DataFiles(i) = sDBPathName
        'Next i
'        bFine = True
'        CheckDependantFiles (bFine)
'        prgBar.Value = 40
'        If bFine Then
'            'Get the Last casing Depth to send to the casing subreport
'            fLastCasing = IIf(IsNull(frmLoggingSuite.Dr_Shoe_Depth), 0, frmLoggingSuite.Dr_Shoe_Depth)
'            prgBar.Value = 50
'            sCrysFile = sDBPath & "LQC.rpt"
'             crReport.ReportFileName = sCrysFile
'            sMsg = ""
'            sMsg = "({Wireline_Header_Table.HoleId}=" & sqlchar(HoleId) & ") " _
'                    & "AND ({Wireline_Header_Table.WHAuto}= " & sqlchar(lCurrentLoggingSuite) & ") "
'             crReport.SelectionFormula = ""
'             crReport.SelectionFormula = sMsg
'             prgBar.Value = 60
'            If bPreview Then
'                crReport.WindowTitle = "Wireline Logging Report Preview"
'                crReport.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
'                crReport.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
'                crReport.WindowLeft = 25
'                crReport.WindowTop = 25
'                crReport.Destination = 0
'                crReport.WindowShowCloseBtn = True
'                crReport.WindowShowCancelBtn = True
'                crReport.WindowShowExportBtn = True
'                crReport.WindowShowNavigationCtls = True
'                prgBar.Value = 70
'                crReport.WindowShowPrintBtn = True
'                crReport.WindowShowPrintSetupBtn = True
'                crReport.WindowShowProgressCtls = True
'                crReport.WindowShowZoomCtl = True
'                crReport.ProgressDialog = True
'            Else
'                 crReport.Destination = 1
'            End If
'            prgBar.Value = 80
            'Reset Formulas
'            For i = 0 To 5
'                crReport.Formulas(i) = ""
'            Next i
'            crReport.Formulas(0) = "LastCasing = " & Str(fLastCasing)
            
            ' Start the Preview
'            prgBar.Value = 100
'            i = crReport.PrintReport
'
'            If (i <> 0) Then
'                ShowStatus ("An error has occurred")
'                i = MsgBox("Print Engine Error : " & i & " - " & crReport.LastErrorString, _
'                       vbOKOnly + vbExclamation, "Print Engine Error")
'                Screen.MousePointer = vbDefault
'                ShowStatus ("")
'            End If

            
'            If crReport.LastErrorNumber <> 0 Then
'                 crReport.LastErrorNumber = 0
'                'i = MsgBox("Print Engine Error : " &  crReport.LastErrorString, _
                '        vbOKOnly + vbExclamation, "Print Engine Error")
                'Screen.MousePointer = vbDefault
'            Else
'                ShowStatus ("Ready...")
 '               Screen.MousePointer = vbDefault
                ' Wait here for the user to close the window
'                If bPreview Then
'                    hWndCrystal = GetActiveWindow()
'                    While (IsWindow(hWndCrystal))
'                        DoEvents
'                    Wend
                    'Close the report
'                     crReport.ReportFileName = ""
'                     crReport.Reset
'                End If
'            End If
'        End If
'    Else
'        sMsg = "Can't find file 'LQC.RPT' - should be in " & sShortName & " directory"
'        i = MsgBox(sMsg, vbOKOnly & vbExclamation, "LQC Report")
'    End If
'    prgBar.Visible = False
End Sub


Private Sub Form_Load()
   FontFormControls Me
   
    prgBar.Max = 100
    lCurrentLoggingSuite = frmLoggingSuite.lSuite
    'xCentre Me
End Sub


Private Function CheckDependantFiles(bFine As Boolean)
'Dim bFine As Boolean
'Dim AllFiles As Variant
Dim i As Integer
Dim j As Integer
Dim sMsg As String
    
    'Modified by PB on the 24/5/97 - Added new BMP files to Array list.
    'AllFiles = Array("LQC.rpt")

    
    bFine = True
    If Not FileExist(sDBPath & "lqc.RPT") Then
        j = MsgBox("Couldn't find file named lqc.rpt.", vbOKOnly + vbExclamation, "Missing File")
        bFine = False
    End If

End Function


'Private Sub PrintOpsDiaryReport(bPreview As Boolean)
'Dim i  As Integer
'Dim sMsg As String
''Dim sGeos As String
'Dim sCrysFile As String
''Dim iJobNo As Integer
'Dim bError As Boolean
'Dim hWndCrystal As Integer
''Dim rcSet as dao.recordset
''Dim dbDummy as dao.database
'Dim BM As Variant
'''Dim iRunNumber As Integer
''Dim lCurrentLoggingSuite As Long
''Dim lCurrentLoggingRun As Long
'
'    ShowStatus ("Loading Wireline Ops Diary report...")
'    Screen.MousePointer = vbHourglass
'    prgBar.Value = 20
'    If bPEOpen Then
'        'Load frmCrystal
'         crReport.LastErrorNumber = 0
'        If bPreview Then
'             crReport.Destination = 0
'        Else
'             crReport.Destination = 1
'        End If
'        'Set location of tables used in the reports.
'        'For i = 0 To 3 'There are 4 tables used in the reports.
'        '    crReport.DataFiles(i) = sDBPathName
'        'Next i
'        sCrysFile = sDBPath & "OpsDiary.rpt"
'        If FileExist(sCrysFile) Then
'             crReport.ReportFileName = sCrysFile
'            sMsg = ""
'            sMsg = "({Wireline_Header_Table.Well Sequence}=" & sqlchar(HoleId) & ") " _
'                    & "AND ({Wireline_Header_Table.WHAuto}= " & sqlchar(lCurrentLoggingSuite) & ") "
'
'
'            prgBar.Value = 30
'            Debug.Print sMsg
'             crReport.SelectionFormula = ""
'             crReport.SelectionFormula = sMsg
'            If bPreview Then
'                prgBar.Value = 40
'                crReport.WindowTitle = "Wireline Logging Operations Diary Report Preview"
'                crReport.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
'                crReport.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
'                crReport.WindowLeft = 25
'                crReport.WindowTop = 25
'                crReport.Destination = 0
'                crReport.WindowShowCloseBtn = True
'                crReport.WindowShowCancelBtn = True
'                prgBar.Value = 50
'                crReport.WindowShowExportBtn = True
'                crReport.WindowShowNavigationCtls = True
'                crReport.WindowShowPrintBtn = True
'                crReport.WindowShowPrintSetupBtn = True
'                crReport.WindowShowProgressCtls = True
'                crReport.WindowShowZoomCtl = True
'                crReport.ProgressDialog = True
'                prgBar.Value = 60
'            Else
'                 crReport.Destination = 1
'            End If
'
'            'Reset Formulas
'            For i = 0 To 5
'                crReport.Formulas(i) = ""
'            Next i
'            prgBar.Value = 80
'
'            ' Change the database locations
'            ' There are only 12 tables in the morning report!
'            ' Change this line if further tables are added!
'
'            ' Start the Preview
'            prgBar.Value = 100
'            i = crReport.PrintReport
'            If (i <> 0) Then
'                ShowStatus ("An error has occurred")
'                i = MsgBox("Print Engine Error : " & i & " - " & crReport.LastErrorString, _
'                       vbOKOnly + vbExclamation, "Print Engine Error")
'                Screen.MousePointer = vbDefault
'                ShowStatus ("")
'            End If'
'
'
'            If crReport.LastErrorNumber <> 0 Then
'                 crReport.LastErrorNumber = 0
'                 crReport.ReportFileName = ""
'                'i = MsgBox("Print Engine Error : " &  crReport.LastErrorString, _
'                '        vbOKOnly + vbExclamation, "Print Engine Error")
'                'Screen.MousePointer = vbDefault
'            Else
'                ShowStatus ("")
'                Screen.MousePointer = vbDefault
'                ' Wait here for the user to close the window
'                If bPreview Then
'                    hWndCrystal = GetActiveWindow()
'                    While (IsWindow(hWndCrystal))
'                        DoEvents
'                    Wend
'                    'Close the report
'                     crReport.ReportFileName = ""
'                     crReport.Reset
'                    'Unload frmCrystal
'                End If
'            End If
'        End If
'    Else
'        sMsg = "Can't find file 'OpsDiary.RPT' - should be in " & sShortName & " directory"
'        i = MsgBox(sMsg, vbOKOnly & vbExclamation, "OpsDiary Report")
'    End If
'
'    prgBar.Visible = False
'
'End Sub
