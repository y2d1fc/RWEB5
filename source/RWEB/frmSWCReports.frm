VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmSWCReports 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "SWC Report Options"
   ClientHeight    =   2130
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   3750
   HelpContextID   =   7
   Icon            =   "frmSWCReports.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2130
   ScaleWidth      =   3750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ProgressBar prgBar 
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   1800
      Width           =   3495
      _ExtentX        =   6165
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton btnPreview 
      Caption         =   "Pre&view"
      Height          =   375
      Left            =   2400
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
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   1935
      Begin VB.OptionButton optSWC 
         Caption         =   "SWC Shots"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   1335
      End
      Begin VB.OptionButton optSWC 
         Caption         =   "SWC Descriptions"
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   2
         Top             =   840
         Width           =   1695
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   2400
      TabIndex        =   0
      Top             =   1200
      Width           =   1095
   End
End
Attribute VB_Name = "frmSWCReports"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Public iLostinHole As Integer, ibought As Integer, iMisfires As Integer, icount As Integer
Public iRejected As Integer, iEmpty As Integer

Private Sub GetShotTotals(ibought As Integer, iMisfires As Integer, iLostinHole As Integer, _
   iRejected As Integer, iEmpty As Integer, icount As Integer, sMsg As String)
   
   Dim sSql  As String
   Dim rcSet As ADODB.Recordset


   On Error GoTo err_handler
   
           'Get all the shot Result Data to add to the report.
            sSql = "SELECT Count([Result]) AS [ThisTotal], Result FROM SWC_Shot_Table " _
              & "WHERE (SWC_Shot_Table.WRAuto = " _
              & SqlChar(frmSWCMain.lCurrentLoggingRun) & ") GROUP BY Result"
             
            Set rcSet = New ADODB.Recordset    '.OpenRecordset(sSQL, dbOpenForwardOnly)
            rcSet.CursorLocation = adUseClient
            RWEB_Open
            rcSet.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            Set rcSet.ActiveConnection = Nothing
            RWEB_Close
            
          ' Get number of Bought Shots
            rcSet.Filter = "(Result = 'Bought')"
            ibought = 0
            If rcSet.RecordCount > 0 Then ibought = rcSet!thistotal
            'prgBar.Value = 30
            
           'Next get the Misfires
            rcSet.Filter = "(Result = 'Misfire')"
            iMisfires = 0
            If rcSet.RecordCount > 0 Then iMisfires = rcSet!thistotal
            'prgBar.Value = 40
            
           'Next get the Lost in hole records
            rcSet.Filter = "(Result = 'Lost In Hole')"
            iLostinHole = 0
            If rcSet.RecordCount > 0 Then iLostinHole = rcSet!thistotal
            'prgBar.Value = 50
            
            
           'Next get total Rejected
            rcSet.Filter = "(Result = 'Rejected')"
            iRejected = 0
            If rcSet.RecordCount > 0 Then iRejected = rcSet!thistotal
            'prgBar.Value = 60
           
           'Next get total Empty
            rcSet.Filter = "(Result = 'Empty')"
            iEmpty = 0
            If rcSet.RecordCount > 0 Then iEmpty = rcSet!thistotal
            'prgBar.Value = 70
            
            rcSet.Close
            Set rcSet = Nothing
            Set rcSet = New ADODB.Recordset
            
        '   get geologists*********************
            'sSQL = "SELECT * FROM [People] "
            '  & "WHERE (WellID = " & sqlchar(WellID) & ") AND (Date_Off Is Null)" _
            '  & " ORDER BY Date_On"
            'Rweb_Open
            'rcSet.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
            'Set rcSet.ActiveConnection = Nothing
            'Rweb_Close
            'iCount = 0
            'sMsg = ""
            'Do While Not rcSet.EOF
            '   iCount = iCount + 1
            '   sMsg = sMsg & rcSet.Fields("NameID").Value & "   "
            '   rcSet.MoveNext
            'Loop
            'rcSet.Close
            'Set rcSet = Nothing
   
            'prgBar.Value = 80
            
    
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".GetShotTotals"
  Resume Next 'exit_sub
              
End Sub


'Private Sub PrintSWCShotReport(bPreview As Boolean)
'    On Error GoTo err_handler
'
'    Dim i As Integer
'    Dim sMsg As String
'    Dim sCrysFile As String
'    Dim bError As Boolean
'    Dim hWndCrystal As Integer
'
'   'Dim dbDummy As DAO.Database
'    Dim lCurrentLoggingRun As String, lCurrentLoggingSuite As String
'    Dim iLostinHole As Integer, ibought As Integer, iMisfires As Integer
'    Dim iRejected As Integer, iEmpty As Integer
'    Dim iCount As Integer
'
'
'    ShowStatus ("Loading SWC Shot Summary Report...")
'    prgBar.Visible = True
'    Screen.MousePointer = vbHourglass
'    lCurrentLoggingSuite = frmSWCMain.lCurrentLoggingSuite
'    lCurrentLoggingRun = frmSWCMain.lCurrentLoggingRun'
'
'    If bPEOpen Then
'        crSWC.LastErrorNumber = 0
'        If bPreview Then
'            crSWC.Destination = 0
'        Else
'            crSWC.Destination = 1
'        End If
'        'Set location of tables for the report.
'        'For i = 0 To 4 ' 5 tables used in the report
'        '    crSWC.DataFiles(i) = sDBPathName
'        'Next i
'        sCrysFile = sDBPath & "SWCShots.rpt"
'        If FileExist(sCrysFile) Then
'            crSWC.ReportFileName = sCrysFile
'
'            sMsg = "({Wireline_Header_Table.HoleId}=" & SqlChar(HoleId) & ") " _
'                    & "AND ({Wireline_Run_Table.WHAuto}= " & SqlChar(lCurrentLoggingSuite) & ") " _
'                    & "AND ({SWC_Shot_Table.WRAuto} = " & SqlChar(lCurrentLoggingRun) & ") "
'
'  '         Debug.Print sMsg
'            crSWC.SelectionFormula = sMsg
'
'            If bPreview Then
'                crSWC.WindowTitle = "SWC Shot Summary Report Preview"
'                crSWC.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
'                crSWC.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
'                crSWC.WindowLeft = 25
'                crSWC.WindowTop = 25
'                crSWC.Destination = 0
'                crSWC.WindowShowCloseBtn = True
'                crSWC.WindowShowCancelBtn = True
'                crSWC.WindowShowExportBtn = True
'                crSWC.WindowShowNavigationCtls = True
'                crSWC.WindowShowPrintBtn = True
'                crSWC.WindowShowPrintSetupBtn = True
'                crSWC.WindowShowProgressCtls = True
'                crSWC.WindowShowZoomCtl = True
'            Else
'                crSWC.Destination = 1
'            End If
'
'            prgBar.Value = 20
'
'
'
'            'Rest the Formulas
'            For i = 0 To 20
'                crSWC.Formulas(i) = ""
'            Next i
'
'          ' get the shot totals
'            GetShotTotals ibought, iMisfires, iLostinHole, iRejected, iEmpty, iCount, sMsg
'
'           'Send the results to the SWCShot report
'            crSWC.Formulas(0) = "Lost = " & iLostinHole
'            crSWC.Formulas(1) = "Empty = " & iEmpty
'            crSWC.Formulas(2) = "Rejected = " & iRejected
'            crSWC.Formulas(3) = "Bought = " & ibought
'            crSWC.Formulas(4) = "Misfires =" & iMisfires
'            crSWC.Formulas(5) = "Geologists= " & "'" & sMsg & "'"
'
'          ' Start the Preview
'            prgBar.Value = 100
'            i = crSWC.PrintReport
'            If (i <> 0) Then
'                i = MsgBox("Print Engine Error : " & crSWC.LastErrorString, _
'                       vbOKOnly + vbExclamation, "Print Engine Error")
'            End If
'
'            If crSWC.LastErrorNumber <> 0 Then
'                crSWC.LastErrorNumber = 0
'                i = MsgBox("Print Engine Error : " & crSWC.LastErrorString, _
'                        vbOKOnly + vbExclamation, "Print Engine Error")
'            Else
'                ShowStatus ("")
'                Screen.MousePointer = vbDefault
'                ' Wait here for the user to close the window
'                If bPreview Then
'                   hWndCrystal = GetActiveWindow()
'                    While (IsWindow(hWndCrystal))
'                        DoEvents
'                    Wend
'                    'Close Report
'                    crSWC.ReportFileName = ""
'                    crSWC.Reset
'                End If
'            '   Reset the Formulas
'                crSWC.Formulas(0) = ""
'                crSWC.Formulas(1) = ""
'                crSWC.Formulas(2) = ""
'                crSWC.Formulas(3) = ""
'                crSWC.Formulas(4) = ""
'             End If
'        End If
'    Else
'        sMsg = "Can't find file 'SWCShots.RPT' - should be in " & sShortName & " directory"
'        i = MsgBox(sMsg, vbOKOnly & vbExclamation, "SWC Descriptions")
'    End If
'    prgBar.Visible = False
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".PrintSWCShotReport"
'  Resume exit_sub
'
'End Sub


'Private Sub PrintSWCDescriptionsReport(bPreview As Boolean)
'
'    Dim i As Integer
' '  Dim sGeos As String
'    Dim sCrysFile As String
' '  Dim iJobNo As Integer
'    Dim bError As Boolean
'    Dim hWndCrystal As Integer
' '  Dim rcSet As adodb.Recordset
' '  Dim dbDummy As DAO.Database
' '  Dim bm As Variant
' '  Dim iRunNumber As Integer
'    Dim lCurrentLoggingRun As String
'    Dim lCurrentLoggingSuite As String
'    Dim sMsg As String  ', sSQL, sSQL1, sSQL2, sSQL3 As String
'    Dim iLostinHole As Integer, ibought As Integer, iMisfires As Integer
'    Dim iRejected As Integer, iEmpty As Integer
'    Dim iCount As Integer
'
'
'On Error GoTo err_handler'
'
'    ShowStatus ("Loading SWC Descriptions Report...")
'    Screen.MousePointer = vbHourglass
'    prgBar.Visible = True
'    lCurrentLoggingSuite = frmSWCMain.lCurrentLoggingSuite
'    lCurrentLoggingRun = frmSWCMain.lCurrentLoggingRun
'    If bPEOpen Then
'        crSWC.LastErrorNumber = 0
'        If bPreview Then
'            crSWC.Destination = 0
'        Else
'            crSWC.Destination = 1
'        End If
'        'Locate the databse tables for the report
'        'For i = 0 To 4  '5 tables used in the report.
'        '    crSWC.DataFiles(i) = sDBPathName
'        'Next i
'        sCrysFile = sDBPath & "SWCDescp.rpt"
'        If FileExist(sCrysFile) Then
'            crSWC.ReportFileName = sCrysFile
'            sMsg = ""
'            sMsg = "({Wireline_Header_Table.HoleID}=" & sqlchar(HoleId) & ") " _
'                    & "AND ({Wireline_Run_Table.WHAuto}= " & sqlchar(lCurrentLoggingSuite) & ") " _
'                    & "AND ({SWC_Shot_Table.WRAuto} = " & sqlchar(lCurrentLoggingRun) & ") "
'         '  Debug.Print sMsg
'            crSWC.SelectionFormula = ""
'            crSWC.SelectionFormula = sMsg
'            If bPreview Then
'                crSWC.WindowTitle = "SWC Cuttings Description Report Preview"
'                crSWC.WindowWidth = Screen.Width / Screen.TwipsPerPixelX - 50
'                crSWC.WindowHeight = Screen.Height / Screen.TwipsPerPixelY - 50
'                crSWC.WindowLeft = 25
'                crSWC.WindowTop = 25
'                crSWC.Destination = 0
'                crSWC.WindowShowCloseBtn = True
'                crSWC.WindowShowCancelBtn = True
'                crSWC.WindowShowExportBtn = True
'                crSWC.WindowShowNavigationCtls = True
'                crSWC.WindowShowPrintBtn = True
'                crSWC.WindowShowPrintSetupBtn = True
'                crSWC.WindowShowProgressCtls = True
'                crSWC.WindowShowZoomCtl = True
'            Else
'                crSWC.Destination = 1
'            End If
'
'           'Get the shot Result Data to add to the report.
'            GetShotTotals ibought, iMisfires, iLostinHole, iRejected, iEmpty, iCount, sMsg
'
'            'Rest the Formulas
'            For i = 0 To 20
'                crSWC.Formulas(i) = ""
'            Next i
'            prgBar.Value = 80
'
'            'Send the results to the SWCShot report
'            crSWC.Formulas(0) = "Lost = " & iLostinHole
'            crSWC.Formulas(1) = "Empty = " & iEmpty
'            crSWC.Formulas(2) = "Rejected = " & iRejected
'            crSWC.Formulas(3) = "Bought = " & ibought
'            crSWC.Formulas(4) = "Misfires =" & iMisfires
'            crSWC.Formulas(5) = "Geologists= " & "'" & sMsg & "'"'
'
'            ' Start the Preview
'            prgBar.Value = 100
'            i = crSWC.PrintReport
'            If (i <> 0) Then
'                ShowStatus ("An error has occurred")
'                i = MsgBox("Print Engine Error : " & i & " - " & crSWC.LastErrorString, _
'                       vbOKOnly + vbExclamation, "Print Engine Error")
'                Screen.MousePointer = vbDefault
'                ShowStatus ("")
'            End If'
'
'            If crSWC.LastErrorNumber <> 0 Then
'               crSWC.LastErrorNumber = 0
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
'                    crSWC.ReportFileName = ""
'                    crSWC.Reset
'                End If
'            End If
'        End If
'    Else
'        sMsg = "Can't find file 'SWCDESCP.RPT' - should be in " & sShortName & " directory"
'        i = MsgBox(sMsg, vbOKOnly & vbExclamation, "SWC Descriptions")
'    End If
'
'    prgBar.Visible = False
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".PrintSWCDescriptionsReport"
'  Resume Next 'exit_sub
'
'End Sub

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
   
      'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 RunId=77df7770-63fa-4dc3-90aa-6d5a3cb744ff DefaultReport=Default_Sidewall_Core_Shot_Summary_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=SWCShots LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 RunId=77df7770-63fa-4dc3-90aa-6d5a3cb744ff DefaultReport=Default_Sidewall_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=SWCDescription LastUomFromRWeb5=ImperialUnits_Id"


   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   
   If optSWC(0).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""RunId=" & LCase(frmSWCMain.lCurrentLoggingRun) & """ ""DefaultReport=Default_Sidewall_Core_Shot_Summary_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=SWCShots"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   ElseIf optSWC(1).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""RunId=" & LCase(frmSWCMain.lCurrentLoggingRun) & """ ""DefaultReport=Default_Sidewall_Core_Description_Report.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=SWCDescription"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   End If
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   'MsgBox rwebReportingPath
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   
   Screen.MousePointer = vbDefault
   
   

  'DoPrint (True)   'print preview
   
exit_sub:
   ReleaseObject frmCRViewer
   RWEB_Close
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoPrint"
   Resume exit_sub
End Sub


Private Sub DoPrint(PrintPreview As Boolean)
    
Dim i As Integer
Dim sMsg As String
Dim rsCheckData As ADODB.Recordset
Dim sSql As String
Dim lCurrentLoggingRun As String
Dim lCurrentLoggingSuite As String
    
    On Error GoTo err_handler
    
    'Define the currently selected logging suite and Run_Number.
    If frmSWCMain.rs_SWCLoggingSuite.RecordCount > 0 Then
        lCurrentLoggingSuite = frmSWCMain.lCurrentLoggingSuite
        lCurrentLoggingRun = frmSWCMain.lCurrentLoggingRun
    Else
        i = MsgBox("No Records to preview!", vbExclamation + vbOKOnly, "Print Preview")
        Exit Sub
    End If
    
   
    prgBar.Visible = True
      
 
    
    If optSWC(0).value = True Then
        'Check to see if any SWC Shots exist
        sSql = " SELECT Count(Shot_Number) as CountOfShot FROM SWC_Shot_Table " _
            & "WHERE WRAuto = " & SqlChar(lCurrentLoggingRun)

        Set rsCheckData = New ADODB.Recordset  'db.OpenRecordset(sSQL, dbOpenForwardOnly)
        rsCheckData.CursorLocation = adUseClient
        RWEB_Open
        rsCheckData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsCheckData.ActiveConnection = Nothing
        RWEB_Close
      
        prgBar.value = 10
      
        If rsCheckData!CountOfShot = 0 Then
            i = MsgBox("No Shot Data to Preview." & vbCrLf _
                & "Enter SWC data first.", vbOKOnly + vbExclamation, "No SWC Shots")
            prgBar.Visible = False
        Else
            prgBar.Visible = True
            prgBar.value = 10
            ShowStatus ("Loading Sidewall Core Report...")
            Screen.MousePointer = vbHourglass
            sSql = ""
            sSql = "({Wireline_Header_Table.HoleId}=" & SqlReportChar(Current.Well.HoleID) & ") " _
                   & " AND ({Wireline_Run_Table.WHAuto}= " & SqlReportChar(lCurrentLoggingSuite) & ") " _
                   & " AND ({SWC_Shot_Table.WRAuto} = " & SqlReportChar(lCurrentLoggingRun) & ") "
            prgBar.value = 30
            GetShotTotals ibought, iMisfires, iLostinHole, iRejected, iEmpty, icount, sMsg
            frmSWCReports.Enabled = False
            frmCRViewer.ReportName = "SWCShots.rpt"
            frmCRViewer.RecordSelectionFormula = sSql
            prgBar.value = 50
            Load frmCRViewer
            frmCRViewer.Caption = "Crystal Reports - Sidewall Core Shot Report"
            prgBar.value = 90
            If frmCRViewer.Retval = ok Then
                prgBar.value = 100
                frmCRViewer.Show vbModal
            End If
            ShowStatus ("Ready")
            Screen.MousePointer = vbDefault
            Unload frmCRViewer
            frmSWCReports.Enabled = True
            prgBar.Visible = False
        End If
      
        rsCheckData.Close
        Set rsCheckData = Nothing
          
        ' dbDummy.Close
        ' Set dbDummy = Nothing
          
        'Exit Sub
    End If
    
    If optSWC(1).value = True Then
    
        ' Check to see if any SWC descriptions exist for this Run.
        sSql = " SELECT Count(SWC_Descriptions_Table.Seq) as CountOfDesc " _
            & " FROM  (SWC_Shot_Table INNER JOIN SWC_Descriptions_Table ON " _
            & " SWC_Shot_Table.SWCAuto = SWC_Descriptions_Table.SWCAuto) " _
            & " WHERE SWC_Shot_Table.WRAuto = " & SqlChar(lCurrentLoggingRun)
      
        ' sSQL = " SELECT Count(SWC_Shot_Table.Shot_Number) as CountOfShot FROM SWC_Shot_Table " _
        '    & "WHERE (SWC_Shot_Table.WRAuto = " & sqlchar(lCurrentLoggingRun) & ")"
         
        Set rsCheckData = New ADODB.Recordset  'db.OpenRecordset(sSQL, dbOpenForwardOnly)
        rsCheckData.CursorLocation = adUseClient
        RWEB_Open
        rsCheckData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rsCheckData.ActiveConnection = Nothing
        RWEB_Close
       
        If rsCheckData!CountOfDesc = 0 Then
            i = MsgBox("No SWC Descriptions to Preview." & vbCrLf _
                & "Enter SWC Shot data first.", vbOKOnly + vbExclamation, "No SWC Descriptions")
            prgBar.Visible = False
        Else
            prgBar.Visible = True
            prgBar.value = 10
            ShowStatus ("Loading Sidewall Core Descriptions Report...")
            Screen.MousePointer = vbHourglass
            sSql = ""
            sSql = "({Wireline_Header_Table.HoleID}=" & SqlReportChar(Current.Well.HoleID) & ") " _
                    & "AND ({Wireline_Run_Table.WHAuto}= " & SqlReportChar(lCurrentLoggingSuite) & ") " _
                    & "AND ({SWC_Shot_Table.WRAuto} = " & SqlReportChar(lCurrentLoggingRun) & ") "
            prgBar.value = 30
            GetShotTotals ibought, iMisfires, iLostinHole, iRejected, iEmpty, icount, sMsg
            frmSWCReports.Enabled = False
            frmCRViewer.ReportName = "SWCDescp.rpt"
            frmCRViewer.RecordSelectionFormula = sSql
            prgBar.value = 50
            Load frmCRViewer
            frmCRViewer.Caption = "Crystal Reports - Sidewall Core Descriptions Report"
            prgBar.value = 90
            If frmCRViewer.Retval = ok Then
                prgBar.value = 100
                frmCRViewer.Show vbModal
            End If
            ShowStatus ("Ready")
            Screen.MousePointer = vbDefault
            Unload frmCRViewer
            frmSWCReports.Enabled = True
            prgBar.Visible = False
        End If
        
        rsCheckData.Close
        Set rsCheckData = Nothing
        'Exit Sub
    End If
    
exit_sub:
   ReleaseObject frmCRViewer
   RWEB_Close
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".DoPrint"
   Resume exit_sub
  
End Sub


Private Sub btnPrint_Click()
    
    DoPrint False  'send to printer
  
End Sub


Private Sub cmdClose_Click()
    Unload Me
End Sub


Private Sub Form_Load()
    
   FontFormControls Me
   
   prgBar.Visible = False
   prgBar.Max = 100
   
   btnPreview.Enabled = modMain.blnReadPSWC
   'btnPrint.Enabled = True
     
   optSWC(1).value = True
   optSWC(0).value = False
   'xCentre Me
End Sub


Private Sub optSWC_Click(index As Integer)
    prgBar.Visible = False
End Sub
