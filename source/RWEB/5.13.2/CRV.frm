VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCRViewer 
   ClientHeight    =   9315
   ClientLeft      =   2070
   ClientTop       =   1860
   ClientWidth     =   11400
   Icon            =   "CRV.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9315
   ScaleWidth      =   11400
   WindowState     =   2  'Maximized
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   8295
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11535
      lastProp        =   500
      _cx             =   20346
      _cy             =   14631
      DisplayGroupTree=   -1  'True
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   -1  'True
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   0   'False
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
      LaunchHTTPHyperlinksInNewBrowser=   -1  'True
   End
   Begin VB.PictureBox Picture1 
      Height          =   1215
      Left            =   4920
      ScaleHeight     =   1155
      ScaleWidth      =   2115
      TabIndex        =   0
      Top             =   9360
      Visible         =   0   'False
      Width           =   2175
   End
End
Attribute VB_Name = "frmCRViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Dim rsLogos As ADODB.Recordset
Dim crxApplication As New CRAXDRT.Application
Attribute crxApplication.VB_VarHelpID = -1
Public crReport As CRAXDRT.Report
Attribute crReport.VB_VarHelpID = -1
Dim WithEvents CrSecRH As CRAXDRT.Section 'dim them with events so we can access the format event
Attribute CrSecRH.VB_VarHelpID = -1
Dim WithEvents CrSecPH As CRAXDRT.Section 'dim them with events so we can access the format event
Attribute CrSecPH.VB_VarHelpID = -1
Dim WithEvents CrSecRFb As CRAXDRT.Section 'dim them with events so we can access the format event
Attribute CrSecRFb.VB_VarHelpID = -1
Dim WithEvents CrSecRFc As CRAXDRT.Section 'dim them with events so we can access the format event
Attribute CrSecRFc.VB_VarHelpID = -1
Dim WithEvents CrSecPressure As CRAXDRT.Section 'dim them with events so we can access the format event
Attribute CrSecPressure.VB_VarHelpID = -1
Dim WithEvents CrSecSketch As CRAXDRT.Section 'dim them with events so we can access the format event
Attribute CrSecSketch.VB_VarHelpID = -1
Dim WithEvents CrSecSlots As CRAXDRT.Section 'dim them with events so we can access the format event
Attribute CrSecSlots.VB_VarHelpID = -1

Dim crSecRF As CRAXDRT.Section
Dim CrSecs As CRAXDRT.Sections
Dim crxDatabaseTable As CRAXDRT.DatabaseTable
Dim crxFormulas As CRAXDRT.FormulaFieldDefinitions
Dim crxFormula As CRAXDRT.FormulaFieldDefinition
'Dim crxDatabaseField As CRAXDRT.DatabaseFieldDefinition
'Dim crxReportObject As CRAXDRT.IReportObject
'Dim crxBlobObject As CRAXDRT.BlobFieldObject
Dim crxOLEObject1 As CRAXDRT.OLEObject
Dim crxOLEObject2 As CRAXDRT.OLEObject
Dim crxFieldObject As CRAXDRT.FieldObject
Dim crxLineObject As CRAXDRT.LineObject
Dim crxLineObject1 As CRAXDRT.LineObject
Dim crxTextObject As CRAXDRT.TextObject
Dim LineCount As Integer
'Dim myObject As CRVIEWERLibCtl.CRObjectType
'Dim myEventInfo As CRVIEWERLibCtl.CRVEventInfo
Public ReportName As String
Public RecordSelectionFormula As String
Public RetVal As Integer
Public fLastCasing As Double
Public SuppressPressureGraph As Boolean

Dim crxOLEHorner As CRAXDRT.OLEObject
Dim crxOLEGradient As CRAXDRT.OLEObject
Dim crxOLESlots As CRAXDRT.OLEObject

Dim crxOLEPressure As CRAXDRT.OLEObject
Dim crxOLESketch As CRAXDRT.OLEObject

Private oPicHorner As stdole.StdPicture
Private oPicSlots As stdole.StdPicture
Private oPicGradient As stdole.StdPicture
Private oPicPressure As stdole.StdPicture
Private oPicSketch As stdole.StdPicture


'Public m_Report As New Tops


Private Sub CrSecPH_Format(ByVal pFormattingInfo As Object)
If Not (crxOLEObject2 Is Nothing) Then
   Set crxOLEObject2.FormattedPicture = Picture1.Picture    'LoadPicture(rsLogos.Fields("LogoPath").Value) 'changes the pic in the Page Header
End If
End Sub

Private Sub CrSecPressure_format(ByVal pFormattingInfo As Object)
   If Not (crxOLEPressure Is Nothing) Then
      If Not (oPicPressure Is Nothing) Then
         Set crxOLEPressure.FormattedPicture = oPicPressure
      End If
   End If
End Sub

Private Sub CrSecRFb_format(ByVal pFormattingInfo As Object)
   If Not (crxOLEHorner Is Nothing) Then
      If Not (oPicHorner Is Nothing) Then
         Set crxOLEHorner.FormattedPicture = oPicHorner
      End If
   End If
End Sub

Private Sub CrSecRFc_format(ByVal pFormattingInfo As Object)
   If Not (crxOLEGradient Is Nothing) Then
      If Not (oPicGradient Is Nothing) Then
         Set crxOLEGradient.FormattedPicture = oPicGradient
      End If
   End If
End Sub

Private Sub CrSecRH_Format(ByVal pFormattingInfo As Object)
If Not (crxOLEObject1 Is Nothing) Then
 Set crxOLEObject1.FormattedPicture = Picture1.Picture 'LoadPicture(rsLogos.Fields("LogoPath").Value) 'changes the pic in the Page Header
End If
End Sub


Private Sub CrSecSketch_format(ByVal pFormattingInfo As Object)
   If Not (crxOLESketch Is Nothing) Then
      If Not (oPicSketch Is Nothing) Then
         Set crxOLESketch.FormattedPicture = oPicSketch
      End If
   End If
End Sub

Private Sub CrSecSlots_format(ByVal pFormattingInfo As Object)
   If Not (crxOLESlots Is Nothing) Then
      If Not (oPicSlots Is Nothing) Then
         Set crxOLESlots.FormattedPicture = oPicSlots
      End If
   End If
End Sub


Private Sub CRViewer1_Clicked(ByVal x As Long, ByVal Y As Long, EventInfo As Variant, UseDefault As Boolean)
'Dim numIndex As Long
'Set myEventInfo = EventInfo
'Set MyFields = myEventInfo.GetFields
'If myEventInfo.Type = 101 Then
'    MsgBox "Ole Object was clicked"
'
    'Load frmOleEdit
    'frmOleEdit.txtX = x
    'frmOleEdit.txtY = y
    'frmOleEdit.XRatio = 100
    'frmOleEdit.YRatio = 100
    'frmOleEdit.Show vbModal
    
'    Exit Sub
'Else
'    numIndex = MyFields.SelectedFieldIndex
'    If numIndex = 0 Then Exit Sub
'    Set MyField = MyFields.Item(numIndex)
'    MsgBox MyField.Name
'    MsgBox MyField.Value
'End If
' CanDrillDown    Boolean. Gets whether or not the object is drillable.   Read-only
'Index   Long. Gets or sets the number identifying a control in a control array. Read-only
'ParentIndex Long. Gets reference to the object's parent's index.    Read-only
'Text    String. Gets the object's text string.  ReaEntry Number 1d-only
'Type

End Sub


Private Sub CRViewer1_OnReportSourceError(ByVal errorMsg As String, ByVal errorCode As Long, UseDefault As Boolean)
    
RetVal = Cancel
End Sub

Private Sub Form_Load()
Dim objCRXSections As CRAXDRT.Sections
Dim objCRXSection As CRAXDRT.Section
Dim objCRXReportObjects As CRAXDRT.ReportObjects
Dim objCRXReportObject As Object
Dim objCRXSubreportObj As CRAXDRT.SubreportObject
Dim objCRXSubreport As CRAXDRT.Report
Dim rsTemp As ADODB.Recordset

Dim iVar As Object
Dim i As Integer
Dim iNB As Long
Dim x As Integer
Dim sLogoPath As String
Dim pBool As Boolean
Dim ppErrString As String
Dim sSql As String

Dim sDatabase As String
Dim sServer As String
Dim sLocation As String
Dim iOfs As Long
Dim lVar As Long

Dim sLogin As String
Dim sPassword As String

Dim lOrientation As Long
Dim lPaperSize As Long
Dim lLeftMarging As Long
Dim lRightMargin As Long

Dim sWrkReportName As String
Dim aSQL As String

On Error GoTo 0

RWEB_Open

RetVal = ok
x = 1
    
OpenReportRetry:
   
Dim reportFilename As String
    
If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
    reportFilename = sDBPath & ReportName
   'Set crReport = crxApplication.OpenReport(sDBPath & ReportName)
Else
   sWrkReportName = ReportName
   iOfs = InStr(1, ReportName, ".rpt")
   If iOfs > 0 Then
      sWrkReportName = Left$(ReportName, iOfs - 1) & "_msa.rpt"
   End If
   'sWrkReportName = "Mike.rpt"
   'RecordSelectionFormula = ""
    reportFilename = sDBPath & sWrkReportName
    'Set crReport = crxApplication.OpenReport(sDBPath & sWrkReportName)
End If

On Error GoTo OpenReportError

Set crReport = crxApplication.OpenReport(reportFilename)

OpenReportError:
If Err.Number = &H80043AC4 Then ' Invalid directory
    Err.Clear
    If MsgBox("The Crystal Reports directory is invalid. Do you want to modify it and retry?", vbYesNo Or vbExclamation) = vbYes Then
        'frmSetupOptionsNew.Show vbModal
        frmSetupOptions.Show vbModal
        GoTo OpenReportRetry
    Else
        Screen.MousePointer = vbDefault
        Me.RetVal = NOTOK
        MsgBox "Operation cancelled."
        Exit Sub
    End If
ElseIf Err.Number <> 0 Then
    MsgBox "An error occurred while opening the report: " & Err.Description, vbExclamation
    Screen.MousePointer = vbDefault
    Me.RetVal = NOTOK
    Err.Clear
    Exit Sub
End If

On Error GoTo 0

'crReport.Database.SetDataSource cnRweb
'crReport.Database.Verify

lOrientation = crReport.PaperOrientation
If lOrientation <> crLandscape Then
   lOrientation = crPortrait
End If

lPaperSize = crReport.PaperSize
lLeftMarging = crReport.LeftMargin
lRightMargin = crReport.RightMargin

On Error Resume Next
'Set oPrinter = Printer
'xPrinter.Orientation = lOrientation
'xPrinter.ColorMode = 2
On Error GoTo err_handler

'crReport.PaperOrientation = 1
crReport.PaperOrientation = lOrientation 'crLandscape=2
'crReport.PrinterName = Printer.DeviceName
On Error Resume Next
crReport.SelectPrinter Printer.DriverName, Printer.DeviceName, Printer.Port


crReport.PaperOrientation = lOrientation 'crLandscape=2
crReport.PaperSize = lPaperSize
crReport.LeftMargin = lLeftMarging
crReport.RightMargin = lRightMargin
On Error GoTo err_handler

If StrComp(ReportName, "Surveys.rpt", vbTextCompare) = 0 Then
   If crReport.PaperSize = crPaperLetter And crReport.PaperOrientation = crLandscape Then
      If Printer.PaperSize = vbPRPSA4 Then
         crReport.PaperSize = crPaperA4
         crReport.LeftMargin = (crReport.LeftMargin * 3)
         crReport.RightMargin = crReport.LeftMargin
      End If
   End If
End If
'Dim hPrinter As Long
'
'Dim nSize As Long           ' Size of DEVMODE
'Dim pDevMode As DEVMODE
'Dim PrinterHandle As Long   ' Handle to printer
'Dim hPrtDC As Long          ' Handle to Printer DC
'Dim PrinterName As String
'Dim aDevMode() As Byte      ' Working DEVMODE
''Dim FormSize As SIZEL
'Dim hPrintDC As Long
'
'PrinterName = Printer.DeviceName  ' Current printer
'hPrtDC = Printer.hdc              ' hDC for current Printer
''SelectForm = FORM_NOT_SELECTED    ' Set for failure unless reset in code.
'
'' Get a handle to the printer.
'hPrintDC = CreateDC(Printer.DriverName, Printer.DeviceName, 0, 0)
'
'If OpenPrinter(PrinterName, PrinterHandle, 0&) Then
'    ' Retrieve the size of the DEVMODE.
'    nSize = DocumentProperties(Me.hwnd, PrinterHandle, PrinterName, 0&, _
'            0&, 0&)
'    ' Reserve memory for the actual size of the DEVMODE.
'    ReDim aDevMode(1 To nSize)
'
'    ' Fill the DEVMODE from the printer.
'    nSize = DocumentProperties(Me.hwnd, PrinterHandle, PrinterName, _
'            aDevMode(1), 0&, DM_OUT_BUFFER)
'    ' Copy the Public (predefined) portion of the DEVMODE.
'    Call CopyMemory(pDevMode, aDevMode(1), Len(pDevMode))
'
'    ' Change the appropriate member in the DevMode.
'    ' In this case, you want to change the form name.
'    'pDevMode.dmFormName = FormName & Chr(0)  ' Must be NULL terminated!
'    pDevMode.dmColor = 2
'    ' Set the dmFields bit flag to indicate what you are changing.
'    pDevMode.dmFields = DM_COLOR 'DM_ORIENTATION 'DM_MODIFY  'DM_FORMNAME
'
'    ' Copy your changes back, then update DEVMODE.
'    Call CopyMemory(aDevMode(1), pDevMode, Len(pDevMode))
'    nSize = DocumentProperties(Me.hwnd, PrinterHandle, PrinterName, _
'            aDevMode(1), aDevMode(1), DM_IN_BUFFER Or DM_OUT_BUFFER)
'
'   nSize = ResetDC(hPrintDC, aDevMode(1))    ' Reset the DEVMODE
'
'   ClosePrinter hPrinter
'End If

sServer = cnRweb.Properties("Data Source")
sDatabase = cnRweb.Properties("Initial Catalog")

    If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
        sLogin = cnRweb.Properties("User ID").value         ' "RWEB_Login"
        sPassword = cnRweb.Properties("Password").value     ' "power"
    End If
    
''''Access bodge
    If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") <> 0 Then
      'sServer = cnRweb.ConnectionString
      'sServer = sServer & "Jet OLEDB:Database Password=power"
      crReport.Database.SetDataSource sServer
      'crReport.Database.AddOLEDBSource cnRweb.ConnectionString
      'crReport.Database.Verify
      'crReport.Database.Tables(1).SetLogOnInfo
      'crReport.Database.LogOnServerEx "p2soledb.dll", sServer, "", "", "", "OLE DB", cnRweb.ConnectionString  '"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\databases\Xtreme2000LiteDBSecure.mdb;Persist Security Info=False;Jet OLEDB:Database Password=password
      'crReport.Database.LogOnServerEx "pdsoledb.dll", sServer, "", "Admin", "", "OLE DB", cnRweb.ConnectionString   '"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\databases\Xtreme2000LiteDBSecure.mdb;Persist Security Info=False;Jet OLEDB:Database Password=password
      crReport.Database.LogOnServerEx "p2soledb.dll", sServer, "", "Admin", "", "OLE DB", cnRweb.connectionString   '"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\databases\Xtreme2000LiteDBSecure.mdb;Persist Security Info=False;Jet OLEDB:Database Password=password
'      crReport.Database.LogOnServerEx "pdbdao.dll", sServer, "", "Admin", "", "OLE DB", cnRweb.ConnectionString   '"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\databases\Xtreme2000LiteDBSecure.mdb;Persist Security Info=False;Jet OLEDB:Database Password=password
    End If

For lVar = 1 To crReport.Database.Tables.Count

    sLocation = crReport.Database.Tables(lVar).Location
    If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
        
      crReport.Database.Tables(lVar).SetLogOnInfo CStr(sServer), CStr(sDatabase), CStr(sLogin), CStr(sPassword)
      'crReport.Database.Tables(lVar).ConnectBufferString = ""
      iOfs = InStr(1, sLocation, ".dbo")
      If iOfs <> 0 Then
         sLocation = sDatabase & Mid$(sLocation, iOfs)
      Else
         sLocation = sDatabase & ".dbo." & sLocation
      End If
      crReport.Database.Tables(lVar).Location = sLocation
    Else
      ''''Access bodge
      sLocation = StrReverse(sLocation)
      If InStr(1, sLocation, ".") <> 0 Then
        sLocation = StrReverse(Left(sLocation, InStr(1, sLocation, ".") - 1))
      Else
        sLocation = StrReverse(sLocation)
      End If
      crReport.Database.Tables(lVar).SetLogOnInfo sServer, "", "Admin", "" ', "RWEBDemo.mdb", "Admin", ""
      'crReport.Database.Tables(lVar).SetLogOnInfo CStr(""), CStr(sServer), CStr(""), CStr("")
      'crReport.Database.Tables(lVar).SetLogOnInfo sServer, sServer
      crReport.Database.Tables(lVar).Location = sLocation
      'crReport.Database.Tables(lVar).Location = crReport.Database.Tables(lVar).SubLocation
      'crReport.Database.AddOLEDBSource cnRweb.ConnectionString, sLocation
      'crReport.Database.SetDataSource cnRweb, 3, lVar
      'If crReport.Database.Tables(lVar).TestConnectivity = False Then
      '   MsgBox "Unable to connect to table"
      'End If
    End If
Next lVar


'If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") <> 0 Then
'   aSQL = crReport.SQLQueryString
'   If InStr(1, aSQL, "*=") > 0 Then
'      crReport.SQLQueryString = ChangeSQLString(aSQL)
'   End If
'End If

Dim iSect As Integer
Dim iRepObj As Integer

Set objCRXSections = crReport.Sections

For Each objCRXSection In objCRXSections

    Set objCRXReportObjects = objCRXSection.ReportObjects

    For Each objCRXReportObject In objCRXReportObjects

        If objCRXReportObject.Kind = crSubreportObject Then

            Set objCRXSubreportObj = objCRXReportObject
    
            Set objCRXSubreport = objCRXSubreportObj.OpenSubreport
            
            'If ReportName = "scr_WIS.rpt" Then
            '    If UCase(objCRXSubreportObj.SubreportName) = "RS_FEWD_WIS.RPT" Then
            '        'objCRXSubreport.RecordSelectionFormula = objCRXSubreport.RecordSelectionFormula & " " & frmLQCSelect.sCasingFilter
            '        'Debug.Print "Suspect report '" & objCRXSubreportObj.SubreportName & "'"
            '        'objCRXSubreport.PaperOrientation = crLandscape
            '        'objCRXSubreport.Database.Tables(1).d
            '    End If
            'End If
            
'            'Debug.Print
'            For iSect = 1 To objCRXSubreport.Sections.Count
'               'Debug.Print
'               For iRepObj = 1 To objCRXSubreport.Sections(iSect).ReportObjects.Count
'                  'Debug.Print objCRXSubreport.Sections(iSect).ReportObjects(iRepObj).Kind; " ";
'                  If objCRXSubreport.Sections(iSect).ReportObjects(iRepObj).Kind = crSubreportObject Then
'                     MsgBox "Another SubReport"
'                  End If
'               Next iRepObj
'            Next iSect
            
            If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") <> 0 Then
              'objCRXSubreport.Database.SetDataSource sServer
              'objCRXSubreport.Database.SetDataSource cnRweb.ConnectionString 'sServer
               'objCRXSubreport.Database.LogOnServerEx "p2soledb.dll", sServer, "", "", "", "OLE DB", cnRweb.ConnectionString
               'objCRXSubreport.Database.LogOnServerEx "pdsoledb.dll", sServer, "", "Admin", "", "OLE DB", cnRweb.ConnectionString
               objCRXSubreport.Database.LogOnServerEx "p2soledb.dll", sServer, "", "Admin", "", "OLE DB", cnRweb.connectionString
            End If
            For lVar = 1 To objCRXSubreport.Database.Tables.Count
'                sLocation = objCRXSubreport.Database.Tables(lVar).Location
'                objCRXSubreport.Database.Tables(lVar).SetLogOnInfo sServer, sDatabase, "sa", ""
'                iOfs = InStr(1, sLocation, ".dbo")
'                If iOfs <> 0 Then
'                    sLocation = sDatabase & Mid$(sLocation, iOfs)
'                End If
'                objCRXSubreport.Database.Tables(lVar).Location = sLocation
                
                sLocation = objCRXSubreport.Database.Tables(lVar).Location
                If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
                  objCRXSubreport.Database.Tables(lVar).SetLogOnInfo CStr(sServer), CStr(sDatabase), CStr(sLogin), CStr(sPassword) ' "rweb_login", "power"
                  iOfs = InStr(1, sLocation, ".dbo")
                  If iOfs <> 0 Then
                      sLocation = sDatabase & Mid$(sLocation, iOfs)
                  Else
                     sLocation = sDatabase & ".dbo." & sLocation
                  End If
                  objCRXSubreport.Database.Tables(lVar).Location = sLocation
                Else
                  ''''Access bodge
                  sLocation = StrReverse(sLocation)
                  If InStr(1, sLocation, ".") <> 0 Then
                    sLocation = StrReverse(Left(sLocation, InStr(1, sLocation, ".") - 1))
                  Else
                    sLocation = StrReverse(sLocation)
                  End If
                  'crReport.Database.Tables(lVar).SetLogOnInfo sServer, "RWEBDemo.mdb", "Admin", ""
                  objCRXSubreport.Database.Tables(lVar).SetLogOnInfo sServer, "", "Admin", "" ', "RWEBDemo.mdb", "Admin", ""
'                  objCRXSubreport.Database.Tables(lVar).SetLogOnInfo sServer, sServer
                  objCRXSubreport.Database.Tables(lVar).Location = sLocation
                  'objCRXSubreport.Database.AddOLEDBSource cnRweb.ConnectionString, sLocation
                  'objCRXSubreport.Database.SetDataSource cnRweb, 3, lVar
                  'If objCRXSubreport.Database.Tables(lVar).TestConnectivity = False Then
                  '   MsgBox "Unable to connect to table"
                  'End If
                End If
                
            Next lVar
            
            If ReportName = "LQC.rpt" Then
                If UCase(objCRXSubreportObj.SubreportName) = "CASING.RPT" Then
                    objCRXSubreport.RecordSelectionFormula = objCRXSubreport.RecordSelectionFormula & " " & frmLQCSelect.sCasingFilter
                End If
            End If
            
            'If InStr(1, UCase(cnRweb.ConnectionString), "JET.OLEDB") <> 0 Then
            '   aSQL = objCRXSubreport.SQLQueryString
            '   If InStr(1, aSQL, "*=") > 0 Then
            '      objCRXSubreport.SQLQueryString = ChangeSQLString(aSQL)
            '   End If
            'End If
        
        End If
    Next
Next

ReleaseObject objCRXSubreport
ReleaseObject objCRXSubreportObj
ReleaseObject objCRXReportObject
ReleaseObject objCRXReportObjects
ReleaseObject objCRXSection
ReleaseObject objCRXSections


Set crxFormulas = crReport.FormulaFields
Select Case ReportName
Case "Cuttings.rpt"
    For iNB = 1 To crxFormulas.Count
        If crxFormulas(iNB).Name = "{@WellName}" Then
            crxFormulas(iNB).Text = SqlChar(Trim(sWellName))
        ElseIf crxFormulas(iNB).Name = "{@Geologists}" Then
            crxFormulas(iNB).Text = SqlChar(frmCuttRep.sGeos)
        End If
    Next
Case "CoreDesc.rpt"
    For iNB = 1 To crxFormulas.Count
        If crxFormulas(iNB).Name = "{@WellName}" Then
            crxFormulas(iNB).Text = SqlChar(Trim(sWellName))
        ElseIf crxFormulas(iNB).Name = "{@Geologists}" Then
            crxFormulas(iNB).Text = SqlChar(frmCoreHeader.sGeos)
        End If
    Next
Case "Tops.rpt"
    For iNB = 1 To crxFormulas.Count
        Call crxFormulas(iNB).Check(pBool, ppErrString)
        If pBool = True And ppErrString = "" Then
            If crxFormulas(iNB).Name = "{@WellName}" Then
                crxFormulas(iNB).Text = SqlChar(Trim(sWellName))
            End If
        End If
    Next
Case "RSWCData.rpt"
    frmRSWCReports.prgBar.value = 70
Case "scr_UnitsOfMeasure.rpt"
    RecordSelectionFormula = ""
Case "scr_ListOfUnits.rpt"
    RecordSelectionFormula = ""
Case "SWCShots.rpt"
    For iNB = 1 To crxFormulas.Count
        frmSWCReports.prgBar.value = 70
        Call crxFormulas(iNB).Check(pBool, ppErrString)
        frmSWCReports.prgBar.value = 80
        If pBool = True And ppErrString = "" Then
            If crxFormulas(iNB).Name = "{@Lost}" Then
                crxFormulas(iNB).Text = frmSWCReports.iLostinHole
            ElseIf crxFormulas(iNB).Name = "{@Bought}" Then
                crxFormulas(iNB).Text = frmSWCReports.ibought
            ElseIf crxFormulas(iNB).Name = "{@Empty}" Then
                crxFormulas(iNB).Text = frmSWCReports.iEmpty
            ElseIf crxFormulas(iNB).Name = "{@Rejected}" Then
                crxFormulas(iNB).Text = frmSWCReports.iRejected
            ElseIf crxFormulas(iNB).Name = "{@Misfires}" Then
                crxFormulas(iNB).Text = frmSWCReports.iMisfires
            End If
        End If
    Next
Case "SWCDescp.rpt"
    For iNB = 1 To crxFormulas.Count
        frmSWCReports.prgBar.value = 70
        Call crxFormulas(iNB).Check(pBool, ppErrString)
        frmSWCReports.prgBar.value = 80
        If pBool = True And ppErrString = "" Then
            If crxFormulas(iNB).Name = "{@Lost}" Then
                crxFormulas(iNB).Text = frmSWCReports.iLostinHole
            ElseIf crxFormulas(iNB).Name = "{@Bought}" Then
                crxFormulas(iNB).Text = frmSWCReports.ibought
            ElseIf crxFormulas(iNB).Name = "{@Empty}" Then
                crxFormulas(iNB).Text = frmSWCReports.iEmpty
            ElseIf crxFormulas(iNB).Name = "{@Rejected}" Then
                crxFormulas(iNB).Text = frmSWCReports.iRejected
            ElseIf crxFormulas(iNB).Name = "{@Misfires}" Then
                crxFormulas(iNB).Text = frmSWCReports.iMisfires
            End If
        End If
    Next

Case "lqc_horner_report.rpt"
    'Find out from the Wireline Header Mud what type of mud is being used.
    'If the Mud type is Oil then suppress the water base mud section.
    'If the Mud type is Water then suppress the oil base mud type section.
    'If both are present then don't suppress either section.
    sSql = "SELECT Mud_Type, COUNT(Mud_Type) AS CountOfMudType" _
            & " From Wireline_Mud_Table " _
            & " GROUP BY   Mud_Type "
    Set rsTemp = New ADODB.Recordset
    RWEB_Open
    rsTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsTemp.ActiveConnection = Nothing
    RWEB_Close
    Select Case rsTemp.RecordCount
      Case 1
        If rsTemp!Mud_Type = "O" Then
'          Set crSecRF = crReport.Sections("RFb")
'          crSecRF.Suppress = True
        ElseIf rsTemp!Mud_Type = "W" Then
'          Set crSecRF = crReport.Sections("RFc")
'          crSecRF.Suppress = True
        End If
      Case 2
        ' water and oil - No action to take
    End Select
'    Set crSecRF = Nothing
    rsTemp.Close
    Set rsTemp = Nothing
    'Check that all formulas are OK then assign the lastcasing variable.
    For iNB = 1 To crxFormulas.Count
        'frmLQCSelect.prgBar.Value = 70
        Call crxFormulas(iNB).Check(pBool, ppErrString)
        'frmLQCSelect.prgBar.Value = 80
        If pBool = True And ppErrString = "" Then
            If crxFormulas(iNB).Name = "{@LastCasing}" Then
                crxFormulas(iNB).Text = frmLQCSelect.fLastCasing
            End If
        
            'Horner Data
            '============
            If UCase$(crxFormulas(iNB).Name) = "{@HD_D1}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(0).CellValue(0)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@HD_D2}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(0).CellValue(1)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@HD_T1}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(1).CellValue(0)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@HD_T2}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(1).CellValue(1)
            End If
        
            'Horner Modified Data
            '=====================
            If UCase$(crxFormulas(iNB).Name) = "{@HM_D1}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(2).CellValue(0)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@HM_D2}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(2).CellValue(1)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@HM_T1}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(3).CellValue(0)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@HM_T2}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(3).CellValue(1)
            End If
        
            'Shell Method Data
            '==================
            If UCase$(crxFormulas(iNB).Name) = "{@SM_D1}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(4).CellValue(0)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@SM_D2}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(4).CellValue(1)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@SM_T1}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(5).CellValue(0)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@SM_T2}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradient.Columns(5).CellValue(1)
            End If
        
            'Gradient
            '=========
            If UCase$(crxFormulas(iNB).Name) = "{@HDG}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradientValue.Columns(0).CellValue(1)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@HMG}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradientValue.Columns(2).CellValue(1)
            End If
            If UCase$(crxFormulas(iNB).Name) = "{@SMG}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdGradientValue.Columns(4).CellValue(1)
            End If
            
            'Average Gradient
            '=================
            If UCase$(crxFormulas(iNB).Name) = "{@AVG_G}" Then
                crxFormulas(iNB).Text = frmHornerPlot.grdAveGradient.Columns(1).CellValue(0)
            End If
        
            'Extrapolated BHT
            '=================
            If UCase$(crxFormulas(iNB).Name) = UCase$("{@ExtrapBHT1}") Then
                crxFormulas(iNB).Text = frmHornerPlot.grdTemp.Columns(1).CellValue(0)   'Extrap BHT
            End If
            If UCase$(crxFormulas(iNB).Name) = UCase$("{@ExtrapBHT2}") Then
                crxFormulas(iNB).Text = frmHornerPlot.grdTemp.Columns(1).CellValue(1)   'Horner Modified
            End If
            If UCase$(crxFormulas(iNB).Name) = UCase$("{@ExtrapBHT3}") Then
                crxFormulas(iNB).Text = frmHornerPlot.grdShell.Columns(1).CellValue(2)  'Shell Method
            End If
            If UCase$(crxFormulas(iNB).Name) = UCase$("{@ExtrapAv}") Then
                crxFormulas(iNB).Text = frmHornerPlot.grdTemp.Columns(1).CellValue(2)    'Average
            End If
        
            If crxFormulas(iNB).Text = "N/A" Then
               crxFormulas(iNB).Text = SqlChar(crxFormulas(iNB).Text)
            End If
            
        End If
    Next

Case "LQC.rpt"
    'Find out from the Wireline Header Mud what type of mud is being used.
    'If the Mud type is Oil then suppress the water base mud section.
    'If the Mud type is Water then suppress the oil base mud type section.
    'If both are present then don't suppress either section.
'    sSQL = "SELECT Mud_Type, COUNT(Mud_Type) AS CountOfMudType" _
'            & " From Wireline_Mud_Table " _
'            & " GROUP BY   Mud_Type "
            
    sSql = " SELECT     Wireline_Mud_Table.Mud_Type, COUNT(Wireline_Mud_Table.Mud_Type) AS CountOfMudType" _
           & " FROM     (Wireline_Mud_Table INNER JOIN" _
           & " Wireline_Header_Table ON Wireline_Mud_Table.WHAuto = Wireline_Header_Table.WHAuto) " _
           & " WHERE     (Wireline_Header_Table.WHAuto = " & SqlChar(frmLoggingSuite.lSuite) & ")" _
           & " GROUP BY Wireline_Mud_Table.Mud_Type"
            
            
    Set rsTemp = New ADODB.Recordset
    RWEB_Open
    rsTemp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rsTemp.ActiveConnection = Nothing
    RWEB_Close
    Select Case rsTemp.RecordCount
      Case 1
        If rsTemp!Mud_Type = "O" Then
          Set crSecRF = crReport.Sections("RFb")
          crSecRF.Suppress = True
        ElseIf rsTemp!Mud_Type = "W" Then
          Set crSecRF = crReport.Sections("RFc")
          crSecRF.Suppress = True
        End If
      Case 2
        ' water and oil - No action to take
    End Select
    Set crSecRF = Nothing
    rsTemp.Close
    Set rsTemp = Nothing
    'Check that all formulas are OK then assign the lastcasing variable.
    For iNB = 1 To crxFormulas.Count
        frmLQCSelect.prgBar.value = 70
        Call crxFormulas(iNB).Check(pBool, ppErrString)
        frmLQCSelect.prgBar.value = 80
        If pBool = True And ppErrString = "" Then
            If crxFormulas(iNB).Name = "{@LastCasing}" Then
                crxFormulas(iNB).Text = frmLQCSelect.fLastCasing
            End If
        End If
    Next
End Select

LoadLogos

If Not rsLogos.RecordCount = 0 Then
    Call BlobToFile(rsLogos!logoObject, sLogoPath)
    On Error Resume Next
    Set Picture1.Picture = LoadPicture(sLogoPath)
    On Error GoTo err_handler
    
    'Set Picture1.DataSource = rsLogos
    'Set Picture1.DataSource = Nothing
    Set CrSecPH = crReport.Sections("PHa")  ' set this section object to the page header
    Set CrSecRH = crReport.Sections("RH") ' set this section object to the report header
    LineCount = 0
    For i = 1 To CrSecPH.ReportObjects.Count 'Loop through the report objects and see if they are pictures
        If CrSecPH.ReportObjects(i).Kind = CRAXDRT.crOLEObject Then ' if it is a CrOleObject then
            Set crxOLEObject2 = CrSecPH.ReportObjects(i) 'Set the pic1 object to the Ole Report object
        End If
        If CrSecPH.ReportObjects(i).Kind = CRAXDRT.crFieldObject Then ' if it is a CrOleObject then
            Set crxFieldObject = CrSecPH.ReportObjects(i) 'Set the pic1 object to the Ole Report object
            'If crxFieldObject.Name <> "Text1" Then
            '    Set crxTextObject = Nothing
            'End If
        End If
        If CrSecPH.ReportObjects(i).Kind = CRAXDRT.crLineObject Then ' if it is a CrOleObject then
            LineCount = LineCount + 1
            If LineCount = 1 Then
                Set crxLineObject = CrSecPH.ReportObjects(i) 'Set the pic1 object to the Ole Report object
            ElseIf LineCount = 2 Then
                Set crxLineObject1 = CrSecPH.ReportObjects(i)
            End If
        End If
    Next i
    For i = 1 To CrSecRH.ReportObjects.Count 'loop through the report objects and see if they are pictures
        If CrSecRH.ReportObjects(i).Kind = CRAXDRT.crOLEObject Then ' if it is a CrOleObject then
            Set crxOLEObject1 = CrSecRH.ReportObjects(i) 'Set the pic2 object to the Ole Report object
        End If
    Next i
End If

'Dim iFoot As Integer
If ReportName = "lqc_horner_report.rpt" Then
   On Error Resume Next
   Set CrSecRFb = crReport.Sections("RFb")
   Set CrSecRFc = crReport.Sections("RFc")
   
   On Error GoTo err_handler
   
   'iFoot = crReport.Sections("RFa").Number
   'Set CrSecRFa = crReport.Sections(8)
   
   If Not (CrSecRFb Is Nothing) Then
      For i = 1 To CrSecRFb.ReportObjects.Count 'Loop through the report objects and see if they are pictures
          If CrSecRFb.ReportObjects(i).Kind = CRAXDRT.crOLEObject Then ' if it is a CrOleObject then
              Set crxOLEHorner = CrSecRFb.ReportObjects(i) 'Set the pic1 object to the Ole Report object
          End If
          'If CrSecPH.ReportObjects(i).Kind = CRAXDRT.crFieldObject Then ' if it is a CrOleObject then
          '    Set crxFieldObject = CrSecPH.ReportObjects(i) 'Set the pic1 object to the Ole Report object
          '    'If crxFieldObject.Name <> "Text1" Then
          '    '    Set crxTextObject = Nothing
          '    'End If
          'End If
          'If CrSecPH.ReportObjects(i).Kind = CRAXDRT.crLineObject Then ' if it is a CrOleObject then
          '    LineCount = LineCount + 1
          '    If LineCount = 1 Then
          '        Set crxLineObject = CrSecPH.ReportObjects(i) 'Set the pic1 object to the Ole Report object
          '    ElseIf LineCount = 2 Then
          '        Set crxLineObject1 = CrSecPH.ReportObjects(i)
          '    End If
          'End If
      Next i
   End If
   
   If Not (CrSecRFc Is Nothing) Then
      For i = 1 To CrSecRFc.ReportObjects.Count 'Loop through the report objects and see if they are pictures
          If CrSecRFc.ReportObjects(i).Kind = CRAXDRT.crOLEObject Then ' if it is a CrOleObject then
              Set crxOLEGradient = CrSecRFc.ReportObjects(i) 'Set the pic1 object to the Ole Report object
          End If
      Next i
   End If
   
   If Not (crxOLEHorner Is Nothing) Then
      frmHornerPlot.graPrint(1).Width = crxOLEHorner.Width  '* crxOLEHorner.XScaling  'CrSecRFa.Width
      frmHornerPlot.graPrint(1).Height = crxOLEHorner.Height '* crxOLEHorner.YScaling
      frmHornerPlot.graPrint(1).Refresh
      
      Set oPicHorner = New stdole.StdPicture
      Set oPicHorner = frmHornerPlot.graPrint(1).GraphPicture
      frmHornerPlot.graPrint(1).ClearGraphPicture
   End If

   If Not (crxOLEGradient Is Nothing) Then
      frmHornerPlot.graPrint(2).Width = crxOLEGradient.Width
      frmHornerPlot.graPrint(2).Height = crxOLEGradient.Height
      frmHornerPlot.graPrint(2).Refresh
      
      Set oPicGradient = New stdole.StdPicture
      Set oPicGradient = frmHornerPlot.graPrint(2).GraphPicture
      frmHornerPlot.graPrint(2).ClearGraphPicture
   End If
End If


If (ReportName = "WellSketch.rpt") Then
   On Error Resume Next
   Set CrSecSketch = crReport.Sections("RHb")

   On Error GoTo err_handler
   
   If Not (CrSecSketch Is Nothing) Then
      For i = 1 To CrSecSketch.ReportObjects.Count 'Loop through the report objects and see if they are pictures
          If CrSecSketch.ReportObjects(i).Kind = CRAXDRT.crOLEObject Then ' if it is a CrOleObject then
              Set crxOLESketch = CrSecSketch.ReportObjects(i)  'Set the pic1 object to the Ole Report object
          End If
      Next i
   End If
   
   If Not (crxOLESketch Is Nothing) Then
      If Not CrSecSketch.Suppress Then
         frmWellSketch.picPrint.Width = crxOLESketch.Width  '* crxOLEHorner.XScaling  'CrSecRFa.Width
         frmWellSketch.picPrint.Height = crxOLESketch.Height '* crxOLEHorner.YScaling
         
         Set frmWellSketch.picPrint.Picture = LoadPicture("")
         
         frmWellSketch.DrawSketch frmWellSketch.picPrint
         
         Set oPicSketch = New stdole.StdPicture
         Set frmWellSketch.picPrint.Picture = frmWellSketch.picPrint.Image
         Set oPicSketch = frmWellSketch.picPrint.Picture 'frmWLPressureData.graPrint(1).GraphPicture
      
      End If   'If Not CrSecPressure.Suppress Then
   End If   'If Not (crxOLEPressure Is Nothing) Then
End If

If (ReportName = "Platforms_Slots.rpt") Then
   On Error Resume Next
   Set CrSecSlots = crReport.Sections("RFa")

   On Error GoTo err_handler
   
   If Not (CrSecSlots Is Nothing) Then
      For i = 1 To CrSecSlots.ReportObjects.Count 'Loop through the report objects and see if they are pictures
          If CrSecSlots.ReportObjects(i).Kind = CRAXDRT.crOLEObject Then ' if it is a CrOleObject then
              Set crxOLESlots = CrSecSlots.ReportObjects(i)  'Set the pic1 object to the Ole Report object
          End If
      Next i
   End If
   
   If Not (crxOLESlots Is Nothing) Then
Dim oFrm As frmPlatform
    For lVar = 0 To Forms.Count
       If Forms(lVar).Name = "frmPlatform" Then
        Set oFrm = Forms(lVar)
        Exit For
       End If
    Next
    If Not (oFrm Is Nothing) Then
      oFrm.graSlots.Width = crxOLESlots.Width  '* crxOLEHorner.XScaling  'CrSecRFa.Width
      oFrm.graSlots.Height = crxOLESlots.Height '* crxOLESlots.YScaling
      oFrm.graSlots.Refresh
      
      Set oPicSlots = New stdole.StdPicture
      Set oPicSlots = oFrm.graSlots.GraphPicture
      oFrm.graSlots.ClearGraphPicture
    End If
    ReleaseObject oFrm
   End If
End If


If (ReportName = "WLPressures.rpt") Or (ReportName = "WLPressures_Chart.rpt") Then
   'Set CrSecPressure = crReport.reporto.Sections("RFb")
   'Set CrSecRFc = crReport.Sections("RFc")
   'iFoot = crReport.Sections("RFa").Number
   'Set CrSecRFa = crReport.Sections(8)
   
   
   If (ReportName = "WLPressures.rpt") Then
      Set objCRXSections = crReport.Sections
      
      For Each objCRXSection In objCRXSections
         Set objCRXReportObjects = objCRXSection.ReportObjects
         For Each objCRXReportObject In objCRXReportObjects
            If objCRXReportObject.Kind = crSubreportObject Then
               Set objCRXSubreportObj = objCRXReportObject
               If objCRXSubreportObj.SubreportName = "sr_WLPressure_Data.rpt" Then
                  Set objCRXSubreport = objCRXSubreportObj.OpenSubreport
                  
                  On Error Resume Next
                  Set CrSecPressure = objCRXSubreport.Sections("RFa")
                  If SuppressPressureGraph = True Then
                     CrSecPressure.Suppress = True
                     CrSecPressure.parent.Suppress = True
                     crReport.Sections("RFb").Suppress = True
                  End If
               End If
            End If
         Next
      Next
   Else
      On Error Resume Next
      Set CrSecPressure = crReport.Sections("RHb")
   End If
   
   On Error GoTo err_handler
   
   If Not (CrSecPressure Is Nothing) Then
      For i = 1 To CrSecPressure.ReportObjects.Count 'Loop through the report objects and see if they are pictures
          If CrSecPressure.ReportObjects(i).Kind = CRAXDRT.crOLEObject Then ' if it is a CrOleObject then
              Set crxOLEPressure = CrSecPressure.ReportObjects(i) 'Set the pic1 object to the Ole Report object
          End If
      Next i
   End If
   
Dim sRatioPressure As Single
Dim sRatioGamma As Single

   If Not (crxOLEPressure Is Nothing) Then
      If Not CrSecPressure.Suppress Then
         frmWLPressureData.picPrint(0).Width = crxOLEPressure.Width  '* crxOLEHorner.XScaling  'CrSecRFa.Width
         frmWLPressureData.picPrint(0).Height = crxOLEPressure.Height '* crxOLEHorner.YScaling
         
         sRatioPressure = frmWLPressureData.graPressure.Width / frmWLPressureData.picGraph.Width
      
         frmWLPressureData.graPrint(1).Width = ((crxOLEPressure.Width * sRatioPressure) \ Screen.TwipsPerPixelX) * Screen.TwipsPerPixelX
         frmWLPressureData.graPrint(1).Height = crxOLEPressure.Height
         frmWLPressureData.graPrint(1).Refresh
         frmWLPressureData.picPrint(1).Width = frmWLPressureData.graPrint(1).Width
         frmWLPressureData.picPrint(1).Height = frmWLPressureData.graPrint(1).Height
         Set frmWLPressureData.picPrint(1).Picture = frmWLPressureData.graPrint(1).GraphPicture 'frmWLPressureData.picPrint.Image
         frmWLPressureData.graPrint(1).ClearGraphPicture
         
         'Gamma Curve
         If frmWLPressureData.graGamma.Visible Then
            frmWLPressureData.graPrint(2).Width = crxOLEPressure.Width - frmWLPressureData.graPrint(1).Width
            frmWLPressureData.graPrint(2).Height = crxOLEPressure.Height
            frmWLPressureData.graPrint(2).Refresh
            frmWLPressureData.picPrint(2).Width = frmWLPressureData.graPrint(2).Width
            frmWLPressureData.picPrint(2).Height = frmWLPressureData.graPrint(2).Height
            Set frmWLPressureData.picPrint(2).Picture = frmWLPressureData.graPrint(2).GraphPicture 'frmWLPressureData.picPrint.Image
            frmWLPressureData.graPrint(2).ClearGraphPicture
         End If
         
   
   
         Set frmWLPressureData.picPrint(0).Picture = LoadPicture("")
         If frmWLPressureData.graGamma.Visible Then
            lVar = BitBlt(frmWLPressureData.picPrint(0).hDC, 0, 0, (frmWLPressureData.picPrint(2).Width / Screen.TwipsPerPixelX), (frmWLPressureData.picPrint(2).Height / Screen.TwipsPerPixelY), frmWLPressureData.picPrint(2).hDC, 0, 0, SRCCOPY)
            lVar = BitBlt(frmWLPressureData.picPrint(0).hDC, (frmWLPressureData.picPrint(2).Width / Screen.TwipsPerPixelX), 0, (frmWLPressureData.picPrint(1).Width / Screen.TwipsPerPixelX), (frmWLPressureData.picPrint(1).Height / Screen.TwipsPerPixelY), frmWLPressureData.picPrint(1).hDC, 0, 0, SRCCOPY)
            frmWLPressureData.picPrint(0).Line (frmWLPressureData.picPrint(2).Width, 0)-(frmWLPressureData.picPrint(2).Width, frmWLPressureData.picPrint(2).Height)
         Else
            lVar = BitBlt(frmWLPressureData.picPrint(0).hDC, 0, 0, (frmWLPressureData.picPrint(1).Width / Screen.TwipsPerPixelX), (frmWLPressureData.picPrint(1).Height / Screen.TwipsPerPixelY), frmWLPressureData.picPrint(1).hDC, 0, 0, SRCCOPY)
         End If
   'lVar = BitBlt(frmWLPressureData.picPrint(0).hdc, 200, 0, (frmWLPressureData.picPrint(1).Width / Screen.TwipsPerPixelX), (frmWLPressureData.picPrint(1).Height / Screen.TwipsPerPixelY), frmWLPressureData.picPrint(1).hdc, 0, 0, &HCC0020)
   
   'frmWLPressureData.picPrint(0).PaintPicture frmWLPressureData.picPrint(1), 1, 1   ', frmWLPressureData.picPrint(1).Width, frmWLPressureData.picPrint(1).Height, 0, 0, frmWLPressureData.picPrint(1).Width, frmWLPressureData.picPrint(1).Height, vbSrcCopy
   'Set frmWLPressureData.picPrint(0).Picture = frmWLPressureData.picPrint(1).Picture
           
         Set oPicPressure = New stdole.StdPicture
         Set frmWLPressureData.picPrint(0).Picture = frmWLPressureData.picPrint(0).Image
         'frmWLPressureData.picPrint(0).Visible = True
         'frmWLPressureData.picPrint(0).ZOrder 0
         'frmWLPressureData.picPrint(0).Move 0, 0
         Set oPicPressure = frmWLPressureData.picPrint(0).Picture 'frmWLPressureData.graPrint(1).GraphPicture
         'frmWLPressureData.graPrint(1).ClearGraphPicture
      
      End If   'If Not CrSecPressure.Suppress Then
   End If   'If Not (crxOLEPressure Is Nothing) Then

End If


Screen.MousePointer = vbHourglass
CRViewer1.EnableHelpButton = True
CRViewer1.EnableExportButton = True
CRViewer1.EnableCloseButton = True
CRViewer1.EnableRefreshButton = True
CRViewer1.EnableNavigationControls = True
CRViewer1.EnablePopupMenu = True
CRViewer1.EnablePrintButton = True
CRViewer1.EnableProgressControl = True
CRViewer1.EnableSearchControl = True
CRViewer1.Zoom 100
'CRViewer1.EnableSearchExpertButton = True
'CRViewer1.EnableSelectExpertButton = True
CRViewer1.EnableStopButton = True
CRViewer1.EnableAnimationCtrl = True
CRViewer1.EnableGroupTree = True
If (ReportName = "WellSketch.rpt") Then
   CRViewer1.DisplayGroupTree = False
End If
CRViewer1.EnableZoomControl = True
'crReport.CanPerformGroupingOnServer
crReport.RecordSelectionFormula = RecordSelectionFormula
If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") <> 0 Then
'   crReport.UseIndexForSpeed = False
End If
CRViewer1.ReportSource = crReport
If Not (rsLogos.EOF Or rsLogos.BOF) Then
   If Not (crxOLEObject1 Is Nothing) Then
    crxOLEObject1.Left = rsLogos.fields("LogoObject1Left").value
    crxOLEObject1.Top = rsLogos.fields("LogoObject1Top").value
    crxOLEObject1.Width = (rsLogos.fields("LogoWidth").value * Screen.TwipsPerPixelX) * _
                        ((rsLogos.fields("LogoObject1_X_Aspect_Ratio").value) / 100)
    crxOLEObject1.Height = rsLogos.fields("LogoHeight").value * Screen.TwipsPerPixelY * _
                        ((rsLogos.fields("LogoObject1_Y_Aspect_Ratio").value) / 100)
   End If
   
   If Not (crxOLEObject2 Is Nothing) Then
    crxOLEObject2.Left = rsLogos.fields("LogoObject2Left").value
    crxOLEObject2.Top = rsLogos.fields("LogoObject2Top").value
    crxOLEObject2.Width = rsLogos.fields("LogoWidth").value * Screen.TwipsPerPixelX * _
                        ((rsLogos.fields("LogoObject2_X_Aspect_Ratio").value) / 100)
    crxOLEObject2.Height = rsLogos.fields("LogoHeight").value * Screen.TwipsPerPixelY * _
                        ((rsLogos.fields("LogoObject2_Y_Aspect_Ratio").value) / 100)
    'crxOLEObject2.XScaling = ((rsLogos.Fields("LogoObject2_X_Aspect_Ratio").Value) / 100)
    'crxOLEObject2.YScaling = rsLogos.Fields("LogoObject2_Y_Aspect_Ratio").Value / 100
    'crxOLEObject1.XScaling = ((rsLogos.Fields("LogoObject1_X_Aspect_Ratio").Value) / 100)
    'crxOLEObject1.YScaling = rsLogos.Fields("LogoObject1_Y_Aspect_Ratio").Value / 100
   End If
End If
x = crReport.Sections("RH").MinimumHeight
crReport.Sections("RH").Height = x + 200
x = crReport.Sections("PH").MinimumHeight
crReport.Sections("PH").Height = x + 100
Dim NewX As Long
If Not (rsLogos.EOF Or rsLogos.BOF) Then
   
  If Not (crxOLEObject2 Is Nothing) Then
   NewX = crxOLEObject2.Left + crxOLEObject2.Width + 100
  End If
   If Not (crxFieldObject Is Nothing) Then
      crxFieldObject.Left = NewX
   End If
   If LineCount = 1 Then
      If Not (crxLineObject Is Nothing) Then
         crxLineObject.Left = NewX
      End If
   ElseIf LineCount = 2 Then
      If Not (crxLineObject Is Nothing) Then
         crxLineObject.Left = NewX
      End If
      If Not (crxLineObject1 Is Nothing) Then
         crxLineObject1.Left = NewX
      End If
   End If
End If

'Dim fso As New FileSystemObject
'Dim tn As String
'Dim strm As TextStream
'
'tn = fso.GetTempName
'Set strm = fso.CreateTextFile(tn)
'
'OutputFormulas crReport, strm
'
'strm.Close
'
'MsgBox tn



crxApplication.SetMorePrintEngineErrorMessages True
CRViewer1.ViewReport
Screen.MousePointer = vbDefault

exit_sub:
   ReleaseObject objCRXSections
   ReleaseObject objCRXSection
   ReleaseObject objCRXReportObjects
   ReleaseObject objCRXReportObject
   ReleaseObject objCRXSubreportObj
   ReleaseObject objCRXSubreport
   ReleaseObject rsTemp
   RWEB_Close
 
  Exit Sub

err_handler:
   If LogErrorResult(Err.Number, Err.Description, Me.Name & ".Form_Load") = vbCancel Then
      RetVal = Cancel
      Resume exit_sub
   Else
      RetVal = Cancel
      Resume Next 'exit_sub
   End If
End Sub



Private Sub OutputFormulas(rpt As CRAXDRT.Report, out As TextStream)
    Dim ffd As FormulaFieldDefinition
    
    For Each ffd In rpt.FormulaFields
        out.WriteLine "Name: " & ffd.Name & ", Text: " & ffd.Text
    Next ffd
    
    Dim sect As CRAXDRT.Section
    For Each sect In rpt.Sections
        Dim ro As Object
        For Each ro In sect.ReportObjects
            If ro.Kind = crSubreportObject Then
                out.WriteLine "Subreport:"
                OutputFormulas ro.OpenSubreport, out
                out.WriteLine
            End If
        Next ro
    Next sect
End Sub


Private Sub Form_Resize()
On Error GoTo err_handler
CRViewer1.Top = 0
CRViewer1.Left = 0
CRViewer1.Height = ScaleHeight
CRViewer1.Width = ScaleWidth

exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Resize"
  Resume exit_sub

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo err_handler

'Set crxApplication = Nothing
'Set crReport = Nothing

'Set m_Report = Nothing

'If Not (crxBlobObject Is Nothing) Then Set crxBlobObject = Nothing
'If Not (crxSection Is Nothing) Then Set crxSection = Nothing
'If Not (crxArea Is Nothing) Then Set crxArea = Nothing

'If Not (crxOLEObject1 Is Nothing) Then Set crxOLEObject1 = Nothing
'If Not (crxOLEObject2 Is Nothing) Then Set crxOLEObject2 = Nothing
'If Not (CrSecRH Is Nothing) Then Set CrSecRH = Nothing
'If Not (CrSecPH Is Nothing) Then Set CrSecPH = Nothing
'If Not (CrSecs Is Nothing) Then Set CrSecs = Nothing
'If Not (crxDatabaseTable Is Nothing) Then Set crxDatabaseTable = Nothing
'If Not (crxFormulas Is Nothing) Then Set crxFormulas = Nothing
'If Not (crxFormula Is Nothing) Then Set crxFormula = Nothing
'If Not (crxFieldObject Is Nothing) Then Set crxFieldObject = Nothing
'If Not (crxLineObject Is Nothing) Then Set crxLineObject = Nothing
'If Not (crxLineObject1 Is Nothing) Then Set crxLineObject = Nothing
'If Not (crxTextObject Is Nothing) Then Set crxTextObject = Nothing
'

ReleaseObject rsLogos ' As ADODB.Recordset
ReleaseObject CrSecRH ' As CRAXDRT.Section
ReleaseObject CrSecPH ' As CRAXDRT.Section
ReleaseObject CrSecRFb ' As CRAXDRT.Section
ReleaseObject CrSecRFc ' As CRAXDRT.Section
ReleaseObject crSecRF ' As CRAXDRT.Section
ReleaseObject CrSecs ' As CRAXDRT.Sections
ReleaseObject crxDatabaseTable ' As CRAXDRT.DatabaseTable
ReleaseObject crxFormulas ' As CRAXDRT.FormulaFieldDefinitions
ReleaseObject crxFormula ' As CRAXDRT.FormulaFieldDefinition
ReleaseObject crxOLEObject1 ' As CRAXDRT.OLEObject
ReleaseObject crxOLEObject2 ' As CRAXDRT.OLEObject
ReleaseObject crxFieldObject ' As CRAXDRT.FieldObject
ReleaseObject crxLineObject ' As CRAXDRT.LineObject
ReleaseObject crxLineObject1 ' As CRAXDRT.LineObject
ReleaseObject crxTextObject ' As CRAXDRT.TextObject



ReleaseObject CrSecPressure ' As CRAXDRT.Section
ReleaseObject CrSecSketch  ' As CRAXDRT.Section

ReleaseObject crxOLEPressure ' As CRAXDRT.OLEObject
ReleaseObject crxOLEHorner ' As CRAXDRT.OLEObject
ReleaseObject crxOLEGradient ' As CRAXDRT.OLEObject
ReleaseObject crxOLESketch  ' As CRAXDRT.OLEObject

ReleaseObject oPicHorner ' As stdole.StdPicture
ReleaseObject oPicGradient ' As stdole.StdPicture
ReleaseObject oPicPressure ' As stdole.StdPicture
ReleaseObject oPicSketch  ' As stdole.StdPicture

ReleaseObject crReport
ReleaseObject crxApplication

exit_sub:
  Exit Sub

err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Form_Unload"
  Resume exit_sub
End Sub


Private Sub LoadLogos()
Dim sSql As String

    sSql = " SELECT      LogoPath, LogoObject, LogoObjectComments, LogoWidth, LogoHeight, ReportName," _
        & "              LogoObject1Top,LogoObject1Left,LogoObject1_X_Aspect_Ratio, LogoObject1_Y_Aspect_Ratio, " _
        & "              LogoObject2Top,LogoObject2Left,LogoObject2_X_Aspect_Ratio, LogoObject2_Y_Aspect_Ratio " _
        & "  FROM        Logos,LU_Reports " _
        & "  WHERE   Logos.LogoID = LU_Reports.LogoID " _
        & "  AND       ReportName = " & SqlChar(ReportName)
    Set rsLogos = New ADODB.Recordset
    rsLogos.CursorLocation = adUseClient
    
    RWEB_Open
    rsLogos.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
    Set rsLogos.ActiveConnection = Nothing
    RWEB_Close
End Sub


Function ChangeSQLString(ByVal aSQL As String)
Dim sFROM As String
Dim sWHERE As String
Dim sQry As String
Dim iFrom As Long
Dim iWhere As Long
Dim iStripStart As Long
Dim iStripEnd As Long
   
      iFrom = InStr(1, aSQL, "FROM" & vbCrLf)
      If iFrom > 0 Then
         sQry = Left$(aSQL, iFrom - 1)
         
         iWhere = InStr(iFrom, aSQL, "WHERE" & vbCrLf)
         sFROM = Mid$(aSQL, iFrom, iWhere - iFrom - 1)
         sWHERE = Mid$(aSQL, iWhere)
         
         Do While InStr(1, sWHERE, "*=") > 0
            iStripStart = InStr(1, sWHERE, "*=") - 2
            Do While Mid$(sWHERE, iStripStart, 1) <> vbLf And Mid$(sWHERE, iStripStart, 1) <> " "
               If iStripStart = 1 Then
                  Exit Do
               Else
                  iStripStart = iStripStart - 1
               End If
            Loop
            
            iStripEnd = InStr(1, sWHERE, "*=") + 3
            
            Do While Mid$(sWHERE, iStripEnd, 1) <> vbCr And Mid$(sWHERE, iStripEnd, 1) <> " "
               If iStripEnd = Len(sWHERE) Then
                  Exit Do
               Else
                  iStripEnd = iStripEnd + 1
               End If
            Loop
            
            sWHERE = Left$(sWHERE, iStripStart) + Mid$(sWHERE, iStripEnd + 1)
         Loop
      
      End If
   
      sWHERE = Replace(sWHERE, vbCr, " ")
      sWHERE = Replace(sWHERE, vbLf, " ")
      If Trim$(UCase(sWHERE)) = "WHERE" Then
         sWHERE = ""
      End If
   
   aSQL = sQry & " " & sFROM & " " & sWHERE
   
   ChangeSQLString = aSQL
End Function
