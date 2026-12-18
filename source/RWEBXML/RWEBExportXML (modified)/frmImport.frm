VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "Comdlg32.ocx"
Begin VB.Form frmImport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB Data Import"
   ClientHeight    =   5610
   ClientLeft      =   2655
   ClientTop       =   3870
   ClientWidth     =   6030
   Icon            =   "frmImport.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame fmeResults 
      Caption         =   "Results"
      Height          =   1005
      Left            =   150
      TabIndex        =   15
      Top             =   4395
      Visible         =   0   'False
      WhatsThisHelpID =   3045
      Width           =   5730
      Begin VB.Label lblUpdated 
         Caption         =   "421"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   3810
         TabIndex        =   23
         Top             =   570
         Width           =   1215
      End
      Begin VB.Label lblErrors 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   3810
         TabIndex        =   22
         Top             =   225
         Width           =   1215
      End
      Begin VB.Label lblInserted 
         Caption         =   "152"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   1440
         TabIndex        =   21
         Top             =   570
         Width           =   1215
      End
      Begin VB.Label lblProcessed 
         Caption         =   "765/806"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1440
         TabIndex        =   20
         Top             =   225
         Width           =   1215
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Updated:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2790
         TabIndex        =   19
         Top             =   570
         Width           =   870
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Errors:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2790
         TabIndex        =   18
         Top             =   225
         Width           =   870
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Inserted:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   225
         TabIndex        =   17
         Top             =   570
         Width           =   1050
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Processed:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   225
         TabIndex        =   16
         Top             =   225
         Width           =   1050
      End
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   825
      Top             =   3525
   End
   Begin VB.CommandButton btnViewImportLog 
      Caption         =   "View Log"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   2340
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmImport.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3240
      UseMaskColor    =   -1  'True
      WhatsThisHelpID =   3012
      Width           =   1095
   End
   Begin VB.PictureBox picControlContainer 
      Height          =   2145
      Left            =   0
      ScaleHeight     =   2085
      ScaleWidth      =   6525
      TabIndex        =   4
      Top             =   0
      Width           =   6585
      Begin VB.CheckBox chkAllowUpdateView 
         Caption         =   "Allow updates view"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   600
         TabIndex        =   24
         Top             =   1875
         WhatsThisHelpID =   3046
         Width           =   4140
      End
      Begin VB.CheckBox chkAllowUpdates2LU 
         Caption         =   "Allow updates to lookup tables"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   600
         TabIndex        =   14
         Top             =   1620
         WhatsThisHelpID =   3046
         Width           =   4140
      End
      Begin VB.CommandButton cmdBrowse 
         Caption         =   "..."
         Height          =   270
         Left            =   5385
         TabIndex        =   13
         Top             =   1230
         WhatsThisHelpID =   3047
         Width           =   330
      End
      Begin VB.TextBox txtFilename 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2160
         TabIndex        =   12
         Top             =   1215
         Width           =   3105
      End
      Begin VB.ComboBox cboImportDB 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   840
         WhatsThisHelpID =   3044
         Width           =   3105
      End
      Begin VB.Label Label3 
         Caption         =   "XML File:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   600
         TabIndex        =   11
         Top             =   1275
         Width           =   1410
      End
      Begin VB.Label lblInfoDest 
         AutoSize        =   -1  'True
         Caption         =   "Information Destination  "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   330
         TabIndex        =   8
         Top             =   210
         WhatsThisHelpID =   3014
         Width           =   1785
      End
      Begin VB.Line linInfoDestBot 
         BorderColor     =   &H80000014&
         X1              =   1110
         X2              =   5070
         Y1              =   270
         Y2              =   270
      End
      Begin VB.Line linInfoDestTop 
         BorderColor     =   &H80000010&
         X1              =   1110
         X2              =   4920
         Y1              =   240
         Y2              =   240
      End
      Begin VB.Label Label1 
         Caption         =   "Database Server:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   600
         TabIndex        =   7
         Top             =   540
         WhatsThisHelpID =   3048
         Width           =   1485
      End
      Begin VB.Label Label2 
         Caption         =   "Database:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   600
         TabIndex        =   6
         Top             =   900
         Width           =   1485
      End
      Begin VB.Label lblDBServer 
         Caption         =   "(Server)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2160
         TabIndex        =   5
         Top             =   540
         WhatsThisHelpID =   3015
         Width           =   2775
      End
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "Close"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   2970
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmImport.frx":057C
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3240
      UseMaskColor    =   -1  'True
      WhatsThisHelpID =   3016
      Width           =   1095
   End
   Begin VB.CommandButton btnImport 
      Caption         =   "Import"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   1710
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmImport.frx":115E
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3240
      UseMaskColor    =   -1  'True
      WhatsThisHelpID =   3017
      Width           =   1095
   End
   Begin MSComDlg.CommonDialog dlgFile 
      Left            =   105
      Top             =   3450
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   285
      Left            =   180
      TabIndex        =   3
      Top             =   3675
      WhatsThisHelpID =   3018
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label lblProcess 
      Caption         =   "Processing..."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   210
      TabIndex        =   10
      Top             =   2250
      Width           =   5715
   End
End
Attribute VB_Name = "frmImport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
' ##MODULE_EXAMPLEINTRO No example required for this form.
' ##MODULE_REMARKS It is important that the Import button is not enabled unless the user has authenticated to the selected database. Even though authentication is handled externally, by being lax with the enabling of the Import button we can inadvertantly allow non-authenticated users to modify a database to which they should have no access.
' ##MODULE_SUMMARY This form is displayed when selecting import conditions, as well as presenting progress during the import itself and for displaying a summary of import results.

Private IsFormLoaded As Boolean

Private sImportDistributor As String
Private sImportPublication As String

Private lNavErrNo As Long
Private sNavErrSrc As String
Private sNavErrDesc As String
Private sNavErrHelpFile As String
Private lNavErrCtx As Long

Private sNavText As String
Private blnChangedDB As Boolean
Private objSecFacade As PDSISecurity2.clsSecurityFacade
'
Private LoginUser As PDSISecurity2.clsLogin  'Login
'

'=============================================================
'btnCancel_Click
'=============================================================
Private Sub btnCancel_Click()
   Unload Me
End Sub


'=============================================================
'btnImport_Click
'Created By: Rob Francis
'Creation date: 3 May 2006
'=============================================================
' ##SUMMARY Checks for empty text field and that the file exists before actually beginning the import.
' ##RETURNS Nothing
' ##REMARKS None
Private Sub btnImport_Click()
Dim objFS As New FileSystemObject
    ' ##Checks for empty text field
    If txtFilename = "" Then
        MsgBox "The filename field cannot be empty.", vbExclamation, "No filename specified."
        btnImport.Enabled = False
    Else
        ' ##Checks that file exists
        If objFS.FileExists(txtFilename) = False Then
            MsgBox "The file specified does not exist.", vbExclamation, "File not found."
        Else
            ' ##Start importing file process
            BeginImport txtFilename
        End If
    End If
End Sub


'=============================================================
'BeginImport
'=============================================================
' ##SUMMARY Start the process of preparing to import the XML file.
' ##RETURNS Nothing
' ##REMARKS This function does not actually process the XML file. It begins the process of importing which is really a lot a preparation work and integrity checks.
' ##EXAMPLEINTRO BeginImport txtFilename
' ##PARAM strFile2Import Optional text string that contains the name of the XML file being processed. If this filename is not passed then a common file open dialog is presented to the user.
Private Sub BeginImport(Optional ByVal strFile2Import As String = "")
Dim oDOM As MSXML2.DOMDocument
Dim oNode As IXMLDOMNode
Dim oElements As IXMLDOMNodeList
Dim sSQL As String
Dim sColumnList As String
Dim sColumnValList As String
Dim sImportFileName As String
Dim sSourceDistributor As String
Dim sSourcePublication As String
Dim bImportingReportTemplate As Boolean
Dim sRptTemplateName As String
Dim sRptReportTitle As String
Dim rs As ADODB.Recordset
Dim bWellExists As Boolean
Dim sDeleteID As String
Dim strError As String
Dim intCount As Integer
On Error Resume Next

    ' ## Initialize global (public) variables
    modImpExp.nErrors = 0
    modImpExp.nInserted = 0
    modImpExp.nUpdated = 0
    modMain.lngSuperRowCount = 0
    modMain.blnAlwaysUpdate = False
    
    ' ## Clear all items in the collection (if any)
    For intCount = modMain.colSpecialCaseBasins.Count To 1 Step -1
        modMain.colSpecialCaseBasins.Remove intCount
    Next
    
    ' ## Hide the results frame for now
    fmeResults.Visible = False

    ' ## Disable objects on form
    EnableObjectsOnImportForm False

    ' ## Get the filename to import from
    If strFile2Import = "" Then
        sImportFileName = GetXMLFilenameWithDialog
    Else
        sImportFileName = strFile2Import
    End If

    ' ## Check if user cancelled the selection of a file
    If sImportFileName = "" Then GoTo exit_sub



    ' ## ## ## PreBeginImport
    ' ## ## ## added by Arnold 20110107
    Dim choosenFileName As String
    
    choosenFileName = sImportFileName
    
    objViewExpImp.PreBeginImport sImportFileName
    sImportFileName = objViewExpImp.XMLFile1
    
    ' ## ## ## End of PreBeginImport




    ' ## Open the database connection using global settings
    ConnectionOpen cnImp

    ' ## Create an XML object to store the entire XML import file
    Set oDOM = New DOMDocument
    oDOM.async = False
    oDOM.resolveExternals = False
    oDOM.Load sImportFileName
    
    ' ## check if XML file loaded at all
    If oDOM.childNodes.length = 0 Then
        ' ## Collect error information as text
        strError = "Could not load in the XML file." & vbCrLf & vbCrLf
        strError = strError & "Line: " & oDOM.parseError.Line
        strError = strError & " Position: " & oDOM.parseError.linepos
        strError = strError & vbCrLf
        strError = strError & "Reason: " & oDOM.parseError.reason
        strError = strError & vbCrLf
        strError = strError & "Problem line: " & oDOM.parseError.srcText
        
        ' ## If bad character then can we help user by suggesting a different encoding type?
        If Left(oDOM.parseError.reason, 47) = "An invalid character was found in text content." Then
            Load frmEncoding
            frmEncoding.SetErrorMsg (strError)
            frmEncoding.SetFilename sImportFileName
            frmEncoding.Show vbModal, Me
            If modMain.blnRetryImport Then BeginImport modMain.strImportFileName
            GoTo exit_sub
        Else
            MsgBox strError, vbExclamation, "File Not Loaded"
            GoTo exit_sub
        End If
        
    End If

    ' ## Determine the number of rows loaded into our XML object
    modImpExp.nExportedDataRows = CLng(GetTextFromXMLObject(oDOM, "EXPORT_COUNT", "RowCount"))

    ' ## Retrieve Dist/Pub details from Destination DB and assign results to
    ' ## global variables sImportDistributor and sImportPublication
    GetImport_Distributor_Publication

    ' ## Retrieve Dist/Pub details from Source XML
    sSourceDistributor = GetTextFromXMLObject(oDOM, "RWEB_Distributor", "Distributor")
    sSourcePublication = GetTextFromXMLObject(oDOM, "RWEB_Publication", "Publication")

    ' ## Check if replication is used on the destination database
    If sImportDistributor <> "" And sImportPublication <> "" Then
        ' ## Check for importing back into the original source
        If sImportDistributor = sSourceDistributor Then
            MsgBox "Import is unable to continue as the Source and Destination data sources " _
            & "appear to be from the same replica set.", vbExclamation + vbOKOnly, "Import Data Cancelled"
            GoTo exit_sub
        End If
    End If

    ' ## Check if importing Report Template and if so get the name and title
    bImportingReportTemplate = IsReportTemplateImported(oDOM, sRptTemplateName, sRptReportTitle)

    ' ## Set the ID of the old report template that needs to be later deleted. If the user decides that
    ' ## they don't want to overwrite the existing report template then exit the subroutine.
    Dim blnExit As Boolean
    blnExit = False
    sDeleteID = GetReportTemplateIDToDelete(bImportingReportTemplate, sRptTemplateName, blnExit)
    If blnExit Then GoTo exit_sub

    ' ## Check if the well exists in the destination database (or there is no source well to check)
    Dim sImportWellName As String
    bWellExists = DoesWellExist(oDOM, sImportWellName)
    If Not bWellExists Then
        MsgBox "The import process is unable to continue as the required well '" & sImportWellName _
        & "' does not exist in the database.", vbExclamation, "R-WEB Import"
        GoTo exit_sub
    End If
    
    Dim strWellID As String
    strWellID = GetWellIDFromXMLDocument(oDOM)
    If Trim$(strWellID) <> "" Then
        If Not CanImportWell(strWellID) Then
            MsgBox "You don't have sufficient rights to perform this operation.", vbExclamation
            GoTo exit_sub
        End If
    End If
    
    Dim isNewWell As Boolean
    isNewWell = Not IsWellIDExistInDatabase(strWellID)
    '***********************************************************
    ' ## Everything is prepared. Now to actually process importing the data.

        ProcessImportRoutine oDOM, sDeleteID

    '***********************************************************
    
    
    ' ## ## ## Imported view using .net component
    ' ## ## ## added by Arnold 20110107
    
        objViewExpImp.ImportViewData (chkAllowUpdateView.Value = vbChecked)
        
        'to refresh information after importing view data
        lblProcessed.Caption = CStr(modMain.lngSuperRowCount) & "/" & CStr(modImpExp.nExportedDataRows)
        lblInserted.Caption = CStr(modImpExp.nInserted)
        lblErrors.Caption = CStr(modImpExp.nErrors)
        lblUpdated.Caption = CStr(modImpExp.nUpdated)
    
    ' ## ## ## End of addition
    
    
    If Trim$(strWellID) <> "" And isNewWell = True Then
        PopulateUserPermissionsForNewWell strWellID
    End If
    
exit_sub:
    ' ## Clean up and reset form back to normal
    ProgressBar1.Visible = False
    EnableObjectsOnImportForm True
End Sub

Private Sub PopulateUserPermissionsForNewWell(ByRef WellID As String)
    
    'create default security
    Dim objFacade As clsSecurityFacade, objSecMngr As clsSecurityManager
    Set objFacade = New clsSecurityFacade
    objFacade.Init cnImp.ConnectionString
    Set objSecMngr = objFacade.GetSecurityManager()
    objSecMngr.CreateUserDefaultPermissionForWell WellID

End Sub

'==========================================================================
'ProcessImportRoutine
'Date created: 29th March 2006
'Created by: Rob Francis
'==========================================================================
' ##SUMMARY Process the importing of data.
' ##RETURNS Nothing
' ##REMARKS None
' ##EXAMPLEINTRO None
' ##PARAM oDOM Microsoft XML Document object that contains our XML file contents.
' ##PARAM strRTDeleteID Text string that contains the report template ID to be deleted/overwritten.
Private Sub ProcessImportRoutine(ByRef oDOM As MSXML2.DOMDocument, ByVal strRTDeleteID As String)
Dim oTables As IXMLDOMNode
Dim oTable As IXMLDOMNode
Dim lVar As Long


    ' ## Set the progress bar and label for user feedback
    ProgressBar1.Min = 0
    ProgressBar1.Value = 0
    ProgressBar1.Max = 100
    lblProcess.Caption = "Processing..."
    lblProcess.Visible = True
    ProgressBar1.Visible = True
    fmeResults.Visible = False
    DoEvents
    
    ' ## Remove obsolete report template if one exists
    If strRTDeleteID <> "" Then
        NavDeleteForeignKey "RPT_Template", strRTDeleteID, 0, False, True
    End If
    
    ' ## Open up a text file for writing to the logs
    modLogFile.InitImportLogFile ("ERROR")
    modLogFile.InitImportLogFile ("INSERT")
    modLogFile.InitImportLogFile ("UPDATE")
    
    ' ## Should be at root
    Set oTables = oDOM.childNodes(oDOM.childNodes.length - 1)
    
    ' ## Refresh automatically
    Timer1.Enabled = True
    
    ' ## Loop through all of the tables
    On Error GoTo err_badxml
    For lVar = 0 To oTables.childNodes.length - 1
        ' ## Set a XML object to hold the current table
        Set oTable = oTables.childNodes(lVar)
        
        ' ## Make sure the current table is not stats, replication or the well
        If (oTable.nodeName <> "EXPORT_COUNT") And _
        (oTable.nodeName <> "RWEB_Distributor") And _
        (oTable.nodeName <> "RWEB_Publication") And _
        (oTable.nodeName <> "RWEB_Well") Then
            ' ## Import the information in the current table
            modImpExp.ImportNode oTable
        End If
    Next
    
    ' ## Stop automatic refresh
    Timer1.Enabled = False
   
    ' ## Close the text file for writing to the log
    modLogFile.FinishErrorLog
    modLogFile.FinishInsertLog
    modLogFile.FinishUpdateLog

    ' ## Display the progressbar and label as finished/completed
    ProgressBar1.Value = ProgressBar1.Max
    ProgressBar1.Refresh
    DoEvents
    
    ' ## Now hide the progress bar and display the totals
    fmeResults.Top = 2205
    fmeResults.Left = 150
    lblProcessed.Caption = CStr(modMain.lngSuperRowCount) & "/" & CStr(modImpExp.nExportedDataRows)
    lblInserted.Caption = CStr(modImpExp.nInserted)
    lblErrors.Caption = CStr(modImpExp.nErrors)
    lblUpdated.Caption = CStr(modImpExp.nUpdated)
    
    fmeResults.Visible = True
    lblProcess.Visible = False
    ProgressBar1.Visible = False
    

    ' ## Enable the button so the user can view the import log text file
    btnViewImportLog.Enabled = True
    
exit_sub:
    ' ## Exit this subroutine
    Exit Sub
    
err_badxml:
    ' ## Created this to handle exceptions gracefully.  PB and RF  16-01-2006
    If Err.Number = 91 Then
        ' ## This handles 'Object or with variable not set' errors
        ' ## Mostly to catch 'oTables.childNodes.length' not being set correctly.
        MsgBox "Invalid XML File - File may contain illegal XML characters." & vbCrLf & "Contact PDSI Support for assistance.", vbInformation, "R-WEB XML Parsing Error"
        lblProcess.Visible = False
        GoTo exit_sub
    Else
        ' ## All other exceptions like Nulls.
        Resume Next
    End If
End Sub



'==========================================================================
'EnableObjectsOnImportForm
'Date created: 29th March 2006
'Created by: Rob Francis
'==========================================================================
' ##SUMMARY Give the user feedback (hourglass) and prevent further selections being made simultaneously which may conflict by disabling objects.
' ##RETURNS Nothing
' ##REMARKS Also sets the mouse pointer to an arrow or hourglass depending on whether objects are enabled or not.
' ##EXAMPLEINTRO EnableObjectsOnImportForm True
' ##PARAM blnEnable Boolean value indicating whether the objects are to be enabled or disabled.
Private Sub EnableObjectsOnImportForm(ByVal blnEnable As Boolean)
    ' ## Change mouse cursor
    If blnEnable Then
        Screen.MousePointer = vbDefault
    Else
        Screen.MousePointer = vbHourglass
    End If
    
    ' ## Disable/Enable objects
   picControlContainer.Enabled = blnEnable
   btnViewImportLog.Enabled = blnEnable
   Me.Enabled = blnEnable
   btnCancel.Enabled = blnEnable
   btnImport.Enabled = blnEnable
   chkAllowUpdates2LU.Enabled = blnEnable
   chkAllowUpdateView.Enabled = blnEnable
End Sub


'==========================================================================
'GetXMLFilenameWithDialog
'Date created: 29th March 2006
'Created by: Rob Francis
'==========================================================================
' ##SUMMARY Retreives the filename of the XML file from the user.
' ##RETURNS Text string that contains the XML file name.
' ##REMARKS Instead of always starting in the R-WEB folder, the code will now remember the last used folder to make multiple imports easier for the user. The last used directory is "forgotten" when the program is restarted.
' ##EXAMPLEINTRO strFileName = GetXMLFilenameWithDialog()
Private Function GetXMLFilenameWithDialog() As String
Static blnNotFirstTime As Boolean
On Error GoTo Cancelled

    ' ## Prepare the filename dialog and catch error if user cancels
    dlgFile.CancelError = True
    dlgFile.DefaultExt = "xml"
    dlgFile.DialogTitle = "Select XML Import File to Load"
    dlgFile.Filter = "XML Files (*.xml)|*.xml"
    
    ' ## Set the initial directory. This should only be set the first time and
    ' ## then use the last directory chosen by the user.
    If blnNotFirstTime Then
        dlgFile.InitDir = App.Path
        blnNotFirstTime = True
    End If
    
    ' ## Display the filename dialog to the user
    dlgFile.ShowOpen
    
    ' ## Return the result of the filename dialog
    GetXMLFilenameWithDialog = dlgFile.FileName
    Exit Function
    
Cancelled:
    ' ## Dialog cancelled
    GetXMLFilenameWithDialog = ""
End Function


'==========================================================================
'GetTextFromXMLObject
'Date created: 29th March 2006
'Created by: Rob Francis
'==========================================================================
' ##SUMMARY Gets a specific piece of text information from the XML object that was populated by the XML import file.
' ##RETURNS Text string containing the value of the requested XML item.
' ##REMARKS None
' ##EXAMPLEINTRO strImportWellName = GetTextFromXMLObject(oDOM, "RWEB_Well", "WellName")
' ##EXAMPLEINTRO strImportWellID = GetTextFromXMLObject(oDOM, "RWEB_Well", "WellID")
' ##PARAM oDOM Microsoft XML Document object that contains our XML file contents.
' ##PARAM strTagName Text string that contains the name of the element.
' ##PARAM strNamedItem Text string that contains the name of the required text field. Note that this item should be an attribute of the element strTagName.)
Private Function GetTextFromXMLObject(ByRef oDOM As MSXML2.DOMDocument, ByVal strTagName As String, ByVal strNamedItem As String) As String
Dim oNode As IXMLDOMNode
Dim oElements As IXMLDOMNodeList
Dim strResult As String
On Error Resume Next

    ' ## Initialize the result
    strResult = ""
    
    ' ## Extract data from the XML object
    Set oElements = oDOM.documentElement.getElementsByTagName(strTagName)
    If Not (oElements Is Nothing) Then
       Set oNode = oElements.Item(0)
       If Not (oNode Is Nothing) Then
          Set oNode = oNode.Attributes.getNamedItem(strNamedItem)
          strResult = oNode.Text
       End If
    End If
    
    ' ## Return result
    GetTextFromXMLObject = strResult
End Function


'==========================================================================
'DoesWellExist
'Date created: 29th March 2006
'Created by: Rob Francis
'==========================================================================
' ##SUMMARY Checks to see if the well extracted from the XML object exists in the destination database and return true if it does or false otherwise.
' ##RETURNS Boolean value indicating if the well exists (True) or not (False).
' ##REMARKS The default is that it does not exist.
' ##EXAMPLEINTRO None
' ##PARAM oDOM Microsoft XML Document object that contains our XML file contents.
' ##PARAM sImportWellName Text string that contains the well name to look for.
Private Function DoesWellExist(ByRef oDOM As MSXML2.DOMDocument, ByRef sImportWellName As String) As Boolean
Dim sImportWellID As String
Dim strSQL As String
Dim blnResult As Boolean
Dim rs As ADODB.Recordset

    ' ## Initialize the result
    blnResult = False
    
    ' ## Retrieve Well details from Source XML
    sImportWellName = GetTextFromXMLObject(oDOM, "RWEB_Well", "WellName")
    sImportWellID = GetTextFromXMLObject(oDOM, "RWEB_Well", "WellID")
    
    If sImportWellID <> "" Then
        ' ## Check if required Well exists
        strSQL = "SELECT Well FROM Well_Table WHERE Seq=" & SqlChar(sImportWellID)
        Set rs = New ADODB.Recordset
        
        ' ## Open the database connection if it is not already open
        modMain.ConnectionOpen cnImp
        
        ' ## Execute the SQL statement
        rs.Open strSQL, cnImp, adOpenForwardOnly, adLockReadOnly, adCmdText
        
        ' ## Check the result
        If rs.State = adStateOpen Then
           If Not rs.EOF Then
              If Not IsNull(rs.Fields(0).Value) Then blnResult = True
           End If
        End If
    Else
        ' ## There is no well specified so it is the same as if it did exist
        blnResult = True
    End If
   
    ' ## Return result
    DoesWellExist = blnResult
End Function


'==========================================================================
'IsReportTemplateImported
'Date created: 29th March 2006
'Created by: Rob Francis
'==========================================================================
' ##SUMMARY Checks to see if a report template is imported. Also returns the report template name and title if a report template is being imported.
' ##RETURNS Boolean value indicating if the report template is imported (True) or not (False).
' ##REMARKS None
' ##EXAMPLEINTRO None
' ##PARAM oDOM Microsoft XML Document object that contains our XML file contents.
' ##PARAM sRptTemplateName Text string variable that will contain the name of the report template.
' ##PARAM sRptReportTitle Text string variable that will contain the title of the report template.
Private Function IsReportTemplateImported(ByRef oDOM As MSXML2.DOMDocument, _
ByRef sRptTemplateName As String, ByRef sRptReportTitle As String) As Boolean
Dim oNode As IXMLDOMNode
Dim oRptTemplateHdr As IXMLDOMNode
Dim oElements As IXMLDOMNodeList
Dim blnResult As Boolean

    ' ## Initialize the result and the report template title and name
    blnResult = False
    sRptTemplateName = ""
    sRptReportTitle = ""
    
    Set oElements = oDOM.documentElement.getElementsByTagName("RPT_Template")
    If Not (oElements Is Nothing) Then
        ' ## We are importing a report template so indicate true in result
        If oElements.length > 0 Then blnResult = True
        
        Set oNode = oElements.Item(0)
        If Not (oNode Is Nothing) Then
            If oNode.childNodes.length > 0 Then
                Set oRptTemplateHdr = oNode.childNodes(0)
                If Not (oRptTemplateHdr Is Nothing) Then
                    ' ## Get the report template name
                    Set oNode = oRptTemplateHdr.Attributes.getNamedItem("TemplateName")
                    If Not (oNode Is Nothing) Then
                        sRptTemplateName = oNode.nodeValue
                    End If
                    
                    ' ## Get the report template title
                    Set oNode = oRptTemplateHdr.Attributes.getNamedItem("ReportTitle")
                    If Not (oNode Is Nothing) Then
                        sRptReportTitle = oNode.nodeValue
                    End If
                End If
            End If
        End If
    End If
    
    ' ## Return result
    IsReportTemplateImported = blnResult
End Function


'==========================================================================
'GetReportTemplateIDToDelete
'Date created: 29th March 2006
'Created by: Rob Francis
'==========================================================================
' ##SUMMARY Checks to see if a report template is imported via one of its parameters
' ##SUMMARY and if so it determines if the report template already exists and returns the
' ##SUMMARY report template's ID to be deleted later.
' ##RETURNS Text string that contains the report template's ID.
' ##REMARKS None
' ##EXAMPLEINTRO None
' ##PARAM blnRTImporting Microsoft XML Document object that contains our XML file contents.
' ##PARAM sRptTemplateName Text string that contains the name of the report template.
' ##PARAM blnExit This flag is set to True when the user does not want to overwrite an existing report template.
Private Function GetReportTemplateIDToDelete(ByVal blnRTImporting As Boolean, ByVal sRptTemplateName As String, ByRef blnExit As Boolean) As String
Dim strRTDeleteID As String
Dim strSQL As String
Dim rs As ADODB.Recordset

    ' ## Initialize the report template ID to be deleted to be none
    strRTDeleteID = ""
    
    ' ## Check if we are actually importing a report template at all
    If blnRTImporting Then
        ' ## Prepare the SQL statement to check if report template already exists
        strSQL = "SELECT TemplateID FROM RPT_Template WHERE TemplateName=" & SqlChar(sRptTemplateName)
        Set rs = New ADODB.Recordset
        
        ' ## Open the database connection if it is not already open
        modMain.ConnectionOpen cnImp
        
        ' ## Execute the SQL statement
        rs.Open strSQL, cnImp, adOpenForwardOnly, adLockReadOnly, adCmdText
        
        If rs.State = adStateOpen Then
            If Not rs.EOF Then
                If Not IsNull(rs.Fields(0).Value) Then
                   If MsgBox("A report template '" & sRptTemplateName & "' already exists.  Do you want to overwrite it?", vbQuestion + vbYesNo, "R-WEB Import") = vbNo Then
                      blnExit = True
                   Else
                      ' ## Assign the report template ID to be deleted
                      strRTDeleteID = rs.Fields(0).Value
                   End If
                End If
            End If
        End If
    End If
    
    ' ## Return result (report template ID to be deleted if any)
    GetReportTemplateIDToDelete = strRTDeleteID
End Function


'=============================================================
'btnViewImportLog_Click
'=============================================================
' ##SUMMARY Displays the form with all the import log information.
' ##RETURNS Nothing
' ##REMARKS The form is called in a modal manner and must be closed before this form can continue to be used.
' ##EXAMPLEINTRO None
Private Sub btnViewImportLog_Click()
'Dim pid As Long
    'pid = Shell("Notepad.exe " & modLogFile.GetLogFileName("ERROR"), vbNormalFocus)
    
    frmViewLog.Show vbModal, Me

End Sub


'=============================================================
'cboImportDB_Click
'=============================================================
' ##SUMMARY The user has changed the database selection so determine action to be taken.
' ##RETURNS Nothing
' ##REMARKS Be careful to note the difference between "Exit Sub" and "GoTo exit_sub" as
' ##REMARKS they behave differently in a subtle way. the prevention if multiple instances
' ##REMARKS would be abolished if the forceful "Exit Sub" calls were replaced.
' ##REMARKS Also note the importance of setting the Import button on or off here as this
' ##REMARKS is paramount in maintaining security.
' ##EXAMPLEINTRO None
Private Sub cboImportDB_Click()
Static bInHere As Boolean
Dim sCon As String


    ' ## Prevent multiple instances from being opened up simultaneously.
    If bInHere Then
       Exit Sub
    End If
    If Not IsFormLoaded Then
       Exit Sub
    End If
    
    bInHere = True

    ' ## Check that the connection object is not open
    On Error Resume Next
    If cnImp.State <> 0 Then cnImp.Close
    
    sCon = cnRweb.ConnectionString
    cnImp.ConnectionString = sCon
    ConnectionClose cnImp
   
   ' ## Change the database (always prompt for a password when database selection is changed)
    cnImp.Properties("Initial Catalog").Value = cboImportDB.Text
      
    ' ## Indicate that database selection may have changed.
    blnChangedDB = True
    
      
      
      ' ## Have to logon again
      On Error Resume Next
      objSecFacade.Init cnImp.ConnectionString
      Set LoginUser = objSecFacade.Login(gUserName)
      If Err.Number <> 0 Then
         If Err.Number <> -2147161304 Then
            MsgBox "Unable to Login." & vbCr & vbCr & "Please contact Petroleum Data Systems International Pty Ltd.", vbCritical + vbOKOnly, "Login Error"
            'End
         Else
            MsgBox Err.Description, vbExclamation
         End If
            
            
          bIsImportLoggedIn = False
       
         
         
         cboImportDB.Enabled = True
         ' ## Clear selection
         cboImportDB.ListIndex = -1
         btnImport.Enabled = False
         GoTo exit_sub
      Else
          bIsImportLoggedIn = True
         
         SecLevel_ImportUser = LoginUser.UserLevel
         gUserID_ImportUser = LoginUser.UserID
         
         btnImport.Enabled = (SecLevel_ImportUser <> General_User)
      End If
        '//LoginUser.GetPermissionsForAllWells
        
'      LoginUser.ConnectionString = cnImp.ConnectionString
'      LoginUser.User = gUserName
'      LoginUser.Login
      
    
     

exit_sub:
   
   ReleaseObject LoginUser
   Screen.MousePointer = vbDefault
   bInHere = False
   Exit Sub
End Sub


'==========================================================================
'Browse
'Created by: Rob Francis
'Creation date: 3 May 2006
'==========================================================================
' ##SUMMARY Browse to an XML filename to use.
' ##RETURNS Nothing
' ##REMARKS This is part of the code to make it more friendly for the end user
' ##REMARKS to select a filename without having to type it in from memory. It
' ##REMARKS appears to the user as a small button with three dots.
' ##EXAMPLEINTRO None
Private Sub cmdBrowse_Click()
Dim strFileName As String
    ' ## Switch the cursor to an arrow
    Screen.MousePointer = vbDefault
    
    ' ## Get the filename using a browsable dialog box
    strFileName = GetXMLFilenameWithDialog
    
    ' ## Only update the filename if the user committed
    If Not strFileName = "" Then
        txtFilename = strFileName
    End If
End Sub

'=============================================================
'Form_Load
'=============================================================
' ##SUMMARY The start routine of the form.
' ##RETURNS Nothing
' ##REMARKS Initializes a few settings when opening up the form.
' ##REMARKS Note that there is no security check at this stage (previously
' ##REMARKS limited to Operations user account).
' ##EXAMPLEINTRO None
Private Sub Form_Load()
   Screen.MousePointer = vbHourglass
   Me.Height = 4695 '4545
   
   ' ## Currently we are using the default database connection.
   blnChangedDB = False
   
   picControlContainer.BorderStyle = 0
   lblProcess.Visible = False
   ProgressBar1.Visible = False
   ProgressBar1.Top = 2565
   fmeResults.Visible = False
   
   GetDatabases

'   If (SecLevel_ImportUser = General_User) Or (Not bIsImportLoggedIn) Then
'      btnImport.Enabled = False
'   Else
'      btnImport.Enabled = True
'   End If
   btnImport.Enabled = False
   IsFormLoaded = True
   Set objSecFacade = New PDSISecurity2.clsSecurityFacade
   Screen.MousePointer = vbDefault

End Sub


'=============================================================
'GetDatabases
'Created by: Mike McPheat
'=============================================================
' ##SUMMARY Gets a list of databases and populates the combo list box.
' ##RETURNS Nothing
' ##REMARKS Note that this does not return only R-WEB databases but all databases
' ##REMARKS in the current connection.
' ##EXAMPLEINTRO None
Private Sub GetDatabases()
Dim objDatabases As SQLDMO.Databases
Dim objDatabase As SQLDMO.Database
Dim objServer As SQLDMO.SQLServer
Dim dmoApp As SQLDMO.Application
Dim sServer As String
Dim sUserID As String
Dim sPassword As String
Dim sDatabase As String
Dim objReplication As SQLDMO.Replication
Dim objRepDBase As ReplicationDatabase
Dim bIsDBPublished As Boolean

   Set dmoApp = New SQLDMO.Application
   Set objServer = New SQLDMO.SQLServer
   
   sServer = cnImp.Properties("Data Source").Value
   sDatabase = cnImp.Properties("Initial Catalog").Value
   sUserID = cnImp.Properties("User ID").Value
   sPassword = cnImp.Properties("Password").Value
   
   lblDBServer.Caption = sServer
   
   objServer.Connect sServer, sUserID, sPassword '"RWEB_Login", "power"
   
   Set objReplication = objServer.Replication
   
   Set objDatabases = objServer.Databases
   For Each objDatabase In objDatabases
      If Not objDatabase.SystemObject Then 'Or (UCase(objDatabase.Name) = "RWEB_DIST") Or (objDatabase.Name = "master") Or (objDatabase.Name = "msdb") Then  'And UCase(objDatabase.Name) <> "PUBS" And UCase(objDatabase.Name) <> "NORTHWIND" Then
         If UCase(objDatabase.Name) <> "PUBS" And UCase(objDatabase.Name) <> "NORTHWIND" Then

            On Error Resume Next
            bIsDBPublished = False
            If Not (objRepDBase Is Nothing) Then Set objRepDBase = Nothing
   
            Set objRepDBase = objReplication.ReplicationDatabases(objDatabase.Name)
            If Not (objRepDBase Is Nothing) Then
               On Error GoTo 0
               If objRepDBase.EnableMergePublishing = True Then
                  bIsDBPublished = True
               End If
            End If
            On Error GoTo 0
                 
            If Not bIsDBPublished Then
               cboImportDB.AddItem objDatabase.Name
               
               If objDatabase.Name = sDatabase Then
                  If bIsImportLoggedIn Then
                     cboImportDB.ListIndex = cboImportDB.NewIndex
                  End If
               End If
            End If
         End If
      End If
   Next

   If cboImportDB.ListIndex < 0 Then
      If cboImportDB.ListCount > 0 Then
         
'         If bIsImportLoggedIn Then
'            cboImportDB.ListIndex = 0
'         End If
      End If
   End If
   
End Sub


'=============================================================
'Form_Resize
'=============================================================
' ##SUMMARY Handles resizing objects when the user resizes the form.
' ##RETURNS Nothing
' ##REMARKS None
' ##EXAMPLEINTRO None
Private Sub Form_Resize()
Dim dblButtonPanelWidth As Double

   ' ## Information Source
   '-------------------
   lblInfoDest.ZOrder
   lblInfoDest.Left = (Screen.TwipsPerPixelX * 22)
   lblInfoDest.Top = (Screen.TwipsPerPixelY * 28)
   lblInfoDest.Caption = Trim$(lblInfoDest.Caption) + "  "
   
   ' ## Set position
   linInfoDestTop.Y1 = lblInfoDest.Top + (Screen.TwipsPerPixelY * 6)
   linInfoDestTop.Y2 = linInfoDestTop.Y1

   linInfoDestBot.Y1 = linInfoDestTop.Y1 + Screen.TwipsPerPixelY
   linInfoDestBot.Y2 = linInfoDestBot.Y1

   ' ## Set width
   linInfoDestTop.X2 = Me.ScaleWidth - lblInfoDest.Left
   linInfoDestBot.X2 = linInfoDestTop.X2
   
   
   dblButtonPanelWidth = (btnImport.Width * 3) + ((Screen.TwipsPerPixelX * 6) * 2)
   btnImport.Left = (Me.ScaleWidth / 2) - (dblButtonPanelWidth / 2)
   
   btnViewImportLog.Top = btnImport.Top
   btnViewImportLog.Left = btnImport.Left + btnImport.Width + (Screen.TwipsPerPixelX * 6)
   
   btnCancel.Top = btnImport.Top
   btnCancel.Left = btnViewImportLog.Left + btnViewImportLog.Width + (Screen.TwipsPerPixelX * 6)
   
End Sub


'=============================================================
'NavDeleteForeignKey
'Created by: Mike McPheat
'=============================================================
' ##SUMMARY Unknown at this stage but used to remove report templates.
' ##RETURNS Nothing
' ##REMARKS Created by: Mike McPheat
' ##REMARKS This appears to be some sort of recursive function that traverses
' ##REMARKS foreign keys in the table structure. Hard to follow what is exactly
' ##REMARKS going on or its purpose.
' ##EXAMPLEINTRO None
' ##PARAM sTableName Text string that contains the name of the table currently being processed.
' ##PARAM RefColVal Text string. Unsure exactly but something to do with a column value perhaps.
' ##PARAM iLevel Unknown
' ##PARAM bNoDel Unknown
' ##PARAM bDelMe Unknown
Sub NavDeleteForeignKey(ByVal sTableName As String, ByVal RefColVal As String, Optional ByVal iLevel = 0, Optional ByVal bNoDel = True, Optional ByVal bDelMe = True) ', ByVal sRootKey As String)
Dim sRefTable As String, sRefCol As String
Dim FKTable As String, FKCol As String
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim sTxt As String
Dim rsData As ADODB.Recordset
Dim sKeyField As String
Dim sItemKey As String
Dim sItemTxt As String
Dim sDelTxt As String
Dim iFieldType As Long

    On Error GoTo err_handler
    
    If iLevel = 0 Then
        lNavErrNo = 0
        sNavErrSrc = ""
        sNavErrDesc = ""
        sNavErrHelpFile = ""
        lNavErrCtx = 0
    End If
    
    'RWEB_Open
    ConnectionOpen cnImp
    
    sSQL = "SELECT pt.name,fkt.name,ptc.name,fktc.name " _
        & " FROM sysobjects pt,sysforeignkeys fk,sysobjects fkt,syscolumns ptc,syscolumns fktc " _
        & " WHERE pt.id = fk.rkeyid " _
        & " AND fkt.id=fk.fkeyid " _
        & " AND (ptc.id=fk.rkeyid AND ptc.colid=fk.rkey) " _
        & " AND (fktc.id=fk.fkeyid AND fktc.colid=fk.fkey) " _
        & " AND pt.name = " & SqlChar(sTableName)

    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open sSQL, cnImp, adOpenStatic, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    
    Do While Not rs.EOF
        
        FKTable = rs.Fields(1).Value
        FKCol = rs.Fields(3).Value
        
        If RefColVal <> "" Then
        
            sSQL = "SELECT c.Name,c.type " _
                & " FROM sysindexes i, sysobjects o, syscolumns c " _
                & " WHERE o.Name = " & SqlChar(FKTable) _
                & " AND (i.status & 0x800) = 0x800 " _
                & " AND o.ID = i.ID " _
                & " AND o.ID = c.ID " _
                & " AND c.Name=index_col (o.Name, i.IndID, 1)"
            Set rsData = New ADODB.Recordset
            rsData.CursorLocation = adUseClient
            rsData.Open sSQL, cnImp, adOpenStatic, adLockReadOnly, adCmdText
            Set rsData.ActiveConnection = Nothing
            If Not rsData.EOF Then
                sKeyField = rsData.Fields(0).Value
                iFieldType = rsData.Fields(1).Value
                
                sSQL = "SELECT " & sKeyField & " FROM " & FKTable & " WHERE " & FKCol & " = "
                If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                    sSQL = sSQL & SqlChar(RefColVal)
                Else
                    sSQL = sSQL & RefColVal
                End If
                
                Set rsData = New ADODB.Recordset
                rsData.CursorLocation = adUseClient
                rsData.Open sSQL, cnImp, adOpenStatic, adLockReadOnly, adCmdText
                Set rsData.ActiveConnection = Nothing
                Do While Not rsData.EOF
                    
                    NavDeleteForeignKey FKTable, rsData.Fields(0).Value, iLevel + 1, bNoDel, bDelMe ', sItemKey
                    
                    sDelTxt = "DELETE FROM " & FKTable & " WHERE " & sKeyField & "="
                    If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                        sDelTxt = sDelTxt & SqlChar(rsData.Fields(0).Value)
                    Else
                        sDelTxt = sDelTxt & rsData.Fields(0).Value
                    End If
                    
                    If bNoDel = 1 Then
                        sNavText = sNavText & vbCrLf & sDelTxt
                    Else
                        cnImp.Execute sDelTxt
                    End If
                    
                    rsData.MoveNext
                Loop
            End If
        
        End If

        rs.MoveNext
    Loop
    
    If iLevel = 0 Then
        If bDelMe = True Then
            sSQL = "SELECT c.Name, c.type " _
                & " FROM sysindexes i, sysobjects o, syscolumns c " _
                & " WHERE o.Name = " & SqlChar(sTableName) _
                & " AND (i.status & 0x800) = 0x800 " _
                & " AND o.ID = i.ID " _
                & " AND o.ID = c.ID " _
                & " AND c.Name=index_col (o.Name, i.IndID, 1)"
            Set rsData = New ADODB.Recordset
            rsData.CursorLocation = adUseClient
            rsData.Open sSQL, cnImp, adOpenStatic, adLockReadOnly, adCmdText
            Set rsData.ActiveConnection = Nothing
            If Not rsData.EOF Then
                sKeyField = rsData.Fields(0).Value
                iFieldType = rsData.Fields(1).Value
                sDelTxt = "DELETE FROM " & sTableName & " WHERE " & sKeyField & "="
                If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                    sDelTxt = sDelTxt & SqlChar(RefColVal)
                Else
                    sDelTxt = sDelTxt & RefColVal
                End If
                If bNoDel = 1 Then
                    sNavText = sNavText & vbCrLf & sDelTxt
                Else
                    cnImp.Execute sDelTxt
                End If
            End If
        End If
    End If
    
    If Not (rs Is Nothing) Then
        Set rs = Nothing
    End If
    
exit_sub:
    ReleaseObject rsData
    ReleaseObject rs
    Exit Sub

err_handler:
    lNavErrNo = Err.Number
    sNavErrSrc = Err.Source
    sNavErrDesc = Err.Description
    sNavErrHelpFile = Err.HelpFile
    lNavErrCtx = Err.HelpContext

    ReleaseObject rsData
    ReleaseObject rs
    If iLevel = 0 Then
        Err.Raise lNavErrNo, sNavErrSrc, sNavErrDesc, sNavErrHelpFile, lNavErrCtx
    End If
    Resume exit_sub

End Sub


'=============================================================
'GetImport_Distributor_Publication
'=============================================================
' ##SUMMARY Determines the SQL Replication Publisher or Distributor
' ##RETURNS Nothing
' ##REMARKS This subroutine appears to be used to prevent the data being
' ##REMARKS reimported when replication is being used.
' ##EXAMPLEINTRO None
Private Sub GetImport_Distributor_Publication()
Dim sSQL As String
Dim rs As ADODB.Recordset
Dim sSubscriberDB As String

   On Error GoTo err_handler
   
   ' ## Initialize these global string variables (available within this form only)
   sImportDistributor = ""
   sImportPublication = ""
   
   ' ## Create a SQL query string to pull back merge properties (only useful if replication is being used)
   sSubscriberDB = cnImp.Properties("Initial Catalog")
   sSQL = "SELECT * FROM sysmergesubscriptions "
   sSQL = sSQL & " WHERE db_name='" & sSubscriberDB & "'"
   sSQL = sSQL & " and subid <> pubid"
   sSQL = sSQL & " and subscriber_server='" & cnImp.Properties("Data Source") & "'"

   Set rs = New ADODB.Recordset
   
   ' ## Open the database connection if it is not already open
   modMain.ConnectionOpen cnImp
   
   rs.CursorLocation = adUseClient
   rs.Open sSQL, cnImp, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   modMain.ConnectionClose cnImp
   
   ' ## Set the global strings for distributor and publisher
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("distributor").Value) Then
            sImportDistributor = rs.Fields("distributor").Value
         End If
         If Not IsNull(rs.Fields("publication").Value) Then
            sImportPublication = rs.Fields("publication").Value
         End If
      End If
   End If

exit_sub:
   ReleaseObject rs
   ConnectionClose cnImp
   Exit Sub
   
err_handler:
   'Ignore any errors for now
   Resume exit_sub
End Sub

Private Sub Timer1_Timer()
    frmImport.Refresh
    lblProcess.Refresh
    DoEvents
End Sub

Private Sub txtFilename_Change()
    If Not blnChangedDB Then
        If txtFilename.Text = "" Then
            btnImport.Enabled = False
        Else
            btnImport.Enabled = True
        End If
    End If
End Sub

Private Function CanImportWell(ByRef WellID As String) As Boolean
    
    'Assume OK
    CanImportWell = True
    
    If Trim$(WellID) = "" Then
        Exit Function
    End If
    
    'Check user access for this well
    If LoginUser Is Nothing Then
        Set LoginUser = InitialLogin
    End If
        
    If IsWellIDExistInDatabase(WellID) Then
        CanImportWell = LoginUser.CanWriteModule(WellID, XMLExportImport)
    Else
        CanImportWell = LoginUser.HasAccess(AddNewWell)
    End If
    
End Function

Private Function GetWellIDFromXMLDocument(ByRef Doc As MSXML2.DOMDocument) As String
    
    'Scan document whether there is well id
    Dim objNodes As IXMLDOMNode
    Set objNodes = Doc.childNodes(Doc.childNodes.length - 1)
    
    Dim i As Long, objNode As IXMLDOMNode, j As Long, k As Long
    Dim strWellID As String, objChildNode As IXMLDOMNode, objAttr As IXMLDOMAttribute
    For i = 0 To objNodes.childNodes.length - 1
        Set objNode = objNodes.childNodes(i)
        If Trim$(UCase$(objNode.nodeName)) = "WELL_TABLE" Then
            For j = 0 To objNode.childNodes.length - 1
                Set objChildNode = objNode.childNodes(j)
                For k = 0 To objChildNode.Attributes.length - 1
                    Set objAttr = objChildNode.Attributes(k)
                    If Trim$(UCase$(objAttr.Name)) = "SEQ" Then
                        strWellID = objAttr.Text
                    End If
                Next k
            Next j
        End If
    Next i
    
    GetWellIDFromXMLDocument = strWellID
   
End Function

Private Function IsWellIDExistInDatabase(ByVal WellID As String) As Boolean
    
    Dim strSQL As String
    strSQL = "Select * From Well_Table Where Seq = '" & WellID & "'"
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    modMain.ConnectionOpen cnImp
    adr.Open strSQL, cnImp, adOpenStatic, adLockReadOnly
    
    IsWellIDExistInDatabase = Not (adr.BOF And adr.EOF)
    
    adr.Close
    Set adr = Nothing
    
End Function

