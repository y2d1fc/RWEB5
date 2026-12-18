VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Begin VB.Form frmExport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB Data Export"
   ClientHeight    =   6120
   ClientLeft      =   3315
   ClientTop       =   3315
   ClientWidth     =   6600
   Icon            =   "frmExport.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6120
   ScaleWidth      =   6600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.ComboBox cboEncoding 
      Height          =   315
      ItemData        =   "frmExport.frx":030A
      Left            =   2175
      List            =   "frmExport.frx":030C
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1470
      WhatsThisHelpID =   3039
      Width           =   3315
   End
   Begin VB.PictureBox picControlContainer 
      Height          =   4845
      Left            =   0
      ScaleHeight     =   4785
      ScaleWidth      =   6525
      TabIndex        =   9
      Top             =   0
      Width           =   6585
      Begin VB.CheckBox cboExportDrillingData 
         Caption         =   "Export Drilling Data"
         Height          =   255
         Left            =   2160
         TabIndex        =   20
         Top             =   3480
         Width           =   1815
      End
      Begin VB.CheckBox cboExportGasData 
         Caption         =   "Export Gas Data"
         Height          =   255
         Left            =   2160
         TabIndex        =   19
         Top             =   3120
         Width           =   1815
      End
      Begin VB.CheckBox cboExportWell 
         Caption         =   "Export Well"
         Height          =   255
         Left            =   2160
         TabIndex        =   18
         Top             =   2760
         Width           =   1455
      End
      Begin VB.Frame fmeExportOptions 
         Height          =   1215
         Left            =   1965
         TabIndex        =   17
         Top             =   2595
         Width           =   3000
      End
      Begin VB.ComboBox cboWell 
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
         TabIndex        =   1
         Top             =   2280
         WhatsThisHelpID =   3001
         Width           =   3315
      End
      Begin VB.OptionButton optWellExport 
         Caption         =   "Well Export"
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
         Left            =   330
         TabIndex        =   6
         Top             =   1995
         Value           =   -1  'True
         WhatsThisHelpID =   3006
         Width           =   1185
      End
      Begin VB.OptionButton optReportTemplate 
         Caption         =   "Report Template Export"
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
         Left            =   330
         TabIndex        =   7
         Top             =   4020
         WhatsThisHelpID =   3007
         Width           =   2055
      End
      Begin VB.ComboBox cboTemplates 
         Height          =   315
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   4320
         WhatsThisHelpID =   3008
         Width           =   3315
      End
      Begin VB.ComboBox cboExportDB 
         Height          =   315
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   1050
         WhatsThisHelpID =   3009
         Width           =   3315
      End
      Begin VB.Label Label3 
         Caption         =   "Encoding:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   16
         Top             =   1500
         Width           =   1485
      End
      Begin VB.Label lblWell 
         Caption         =   "Well:"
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
         TabIndex        =   15
         Top             =   2325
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
         TabIndex        =   14
         Top             =   735
         WhatsThisHelpID =   3040
         Width           =   2775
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
         Height          =   255
         Left            =   600
         TabIndex        =   13
         Top             =   1110
         Width           =   1485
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
         TabIndex        =   12
         Top             =   720
         WhatsThisHelpID =   3041
         Width           =   1485
      End
      Begin VB.Line linInfoSourceTop 
         BorderColor     =   &H80000010&
         X1              =   1110
         X2              =   4920
         Y1              =   450
         Y2              =   450
      End
      Begin VB.Line linInfoSourceBot 
         BorderColor     =   &H80000014&
         X1              =   1110
         X2              =   5070
         Y1              =   480
         Y2              =   480
      End
      Begin VB.Label lblInfoSource 
         AutoSize        =   -1  'True
         Caption         =   "Information Source  "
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
         TabIndex        =   11
         Top             =   420
         Width           =   1470
      End
      Begin VB.Line linWellExportBot 
         BorderColor     =   &H80000014&
         X1              =   1080
         X2              =   5040
         Y1              =   2025
         Y2              =   2025
      End
      Begin VB.Line linWellExportTop 
         BorderColor     =   &H80000010&
         X1              =   1080
         X2              =   4890
         Y1              =   2010
         Y2              =   2010
      End
      Begin VB.Line linReportTemplateTop 
         BorderColor     =   &H80000010&
         X1              =   990
         X2              =   4800
         Y1              =   4110
         Y2              =   4110
      End
      Begin VB.Line linReportTemplateBot 
         BorderColor     =   &H80000014&
         X1              =   990
         X2              =   4950
         Y1              =   4140
         Y2              =   4140
      End
      Begin VB.Label lblTemplate 
         Caption         =   "Template:"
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
         TabIndex        =   10
         Top             =   4380
         Width           =   1485
      End
   End
   Begin VB.CommandButton btnExport 
      Caption         =   "Export"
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
      Left            =   2130
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmExport.frx":030E
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5190
      UseMaskColor    =   -1  'True
      WhatsThisHelpID =   3010
      Width           =   1095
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
      Left            =   3390
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmExport.frx":0580
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   5190
      UseMaskColor    =   -1  'True
      WhatsThisHelpID =   3011
      Width           =   1095
   End
   Begin MSComDlg.CommonDialog dlgFile 
      Left            =   5490
      Top             =   5370
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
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
      Height          =   555
      Left            =   330
      TabIndex        =   8
      Top             =   4920
      Visible         =   0   'False
      WhatsThisHelpID =   3042
      Width           =   4215
   End
End
Attribute VB_Name = "frmExport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim colWellSeq As Collection
Dim colTemplateSeq As Collection

Dim TemplateID As String
Dim IsFormLoaded As Boolean

Dim LoginUser As PDSISecurity2.clsLogin 'Login
Private adrWells As ADODB.Recordset
'
'Modification
'EA 20141215   Add table to export

'=============================================================
'btnCancel_Click
'=============================================================
Private Sub btnCancel_Click()
   Unload Me
End Sub


'=============================================================
'CheckDataSelected
'Creation Date: 27 Jan 2006
'Created By: Rob Francis
'Description:
'Tests whether the user has actually selected a data source
'and returns false if they haven't.
'=============================================================
Private Function CheckDataSelected() As Boolean
Dim IsDataSelected As Boolean
    'set the default to be data selected
    IsDataSelected = True
    
    'check to see if the user has selected well export
    If optWellExport.Value = True Then
        'well export
        If lblWell.Enabled = False Then
           IsDataSelected = False
        End If
        
        
        If (cboExportWell.Value = 0) And (cboExportDrillingData.Value = 0) And _
        (cboExportGasData.Value = 0) Then
           IsDataSelected = False
        End If
    Else
        'remote template export
        If lblTemplate.Enabled = False Then
           IsDataSelected = False
        End If
    End If
    
    'Return result
    CheckDataSelected = IsDataSelected
End Function


'=============================================================
'CheckDataSelected
'Creation Date: 27 Jan 2006
'Created By: Rob Francis
'Description:
'Sets the default configuration settings for the File Save
'dialog box. Also makes sure to only set the initial folder
'once to avoid annoying user who selects a folder other than
'the application folder from having to re-navigate every time.
'=============================================================
Private Sub SetSaveDialog()
Static NotFirstTime As Boolean

    'Data has been selected so configure File Save dialog box
    dlgFile.DefaultExt = "xml"
    dlgFile.DialogTitle = "Save Export File As..."
    dlgFile.Filter = "XML Files (*.xml)|*.xml"
   
    'Only set the initial folder once
    If NotFirstTime = False Then
        dlgFile.InitDir = App.Path
        NotFirstTime = True
    End If
   
    'Set the File Save dialog box to use the current date in the file name by default
    If optWellExport.Value = True Then
      dlgFile.FileName = cboWell.Text & "_" & Format$(Now, "YYYYMMDD") & ".xml"
    Else
      dlgFile.FileName = cboTemplates.Text & "_" & Format$(Now, "YYYYMMDD") & ".xml"
    End If
    
    'Incase of illegal characters in title replace them
    dlgFile.FileName = Replace(dlgFile.FileName, "/", "_")
End Sub


'=============================================================
'btnExport_Click
'Creation Date: Unknown
'Created By: Mike McPheat
'Description:
'Starts processing the export of the R-WEB database to an XML
'file.
'Modification Date: 27 Jan 2006
'Modified By: Rob Francis
'Modification:
'Cut out huge amounts of code and placed it into standard
'sized functions and subroutines, reworking some of the
'basic conditional statements to be more optimized and readable.
'Added code comments to explain what is going on in the code.
'=============================================================
'Modification Date: 26 Aug 2011
'Modification:
'Add public variable IsProcessError to hold global process status when exporting table content
'
Private Sub btnExport_Click()
Dim sTxtHistory As String
Dim sExportFileName As String
Dim sDistributor As String
Dim sPublication As String
Dim strXMLHeader As String
Dim objEncoding As New clsEncoding

Dim isExportError As Boolean

    IsProcessError = False
    isExportError = False
    
    lblProcess.Caption = ""
    
    On Error GoTo err_handler
    
    'Check that data has been selected
    If Not CheckDataSelected Then
       MsgBox "No data has been selected to export.", vbExclamation, "Data Export"
       GoTo exit_sub
    End If
   
    ' ## Get the filename for saving
    ' ## Note: The filename default has been previously set in the subroutine SetSaveDialog
    SetSaveDialog
    On Error Resume Next

    dlgFile.ShowSave
    If Err.Number <> 0 Then
       GoTo exit_sub
    End If
    sExportFileName = dlgFile.FileName
    
    
    On Error GoTo err_handler
    
    'Show busy cursor
    Screen.MousePointer = vbHourglass
    
    modMain.WellID = ""
    If cboWell.ListCount > 0 Then
       modMain.WellID = colWellSeq(cboWell.ListIndex + 1)
    End If
    
    nExportedDataRows = 0
   
   
   Set colDescribedTable = New Collection
   
   'Disable controls
   Me.Enabled = False
   btnCancel.Enabled = False
   btnExport.Enabled = False
   picControlContainer.Enabled = False
   
   
   Set oFS = New Scripting.FileSystemObject
   'Set oTS = oFS.CreateTextFile(App.Path & "\RWEB_XML.xml", True)
   'Set oTS = oFS.CreateTextFile(sExportFileName, True)
   
   '//ARS-Task39
        modImpExp.IsUseUTF16Encoding = (InStr(1, UCase(cboEncoding.Text), "UTF-16") > 0)
             
        Set oTS = oFS.CreateTextFile(sExportFileName, True, modImpExp.IsUseUTF16Encoding)
   '//end of ARS-Task39
   
   'Set the XML header
   strXMLHeader = "<?xml version=""1.0"""
   strXMLHeader = strXMLHeader & objEncoding.GetXMLEncodingType(cboEncoding)
   strXMLHeader = strXMLHeader & "?>"
   oTS.WriteLine strXMLHeader
   oTS.WriteLine "<ROOT>"
   
'   ExportUOM
   


   ExportDistributor_Publication
'      oTS.WriteLine "<EXPORT_COUNT RowCount=" & FormatXML(nExportedDataRows) & "/>"

'   cnRweb.BeginTrans
   
   RWEB_Open
   
   lblProcess.Enabled = True
   lblProcess.Visible = True
   
   '---------------
   ' Do the export
   '---------------
   If optWellExport.Value = True Then
      ExportWellInformation
   ElseIf optReportTemplate.Value = True Then
      TemplateID = colTemplateSeq(cboTemplates.ListIndex + 1)
      ExportReportTemplate
   End If
      
      
close_xml_file:

    sTxtHistory = "Exported " & nExportedDataRows & " Record(s)" & vbCrLf & sTxtHistory

    
    oTS.WriteLine "<EXPORT_COUNT RowCount=" & FormatXML(nExportedDataRows) & "/>"
    oTS.WriteLine "</ROOT>"
    oTS.Close
      
      
   'cnRweb.RollbackTrans
   If Not (isExportError Or IsProcessError) Then
        lblProcess.Caption = "Data export process complete"
   End If
   
   
Dim oFile As Scripting.File
Dim lFile As Long
Dim dblFile As Double
Dim bIsKB As Boolean
Dim bIsMB As Boolean
Dim bIsGB As Boolean
Dim szFileSize As String
Dim dblInitFileSize As Double

   Set oFile = oFS.GetFile(sExportFileName)
   dblInitFileSize = oFile.Size
   dblFile = dblInitFileSize
   bIsKB = False
   bIsMB = False
   bIsGB = False
   
   If dblFile > 1024 Then
      dblFile = dblFile / 1024
      bIsKB = True
      If dblFile > 1024 Then
         dblFile = dblFile / 1024
         bIsKB = False
         bIsMB = True
         If dblFile > 1024 Then
            dblFile = dblFile / 1024
            bIsKB = False
            bIsMB = False
            bIsGB = True
         End If
      End If
   End If
   If bIsGB Then
      szFileSize = Format$(dblFile, "0.00") & " GB"
   ElseIf bIsMB Then
      szFileSize = Format$(dblFile, "0.00") & " MB"
   ElseIf bIsKB Then
      szFileSize = Format$(dblFile, "#,###,##0") & " KB"
   Else
      szFileSize = Format$(dblFile, "0") & " bytes"
   End If
      szFileSize = szFileSize & " (" & Format$(dblInitFileSize, "#,###,###,###,###,###,##0") & " bytes)"
   
   If Not (isExportError Or IsProcessError) Then
        MsgBox "Data Export Complete" & vbCrLf & vbCrLf & "Data Exported: " & vbTab & nExportedDataRows & " data rows" & vbCrLf _
           & "File Location: " & vbTab & sExportFileName & vbCrLf _
           & "File Size: " & vbTab & vbTab & szFileSize, vbInformation + vbOKOnly, "Data Export"
   Else
        If isExportError Then
            MsgBox "Data Export Complete but with error, try to export again with utf-16 encoding" & vbCrLf & vbCrLf & "Data Exported: " & vbTab & nExportedDataRows & " data rows" & vbCrLf _
               & "File Location: " & vbTab & sExportFileName & vbCrLf _
               & "File Size: " & vbTab & vbTab & szFileSize, vbExclamation + vbOKOnly, "Data Export"
        Else
            MsgBox "Data Export Incomplete, error occured when exporting table " & LatestExportedTable & vbCrLf & vbCrLf & "Data Exported: " & vbTab & nExportedDataRows & " data rows" & vbCrLf _
               & "File Location: " & vbTab & sExportFileName & vbCrLf _
               & "File Size: " & vbTab & vbTab & szFileSize, vbExclamation + vbOKOnly, "Data Export"
        End If
   End If
    
   DoEvents

exit_sub:
   ReleaseObject oTS
   ReleaseObject oFS
'   ReleaseObject rs
   
   RWEB_Close
   'EnableControls Me, True
   'EnableDisableControls
   
   picControlContainer.Enabled = True
   btnCancel.Enabled = True
   btnExport.Enabled = True
   Me.Enabled = True
   
   Screen.MousePointer = vbDefault
   
   Exit Sub
   
err_handler:
    '//ARS-Task39b
        'handle error caused by unicode char in modImpExp.CopyRelatedTable
        'eventhough err number is 5 (Invalid Procedure Call), but we assume that error caused by unicode char
        'maybe next release we will treat this problem in a more specific way
        If Err.Number = 5 Then
        
            isExportError = True
            lblProcess.Caption = "Data Export Complete but with error"
            
            Resume close_xml_file
        
'            Dim lngError As Long
'            Dim strError As String
'            Dim strSource As String
'            Dim errMsg As String
'
'            lngError = Err.Number
'            strError = Err.Description
'            strSource = Err.Source
'
'            'close TextWriter
'            If Not oTS Is Nothing Then oTS.Close
'
'            'delete created file
'            If oFS.FileExists(sExportFileName) Then
'                oFS.DeleteFile sExportFileName, True
'            End If
'
'            lblProcess.Caption = "Data export terminated"
'
'            errMsg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & _
'                "Error " & lngError & " from " & strSource & ": " & vbCrLf & _
'                strError
'
'            MsgBox errMsg, vbOKOnly, "Unexpected Error"
'
'            Resume exit_sub
        End If
    '//end of ARS-Task39b

   LogError Err.Number, Err.Description, Me.Name & ".btnExport_Click()"
   Resume exit_sub
Resume
End Sub


'=============================================================
'cboExportDB_Click
'=============================================================
Private Sub cboExportDB_Click()
Static bInHere As Boolean
Dim sCon As String


   If bInHere Then
      Exit Sub
   End If
   If Not IsFormLoaded Then
      Exit Sub
   End If

   bInHere = True
   
   sCon = cnRweb.ConnectionString

   RWEB_Close
   'Change the database
   cnRweb.Properties("Initial Catalog").Value = cboExportDB.Text
   
   'reload data
   Screen.MousePointer = vbDefault
   
   'have to logon again
   On Error Resume Next
   Dim objSecFacade As PDSISecurity2.clsSecurityFacade
   Set objSecFacade = New PDSISecurity2.clsSecurityFacade
   objSecFacade.Init cnRweb.ConnectionString
   Set LoginUser = objSecFacade.Login(gUserName)
   If Err.Number <> 0 Then
      If Err.Number <> -2147161304 Then
         MsgBox "Unable to Login." & vbCr & vbCr & "Please contact Petroleum Data Systems International Pty Ltd.", vbCritical + vbOKOnly, "Login Error"
         'End
      Else
         MsgBox Err.Description, vbExclamation
         '            EndCrypKey
         '            Unload frmSplash
         'End
      End If
       
      bIsExportLoggedIn = False
       
      'Disable everything
      EnableControls Me, False
      Me.Enabled = True
      btnCancel.Enabled = True
      lblWell.Enabled = False
      lblTemplate.Enabled = False
      cboExportDB.Enabled = True
      cboExportDB.ListIndex = -1   'clear selection
      
      GoTo exit_sub
   End If
      
'   LoginUser.ConnectionString = cnRweb.ConnectionString
'   LoginUser.User = gUserName
'   LoginUser.Login
   
   If LoginUser.LoginSucceeded Then
      
      bIsExportLoggedIn = True
      
      Sec_Level = LoginUser.UserLevel
      gUserName = LoginUser.User
      gUserID = LoginUser.UserID
      
      
      'ARS-20121001
      selectedConnectionString = cnRweb.ConnectionString
      
      EnableControls Me, True
      lblWell.Enabled = True
      lblTemplate.Enabled = True

 
            
   End If
     
    '//LoginUser.GetPermissionsForAllWells
    
   bWriteOK = Sec_Level <> General_User And Sec_Level <> Admin_User
  
  
   
   'reload data
   GetWells
   GetReportTemplates

   EnableDisableControls
   


exit_sub:
'   ReleaseObject LoginUser
   Screen.MousePointer = vbDefault
   bInHere = False
   Exit Sub

End Sub

'=============================================================
'Form_Load
'=============================================================
Private Sub Form_Load()
Dim objEncoding As New clsEncoding
  
   IsFormLoaded = False
   'Default connection details should be available already
   'and will be assumed as accurate
   
   
   'Attempt to connect to R-WEB using settings file
   'otherwise need to prompt for connection settings
   

'   sSQLConServer = "TOSHIBA"
'   sSQLConDB = "RWEB5"
'
'   txtSrcServer.Text = sSQLConServer
'   txtSrcDatabase.Text = sSQLConDB
   
    Screen.MousePointer = vbHourglass
    
    picControlContainer.BorderStyle = 0
    
    lblProcess.Caption = ""
    
    ' ## hide the export options frame border
    Me.fmeExportOptions.BorderStyle = 0
    
    lblDBServer.Caption = cnRweb.Properties("Data Source")
    GetDatabases
    
    'Display encoding options
    objEncoding.GetEncodingOptions cboEncoding
    
    If Not bIsExportLoggedIn Then
        'Disable everything
        EnableControls Me, False
        Me.Enabled = True
        btnCancel.Enabled = True
        lblWell.Enabled = False
        lblTemplate.Enabled = False
        cboExportDB.Enabled = True
        cboExportDB.ListIndex = -1   'clear selection
        
        GoTo exit_sub
    End If
   
    GetWells
    GetReportTemplates
    EnableDisableControls
   
exit_sub:
   'ReleaseObject oRS
   RWEB_Close
   IsFormLoaded = True
   
   Screen.MousePointer = vbDefault
   
End Sub


'=============================================================
'Form_Resize
'=============================================================
Private Sub Form_Resize()

   'Information Source
   '-------------------
   lblInfoSource.ZOrder
   lblInfoSource.Left = (Screen.TwipsPerPixelX * 22)
   lblInfoSource.Top = (Screen.TwipsPerPixelY * 28)
   lblInfoSource.Caption = Trim$(lblInfoSource.Caption) + "  "
   
   'Set position
   linInfoSourceTop.Y1 = lblInfoSource.Top + (Screen.TwipsPerPixelY * 6)
   linInfoSourceTop.Y2 = linInfoSourceTop.Y1

   linInfoSourceBot.Y1 = linInfoSourceTop.Y1 + Screen.TwipsPerPixelY
   linInfoSourceBot.Y2 = linInfoSourceBot.Y1

   'Set width
   linInfoSourceTop.X2 = Me.ScaleWidth - lblInfoSource.Left
   linInfoSourceBot.X2 = linInfoSourceTop.X2
   
   
   'Well Export
   '------------
   optWellExport.ZOrder
   
   optWellExport.Left = (Screen.TwipsPerPixelX * 22)
   optWellExport.Caption = Trim$(optWellExport.Caption) + " "
   
   'Set position
   linWellExportTop.Y1 = optWellExport.Top + (Screen.TwipsPerPixelY * 7)
   linWellExportTop.Y2 = linWellExportTop.Y1

   linWellExportBot.Y1 = linWellExportTop.Y1 + Screen.TwipsPerPixelY
   linWellExportBot.Y2 = linWellExportBot.Y1

   'Set width
   linWellExportTop.X2 = Me.ScaleWidth - optWellExport.Left
   linWellExportBot.X2 = linWellExportTop.X2
   
   
   'Report Template Export
   '-----------------------
   optReportTemplate.ZOrder
   
   optReportTemplate.Left = (Screen.TwipsPerPixelX * 22)
   optReportTemplate.Caption = Trim$(optReportTemplate.Caption) + " "
   
   'Set position
   linReportTemplateTop.Y1 = optReportTemplate.Top + (Screen.TwipsPerPixelY * 7)
   linReportTemplateTop.Y2 = linReportTemplateTop.Y1

   linReportTemplateBot.Y1 = linReportTemplateTop.Y1 + Screen.TwipsPerPixelY
   linReportTemplateBot.Y2 = linReportTemplateBot.Y1

   'Set width
   linReportTemplateTop.X2 = Me.ScaleWidth - optReportTemplate.Left
   linReportTemplateBot.X2 = linReportTemplateTop.X2
   
   
End Sub


'=============================================================
'optWellExport_Click
'=============================================================
Private Sub optWellExport_Click()
   EnableDisableControls
End Sub


'=============================================================
'optReportTemplate_Click
'=============================================================
Private Sub optReportTemplate_Click()
   EnableDisableControls
End Sub


'=============================================================
'EnableDisableControls
'=============================================================
Private Sub EnableDisableControls()
Dim bEnabled As Boolean

   'Wells
   bEnabled = (optWellExport.Value = True) And (cboWell.ListCount <> 0)
   lblWell.Enabled = bEnabled
   cboWell.Enabled = bEnabled
   
   cboExportWell.Enabled = bEnabled
   cboExportDrillingData.Enabled = bEnabled
   cboExportGasData.Enabled = bEnabled
   
   'Templates
   bEnabled = (optReportTemplate.Value = True) And (cboTemplates.ListCount <> 0)
   lblTemplate.Enabled = bEnabled
   cboTemplates.Enabled = bEnabled
End Sub


'=============================================================
'ExportLookups
'=============================================================
Private Sub ExportLookups()
   
   
   'bind to exporting of Well
   If cboExportWell.Value = 1 Then

'      ExportTable "tblDataSource", True
'
      ExportTable "LU_MasterContractors", True
      ExportTable "LU_ContractorTypes", True
      ExportTable "LU_ContractorTypeLink", True
'
      ExportTable "Gas_Types", True
      ExportTable "GeometryTypes", True
'      ExportTable "Logos", True
'      'ExportTable "tblAdmin"
      ExportTable "LU_Country", True    '//ARS-20120103 - unremarked
      ExportTable "LU_Basins", True
      ExportTable "LU_Formations", True

      ExportTable "LU_Cat_Primary", True
      ExportTable "LU_Cat_Main", True
      ExportTable "LU_Cat_Minor", True

      ExportTable "LU_Discuss", True
      ExportTable "LU_Doc_Cat_Primary", True
      ExportTable "LU_Doc_Cat_Main", True
      ExportTable "LU_Doc_Cat_Minor", True

'      ExportTable "LU_Geodetic_Ellipsoid", True
'      ExportTable "LU_Geodetic_Datum", True
      ExportTable "LU_IntegrityCodeTable", True
      ExportTable "LU_LithoType", True
      ExportTable "LU_Litho_Dictionary", True
'      ExportTable "LU_UserSet", True
'
      ExportTable "LU_LWD_CLASS", True
      ExportTable "LU_LWD_DATAQUALITY", True
      ExportTable "LU_LWD_SUBCLASS", True
      ExportTable "LU_LWD_TELEMETRYTYPES", True
      ExportTable "LU_LWD_TOOL_MEASTYPES", True
      ExportTable "LU_LWD_TOOL_MNEMONICS", True
      ExportTable "LU_LWD_TOOL_SPECS", True        'After MeasType,Mnemonic,  ServiceCo (LU_MasterContractors)
'
      ExportTable "LU_Positions", True
'      ExportTable "LU_Reports", True
'
      ExportTable "LU_Srvy_Types", True
      ExportTable "LU_Well_Classification", True
      ExportTable "LU_Well_Elevations", True
'
      ExportTable "tblWLSTCodes", True
      ExportTable "Wireline_Log_Codes", True
      ExportTable "Wireline_Event_Codes", True
      ExportTable "ShortCut_Table", True
   
   
   End If
End Sub


'=============================================================
'ExportReportTemplate
'=============================================================
Private Sub ExportReportTemplate()
Dim sSQL As String
Dim rs As ADODB.Recordset
Dim sTable As String
Dim sFieldName As String
Dim sField As String
Dim lVar As Long
Dim lNumRecs As Long


'//xml tag flag
Dim isTableTagClosed As Boolean        '##
Dim isOpeningRowTagClosed As Boolean   '##
Dim isClosingRowTagClosed As Boolean   '##


   sTable = "RPT_Template"
   
      lblProcess.Caption = "Exporting [" & sTable & "]"
      DoEvents
      
   '   dNewElevation = CDbl(Val(txtElevation.Text))
   '   dNewElevationSI = cu.storeY("Well_Table", "Rig_RT_above_Datum", dNewElevation)
   '   dElevationDiff = dNewElevationSI - dOrigElevationSI
      
      
       
      sSQL = "SELECT * FROM " & sTable & " WHERE TemplateID = " & SqlChar(TemplateID)
      Set rs = New ADODB.Recordset
      RWEB_Open
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      If rs.State <> adStateClosed Then
         
         oTS.WriteLine "<" & sTable & ">"
         
         If Not rs.EOF Then
            
            '## flag default value
            isTableTagClosed = False
            isOpeningRowTagClosed = False
            isClosingRowTagClosed = False
            
            'oTS.Write "<" & sTable & "_ROW "  '"<ROW "
            oTS.Write "<ROW "  '"<ROW "
            
            For lVar = 0 To rs.Fields.Count - 1
            
               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
                  sFieldName = rs.Fields(lVar).Name
                  If sFieldName <> "rowguid" Then
                     If Not IsNull(rs.Fields(lVar).Value) Then
                        sField = rs.Fields(lVar).Value
                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
                        Else
                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
                                    
                           'Dont bother with Lookup replacement or UOM conversion
                           
   '                        If NeedsUOM(sTable, sFieldName) Then
   '                           'oTS.Write " " & rs.Fields(lVar).Name & " (" & cu.Label(sTable, sFieldName) & ") " & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.000"))
   '                           'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.000") & " (" & cu.Label(sTable, sFieldName) & ")")
   '                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.00000")) ' & " (" & cu.Label(sTable, sFieldName) & ")")
   '                        Else
   '                           If sFieldName <> "Geological_Summary" And sFieldName <> "Drilling_Summary" Then
   '                              If Not ReplaceWithLookup(sTable, sFieldName, sField, sLookupVal) Then
   '                                 oTS.Write " " & sFieldName & "=" & FormatXML(sField)
   '                              Else
   '                                 oTS.Write " " & sLookupVal
   '                              End If
   '                           End If
   '                        End If
                        End If
                     End If
                  End If
               End If
            Next     'Export entire row
         
            'oTS.Write ">"
            'oTS.WriteLine ""
            oTS.WriteLine ">"
            '##
            isOpeningRowTagClosed = True
         
            nExportedDataRows = nExportedDataRows + 1
         
            lNumRecs = lNumRecs + 1
            'lblNumRecs.Caption = CStr(lNumRecs)
            
            DoEvents
         
         
   ''''''   If Not bCancelCopy Then
            CopyRelatedTables sTable, TemplateID, True
   ''''''   End If
   ''''''   If Not bCancelCopy Then
'            CopyRelatedTables "Well_Table", WellID, False
   ''''''   End If
   ''''''
   ''''''   If bCancelCopy Then
   ''''''      GoTo cancel_process
   ''''''   End If
         
            'oTS.WriteLine "</" & sTable & "_ROW>"
            oTS.WriteLine "</ROW>"
            '##
            isClosingRowTagClosed = True
            
            rs.MoveNext
   
         End If
         'Loop
         
         oTS.WriteLine "</" & sTable & ">"
         '##
         isTableTagClosed = True
      End If
      
      
     '//ARS 20110825
    '## if any of xml tag flag was false, then there is orphan tag
    '## export process should not continue
    If Not (isTableTagClosed And isOpeningRowTagClosed And isClosingRowTagClosed) Then
         '## set process-cancellation-flag to true, so next processes will be stopped
         IsProcessError = True
    End If
End Sub


'=============================================================
'ExportWell
'=============================================================
Private Sub ExportWell()
Dim bNeedPlatform As Boolean
Dim sSQL As String
Dim rs As ADODB.Recordset
Dim sProjectID As String
Dim sPlatformID As String
Dim sTable As String
Dim lVar As Long
Dim sFieldName As String
Dim sField As String
Dim lNumRecs As Long

   If cboExportWell.Value = 1 Then
      
      '==============================
      '  PLATFORMS
      '==============================
   
      'Do I need platform?
      bNeedPlatform = False
      
      sSQL = "SELECT Slot_ID, Project_ID FROM Well_Table WHERE Seq = " & SqlChar(WellID)
      Set rs = New ADODB.Recordset
      RWEB_Open
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      If rs.State <> adStateClosed Then
         If Not rs.EOF Then
            If Not IsNull(rs.Fields(0).Value) Then
               bNeedPlatform = True
            End If
            If Not IsNull(rs.Fields(1).Value) Then
               sProjectID = rs.Fields(1).Value
            End If
         End If
      End If
      
   
   
      If bNeedPlatform Then
         lblProcess.Caption = "Exporting [PLATFORM]"
         DoEvents
         sSQL = "SELECT * FROM Platforms"
         Set rs = New ADODB.Recordset
         RWEB_Open
         rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set rs.ActiveConnection = Nothing
         RWEB_Close
         
         If rs.State <> adStateClosed Then
            
            sTable = "Platforms"
            
            oTS.WriteLine "<" & sTable & ">"
            
            Do While Not rs.EOF
            'If Not rs.EOF Then
               
               sPlatformID = rs.Fields(0).Value
               
               'oTS.Write "<" & sTable & "_ROW "  '"<ROW "
               oTS.Write "<ROW "
               
               For lVar = 0 To rs.Fields.Count - 1
               
                  If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
                     sFieldName = rs.Fields(lVar).Name
                     
                     If sFieldName <> "rowguid" Then
                        If Not IsNull(rs.Fields(lVar).Value) Then
                           sField = rs.Fields(lVar).Value
                           
                           If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
                              oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                           ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
                              oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
                           Else
                              'Not replacing lookup of converting UOM
                              oTS.Write " " & sFieldName & "=" & FormatXML(sField)
                           End If
                        End If
                     End If
                  End If
               Next
            
               oTS.WriteLine ">"

               lNumRecs = lNumRecs + 1
               'lblNumRecs.Caption = CStr(lNumRecs)

               nExportedDataRows = nExportedDataRows + 1
               'lblNumRecs.Caption = CStr(lNumRecs)

               DoEvents

      ''''''   If Not bCancelCopy Then
               CopyRelatedTables "Platforms", sPlatformID, True
      ''''''   End If
      ''''''   If Not bCancelCopy Then
      ''''''      CopyRelatedTables "Well_Table", WellID, sNewWellID, False
      ''''''   End If
      ''''''
      ''''''   If bCancelCopy Then
      ''''''      GoTo cancel_process
      ''''''   End If
            
                'oTS.WriteLine "</" & sTable & "_ROW>"
                oTS.WriteLine "</ROW>"
               
               rs.MoveNext
      
            'End If
            Loop
            
            oTS.WriteLine "</" & sTable & ">"
         End If
         
      End If   'Do I need platform?
   
   
      '==============================
      '  WELL_PROJECT
      '==============================
      
      lblProcess.Caption = "Exporting [WELL_PROJECT]"
      DoEvents
      sSQL = "SELECT * FROM Well_Projects WHERE Project_ID=" & SqlChar(sProjectID)
      Set rs = New ADODB.Recordset
      RWEB_Open
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
      If rs.State <> adStateClosed Then
         
         sTable = "Well_Projects"
         
         oTS.WriteLine "<" & sTable & ">"
         
         Do While Not rs.EOF
         'If Not rs.EOF Then
            
            sProjectID = rs.Fields(0).Value
            
            'oTS.Write "<" & sTable & "_ROW "  '"<ROW "
            oTS.Write "<ROW "  '"<ROW "
            
            For lVar = 0 To rs.Fields.Count - 1
            
               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
                  sFieldName = rs.Fields(lVar).Name
                  If sFieldName <> "rowguid" Then
                     If Not IsNull(rs.Fields(lVar).Value) Then
                        sField = rs.Fields(lVar).Value
                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
                        Else
                           
                           'Not replacing lookup of converting UOM
                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
                           
   '                        If NeedsUOM(sTable, sFieldName) Then
   '                           'oTS.Write " " & rs.Fields(lVar).Name & " (" & cu.Label(sTable, sFieldName) & ") " & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.000"))
   '                           'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.000") & " (" & cu.Label(sTable, sFieldName) & ")")
   '                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.00000")) ' & " (" & cu.Label(sTable, sFieldName) & ")")
   '                        Else
   '                           If sFieldName <> "Geological_Summary" And sFieldName <> "Drilling_Summary" Then
   '                              If Not ReplaceWithLookup(sTable, sFieldName, sField, sLookupVal) Then
   '                                 oTS.Write " " & sFieldName & "=" & FormatXML(sField)
   '                              Else
   '                                 oTS.Write " " & sLookupVal
   '                              End If
   '                           End If
   '                        End If
                        End If
                     End If
                  End If
               End If
            Next
         
            'oTS.Write ">"
            'oTS.WriteLine ""
            oTS.WriteLine ">"
         
            nExportedDataRows = nExportedDataRows + 1
         
            lNumRecs = lNumRecs + 1
            'lblNumRecs.Caption = CStr(lNumRecs)
            
            DoEvents
         
         
   ''''''   If Not bCancelCopy Then
   '         CopyRelatedTables "Platforms", sPlatformID, True
   ''''''   End If
   ''''''   If Not bCancelCopy Then
   ''''''      CopyRelatedTables "Well_Table", WellID, sNewWellID, False
   ''''''   End If
   ''''''
   ''''''   If bCancelCopy Then
   ''''''      GoTo cancel_process
   ''''''   End If
         
             'oTS.WriteLine "</" & sTable & "_ROW>"
             oTS.WriteLine "</ROW>"
            
            rs.MoveNext
   
         'End If
         Loop
         
         oTS.WriteLine "</" & sTable & ">"
      End If
   
   
   
      '==============================
      '  WELL_TABLE
      '==============================
   
      lblProcess.Caption = "Exporting [Well_Table]"
      DoEvents
      
   '   dNewElevation = CDbl(Val(txtElevation.Text))
   '   dNewElevationSI = cu.storeY("Well_Table", "Rig_RT_above_Datum", dNewElevation)
   '   dElevationDiff = dNewElevationSI - dOrigElevationSI
      
      
      sSQL = "SELECT * FROM Well_Table WHERE Seq = " & SqlChar(WellID)
      Set rs = New ADODB.Recordset
      RWEB_Open
      rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      
   '   If chkRenameOrigWell.Value = vbChecked Then
   '      cnRweb.Execute "UPDATE Well_Table SET Well=" & SqlChar(txtWellRename.Text) & " WHERE Seq = " & SqlChar(WellID)
   '   End If
   '
   '   sNewWellID = CreateGUID
   '   colCopyID.Add WellID, sNewWellID
      
   'Debug.Print
   'Debug.Print "Well_Table" & ", ";
      
      If rs.State <> adStateClosed Then
         
         sTable = "Well_Table"
         
         oTS.WriteLine "<" & sTable & ">"
         
         'Do While Not rs.EOF
         If Not rs.EOF Then
            
            'oTS.Write "<" & sTable & "_ROW "  '"<ROW "
            oTS.Write "<ROW "  '"<ROW "
            
            For lVar = 0 To rs.Fields.Count - 1
            
               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
                  sFieldName = rs.Fields(lVar).Name
                  If sFieldName <> "rowguid" Then
                     If Not IsNull(rs.Fields(lVar).Value) Then
                        sField = rs.Fields(lVar).Value
                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
                        Else
                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
                                    
                           'Dont bother with Lookup replacement or UOM conversion
                           
   '                        If NeedsUOM(sTable, sFieldName) Then
   '                           'oTS.Write " " & rs.Fields(lVar).Name & " (" & cu.Label(sTable, sFieldName) & ") " & "=" & FormatXML(Format$(cu.getX(sTable, sFieldName, rs.Fields(lVar).Value), "0.000"))
   '                           'oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.000") & " (" & cu.Label(sTable, sFieldName) & ")")
   '                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(cu.getX("Well_Table", sFieldName, rs.Fields(lVar).Value), "0.00000")) ' & " (" & cu.Label(sTable, sFieldName) & ")")
   '                        Else
   '                           If sFieldName <> "Geological_Summary" And sFieldName <> "Drilling_Summary" Then
   '                              If Not ReplaceWithLookup(sTable, sFieldName, sField, sLookupVal) Then
   '                                 oTS.Write " " & sFieldName & "=" & FormatXML(sField)
   '                              Else
   '                                 oTS.Write " " & sLookupVal
   '                              End If
   '                           End If
   '                        End If
                        End If
                     End If
                  End If
               End If
            Next
         
            'oTS.Write ">"
            'oTS.WriteLine ""
            oTS.WriteLine ">"
         
            nExportedDataRows = nExportedDataRows + 1
         
            lNumRecs = lNumRecs + 1
            'lblNumRecs.Caption = CStr(lNumRecs)
            
            DoEvents
         
         
   ''''''   If Not bCancelCopy Then
            CopyRelatedTables "Well_Table", WellID, True
   ''''''   End If
   ''''''   If Not bCancelCopy Then
            CopyRelatedTables "Well_Table", WellID, False
   ''''''   End If
   ''''''
   ''''''   If bCancelCopy Then
   ''''''      GoTo cancel_process
   ''''''   End If
         
            'oTS.WriteLine "</" & sTable & "_ROW>"
            oTS.WriteLine "</ROW>"
            
            rs.MoveNext
   
         End If
         'Loop
         
         oTS.WriteLine "</" & sTable & ">"
      End If
   
   
'   'AS-20141218 no export for new tables
'   Exit Sub
   
   'AS-20141216
   'find the main holeId by WellID
   sSQL = "select holeId from tblSidetrack where WellId = " & SqlChar(WellID) & _
          " and ParentHoleId is null And Sidetrack=0"
   Dim adrST As ADODB.Recordset
   Set adrST = New ADODB.Recordset
   RWEB_Open
   adrST.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly
   Set adrST.ActiveConnection = Nothing
   RWEB_Close
   
   If (adrST.RecordCount = 0) Then
      Exit Sub
   Else
      HoleID = CStr(adrST("HoleId"))
   End If
   
   
'   sSQL = "SELECT * FROM Well_FTIR WHERE HoleID = " & SqlChar(HoleID)
'   ExportTheTable "Well_FTIR", sSQL, False
'
'   sSQL = "SELECT * FROM WELL_Planning WHERE HoleID = " & SqlChar(HoleID)
'   ExportTheTable "WELL_Planning", sSQL, False
'
'   sSQL = "SELECT * FROM FTIR_Other WHERE HoleID = " & SqlChar(HoleID)
'   ExportTheTable "FTIR_Other", sSQL, False
'
'   sSQL = "SELECT * FROM FTIR_Report WHERE HoleID = " & SqlChar(HoleID)
'   ExportTheTable "FTIR_Report", sSQL, False
'
'   sSQL = "SELECT * FROM FTIR_Sample WHERE HoleID = " & SqlChar(HoleID)
'   ExportTheTable "FTIR_Sample", sSQL, False
'
'   sSQL = "SELECT * FROM Interpretive_Lithology_Table WHERE HoleID = " & SqlChar(HoleID)
'   ExportTheTable "Interpretive_Lithology_Table", sSQL, False
'
'   sSQL = "SELECT * FROM Interpretive_Lithology_State "
'   ExportTheTable "Interpretive_Lithology_State", sSQL, False
   
   exportNonPressureView HoleID
   
   Exit Sub
   
''---------------------------------------------------------------
''EA 20141215   Add table to export
'
'      '==============================
'      '  WELL_FTIR
'      '==============================
'
'      lblProcess.Caption = "Exporting [Well_FTIR]"
'      DoEvents
'      sSql = "SELECT * FROM Well_FTIR WHERE HoleID = " & SqlChar(HoleID)
'      Set rs = New ADODB.Recordset
'      RWEB_Open
'      rs.Open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set rs.ActiveConnection = Nothing
'      RWEB_Close
'
'      If rs.State <> adStateClosed Then
'         sTable = "Well_FTIR"
'         oTS.WriteLine "<" & sTable & ">"
'         Do While Not rs.EOF
'            oTS.Write "<ROW "
'            For lVar = 0 To rs.Fields.Count - 1
'               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
'                  sFieldName = rs.Fields(lVar).Name
'                  If sFieldName <> "rowguid" Then
'                     If Not IsNull(rs.Fields(lVar).Value) Then
'                        sField = rs.Fields(lVar).Value
'                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
'                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
'                        Else
'                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
'                        End If
'                     End If
'                  End If
'               End If
'            Next
'            oTS.WriteLine ">"
'            nExportedDataRows = nExportedDataRows + 1
'            lNumRecs = lNumRecs + 1
'            DoEvents
'            'CopyRelatedTables "Well_Table", WellID, True
'            'CopyRelatedTables "Well_Table", WellID, False
'            oTS.WriteLine "</ROW>"
'            rs.MoveNext
'         Loop
'         oTS.WriteLine "</" & sTable & ">"
'      End If
'
'      '==============================
'      '  WELL_Planning
'      '==============================
'
'      lblProcess.Caption = "Exporting [WELL_Planning]"
'      DoEvents
'      sSql = "SELECT * FROM WELL_Planning WHERE HoleID = " & SqlChar(HoleID)
'      Set rs = New ADODB.Recordset
'      RWEB_Open
'      rs.Open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set rs.ActiveConnection = Nothing
'      RWEB_Close
'
'      If rs.State <> adStateClosed Then
'         sTable = "WELL_Planning"
'         oTS.WriteLine "<" & sTable & ">"
'         Do While Not rs.EOF
'            oTS.Write "<ROW "
'            For lVar = 0 To rs.Fields.Count - 1
'               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
'                  sFieldName = rs.Fields(lVar).Name
'                  If sFieldName <> "rowguid" Then
'                     If Not IsNull(rs.Fields(lVar).Value) Then
'                        sField = rs.Fields(lVar).Value
'                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
'                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
'                        Else
'                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
'                        End If
'                     End If
'                  End If
'               End If
'            Next
'            oTS.WriteLine ">"
'            nExportedDataRows = nExportedDataRows + 1
'            lNumRecs = lNumRecs + 1
'            DoEvents
'            'CopyRelatedTables "Well_Table", WellID, True
'            'CopyRelatedTables "Well_Table", WellID, False
'            oTS.WriteLine "</ROW>"
'            rs.MoveNext
'         Loop
'         oTS.WriteLine "</" & sTable & ">"
'      End If
'
'      '==============================
'      '  FTIR_Other
'      '==============================
'
'      lblProcess.Caption = "Exporting [FTIR_Other]"
'      DoEvents
'      sSql = "SELECT * FROM FTIR_Other WHERE HoleID = " & SqlChar(HoleID)
'      Set rs = New ADODB.Recordset
'      RWEB_Open
'      rs.Open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set rs.ActiveConnection = Nothing
'      RWEB_Close
'
'      If rs.State <> adStateClosed Then
'         sTable = "FTIR_Other"
'         oTS.WriteLine "<" & sTable & ">"
'         Do While Not rs.EOF
'            oTS.Write "<ROW "
'            For lVar = 0 To rs.Fields.Count - 1
'               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
'                  sFieldName = rs.Fields(lVar).Name
'                  If sFieldName <> "rowguid" Then
'                     If Not IsNull(rs.Fields(lVar).Value) Then
'                        sField = rs.Fields(lVar).Value
'                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
'                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
'                        Else
'                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
'                        End If
'                     End If
'                  End If
'               End If
'            Next
'            oTS.WriteLine ">"
'            nExportedDataRows = nExportedDataRows + 1
'            lNumRecs = lNumRecs + 1
'            DoEvents
'            'CopyRelatedTables "Well_Table", WellID, True
'            'CopyRelatedTables "Well_Table", WellID, False
'            oTS.WriteLine "</ROW>"
'            rs.MoveNext
'         Loop
'         oTS.WriteLine "</" & sTable & ">"
'      End If
'
'      '==============================
'      '  FTIR_Report
'      '==============================
'
'      lblProcess.Caption = "Exporting [FTIR_Report]"
'      DoEvents
'      sSql = "SELECT * FROM FTIR_Report WHERE HoleID = " & SqlChar(HoleID)
'      Set rs = New ADODB.Recordset
'      RWEB_Open
'      rs.Open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set rs.ActiveConnection = Nothing
'      RWEB_Close
'
'      If rs.State <> adStateClosed Then
'         sTable = "FTIR_Report"
'         oTS.WriteLine "<" & sTable & ">"
'         Do While Not rs.EOF
'            oTS.Write "<ROW "
'            For lVar = 0 To rs.Fields.Count - 1
'               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
'                  sFieldName = rs.Fields(lVar).Name
'                  If sFieldName <> "rowguid" Then
'                     If Not IsNull(rs.Fields(lVar).Value) Then
'                        sField = rs.Fields(lVar).Value
'                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
'                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
'                        Else
'                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
'                        End If
'                     End If
'                  End If
'               End If
'            Next
'            oTS.WriteLine ">"
'            nExportedDataRows = nExportedDataRows + 1
'            lNumRecs = lNumRecs + 1
'            DoEvents
'            'CopyRelatedTables "Well_Table", WellID, True
'            'CopyRelatedTables "Well_Table", WellID, False
'            oTS.WriteLine "</ROW>"
'            rs.MoveNext
'         Loop
'         oTS.WriteLine "</" & sTable & ">"
'      End If
'
'      '==============================
'      '  FTIR_Sample
'      '==============================
'
'      lblProcess.Caption = "Exporting [FTIR_Sample]"
'      DoEvents
'      sSql = "SELECT * FROM FTIR_Sample WHERE HoleID = " & SqlChar(HoleID)
'      Set rs = New ADODB.Recordset
'      RWEB_Open
'      rs.Open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set rs.ActiveConnection = Nothing
'      RWEB_Close
'
'      If rs.State <> adStateClosed Then
'         sTable = "FTIR_Sample"
'         oTS.WriteLine "<" & sTable & ">"
'         Do While Not rs.EOF
'            oTS.Write "<ROW "
'            For lVar = 0 To rs.Fields.Count - 1
'               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
'                  sFieldName = rs.Fields(lVar).Name
'                  If sFieldName <> "rowguid" Then
'                     If Not IsNull(rs.Fields(lVar).Value) Then
'                        sField = rs.Fields(lVar).Value
'                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
'                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
'                        Else
'                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
'                        End If
'                     End If
'                  End If
'               End If
'            Next
'            oTS.WriteLine ">"
'            nExportedDataRows = nExportedDataRows + 1
'            lNumRecs = lNumRecs + 1
'            DoEvents
'            'CopyRelatedTables "Well_Table", WellID, True
'            'CopyRelatedTables "Well_Table", WellID, False
'            oTS.WriteLine "</ROW>"
'            rs.MoveNext
'         Loop
'         oTS.WriteLine "</" & sTable & ">"
'      End If
'
'      '==============================
'      '  Interpretive_Lithology_Table
'      '==============================
'
'      lblProcess.Caption = "Exporting [Interpretive_Lithology_Table]"
'      DoEvents
'      sSql = "SELECT * FROM Interpretive_Lithology_Table WHERE HoleID = " & SqlChar(HoleID)
'      Set rs = New ADODB.Recordset
'      RWEB_Open
'      rs.Open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set rs.ActiveConnection = Nothing
'      RWEB_Close
'
'      If rs.State <> adStateClosed Then
'         sTable = "Interpretive_Lithology_Table"
'         oTS.WriteLine "<" & sTable & ">"
'         Do While Not rs.EOF
'            oTS.Write "<ROW "
'            For lVar = 0 To rs.Fields.Count - 1
'               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
'                  sFieldName = rs.Fields(lVar).Name
'                  If sFieldName <> "rowguid" Then
'                     If Not IsNull(rs.Fields(lVar).Value) Then
'                        sField = rs.Fields(lVar).Value
'                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
'                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
'                        Else
'                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
'                        End If
'                     End If
'                  End If
'               End If
'            Next
'            oTS.WriteLine ">"
'            nExportedDataRows = nExportedDataRows + 1
'            lNumRecs = lNumRecs + 1
'            DoEvents
'            'CopyRelatedTables "Well_Table", WellID, True
'            'CopyRelatedTables "Well_Table", WellID, False
'            oTS.WriteLine "</ROW>"
'            rs.MoveNext
'         Loop
'         oTS.WriteLine "</" & sTable & ">"
'      End If
'
'      '==============================
'      '  Interpretive_Lithology_State
'      '==============================
'
'      lblProcess.Caption = "Exporting [Interpretive_Lithology_State]"
'      DoEvents
'      sSql = "SELECT * FROM Interpretive_Lithology_State "
'      Set rs = New ADODB.Recordset
'      RWEB_Open
'      rs.Open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'      Set rs.ActiveConnection = Nothing
'      RWEB_Close
'
'      If rs.State <> adStateClosed Then
'         sTable = "Interpretive_Lithology_State"
'         oTS.WriteLine "<" & sTable & ">"
'         Do While Not rs.EOF
'            oTS.Write "<ROW "
'            For lVar = 0 To rs.Fields.Count - 1
'               If rs.Fields(lVar).Type <> 128 And (rs.Fields(lVar).Type <> 205) Then
'                  sFieldName = rs.Fields(lVar).Name
'                  If sFieldName <> "rowguid" Then
'                     If Not IsNull(rs.Fields(lVar).Value) Then
'                        sField = rs.Fields(lVar).Value
'                        If rs.Fields(lVar).Type = adDBTimeStamp Then  '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy hh:nn:ss"))
'                        ElseIf rs.Fields(lVar).Type = adDBDate Then   '135 Then
'                           oTS.Write " " & sFieldName & "=" & FormatXML(Format$(rs.Fields(lVar).Value, "dd-Mmm-yyyy"))
'                        Else
'                           oTS.Write " " & sFieldName & "=" & FormatXML(sField)
'                        End If
'                     End If
'                  End If
'               End If
'            Next
'            oTS.WriteLine ">"
'            nExportedDataRows = nExportedDataRows + 1
'            lNumRecs = lNumRecs + 1
'            DoEvents
'            'CopyRelatedTables "Well_Table", WellID, True
'            'CopyRelatedTables "Well_Table", WellID, False
'            oTS.WriteLine "</ROW>"
'            rs.MoveNext
'         Loop
'         oTS.WriteLine "</" & sTable & ">"
'      End If
'
''EA 20141215   End - Add table to export
   
   
   End If
End Sub

Private Sub exportNonPressureView(ByVal sHoleId)
   'AS-20141216
   'delete non-pressure view (tvsd, geomin etc)
   'since their relation to holeId is not normal (usualy by WRAuto field, but these view hold
   'holeID info in WLPView_DataRun.DataID), so we need to execute these lines below
   
   Dim strViewID As String
   Dim sSQL As String
   Dim adrViews As ADODB.Recordset
   
   sSQL = "Select WLPView.PVAuto from WLPView inner join WLPView_DataRun on " & _
          "WLPView.PVAuto = WLPView_DataRun.PVAuto " & _
          "where WLPView.WRAuto is null and WLPView_DataRun.DataID = " & SqlChar(sHoleId)
   
   Set adrViews = New ADODB.Recordset
   RWEB_Open
   adrViews.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly
   Set adrViews.ActiveConnection = Nothing
   RWEB_Close
   
   If Not adrViews.EOF Then
      Do While Not adrViews.EOF
         strViewID = CStr(adrViews("PVAuto"))
         
         sSQL = "Select * from WLPView where PVAuto = " & SqlChar(strViewID)
         ExportTheTable "WLPView", sSQL, False
         CopyRelatedTables "WLPView", strViewID, True
      
         adrViews.MoveNext
      Loop
   End If
   
End Sub


'=============================================================
'ExportGasData
'=============================================================
Private Sub ExportGasData()
   If cboExportGasData.Value = 1 Then
      ExportMLData True
   End If
End Sub


'=============================================================
'ExportDrillingData
'=============================================================
Private Sub ExportDrillingData()
   If cboExportDrillingData.Value = 1 Then
      ExportMLData False
   End If
End Sub


'=============================================================
'ExportWellInformation
'=============================================================
Private Sub ExportWellInformation()
Dim sWellName As String

   
   If (Not (cboExportWell.Value = 1)) And ((Not (cboExportGasData.Value = 1)) Or (Not (cboExportDrillingData.Value = 1))) Then
      'Export selected WellName, WellID, HoleID
      '
      sWellName = cboWell.Text
      oTS.WriteLine "<RWEB_Well WellName=" & FormatXML(sWellName) & " WellID=" & FormatXML(WellID) & " />"
   End If
   
   '## old code
'   ExportLookups
'   ExportWell
'   ExportGasData
'   ExportDrillingData
   
   Set modImpExp.adrRelationLevel = Nothing  'AS-20141219
   
   If Not IsProcessError Then ExportLookups
   If Not IsProcessError Then ExportWell
   If Not IsProcessError Then ExportGasData
   If Not IsProcessError Then ExportDrillingData
   
exit_sub:

End Sub


'=============================================================
'ExportDistributor_Publication
'=============================================================
Private Sub ExportDistributor_Publication()
Dim sSQL As String
Dim rs As ADODB.Recordset
Dim sSubscriberDB As String
Dim sDistributor As String
Dim sPublication As String

   On Error GoTo err_handler
   
   sSubscriberDB = cnRweb.Properties("Initial Catalog")
   sSQL = "SELECT * FROM sysmergesubscriptions "
   sSQL = sSQL & " WHERE db_name='" & sSubscriberDB & "'"
   sSQL = sSQL & " and subid <> pubid"
   sSQL = sSQL & " and subscriber_server='" & cnRweb.Properties("Data Source") & "'"

   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State <> adStateClosed Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields("distributor").Value) Then
            sDistributor = rs.Fields("distributor").Value
         End If
         If Not IsNull(rs.Fields("publication").Value) Then
            sPublication = rs.Fields("publication").Value
         End If
         oTS.WriteLine "<RWEB_Distributor Distributor=" & FormatXML(sDistributor) & "/>"
         oTS.WriteLine "<RWEB_Publication Publication=" & FormatXML(sPublication) & "/>"
      End If
   End If

exit_sub:
   ReleaseObject rs
   RWEB_Close
   Exit Sub
   
err_handler:
   'Ignore any errors for now
   Resume exit_sub
End Sub


'=============================================================
'GetDatabases
'=============================================================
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
   
   sServer = cnRweb.Properties("Data Source").Value
   sDatabase = cnRweb.Properties("Initial Catalog").Value
   sUserID = cnRweb.Properties("User ID").Value
   sPassword = cnRweb.Properties("Password").Value
   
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
               cboExportDB.AddItem objDatabase.Name
               
               If objDatabase.Name = sDatabase Then
                  If bIsExportLoggedIn Then
                     cboExportDB.ListIndex = cboExportDB.NewIndex
                  End If
               End If
            End If
         End If
      End If
   Next

   If cboExportDB.ListIndex < 0 Then
      If cboExportDB.ListCount > 0 Then
'         If bIsExportLoggedIn Then
'            cboExportDB.ListIndex = 0
'         End If
      End If
   End If
End Sub


'=============================================================
'GetWells
'=============================================================
Private Sub GetWells()
Dim oRS As ADODB.Recordset
Dim sSQL As String
  
   On Error GoTo err_handler
    
    If LoginUser Is Nothing Then
        Set LoginUser = InitialLogin
    End If
    
   Set colWellSeq = New Collection
   cboWell.Clear
   
   RWEB_Open
   sSQL = "SELECT Seq,Well FROM Well_Table "
   If (Sec_Level = Ops_User) Or (Sec_Level = Programmer) Then
      'sSQL = "SELECT Seq,Well FROM Well_Table ORDER BY WELL" 'WHERE Seq=" & SqlChar(WellID)
   Else
      'Filter by access level (Well_User_Sec Table)
'      sSQL = sSQL & " INNER JOIN Well_User_Sec ON Well_User_Sec.Well_ID = Well_Table.Seq "
'      sSQL = sSQL & " WHERE Well_User_Sec.Sec_User = " & SqlChar(gUserID)
   End If
   sSQL = sSQL & "  ORDER BY Well"
   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   If oRS.State <> adStateClosed Then
'      If Not oRS.EOF Then
'         lblWell.Caption = oRS.Fields("Well").Value
'      End If
      Do While Not oRS.EOF
        If LoginUser.CanReadModule(oRS.Fields("Seq"), XMLExportImport) Then
            cboWell.AddItem oRS.Fields("Well").Value
            'cboWell.ItemData(cboWell.NewIndex) = 1
            colWellSeq.Add oRS.Fields("Seq").Value
            If oRS.Fields("Seq").Value = WellID Then
               cboWell.ListIndex = cboWell.NewIndex
            End If
         End If
         oRS.MoveNext
      Loop
   End If
   
   If cboWell.ListIndex = -1 And cboWell.ListCount <> 0 Then
      cboWell.ListIndex = 0
   End If

exit_sub:
   ReleaseObject oRS
   
   
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


'=============================================================
'GetReportTemplates
'=============================================================
Private Sub GetReportTemplates()
Dim oRS As ADODB.Recordset
Dim sSQL As String
   
   On Error GoTo err_handler
   
   Set colTemplateSeq = New Collection
   cboTemplates.Clear
   sSQL = "SELECT TemplateID,TemplateName FROM RPT_Template ORDER BY TemplateName"
   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   If oRS.State <> adStateClosed Then
'      If Not oRS.EOF Then
'         lblWell.Caption = oRS.Fields("Well").Value
'      End If
      Do While Not oRS.EOF
         cboTemplates.AddItem oRS.Fields("TemplateName").Value
         'cboWell.ItemData(cboWell.NewIndex) = 1
         colTemplateSeq.Add oRS.Fields("TemplateID").Value
'         If oRS.Fields("Seq").Value = WellID Then
'            cboTemplates.ListIndex = cboTemplates.NewIndex
'         End If
         oRS.MoveNext
      Loop
   End If
   
   If cboTemplates.ListIndex = -1 And cboTemplates.ListCount <> 0 Then
      cboTemplates.ListIndex = 0
   End If

exit_sub:
   ReleaseObject oRS
   
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub





