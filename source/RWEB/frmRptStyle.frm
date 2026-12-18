VERSION 5.00
Begin VB.Form frmRptStyle 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Report Style"
   ClientHeight    =   3645
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   ClipControls    =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmRptStyle.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3645
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox lstDGRReports 
      Height          =   1950
      IntegralHeight  =   0   'False
      Left            =   90
      TabIndex        =   5
      Top             =   1590
      Width           =   4485
   End
   Begin VB.CommandButton btnCreate 
      Caption         =   "Preview Report..."
      Height          =   465
      Left            =   3120
      TabIndex        =   3
      Top             =   240
      Width           =   1455
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   465
      Left            =   3120
      TabIndex        =   4
      Top             =   960
      Width           =   1455
   End
   Begin VB.Frame frmReportStyle 
      Caption         =   "Select Report Style"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   90
      TabIndex        =   0
      Top             =   120
      Width           =   2955
      Begin VB.OptionButton optReport 
         Caption         =   "Word Report"
         Height          =   510
         Index           =   1
         Left            =   240
         TabIndex        =   2
         Top             =   630
         Width           =   1830
      End
      Begin VB.OptionButton optReport 
         Caption         =   "Crystal Report"
         Height          =   390
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   285
         Width           =   1830
      End
   End
End
Attribute VB_Name = "frmRptStyle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private sRepFile As String

Public sMRAuto As String
Public PrintWordDGR As Boolean
Public PrintWordDGRTemplate As String


Private Sub btnCancel_Click()
   PrintWordDGR = False
   Hide
End Sub


Private Sub btnCreate_Click()
   If optReport(0).value = True Then
      'sRepFile = lstDGRReports.FileName '"DGR.rpt"
      sRepFile = lstDGRReports.List(lstDGRReports.ListIndex)
      Screen.MousePointer = vbHourglass
      ShowStatus ("Preparing Daily Report...")
      PrintCrystalReport
      ShowStatus ("Ready")
      Screen.MousePointer = vbDefault
   
   ElseIf optReport(1).value = True Then
      'sRepFile = lstDGRReports.FileName '"DGR.dot"
      sRepFile = lstDGRReports.List(lstDGRReports.ListIndex)
      Screen.MousePointer = vbHourglass
      
      ShowStatus ("Preparing Daily Report...")
      'PrintWordReport
      PrintWordDGR = True
      PrintWordDGRTemplate = sRepFile
      
      ShowStatus ("Ready")
      Screen.MousePointer = vbDefault
      Me.Hide
   End If
End Sub


Private Sub Form_Load()
   If CountFileMatch(sDBPath & "\DGR*.rpt") = 0 Then
      optReport(0).Enabled = False
   End If
   If CountFileMatch(sDBPath & "\DGR*.dot") = 0 Then
      optReport(1).Enabled = False
   End If
   PrintWordDGR = False
End Sub


Private Sub optReport_Click(Index As Integer)
   'Setup the list box of DGR Crystal Reports and or Word Reports
'   If Not lstDGRReports.Visible Then
'      lstDGRReports.Visible = True
'   End If
   
   If Index = 0 Then
      PopulateFileList sDBPath & "\DGR*.rpt"
'      lstDGRReports.Path = sDBPath
'      lstDGRReports.Pattern = "DGR*.rpt"
'      lstDGRReports.ReadOnly = True
   
   ElseIf Index = 1 Then
      PopulateFileList sDBPath & "\DGR*.dot"
'      lstDGRReports.Path = sDBPath
'      lstDGRReports.Pattern = "DGR*.dot"
'      lstDGRReports.ReadOnly = True
   End If

'   If lstDGRReports.ListCount > 0 Then
'      lstDGRReports.ListIndex = 0
'   End If

End Sub


Private Sub PrintCrystalReport()
Dim sSql As String

   frmRptStyle.Enabled = False

   sSql = "{Well_Table.Seq} = " & SqlReportChar(Current.Well.ID)
   sSql = sSql & " AND " & "{Morning_Report_Table.MRAuto} = " & SqlReportChar(sMRAuto)
   frmCRViewer.ReportName = sRepFile
   frmCRViewer.RecordSelectionFormula = sSql
   frmCRViewer.Caption = "Crystal Reports - Daily Geological Report"
   Load frmCRViewer
   frmCRViewer.Show vbModal
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault
   Unload frmCRViewer
   
   On Error Resume Next
   frmRptStyle.Enabled = True
   frmRptStyle.SetFocus

exit_sub:
   ReleaseObject frmCRViewer
   On Error Resume Next
   frmRptStyle.Enabled = True
   frmRptStyle.SetFocus
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".PrintCrystalReport()"
   Resume exit_sub
End Sub


Private Sub PopulateFileList(sPathMatch As String)
Dim sFile As String

   lstDGRReports.Clear
   
   sPathMatch = Replace(sPathMatch, "\\", "\")  'remove double '//'
   If Left(sPathMatch, 1) = "\" Then sPathMatch = "\" & sPathMatch

   sFile = Dir(sPathMatch)
   If UCase(sFile) = "DGR_RWEB.DOT" Then
      sFile = Dir()  'try again
   End If
   
   If sFile <> "" Then
      Do While sFile <> ""
         If sFile <> "" Then
            lstDGRReports.AddItem sFile
         End If
         
         'Get next file
         sFile = Dir()
         If UCase(sFile) = "DGR_RWEB.DOT" Then
            sFile = Dir()  'try again
         End If
         
      Loop
   End If
   
   If lstDGRReports.ListCount > 0 Then
      lstDGRReports.ListIndex = 0
   End If
   
End Sub

