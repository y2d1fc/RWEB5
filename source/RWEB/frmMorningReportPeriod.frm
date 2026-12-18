VERSION 5.00
Begin VB.Form frmMorningReportPeriod 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Daily Geological Report Period"
   ClientHeight    =   2310
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   3525
   HelpContextID   =   35
   Icon            =   "frmMorningReportPeriod.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2310
   ScaleWidth      =   3525
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      Caption         =   "Reporting Period"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   270
      TabIndex        =   0
      Top             =   210
      Width           =   2985
      Begin VB.OptionButton optMidnight 
         Caption         =   "Midnight to Midnight"
         Height          =   255
         Left            =   480
         TabIndex        =   1
         Top             =   300
         Value           =   -1  'True
         Width           =   2055
      End
      Begin VB.OptionButton opt6AM 
         Caption         =   "6 AM to 6 AM"
         Height          =   255
         Left            =   480
         TabIndex        =   2
         Top             =   660
         Width           =   2055
      End
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1860
      TabIndex        =   4
      Top             =   1710
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   450
      TabIndex        =   3
      Top             =   1710
      Width           =   1215
   End
End
Attribute VB_Name = "frmMorningReportPeriod"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub cmdCancel_Click()
   Unload Me
End Sub


Private Sub cmdOK_Click()
   
   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   RWEB_Open
   If optMidnight.Value = True Then
      cnRweb.Execute "UPDATE tblAdmin SET ReportPeriod=0"
   Else
      cnRweb.Execute "UPDATE tblAdmin SET ReportPeriod=1"
   End If
   RWEB_Close

exit_sub:
   RWEB_Close
   Screen.MousePointer = vbDefault
   Unload Me
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".cmdOK_Click()"
   Resume exit_sub

End Sub

Private Sub Form_Load()
Dim sSQL As String
Dim oRS As ADODB.Recordset

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   FontFormControls Me
   
   sSQL = "SELECT ReportPeriod FROM tblAdmin "
   Set oRS = New ADODB.Recordset
   RWEB_Open
   oRS.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set oRS.ActiveConnection = Nothing
   RWEB_Close
   If oRS.State = adStateOpen Then
      If Not oRS.EOF Then
         If Not IsNull(oRS.Fields("ReportPeriod").Value) Then
            If oRS.Fields("ReportPeriod").Value = 1 Then
               opt6AM.Value = True
            End If
         End If
      End If
   End If
   
   opt6AM.Enabled = bWriteOK
   optMidnight.Enabled = bWriteOK

exit_sub:
   ReleaseObject oRS
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load()"
   Resume exit_sub
 Resume
End Sub
