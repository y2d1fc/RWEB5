VERSION 5.00
Begin VB.Form frmRptStyle 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Report Style"
   ClientHeight    =   3315
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4755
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3315
   ScaleWidth      =   4755
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   465
      Left            =   3120
      TabIndex        =   3
      Top             =   2760
      Width           =   1455
   End
   Begin VB.CommandButton btnPreviewReport 
      Caption         =   "Preview Report"
      Height          =   465
      Left            =   1560
      TabIndex        =   1
      Top             =   2760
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
      Height          =   2535
      Left            =   90
      TabIndex        =   0
      Top             =   120
      Width           =   4515
      Begin VB.ListBox lstFWRReports 
         Height          =   1950
         IntegralHeight  =   0   'False
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   4245
      End
   End
End
Attribute VB_Name = "frmRptStyle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public sMRAuto As String
Public PrintWordFWR As Boolean
Public PrintWordFWRTemplate As String
Public TemplateCount As Byte

Private Sub btnPreviewReport_Click()
   'If lstFWRReports.ListCount > 0 Then
        PrintWordFWRTemplate = lstFWRReports.List(lstFWRReports.ListIndex)
        PrintWordFWR = True
   'Else
   '     PrintWordFWR = False
   'End If
   Hide
End Sub

Private Sub cmdCancel_Click()
    PrintWordFWR = False
    Hide
End Sub

Private Sub Form_Load()
   PrintWordFWR = False
   PopulateFileList sDBPath & "\FWR*.dot"
End Sub

Private Sub PopulateFileList(sPathMatch As String)
Dim sFile As String
   PrintWordFWR = True
   lstFWRReports.Clear
   
   sPathMatch = Replace(sPathMatch, "\\", "\")  'remove double '//'
   If Left(sPathMatch, 1) = "\" Then sPathMatch = "\" & sPathMatch
    
   sFile = Dir(sPathMatch)
   If UCase(sFile) = "FWR_RWEB.DOT" Then
      sFile = Dir()  'try again
   End If
   
   If sFile <> "" Then
      Do While sFile <> ""
         If sFile <> "" Then
            lstFWRReports.AddItem sFile
         End If
         
         'Get next file
         sFile = Dir()
         If UCase(sFile) = "FWR_RWEB.DOT" Then
            sFile = Dir()  'try again
         End If
      Loop
   End If
   TemplateCount = lstFWRReports.ListCount
   If TemplateCount > 0 Then
      lstFWRReports.ListIndex = 0
   End If
   If TemplateCount = 1 Then
        PrintWordFWRTemplate = lstFWRReports.List(lstFWRReports.ListIndex)
   ElseIf TemplateCount = 0 Then
        PrintWordFWRTemplate = "Normal.dot"
   End If
End Sub

Private Sub optReport1_Click(Index As Integer)

End Sub

