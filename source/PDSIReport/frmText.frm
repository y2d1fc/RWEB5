VERSION 5.00
Begin VB.Form frmText 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Additional Text"
   ClientHeight    =   1545
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5655
   Icon            =   "frmText.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1545
   ScaleWidth      =   5655
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   2970
      TabIndex        =   3
      Top             =   1050
      Width           =   1215
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4320
      TabIndex        =   2
      Top             =   1050
      Width           =   1215
   End
   Begin VB.TextBox txtCaption 
      Height          =   315
      Left            =   1500
      TabIndex        =   1
      Top             =   120
      Width           =   4035
   End
   Begin VB.TextBox txtReportText 
      Height          =   315
      Left            =   1500
      TabIndex        =   0
      Top             =   540
      Width           =   4035
   End
   Begin VB.Label lblCaption 
      Caption         =   "Text Label"
      Height          =   315
      Left            =   120
      TabIndex        =   5
      Top             =   150
      Width           =   1215
   End
   Begin VB.Label lblText 
      Caption         =   "Report Text"
      Height          =   315
      Left            =   120
      TabIndex        =   4
      Top             =   570
      Width           =   1215
   End
End
Attribute VB_Name = "frmText"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private bOK As Boolean
Private sCaption As String
Private sReportText As String


Private Sub CancelButton_Click()
   bOK = False
   Unload Me
End Sub


Private Sub Form_Load()
   txtCaption.Text = sCaption
   txtReportText.Text = sReportText
   
   bOK = False
End Sub


Private Sub OKButton_Click()
   sCaption = txtCaption.Text
   sReportText = txtReportText.Text
   
   bOK = True
   Unload Me
End Sub


Public Property Get ReturnOK() As Boolean
   ReturnOK = bOK
End Property
Public Property Let ReturnOK(ByVal vNewValue As Boolean)
   bOK = vNewValue
End Property


Public Property Get TextCaption() As String
   TextCaption = sCaption
End Property
Public Property Let TextCaption(ByVal vNewValue As String)
   sCaption = vNewValue
End Property


Public Property Get ReportText() As String
   ReportText = sReportText
End Property
Public Property Let ReportText(ByVal vNewValue As String)
   sReportText = vNewValue
End Property


