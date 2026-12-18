VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmTextObjectProperties 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Text Properties"
   ClientHeight    =   2250
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4800
   Icon            =   "frmTextObjectProperties.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2250
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnTextFont 
      Caption         =   "Font ..."
      Height          =   315
      Left            =   3570
      TabIndex        =   2
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "Apply"
      Height          =   375
      Left            =   3090
      TabIndex        =   13
      Top             =   1710
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1890
      TabIndex        =   12
      Top             =   1710
      Width           =   1095
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   660
      TabIndex        =   11
      Top             =   1710
      Width           =   1095
   End
   Begin VB.TextBox txtTrendLabel 
      Height          =   315
      Left            =   1170
      TabIndex        =   1
      Top             =   120
      Width           =   2325
   End
   Begin VB.CheckBox chkCaptionBorder 
      Alignment       =   1  'Right Justify
      Caption         =   "Show Border"
      Height          =   225
      Left            =   3240
      TabIndex        =   6
      Top             =   810
      Width           =   1395
   End
   Begin VB.CheckBox chkCaptionTransparent 
      Alignment       =   1  'Right Justify
      Caption         =   "Transparent"
      Height          =   225
      Left            =   3240
      TabIndex        =   10
      Top             =   1170
      Width           =   1395
   End
   Begin VB.CommandButton btnBorderColor 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2700
      TabIndex        =   5
      Top             =   780
      Width           =   285
   End
   Begin VB.CommandButton btnBackColor 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2700
      TabIndex        =   9
      Top             =   1140
      Width           =   285
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   4290
      Top             =   180
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Text"
      Height          =   195
      Left            =   150
      TabIndex        =   0
      Top             =   180
      Width           =   315
   End
   Begin VB.Label lblBorderColor 
      BorderStyle     =   1  'Fixed Single
      Enabled         =   0   'False
      Height          =   315
      Left            =   1170
      TabIndex        =   4
      Top             =   750
      Width           =   1845
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Border"
      Height          =   195
      Left            =   150
      TabIndex        =   3
      Top             =   810
      Width           =   465
   End
   Begin VB.Label lblBackColor 
      BorderStyle     =   1  'Fixed Single
      Enabled         =   0   'False
      Height          =   315
      Left            =   1170
      TabIndex        =   8
      Top             =   1110
      Width           =   1845
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Background"
      Height          =   195
      Left            =   150
      TabIndex        =   7
      Top             =   1170
      Width           =   870
   End
End
Attribute VB_Name = "frmTextObjectProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public oTextObj As CTextObj
Public oCtrl As PDSIGraph
Dim oTextFont As CFont


Public Sub InitForm()
On Error Resume Next
   txtTrendLabel.Text = oTextObj.Caption
   
'   chkShowLabel.Value = IIf(oTrendLine.ShowLabel, vbChecked, vbUnchecked)
   
   chkCaptionBorder.Value = IIf(oTextObj.Border, vbChecked, vbUnchecked)
   
   lblBackColor.BackColor = oTextObj.BackColor
   lblBorderColor.BackColor = oTextObj.BorderColor
   chkCaptionTransparent.Value = IIf(oTextObj.Transparent, vbChecked, vbUnchecked)

 '  lblTagLineColor.BackColor = oTrendLine.TagLineColor
 '  SetupTaglineStyleCombo

   Set oTextFont = New CFont
   
   With oTextObj.Font
      oTextFont.FontName = .FontName
      oTextFont.Bold = .Bold
      oTextFont.Italic = .Italic
      oTextFont.Size = .Size
      oTextFont.Strikethru = .Strikethru
      oTextFont.Underline = .Underline
      oTextFont.Color = .Color
   End With

End Sub


Private Sub ApplyChanges()
   oTextObj.Caption = txtTrendLabel.Text
'   oTrendLine.ShowLabel = (chkShowLabel.Value = vbChecked)
   
   oTextObj.BackColor = lblBackColor.BackColor
   oTextObj.Border = (chkCaptionBorder.Value = vbChecked)
   oTextObj.BorderColor = lblBorderColor.BackColor
   oTextObj.Transparent = (chkCaptionTransparent.Value = vbChecked)

   oTextObj.Font.FontName = oTextFont.FontName
   oTextObj.Font.Bold = oTextFont.Bold
   oTextObj.Font.Italic = oTextFont.Italic
   oTextObj.Font.Size = oTextFont.Size
   oTextObj.Font.Strikethru = oTextFont.Strikethru
   oTextObj.Font.Underline = oTextFont.Underline
   oTextObj.Font.Color = oTextFont.Color

End Sub


Private Sub btnBackColor_Click()
   CommonDialog1.Color = lblBackColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblBackColor.BackColor = CommonDialog1.Color
End Sub

Private Sub btnBorderColor_Click()
   CommonDialog1.Color = lblBorderColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblBorderColor.BackColor = CommonDialog1.Color
End Sub


Private Sub btnTextFont_Click()
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oTextFont.FontName
      .FontBold = oTextFont.Bold
      .FontItalic = oTextFont.Italic
      .FontSize = oTextFont.Size
      .FontStrikethru = oTextFont.Strikethru
      .FontUnderline = oTextFont.Underline
      .Color = oTextFont.Color
      
      .ShowFont
      
      oTextFont.FontName = .FontName
      oTextFont.Bold = .FontBold
      oTextFont.Italic = .FontItalic
      oTextFont.Size = .FontSize
      oTextFont.Strikethru = .FontStrikethru
      oTextFont.Underline = .FontUnderline
      oTextFont.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub cmdApply_Click()
   ApplyChanges
   oCtrl.Refresh
End Sub


Private Sub cmdCancel_Click()
   Unload Me
End Sub


Private Sub cmdOK_Click()
   ApplyChanges
   Unload Me
End Sub


Private Sub Form_Load()
   cmdCancel.Left = ((Me.ScaleWidth - Me.ScaleLeft) / 2) - (cmdCancel.Width / 2)
   cmdOK.Left = cmdCancel.Left - cmdOK.Width - (Screen.TwipsPerPixelX * 8)
   cmdApply.Left = cmdCancel.Left + cmdCancel.Width + (Screen.TwipsPerPixelX * 8)
End Sub
