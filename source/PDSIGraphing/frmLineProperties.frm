VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmLineProperties 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Line Properties"
   ClientHeight    =   3180
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8580
   Icon            =   "frmLineProperties.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3180
   ScaleWidth      =   8580
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkKeepWithData 
      Alignment       =   1  'Right Justify
      Caption         =   "Lock Position"
      Height          =   225
      Left            =   120
      TabIndex        =   10
      Top             =   1770
      Width           =   1605
   End
   Begin VB.Frame Frame1 
      Caption         =   "Label Properties"
      Height          =   2505
      Left            =   3570
      TabIndex        =   12
      Top             =   60
      Width           =   4905
      Begin VB.CommandButton btnLabelFont 
         Caption         =   "Font ..."
         Height          =   315
         Left            =   150
         TabIndex        =   26
         Top             =   1770
         Width           =   1095
      End
      Begin VB.CheckBox chkShowRSquared 
         Alignment       =   1  'Right Justify
         Caption         =   "R Squared"
         Height          =   225
         Left            =   2370
         TabIndex        =   29
         Top             =   2160
         Width           =   1065
      End
      Begin VB.CheckBox chkShowEquation 
         Alignment       =   1  'Right Justify
         Caption         =   "Equation"
         Height          =   225
         Left            =   3660
         TabIndex        =   30
         Top             =   2160
         Width           =   1065
      End
      Begin VB.CheckBox chkShowGradient 
         Alignment       =   1  'Right Justify
         Caption         =   "Gradient"
         Height          =   225
         Left            =   1170
         TabIndex        =   28
         Top             =   2160
         Width           =   975
      End
      Begin VB.CheckBox chkShowLabel 
         Alignment       =   1  'Right Justify
         Caption         =   "Label"
         Height          =   225
         Left            =   120
         TabIndex        =   27
         Top             =   2160
         Width           =   795
      End
      Begin VB.CheckBox chkCaptionBorder 
         Alignment       =   1  'Right Justify
         Caption         =   "Show Border"
         Height          =   225
         Left            =   3120
         TabIndex        =   16
         Top             =   330
         Width           =   1305
      End
      Begin VB.CheckBox chkCaptionTransparent 
         Alignment       =   1  'Right Justify
         Caption         =   "Transparent"
         Height          =   225
         Left            =   3120
         TabIndex        =   20
         Top             =   690
         Width           =   1305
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
         Left            =   2670
         TabIndex        =   15
         Top             =   300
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
         Left            =   2670
         TabIndex        =   19
         Top             =   660
         Width           =   285
      End
      Begin VB.CommandButton btnTagLineColor 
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
         Left            =   2670
         TabIndex        =   23
         Top             =   1020
         Width           =   285
      End
      Begin MSComctlLib.ImageCombo cboTagLineStyle 
         Height          =   330
         Left            =   1140
         TabIndex        =   25
         Top             =   1350
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   582
         _Version        =   393216
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
      End
      Begin VB.Label lblBorderColor 
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   315
         Left            =   1140
         TabIndex        =   14
         Top             =   270
         Width           =   1845
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Border"
         Height          =   195
         Left            =   150
         TabIndex        =   13
         Top             =   330
         Width           =   465
      End
      Begin VB.Label lblBackColor 
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   315
         Left            =   1140
         TabIndex        =   18
         Top             =   630
         Width           =   1845
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Background"
         Height          =   195
         Left            =   150
         TabIndex        =   17
         Top             =   690
         Width           =   870
      End
      Begin VB.Label lblTagLineColor 
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   315
         Left            =   1140
         TabIndex        =   22
         Top             =   990
         Width           =   1845
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Tag Colour"
         Height          =   195
         Left            =   150
         TabIndex        =   21
         Top             =   1050
         Width           =   780
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Tag Style"
         Height          =   195
         Left            =   150
         TabIndex        =   24
         Top             =   1410
         Width           =   675
      End
   End
   Begin VB.CommandButton btnLineColor 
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
      Left            =   2490
      TabIndex        =   4
      Top             =   570
      Width           =   285
   End
   Begin VB.TextBox txtSize 
      Height          =   315
      Left            =   960
      Locked          =   -1  'True
      TabIndex        =   6
      Text            =   "1"
      Top             =   900
      Width           =   390
   End
   Begin MSComCtl2.UpDown updLineSize 
      Height          =   315
      Left            =   1350
      TabIndex        =   7
      Top             =   900
      Width           =   255
      _ExtentX        =   450
      _ExtentY        =   556
      _Version        =   393216
      Value           =   1
      BuddyControl    =   "txtSize"
      BuddyDispid     =   196629
      OrigLeft        =   1350
      OrigTop         =   1170
      OrigRight       =   1605
      OrigBottom      =   1485
      Max             =   5
      Min             =   1
      SyncBuddy       =   -1  'True
      BuddyProperty   =   65547
      Enabled         =   -1  'True
   End
   Begin MSComctlLib.ImageCombo cboLineStyle 
      Height          =   330
      Left            =   960
      TabIndex        =   9
      Top             =   1260
      Width           =   1845
      _ExtentX        =   3254
      _ExtentY        =   582
      _Version        =   393216
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
   End
   Begin VB.TextBox txtTrendLabel 
      Height          =   315
      Left            =   960
      TabIndex        =   1
      Top             =   150
      Width           =   2325
   End
   Begin VB.CheckBox chkShowInLegend 
      Alignment       =   1  'Right Justify
      Caption         =   "Show in Legend"
      Height          =   225
      Left            =   120
      TabIndex        =   11
      Top             =   2100
      Width           =   1605
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2670
      TabIndex        =   31
      Top             =   2700
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3870
      TabIndex        =   32
      Top             =   2700
      Width           =   1095
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "Apply"
      Height          =   375
      Left            =   5070
      TabIndex        =   33
      Top             =   2700
      Width           =   1095
   End
   Begin MSComctlLib.ImageList imgTagLineStyle 
      Left            =   6360
      Top             =   2580
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   7560
      Top             =   2640
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList imgLineStyle 
      Left            =   6930
      Top             =   2610
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin VB.PictureBox Picture1 
      Enabled         =   0   'False
      Height          =   525
      Left            =   4740
      ScaleHeight     =   465
      ScaleWidth      =   1485
      TabIndex        =   34
      Top             =   2580
      Visible         =   0   'False
      Width           =   1545
   End
   Begin VB.Label lblLineColor 
      BorderStyle     =   1  'Fixed Single
      Enabled         =   0   'False
      Height          =   315
      Left            =   960
      TabIndex        =   3
      Top             =   540
      Width           =   1845
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Label"
      Height          =   195
      Left            =   150
      TabIndex        =   0
      Top             =   210
      Width           =   390
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Size"
      Height          =   195
      Left            =   150
      TabIndex        =   5
      Top             =   960
      Width           =   300
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Colour"
      Height          =   195
      Left            =   150
      TabIndex        =   2
      Top             =   600
      Width           =   450
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Style"
      Height          =   195
      Left            =   150
      TabIndex        =   8
      Top             =   1320
      Width           =   345
   End
End
Attribute VB_Name = "frmLineProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public oTrendLine As CTrend
Public oCtrl As PDSIGraph

Dim oLabelFont As CFont

Public Sub InitForm()
   txtTrendLabel.Text = oTrendLine.TrendLabel
   
   If oTrendLine.LinearRegressionLine Then
      chkShowEquation.Value = IIf(oTrendLine.ShowEquation, vbChecked, vbUnchecked)
      chkShowRSquared.Value = IIf(oTrendLine.ShowRSquared, vbChecked, vbUnchecked)
   Else
      chkShowEquation.Enabled = False
      chkShowRSquared.Enabled = False
   End If
   chkShowInLegend.Value = IIf(oTrendLine.ShowInLegend, vbChecked, vbUnchecked)
   chkKeepWithData.Value = IIf(oTrendLine.KeepWithData, vbChecked, vbUnchecked)
'   If oTrendLine.LinearRegressionLine Then
'      chkKeepWithData.Enabled = True
'      'chkKeepWithData.Visible = True
'   Else
'      chkKeepWithData.Enabled = False
'      'chkKeepWithData.Visible = True
'   End If
   chkKeepWithData.Enabled = True
   
   chkShowLabel.Value = IIf(oTrendLine.ShowLabel, vbChecked, vbUnchecked)
   chkShowGradient.Value = IIf(oTrendLine.ShowGradient, vbChecked, vbUnchecked)
   
   lblLineColor.BackColor = oTrendLine.Color
   updLineSize.Value = oTrendLine.Size
   
   'SetupColourCombo

   chkCaptionBorder.Value = IIf(oTrendLine.CaptionBorder, vbChecked, vbUnchecked)
   lblBackColor.BackColor = oTrendLine.CaptionBackColor
   lblBorderColor.BackColor = oTrendLine.CaptionBorderColor
   chkCaptionTransparent.Value = IIf(oTrendLine.CaptionTransparent, vbChecked, vbUnchecked)

   lblTagLineColor.BackColor = oTrendLine.TagLineColor
   SetupTaglineStyleCombo

   Set oLabelFont = New CFont

   With oTrendLine.Font
      oLabelFont.FontName = .FontName
      oLabelFont.Bold = .Bold
      oLabelFont.Italic = .Italic
      oLabelFont.Size = .Size
      oLabelFont.Strikethru = .Strikethru
      oLabelFont.Underline = .Underline
      oLabelFont.Color = .Color
   End With

End Sub


Private Sub ApplyChanges()
   oTrendLine.TrendLabel = txtTrendLabel.Text
   If oTrendLine.LinearRegressionLine Then
      oTrendLine.ShowEquation = (chkShowEquation.Value = vbChecked)
      oTrendLine.ShowRSquared = (chkShowRSquared.Value = vbChecked)
   End If
   oTrendLine.ShowInLegend = (chkShowInLegend.Value = vbChecked)
   'If oTrendLine.LinearRegressionLine Then
      oTrendLine.KeepWithData = (chkKeepWithData.Value = vbChecked)
   'End If
   
   oTrendLine.ShowLabel = (chkShowLabel.Value = vbChecked)
   oTrendLine.ShowGradient = (chkShowGradient.Value = vbChecked)
   
   oTrendLine.LineStyle = Val(Mid$(cboLineStyle.SelectedItem.Key, 2))
   oTrendLine.Color = lblLineColor.BackColor 'Val(Mid$(cboLineColor.SelectedItem.Key, 2))
   oTrendLine.Size = updLineSize.Value

   oTrendLine.CaptionBackColor = lblBackColor.BackColor
   oTrendLine.CaptionBorder = (chkCaptionBorder.Value = vbChecked)
   oTrendLine.CaptionBorderColor = lblBorderColor.BackColor
   oTrendLine.CaptionTransparent = (chkCaptionTransparent.Value = vbChecked)

   oTrendLine.TagLineColor = lblTagLineColor.BackColor
   oTrendLine.TagLineStyle = Val(Mid$(cboTagLineStyle.SelectedItem.Key, 2))


   With oTrendLine.Font
      .FontName = oLabelFont.FontName
      .Bold = oLabelFont.Bold
      .Italic = oLabelFont.Italic
      .Size = oLabelFont.Size
      .Strikethru = oLabelFont.Strikethru
      .Underline = oLabelFont.Underline
      .Color = oLabelFont.Color
   End With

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

Private Sub btnLabelFont_Click()
   On Error GoTo err_handler
   
   With CommonDialog1
      .Flags = cdlCFScreenFonts Or cdlCFEffects Or cdlCFTTOnly
   
      .FontName = oLabelFont.FontName
      .FontBold = oLabelFont.Bold
      .FontItalic = oLabelFont.Italic
      .FontSize = oLabelFont.Size
      .FontStrikethru = oLabelFont.Strikethru
      .FontUnderline = oLabelFont.Underline
      .Color = oLabelFont.Color
      
      .ShowFont
      
      oLabelFont.FontName = .FontName
      oLabelFont.Bold = .FontBold
      oLabelFont.Italic = .FontItalic
      oLabelFont.Size = .FontSize
      oLabelFont.Strikethru = .FontStrikethru
      oLabelFont.Underline = .FontUnderline
      oLabelFont.Color = .Color
   End With
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub btnLineColor_Click()
   CommonDialog1.Color = lblLineColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblLineColor.BackColor = CommonDialog1.Color

   'SetupLineStyleCombo imgYAxisMinorGridlinesStyle, cboYAxisMinorGridlinesStyle, Picture1, lblYAxisMinorGridlinesColor.BackColor
   SetupLineStyleCombo

End Sub


Private Sub btnTagLineColor_Click()
   CommonDialog1.Color = lblTagLineColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblTagLineColor.BackColor = CommonDialog1.Color
   
   SetupTaglineStyleCombo

End Sub

'Private Sub cboLineColor_Change()
'   'ChangeLineColors
'   SetupLineStyleCombo
'End Sub
'
'Private Sub cboLineColor_Click()
'DoEvents
'   'ChangeLineColors
'   SetupLineStyleCombo
'End Sub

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


'Private Sub SetupColourCombo()
'   On Error GoTo err_handler
'
'   Set cboLineColor.ImageList = Nothing
'
'   'Picture1.BackColor = vbMagenta
'   Picture1.DrawWidth = 1
'   Picture1.ForeColor = oTrendLine.Color 'vbBlack
'   Picture1.AutoRedraw = True
'
'   imgColour.MaskColor = cboLineColor.BackColor
'   Picture1.BackColor = imgColour.MaskColor 'vbMagenta
'
'   Picture1.ScaleMode = vbPixels
'   Picture1.Height = 14 * Screen.TwipsPerPixelY
'   Picture1.BorderStyle = vbBSNone
'   'ImageList1.MaskColor = vbMagenta
'
'   imgColour.ListImages.Clear
'
'   'Colours
'   Picture1.BackColor = vbBlack
'   Picture1.Cls
'   imgColour.ListImages.Add , "Black", Picture1.Image
'
'   Picture1.BackColor = vbBlue
'   Picture1.Cls
'   imgColour.ListImages.Add , "Blue", Picture1.Image
'
'   Picture1.BackColor = vbCyan
'   Picture1.Cls
'   imgColour.ListImages.Add , "Cyan", Picture1.Image
'
'   Picture1.BackColor = vbGreen
'   Picture1.Cls
'   imgColour.ListImages.Add , "Green", Picture1.Image
'
'   Picture1.BackColor = vbMagenta
'   Picture1.Cls
'   imgColour.ListImages.Add , "Magenta", Picture1.Image
'
'   Picture1.BackColor = vbRed
'   Picture1.Cls
'   imgColour.ListImages.Add , "Red", Picture1.Image
'
'   Picture1.BackColor = vbYellow
'   Picture1.Cls
'   imgColour.ListImages.Add , "Yellow", Picture1.Image
'
'
'   Set cboLineColor.ImageList = imgColour
'   cboLineColor.Text = ""
'   cboLineColor.ComboItems.Clear
'   cboLineColor.ComboItems.Add , CStr("Z" & vbBlack), "", "Black", "Black"
'   cboLineColor.ComboItems.Add , CStr("Z" & vbBlue), "", "Blue", "Blue"
'   cboLineColor.ComboItems.Add , CStr("Z" & vbCyan), "", "Cyan", "Cyan"
'   cboLineColor.ComboItems.Add , CStr("Z" & vbGreen), "", "Green", "Green"
'   cboLineColor.ComboItems.Add , CStr("Z" & vbMagenta), "", "Magenta", "Magenta"
'   cboLineColor.ComboItems.Add , CStr("Z" & vbRed), "", "Red", "Red"
'   cboLineColor.ComboItems.Add , CStr("Z" & vbYellow), "", "Yellow", "Yellow"
'
'   cboLineColor.ComboItems(CStr("Z" & oTrendLine.Color)).Selected = True
'
'exit_sub:
'   Exit Sub
'
'err_handler:
'   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupColourCombo()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
'   Resume exit_sub
'End Sub


Private Sub SetupLineStyleCombo()
Dim X1 As Long, Y1 As Long
Dim X2 As Long, Y2 As Long
   
   On Error GoTo err_handler
   
   Set cboLineStyle.ImageList = Nothing
   
   'Picture1.BackColor = vbMagenta
   Picture1.DrawWidth = updLineSize.Value '1
'   If cboLineColor.ComboItems.Count = 0 Then
'      Picture1.ForeColor = oTrendLine.Color
'   Else
      Picture1.ForeColor = lblLineColor.BackColor 'Val(Mid$(cboLineColor.SelectedItem.Key, 2)) 'oTrendLine.Color 'vbBlack
'   End If
   Picture1.AutoRedraw = True
   
   imgLineStyle.MaskColor = cboLineStyle.BackColor
   Picture1.BackColor = imgLineStyle.MaskColor 'vbMagenta

   Picture1.ScaleMode = vbPixels
   Picture1.Height = 14 * Screen.TwipsPerPixelY
   Picture1.BorderStyle = vbBSNone
   'ImageList1.MaskColor = vbMagenta
   
   imgLineStyle.ListImages.Clear
   
   X1 = Picture1.ScaleLeft
   Y1 = (Picture1.ScaleTop + Picture1.ScaleHeight) / 2
   X2 = Picture1.ScaleWidth
   Y2 = Y1
   
   'Line Styles
   Picture1.Cls
   'Picture1.DrawStyle = vbDash
   'Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
   LineAPI Picture1, X1, Y1, X2, Y2, Picture1.DrawWidth, Picture1.ForeColor, PS_DASH
   imgLineStyle.ListImages.Add , "Dash", Picture1.Image

   Picture1.Cls
   'Picture1.DrawStyle = vbDot
   'Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
   LineAPI Picture1, X1, Y1, X2, Y2, Picture1.DrawWidth, Picture1.ForeColor, PS_DOT
   imgLineStyle.ListImages.Add , "Dot", Picture1.Image

   Picture1.Cls
   'Picture1.DrawStyle = vbDashDot
   'Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
   LineAPI Picture1, X1, Y1, X2, Y2, Picture1.DrawWidth, Picture1.ForeColor, PS_DASHDOT
   imgLineStyle.ListImages.Add , "DashDot", Picture1.Image

   Picture1.Cls
   'Picture1.DrawStyle = vbDashDotDot
   'Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
   LineAPI Picture1, X1, Y1, X2, Y2, Picture1.DrawWidth, Picture1.ForeColor, PS_DASHDOTDOT
   imgLineStyle.ListImages.Add , "DashDotDot", Picture1.Image

   Picture1.Cls
   'Picture1.DrawStyle = vbSolid
   'Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
   LineAPI Picture1, X1, Y1, X2, Y2, Picture1.DrawWidth, Picture1.ForeColor, PS_SOLID
   imgLineStyle.ListImages.Add , "Solid", Picture1.Image

   
   Set cboLineStyle.ImageList = imgLineStyle
   cboLineStyle.Text = ""
'   cboLineStyle.ComboItems.Clear
   If cboLineStyle.ComboItems.Count = 0 Then
      cboLineStyle.ComboItems.Add , CStr("Z" & vbDash), "", "Dash"
      cboLineStyle.ComboItems.Add , CStr("Z" & vbDot), "", "Dot"
      cboLineStyle.ComboItems.Add , CStr("Z" & vbDashDot), "", "DashDot"
      cboLineStyle.ComboItems.Add , CStr("Z" & vbDashDotDot), "", "DashDotDot"
      cboLineStyle.ComboItems.Add , CStr("Z" & vbSolid), "", "Solid"
      cboLineStyle.ComboItems(CStr("Z" & oTrendLine.LineStyle)).Selected = True
   Else
      cboLineStyle.ComboItems(CStr("Z" & vbDash)).Image = "Dash"
      cboLineStyle.ComboItems(CStr("Z" & vbDot)).Image = "Dot"
      cboLineStyle.ComboItems(CStr("Z" & vbDashDot)).Image = "DashDot"
      cboLineStyle.ComboItems(CStr("Z" & vbDashDotDot)).Image = "DashDotDot"
      cboLineStyle.ComboItems(CStr("Z" & vbSolid)).Image = "Solid"
   End If

exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupLineStyleCombo()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
Resume
End Sub


Private Sub SetupTaglineStyleCombo()
Dim X1 As Long, Y1 As Long
Dim X2 As Long, Y2 As Long
   
   On Error GoTo err_handler
   
   Set cboTagLineStyle.ImageList = Nothing
   
   'Picture1.BackColor = vbMagenta
   Picture1.DrawWidth = 1 'updLineSize.Value '1
'   If cboLineColor.ComboItems.Count = 0 Then
'      Picture1.ForeColor = oTrendLine.Color
'   Else
      Picture1.ForeColor = lblTagLineColor.BackColor 'Val(Mid$(cboLineColor.SelectedItem.Key, 2)) 'oTrendLine.Color 'vbBlack
'   End If
   Picture1.AutoRedraw = True
   
   imgLineStyle.MaskColor = cboTagLineStyle.BackColor
   Picture1.BackColor = imgTagLineStyle.MaskColor 'vbMagenta

   Picture1.ScaleMode = vbPixels
   Picture1.Height = 14 * Screen.TwipsPerPixelY
   Picture1.BorderStyle = vbBSNone
   'ImageList1.MaskColor = vbMagenta
   
   imgTagLineStyle.ListImages.Clear
   
   X1 = Picture1.ScaleLeft
   Y1 = (Picture1.ScaleTop + Picture1.ScaleHeight) / 2
   X2 = Picture1.ScaleWidth
   Y2 = Y1
   
   'Line Styles
   Picture1.Cls
   'Picture1.DrawStyle = vbDash
   'Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
   LineAPI Picture1, X1, Y1, X2, Y2, Picture1.DrawWidth, Picture1.ForeColor, PS_DASH
   imgTagLineStyle.ListImages.Add , "Dash", Picture1.Image

   Picture1.Cls
   'Picture1.DrawStyle = vbDot
   'Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
   LineAPI Picture1, X1, Y1, X2, Y2, Picture1.DrawWidth, Picture1.ForeColor, PS_DOT
   imgTagLineStyle.ListImages.Add , "Dot", Picture1.Image

   Picture1.Cls
   'Picture1.DrawStyle = vbDashDot
   'Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
   LineAPI Picture1, X1, Y1, X2, Y2, Picture1.DrawWidth, Picture1.ForeColor, PS_DASHDOT
   imgTagLineStyle.ListImages.Add , "DashDot", Picture1.Image

   Picture1.Cls
   'Picture1.DrawStyle = vbDashDotDot
   'Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
   LineAPI Picture1, X1, Y1, X2, Y2, Picture1.DrawWidth, Picture1.ForeColor, PS_DASHDOTDOT
   imgTagLineStyle.ListImages.Add , "DashDotDot", Picture1.Image

   Picture1.Cls
   'Picture1.DrawStyle = vbSolid
   'Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
   LineAPI Picture1, X1, Y1, X2, Y2, Picture1.DrawWidth, Picture1.ForeColor, PS_SOLID
   imgTagLineStyle.ListImages.Add , "Solid", Picture1.Image

   
   Set cboTagLineStyle.ImageList = imgTagLineStyle
   cboTagLineStyle.Text = ""
'   cboLineStyle.ComboItems.Clear
   If cboTagLineStyle.ComboItems.Count = 0 Then
      cboTagLineStyle.ComboItems.Add , CStr("Z" & vbDash), "", "Dash"
      cboTagLineStyle.ComboItems.Add , CStr("Z" & vbDot), "", "Dot"
      cboTagLineStyle.ComboItems.Add , CStr("Z" & vbDashDot), "", "DashDot"
      cboTagLineStyle.ComboItems.Add , CStr("Z" & vbDashDotDot), "", "DashDotDot"
      cboTagLineStyle.ComboItems.Add , CStr("Z" & vbSolid), "", "Solid"
      cboTagLineStyle.ComboItems(CStr("Z" & oTrendLine.TagLineStyle)).Selected = True
   Else
      cboTagLineStyle.ComboItems(CStr("Z" & vbDash)).Image = "Dash"
      cboTagLineStyle.ComboItems(CStr("Z" & vbDot)).Image = "Dot"
      cboTagLineStyle.ComboItems(CStr("Z" & vbDashDot)).Image = "DashDot"
      cboTagLineStyle.ComboItems(CStr("Z" & vbDashDotDot)).Image = "DashDotDot"
      cboTagLineStyle.ComboItems(CStr("Z" & vbSolid)).Image = "Solid"
   End If

exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupTaglineStyleCombo()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
Resume
End Sub

Private Sub Form_Load()
   cmdCancel.Left = ((Me.ScaleWidth - Me.ScaleLeft) / 2) - (cmdCancel.Width / 2)
   cmdOK.Left = cmdCancel.Left - cmdOK.Width - (Screen.TwipsPerPixelX * 8)
   cmdApply.Left = cmdCancel.Left + cmdCancel.Width + (Screen.TwipsPerPixelX * 8)

End Sub

'Private Sub ChangeLineColors()
'Dim lVar As Long
'Dim hDC As Long
'Dim hOldBmp As Long
'
'   On Error GoTo err_handler
'
'   Set cboLineColor.ImageList = Nothing
'
'   'Picture1.BackColor = vbMagenta
'   DoEvents
'   Picture1.DrawWidth = 1
'   Picture1.ForeColor = Val(Mid$(cboLineColor.SelectedItem.Key, 2)) 'oTrendLine.Color 'vbBlack
'   Picture1.AutoRedraw = True
'
'   imgLineStyle.MaskColor = cboLineStyle.BackColor
'   Picture1.BackColor = imgLineStyle.MaskColor 'vbMagenta
'
'   Picture1.ScaleMode = vbPixels
'   Picture1.Height = 16 * Screen.TwipsPerPixelY
'   Picture1.BorderStyle = vbBSNone
'   'ImageList1.MaskColor = vbMagenta
'   'ImageList1.ListImages.Clear
'
'   'Line Styles
'   Picture1.Cls
'   Picture1.DrawStyle = vbDash
'   Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
'   'ImageList1.ListImages("Dash").Draw Picture2.hdc
''Picture1.PaintPicture ImageList1.ListImages("Dash").Picture, 0, 0, Picture1.Width, Picture1.Height
''Picture2.PaintPicture Picture1.Image, 0, 0  ', Picture1.Width, Picture1.Height
'   Picture2.Cls
''lVar = BitBlt(Picture2.hDC, 0, 0, 10, 10, Picture1.hDC, 0, 0, SRCCOPY)
'
'   hDC = GetDC(Picture2.hWnd)
'
'   lVar = BitBlt(hDC, 0, 0, Picture1.ScaleWidth, Picture1.ScaleHeight, Picture1.hDC, 0, 0, SRCCOPY)
'   lVar = ReleaseDC(Picture2.hWnd, hDC)
'   'Picture2.Refresh
'
'
'   'hDC = GetDC(ImageList1.ListImages("Dash").Picture.Handle)
'   hDC = CreateCompatibleDC(0&)
'   hOldBmp = SelectObject(hDC, ImageList1.ListImages("Dash").Picture.Handle)
'   lVar = BitBlt(hDC, 0, 0, Picture1.ScaleWidth, Picture1.ScaleHeight, Picture1.hDC, 0, 0, SRCCOPY)
'   Call SelectObject(hDC, hOldBmp)
'   Call DeleteDC(hDC)
'
'   'lVar = ReleaseDC(ImageList1.ListImages("Dash").Picture.Handle, hDC)
'
''ImageList1.ListImages("Dash").Picture.
'   Picture1.Cls
'   Picture1.DrawStyle = vbDot
'   Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
'   'ImageList1.ListImages("Dot").Draw Picture1.hDC
'   hDC = CreateCompatibleDC(0&)
'   'hOldBmp = SelectObject(hDC, ImageList1.ListImages("Dot").Picture.Handle)
'   hOldBmp = SelectObject(hDC, Picture2.Image.Handle)  ' ImageList1.ListImages("Dot").Picture.Handle)
'   lVar = BitBlt(hDC, 0, 0, Picture1.ScaleWidth, Picture1.ScaleHeight, Picture1.hDC, 0, 0, SRCCOPY)
'   Call SelectObject(hDC, hOldBmp)
'   Call DeleteDC(hDC)
'Picture2.Refresh
'Picture2.Picture = LoadPicture("")
'
'   Picture1.Cls
'   Picture1.DrawStyle = vbDashDot
'   Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
'   'ImageList1.ListImages("DashDot").Draw Picture1.hDC
'   hDC = CreateCompatibleDC(0&)
'   hOldBmp = SelectObject(hDC, ImageList1.ListImages("DashDot").Picture.Handle)
'   lVar = BitBlt(hDC, 0, 0, Picture1.ScaleWidth, Picture1.ScaleHeight, Picture1.hDC, 0, 0, SRCCOPY)
'   Call SelectObject(hDC, hOldBmp)
'   Call DeleteDC(hDC)
'
'   Picture1.Cls
'   Picture1.DrawStyle = vbDashDotDot
'   Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
'   'ImageList1.ListImages("DashDotDot").Draw Picture1.hDC
'   hDC = CreateCompatibleDC(Picture1.hDC)
'   hOldBmp = Picture1.Image.Handle 'SelectObject(hDC, Picture1.Image.Handle)  '.Handle) ' ImageList1.ListImages("DashDotDot").Picture.Handle)
''   lVar = BitBlt(hDC, 0, 0, Picture1.ScaleWidth, Picture1.ScaleHeight, Picture1.hDC, 0, 0, SRCCOPY)
''   Call SelectObject(hDC, hOldBmp)
''   Call DeleteDC(hDC)
''ImageList1.ListImages("DashDotDot").Draw Picture2.hDC
''Set ImageList1.ListImages("DashDotDot").Picture = Picture1.Picture ' Picture2.hDC
''Picture2.Refresh
'ImageList_Replace ImageList1.hImageList, 1, hOldBmp, &O0
'   Call SelectObject(hDC, hOldBmp)
'   Call DeleteDC(hDC)
'
'   Picture1.Cls
'   Picture1.DrawStyle = vbSolid
'   Picture1.Line (Picture1.ScaleLeft, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))-(Picture1.ScaleWidth, (Picture1.ScaleTop + Picture1.ScaleHeight / 2))
'   'ImageList1.ListImages("Solid").Draw Picture1.hDC
'   hDC = CreateCompatibleDC(0&)
'   hOldBmp = SelectObject(hDC, ImageList1.ListImages("Solid").Picture.Handle)
'   lVar = BitBlt(hDC, 0, 0, Picture1.ScaleWidth, Picture1.ScaleHeight, Picture1.hDC, 0, 0, SRCCOPY)
'   Call SelectObject(hDC, hOldBmp)
'   Call DeleteDC(hDC)
'
''cboLineStyle.Refresh
'
'exit_sub:
'   Exit Sub
'
'err_handler:
'   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".ChangeLineColors()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
'   Resume exit_sub
'Resume
'End Sub


Private Sub updLineSize_Change()
   SetupLineStyleCombo

End Sub
