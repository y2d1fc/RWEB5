VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmLineObjProperties 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Line Properties"
   ClientHeight    =   4605
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8580
   Icon            =   "frmLineObjProperties.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4605
   ScaleWidth      =   8580
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtDepth 
      Height          =   315
      Left            =   960
      TabIndex        =   38
      Top             =   1830
      Width           =   1005
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "Apply"
      Height          =   375
      Left            =   5070
      TabIndex        =   36
      Top             =   4110
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3870
      TabIndex        =   35
      Top             =   4110
      Width           =   1095
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2670
      TabIndex        =   34
      Top             =   4110
      Width           =   1095
   End
   Begin VB.TextBox txtTrendLabel 
      Height          =   315
      Left            =   960
      TabIndex        =   1
      Top             =   150
      Width           =   2325
   End
   Begin VB.TextBox txtSize 
      Height          =   315
      Left            =   960
      Locked          =   -1  'True
      TabIndex        =   6
      Text            =   "1"
      Top             =   990
      Width           =   390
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
      Top             =   660
      Width           =   285
   End
   Begin VB.Frame Frame1 
      Caption         =   "Label Properties"
      Height          =   3885
      Left            =   3570
      TabIndex        =   10
      Top             =   60
      Width           =   4905
      Begin VB.CommandButton btnLabelFont 
         Caption         =   "Font ..."
         Height          =   315
         Left            =   150
         TabIndex        =   25
         Top             =   2220
         Width           =   1095
      End
      Begin VB.Frame Frame3 
         Caption         =   "Vertical Alignment"
         Height          =   555
         Left            =   180
         TabIndex        =   30
         Top             =   3180
         Width           =   4545
         Begin VB.OptionButton optAlignVert 
            Caption         =   "Top"
            Height          =   285
            Index           =   0
            Left            =   150
            TabIndex        =   31
            Top             =   210
            Width           =   615
         End
         Begin VB.OptionButton optAlignVert 
            Caption         =   "Centre"
            Height          =   285
            Index           =   1
            Left            =   990
            TabIndex        =   32
            Top             =   210
            Width           =   825
         End
         Begin VB.OptionButton optAlignVert 
            Caption         =   "Bottom"
            Height          =   285
            Index           =   2
            Left            =   1950
            TabIndex        =   33
            Top             =   210
            Width           =   825
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Horizontal Alignment"
         Height          =   555
         Left            =   180
         TabIndex        =   26
         Top             =   2610
         Width           =   4545
         Begin VB.OptionButton optAlignHoriz 
            Caption         =   "Left"
            Height          =   285
            Index           =   0
            Left            =   150
            TabIndex        =   27
            Top             =   210
            Width           =   615
         End
         Begin VB.OptionButton optAlignHoriz 
            Caption         =   "Centre"
            Height          =   285
            Index           =   1
            Left            =   990
            TabIndex        =   28
            Top             =   210
            Width           =   825
         End
         Begin VB.OptionButton optAlignHoriz 
            Caption         =   "Right"
            Height          =   285
            Index           =   2
            Left            =   1950
            TabIndex        =   29
            Top             =   210
            Width           =   735
         End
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
         TabIndex        =   21
         Top             =   1020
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
         TabIndex        =   17
         Top             =   660
         Width           =   285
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
         TabIndex        =   13
         Top             =   300
         Width           =   285
      End
      Begin VB.CheckBox chkCaptionTransparent 
         Alignment       =   1  'Right Justify
         Caption         =   "Transparent"
         Height          =   225
         Left            =   3120
         TabIndex        =   18
         Top             =   690
         Width           =   1305
      End
      Begin VB.CheckBox chkCaptionBorder 
         Alignment       =   1  'Right Justify
         Caption         =   "Show Border"
         Height          =   225
         Left            =   3120
         TabIndex        =   14
         Top             =   330
         Width           =   1305
      End
      Begin VB.CheckBox chkShowLabel 
         Alignment       =   1  'Right Justify
         Caption         =   "Show Label"
         Height          =   225
         Left            =   120
         TabIndex        =   24
         Top             =   1890
         Width           =   1215
      End
      Begin MSComctlLib.ImageCombo cboTagLineStyle 
         Height          =   330
         Left            =   1140
         TabIndex        =   23
         Top             =   1350
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   582
         _Version        =   393216
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Tag Style"
         Height          =   195
         Left            =   150
         TabIndex        =   22
         Top             =   1410
         Width           =   675
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Tag Colour"
         Height          =   195
         Left            =   150
         TabIndex        =   19
         Top             =   1050
         Width           =   780
      End
      Begin VB.Label lblTagLineColor 
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   315
         Left            =   1140
         TabIndex        =   20
         Top             =   990
         Width           =   1845
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Background"
         Height          =   195
         Left            =   150
         TabIndex        =   15
         Top             =   690
         Width           =   870
      End
      Begin VB.Label lblBackColor 
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   315
         Left            =   1140
         TabIndex        =   16
         Top             =   630
         Width           =   1845
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Border"
         Height          =   195
         Left            =   150
         TabIndex        =   11
         Top             =   330
         Width           =   465
      End
      Begin VB.Label lblBorderColor 
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   315
         Left            =   1140
         TabIndex        =   12
         Top             =   270
         Width           =   1845
      End
   End
   Begin MSComCtl2.UpDown updLineSize 
      Height          =   315
      Left            =   1350
      TabIndex        =   7
      Top             =   990
      Width           =   255
      _ExtentX        =   450
      _ExtentY        =   556
      _Version        =   393216
      Value           =   1
      BuddyControl    =   "txtSize"
      BuddyDispid     =   196614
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
      Top             =   1350
      Width           =   1845
      _ExtentX        =   3254
      _ExtentY        =   582
      _Version        =   393216
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
   End
   Begin VB.PictureBox Picture1 
      Enabled         =   0   'False
      Height          =   525
      Left            =   4740
      ScaleHeight     =   465
      ScaleWidth      =   1485
      TabIndex        =   37
      Top             =   4170
      Visible         =   0   'False
      Width           =   1545
   End
   Begin MSComctlLib.ImageList imgTagLineStyle 
      Left            =   6750
      Top             =   3960
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList imgLineStyle 
      Left            =   7320
      Top             =   3990
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   7950
      Top             =   4020
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Depth"
      Height          =   195
      Left            =   150
      TabIndex        =   39
      Top             =   1890
      Width           =   435
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Style"
      Height          =   195
      Left            =   150
      TabIndex        =   8
      Top             =   1410
      Width           =   345
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Colour"
      Height          =   195
      Left            =   150
      TabIndex        =   2
      Top             =   690
      Width           =   450
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Size"
      Height          =   195
      Left            =   150
      TabIndex        =   5
      Top             =   1050
      Width           =   300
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
   Begin VB.Label lblLineColor 
      BorderStyle     =   1  'Fixed Single
      Enabled         =   0   'False
      Height          =   315
      Left            =   960
      TabIndex        =   3
      Top             =   630
      Width           =   1845
   End
End
Attribute VB_Name = "frmLineObjProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public oLineObj As CLineObj
Public oCtrl As PDSIGraph

Dim oLabelFont As CFont


Public Sub InitForm()
On Error GoTo err_handler

   txtTrendLabel.Text = oLineObj.Label
   
'   If oLineObj.LinearRegressionLine Then
'      chkShowEquation.Value = IIf(oLineObj.ShowEquation, vbChecked, vbUnchecked)
'      chkShowRSquared.Value = IIf(oLineObj.ShowRSquared, vbChecked, vbUnchecked)
'   Else
'      chkShowEquation.Enabled = False
'      chkShowRSquared.Enabled = False
'   End If
'   chkShowInLegend.Value = IIf(oLineObj.ShowInLegend, vbChecked, vbUnchecked)
   
   chkShowLabel.Value = IIf(oLineObj.ShowLabel, vbChecked, vbUnchecked)
'   chkShowGradient.Value = IIf(oLineObj.ShowGradient, vbChecked, vbUnchecked)
   
   lblLineColor.BackColor = oLineObj.Color
   updLineSize.Value = oLineObj.Size
   
   'SetupColourCombo

   chkCaptionBorder.Value = IIf(oLineObj.CaptionBorder, vbChecked, vbUnchecked)
   lblBackColor.BackColor = oLineObj.CaptionBackColor
   lblBorderColor.BackColor = oLineObj.CaptionBorderColor
   chkCaptionTransparent.Value = IIf(oLineObj.CaptionTransparent, vbChecked, vbUnchecked)

   lblTagLineColor.BackColor = oLineObj.TagLineColor
   SetupTaglineStyleCombo

   'Horizontal Alignment
   If oLineObj.CaptionOffsetX = 0 Then
      If oLineObj.CaptionHzAlign = hAlignLeft Then
         optAlignHoriz(0).Value = True
      ElseIf oLineObj.CaptionHzAlign = hAlignRight Then
         optAlignHoriz(2).Value = True
      Else
         optAlignHoriz(1).Value = True
      End If
   End If
   
   'Vertical Alignment
   If oLineObj.CaptionOffsetY = 0 Then
      If oLineObj.CaptionVertAlign = vAlignTop Then
         optAlignVert(0).Value = True
      ElseIf oLineObj.CaptionVertAlign = vAlignBottom Then
         optAlignVert(2).Value = True
      Else
         optAlignVert(1).Value = True
      End If
   End If

   Set oLabelFont = New CFont
   
   With oLineObj.Font
      oLabelFont.FontName = .FontName
      oLabelFont.Bold = .Bold
      oLabelFont.Italic = .Italic
      oLabelFont.Size = .Size
      oLabelFont.Strikethru = .Strikethru
      oLabelFont.Underline = .Underline
      oLabelFont.Color = .Color
   End With

   txtDepth.Text = Format$(oLineObj.PointA.Y, "0.000")
   txtDepth.DataChanged = False
exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupLineStyleCombo()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
Resume
End Sub


Private Sub ApplyChanges()
   oLineObj.Label = txtTrendLabel.Text
'   If oLineObj.LinearRegressionLine Then
'      oLineObj.ShowEquation = (chkShowEquation.Value = vbChecked)
'      oLineObj.ShowRSquared = (chkShowRSquared.Value = vbChecked)
'   End If
'   oLineObj.ShowInLegend = (chkShowInLegend.Value = vbChecked)
   oLineObj.ShowLabel = (chkShowLabel.Value = vbChecked)
'   oLineObj.ShowGradient = (chkShowGradient.Value = vbChecked)
   
   oLineObj.LineStyle = Val(Mid$(cboLineStyle.SelectedItem.Key, 2))
   oLineObj.Color = lblLineColor.BackColor 'Val(Mid$(cboLineColor.SelectedItem.Key, 2))
   oLineObj.Size = updLineSize.Value

   oLineObj.CaptionBackColor = lblBackColor.BackColor
   oLineObj.CaptionBorder = (chkCaptionBorder.Value = vbChecked)
   oLineObj.CaptionBorderColor = lblBorderColor.BackColor
   oLineObj.CaptionTransparent = (chkCaptionTransparent.Value = vbChecked)

   oLineObj.TagLineColor = lblTagLineColor.BackColor
   oLineObj.TagLineStyle = Val(Mid$(cboTagLineStyle.SelectedItem.Key, 2))

   If optAlignHoriz(0).Value Then
      oLineObj.CaptionHzAlign = hAlignLeft
      oLineObj.CaptionOffsetX = 0
   ElseIf optAlignHoriz(1).Value Then
      oLineObj.CaptionHzAlign = hAlignCenter
      oLineObj.CaptionOffsetX = 0
   ElseIf optAlignHoriz(2).Value Then
      oLineObj.CaptionHzAlign = hAlignRight
      oLineObj.CaptionOffsetX = 0
   End If
   
   If optAlignVert(0).Value Then
      oLineObj.CaptionVertAlign = vAlignTop
      oLineObj.CaptionOffsetY = 0
   ElseIf optAlignVert(1).Value Then
      oLineObj.CaptionVertAlign = vAlignNone
      oLineObj.CaptionOffsetY = 0
   ElseIf optAlignVert(2).Value Then
      oLineObj.CaptionVertAlign = vAlignBottom
      oLineObj.CaptionOffsetY = 0
   End If
   
   With oLineObj.Font
      .FontName = oLabelFont.FontName
      .Bold = oLabelFont.Bold
      .Italic = oLabelFont.Italic
      .Size = oLabelFont.Size
      .Strikethru = oLabelFont.Strikethru
      .Underline = oLabelFont.Underline
      .Color = oLabelFont.Color
   End With
   
   If txtDepth.DataChanged Then
      If IsNumeric(txtDepth.Text) Then
         oLineObj.PointA.Y = CDbl(txtDepth.Text)
         oLineObj.PointB.Y = oLineObj.PointA.Y
      End If
   End If
   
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
      cboLineStyle.ComboItems(CStr("Z" & oLineObj.LineStyle)).Selected = True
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
      cboTagLineStyle.ComboItems(CStr("Z" & oLineObj.TagLineStyle)).Selected = True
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

