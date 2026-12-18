VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmSeriesOptions 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Series Options"
   ClientHeight    =   5460
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8925
   Icon            =   "frmSeriesOptions.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5460
   ScaleWidth      =   8925
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2340
      TabIndex        =   37
      Top             =   4725
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3570
      TabIndex        =   36
      Top             =   4725
      Width           =   1095
   End
   Begin VB.CommandButton cmdApply 
      Caption         =   "Apply"
      Height          =   375
      Left            =   4770
      TabIndex        =   35
      Top             =   4725
      Width           =   1095
   End
   Begin VB.PictureBox Picture1 
      Enabled         =   0   'False
      Height          =   525
      Left            =   750
      ScaleHeight     =   465
      ScaleWidth      =   1485
      TabIndex        =   34
      Top             =   4590
      Visible         =   0   'False
      Width           =   1545
   End
   Begin VB.CheckBox chkMoveable 
      Caption         =   "Moveable"
      Enabled         =   0   'False
      Height          =   345
      Left            =   1470
      TabIndex        =   33
      Top             =   2940
      Visible         =   0   'False
      Width           =   1065
   End
   Begin VB.Frame fraSeriesLine 
      Caption         =   "Line"
      Height          =   1995
      Left            =   1500
      TabIndex        =   22
      Top             =   630
      Width           =   2475
      Begin VB.TextBox txtSize 
         Height          =   315
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   26
         Text            =   "1"
         Top             =   1200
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
         Left            =   2070
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   870
         Width           =   255
      End
      Begin VB.OptionButton optSeriesLine 
         Caption         =   "None"
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   24
         Top             =   210
         Width           =   1125
      End
      Begin VB.OptionButton optSeriesLine 
         Caption         =   "Custom"
         Height          =   315
         Index           =   1
         Left            =   120
         TabIndex        =   23
         Top             =   510
         Width           =   1125
      End
      Begin MSComCtl2.UpDown updLineSize 
         Height          =   315
         Left            =   1470
         TabIndex        =   27
         Top             =   1200
         Width           =   255
         _ExtentX        =   450
         _ExtentY        =   556
         _Version        =   393216
         Value           =   1
         AutoBuddy       =   -1  'True
         BuddyControl    =   "txtSize"
         BuddyDispid     =   196615
         OrigLeft        =   1455
         OrigTop         =   1200
         OrigRight       =   1710
         OrigBottom      =   1515
         Max             =   5
         Min             =   1
         SyncBuddy       =   -1  'True
         BuddyProperty   =   65547
         Enabled         =   -1  'True
      End
      Begin MSComctlLib.ImageCombo cboLineStyle 
         Height          =   330
         Left            =   1080
         TabIndex        =   28
         Top             =   1560
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   582
         _Version        =   393216
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         Caption         =   "Style"
         Height          =   195
         Left            =   390
         TabIndex        =   32
         Top             =   1620
         Width           =   345
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         Caption         =   "Colour"
         Height          =   195
         Left            =   390
         TabIndex        =   31
         Top             =   900
         Width           =   450
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "Size"
         Height          =   195
         Left            =   390
         TabIndex        =   30
         Top             =   1260
         Width           =   300
      End
      Begin VB.Label lblLineColor 
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   315
         Left            =   1080
         TabIndex        =   29
         Top             =   840
         Width           =   1275
      End
   End
   Begin VB.Frame fraSeriesMarker 
      Caption         =   "Marker"
      Height          =   2685
      Left            =   4080
      TabIndex        =   7
      Top             =   630
      Width           =   2715
      Begin VB.OptionButton optSeriesMarker 
         Caption         =   "Custom"
         Height          =   315
         Index           =   1
         Left            =   120
         TabIndex        =   12
         Top             =   510
         Width           =   1125
      End
      Begin VB.OptionButton optSeriesMarker 
         Caption         =   "None"
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   210
         Width           =   1125
      End
      Begin VB.CommandButton btnMarkerColor 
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
         Left            =   2310
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   870
         Width           =   255
      End
      Begin VB.TextBox txtMarkerSize 
         Height          =   315
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   13
         Text            =   "1"
         Top             =   1200
         Width           =   390
      End
      Begin VB.CommandButton btnMarkerBackColor 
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
         Left            =   2310
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1950
         Width           =   255
      End
      Begin VB.CheckBox chkMarkerBackground 
         Caption         =   "Show Background"
         Height          =   285
         Left            =   390
         TabIndex        =   8
         Top             =   2310
         Width           =   1875
      End
      Begin MSComCtl2.UpDown updMarkerSize 
         Height          =   315
         Left            =   1710
         TabIndex        =   14
         Top             =   1200
         Width           =   255
         _ExtentX        =   450
         _ExtentY        =   556
         _Version        =   393216
         Value           =   1
         AutoBuddy       =   -1  'True
         BuddyControl    =   "txtMarkerSize"
         BuddyDispid     =   196625
         OrigLeft        =   1710
         OrigTop         =   1200
         OrigRight       =   1965
         OrigBottom      =   1515
         Max             =   5
         Min             =   1
         SyncBuddy       =   -1  'True
         BuddyProperty   =   65547
         Enabled         =   -1  'True
      End
      Begin MSComctlLib.ImageCombo cboMarkerStyle 
         Height          =   330
         Left            =   1320
         TabIndex        =   15
         Top             =   1560
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   582
         _Version        =   393216
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
      End
      Begin VB.Label lblMarkerColor 
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   315
         Left            =   1320
         TabIndex        =   21
         Top             =   840
         Width           =   1275
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         Caption         =   "Size"
         Height          =   195
         Left            =   390
         TabIndex        =   20
         Top             =   1260
         Width           =   300
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Foreground"
         Height          =   195
         Left            =   390
         TabIndex        =   19
         Top             =   900
         Width           =   810
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         Caption         =   "Background"
         Height          =   195
         Left            =   390
         TabIndex        =   18
         Top             =   1980
         Width           =   870
      End
      Begin VB.Label lblMarkerBackColor 
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   315
         Left            =   1320
         TabIndex        =   17
         Top             =   1920
         Width           =   1275
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         Caption         =   "Style"
         Height          =   195
         Left            =   390
         TabIndex        =   16
         Top             =   1620
         Width           =   345
      End
   End
   Begin VB.Frame fraSeriesMultiScale 
      Caption         =   "Multi X Scale"
      Height          =   705
      Left            =   1500
      TabIndex        =   1
      Top             =   3330
      Width           =   4725
      Begin VB.TextBox txtXScaleMax 
         Height          =   315
         Left            =   2070
         TabIndex        =   4
         Text            =   "1"
         Top             =   240
         Width           =   810
      End
      Begin VB.TextBox txtXScaleMin 
         Height          =   315
         Left            =   630
         TabIndex        =   3
         Text            =   "1"
         Top             =   240
         Width           =   810
      End
      Begin VB.CheckBox chkXScaleReverse 
         Caption         =   "Reverse Values"
         Height          =   285
         Left            =   3180
         TabIndex        =   2
         Top             =   270
         Width           =   1485
      End
      Begin VB.Label lblXScaleMax 
         AutoSize        =   -1  'True
         Caption         =   "Max"
         Height          =   195
         Left            =   1560
         TabIndex        =   6
         Top             =   300
         Width           =   300
      End
      Begin VB.Label lblXScaleMin 
         AutoSize        =   -1  'True
         Caption         =   "Min"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   300
         Width           =   255
      End
   End
   Begin VB.ListBox lstSeries 
      Height          =   3960
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   1305
   End
   Begin MSComctlLib.ImageList imgLineStyle 
      Left            =   3990
      Top             =   3810
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList imgMarkerStyle 
      Left            =   4620
      Top             =   3810
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   450
      Top             =   4650
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmSeriesOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public oCtrl As PDSIGraph

Dim oCtrlSeries As CSeriesCol
Dim m_curSeries As Long

Private Sub ApplyChanges()
Dim oSeries As CSeries
Dim oTmpSeries As CSeries
Dim lSeries As Long

   
   'Series
   '-------
   If m_curSeries > 0 Then
      StoreSeries m_curSeries
   End If
   
   
   For lSeries = 1 To oCtrlSeries.Count
      Set oTmpSeries = oCtrlSeries(lSeries)
      Set oSeries = oCtrl.Series(lSeries)
      
      With oTmpSeries
         oSeries.DataLabelContents = .DataLabelContents
         oSeries.DataLabelFont.Bold = .DataLabelFont.Bold
         oSeries.DataLabelFont.Color = .DataLabelFont.Color
         oSeries.DataLabelFont.FontName = .DataLabelFont.FontName
         oSeries.DataLabelFont.Italic = .DataLabelFont.Italic
         oSeries.DataLabelFont.Size = .DataLabelFont.Size
         oSeries.DataLabelFont.Strikethru = .DataLabelFont.Strikethru
         oSeries.DataLabelFont.Underline = .DataLabelFont.Underline
         oSeries.DataLabelHorizontalPos = .DataLabelHorizontalPos
         oSeries.DataLabelVerticalPos = .DataLabelVerticalPos
         oSeries.LineColor = .LineColor
         oSeries.LineSize = .LineSize
         oSeries.LineStyle = .LineStyle
         oSeries.Locked = .Locked
         oSeries.MarkerBorder = .MarkerBorder
         oSeries.MarkerBorderColor = .MarkerBorderColor
         oSeries.ScaleMaxX = .ScaleMaxX
         oSeries.ScaleMinX = .ScaleMinX
         oSeries.ScaleXReverse = .ScaleXReverse
         oSeries.SeriesLabel = .SeriesLabel
         oSeries.SeriesShape = .SeriesShape
         oSeries.SeriesShapeColor = .SeriesShapeColor
         oSeries.SeriesShapeSize = .SeriesShapeSize
         oSeries.ShowDataLabel = .ShowDataLabel
         oSeries.ShowInLegend = .ShowInLegend
         oSeries.ShowLine = .ShowLine
         oSeries.ShowMarkers = .ShowMarkers
         oSeries.ShowTrendline = .ShowTrendline
         oSeries.TrendlineColor = .TrendlineColor
         oSeries.TrendlineLabel = .TrendlineLabel
         oSeries.TrendlineSize = .TrendlineSize
         oSeries.TrendLineStyle = .TrendLineStyle
         
      End With
   Next

End Sub


Private Sub btnLineColor_Click()
   CommonDialog1.Color = lblLineColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblLineColor.BackColor = CommonDialog1.Color

   SetupLineStyleCombo imgLineStyle, cboLineStyle, Picture1, lblLineColor.BackColor, updLineSize.Value
End Sub

Private Sub btnMarkerBackColor_Click()
   CommonDialog1.Color = lblMarkerBackColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblMarkerBackColor.BackColor = CommonDialog1.Color

   'SetupLineStyleCombo imgLineStyle, cboLineStyle, Picture1, lblLineColor.BackColor, updLineSize.Value
End Sub

Private Sub btnMarkerColor_Click()
   CommonDialog1.Color = lblMarkerColor.BackColor
   CommonDialog1.Flags = cdlCCRGBInit
   CommonDialog1.ShowColor
   lblMarkerColor.BackColor = CommonDialog1.Color

   SetupMarkerStyleCombo imgMarkerStyle, cboMarkerStyle, Picture1, lblMarkerColor.BackColor, updMarkerSize.Value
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
   oCtrl.Refresh
   Unload Me
End Sub


Private Sub Form_Load()
Dim oSeries As CSeries
Dim oNewSeries As CSeries
Dim lSeries As Long


   Set oCtrlSeries = New CSeriesCol
   lstSeries.Clear
   
   lSeries = 0
   For Each oSeries In oCtrl.Series
      Set oNewSeries = oCtrlSeries.Add(oSeries.SeriesLabel, oSeries.TrendlineLabel, oSeries.Key)
      lSeries = lSeries + 1
      
      If Not oSeries.SpecialSeries Then
         lstSeries.AddItem oSeries.SeriesLabel
         lstSeries.ItemData(lstSeries.NewIndex) = lSeries
      End If
      
      With oSeries
         oNewSeries.DataLabelContents = .DataLabelContents
         oNewSeries.DataLabelFont.Bold = .DataLabelFont.Bold
         oNewSeries.DataLabelFont.Color = .DataLabelFont.Color
         oNewSeries.DataLabelFont.FontName = .DataLabelFont.FontName
         oNewSeries.DataLabelFont.Italic = .DataLabelFont.Italic
         oNewSeries.DataLabelFont.Size = .DataLabelFont.Size
         oNewSeries.DataLabelFont.Strikethru = .DataLabelFont.Strikethru
         oNewSeries.DataLabelFont.Underline = .DataLabelFont.Underline
         oNewSeries.DataLabelHorizontalPos = .DataLabelHorizontalPos
         oNewSeries.DataLabelVerticalPos = .DataLabelVerticalPos
         oNewSeries.LineColor = .LineColor
         oNewSeries.LineSize = .LineSize
         oNewSeries.LineStyle = .LineStyle
         oNewSeries.Locked = .Locked
         oNewSeries.MarkerBorder = .MarkerBorder
         oNewSeries.MarkerBorderColor = .MarkerBorderColor
         oNewSeries.ScaleMaxX = .ScaleMaxX
         oNewSeries.ScaleMinX = .ScaleMinX
         oNewSeries.ScaleXReverse = .ScaleXReverse
         oNewSeries.SeriesLabel = .SeriesLabel
         oNewSeries.SeriesShape = .SeriesShape
         oNewSeries.SeriesShapeColor = .SeriesShapeColor
         oNewSeries.SeriesShapeSize = .SeriesShapeSize
         oNewSeries.ShowDataLabel = .ShowDataLabel
         oNewSeries.ShowInLegend = .ShowInLegend
         oNewSeries.ShowLine = .ShowLine
         oNewSeries.ShowMarkers = .ShowMarkers
         oNewSeries.ShowTrendline = .ShowTrendline
         oNewSeries.TrendlineColor = .TrendlineColor
         oNewSeries.TrendlineLabel = .TrendlineLabel
         oNewSeries.TrendlineSize = .TrendlineSize
         oNewSeries.TrendLineStyle = .TrendLineStyle
         
      End With
   Next
   
   m_curSeries = -1
   
   'If oCtrl.Series.Count <> 0 Then
   If lstSeries.ListCount <> 0 Then
      'ShowSeries lstSeries.ItemData(0)
      lstSeries.ListIndex = 0
   Else
   End If

   cmdCancel.Left = ((Me.ScaleWidth - Me.ScaleLeft) / 2) - (cmdCancel.Width / 2)
   cmdOK.Left = cmdCancel.Left - cmdOK.Width - (Screen.TwipsPerPixelX * 8)
   cmdApply.Left = cmdCancel.Left + cmdCancel.Width + (Screen.TwipsPerPixelX * 8)
End Sub


Private Sub StoreSeries(ByVal lSeries As Long)
   oCtrlSeries(lSeries).ShowLine = optSeriesLine(1).Value
   oCtrlSeries(lSeries).LineColor = lblLineColor.BackColor
   oCtrlSeries(lSeries).LineSize = updLineSize.Value

   oCtrlSeries(lSeries).LineStyle = Val(Mid$(cboLineStyle.SelectedItem.Key, 2))

   oCtrlSeries(lSeries).ShowMarkers = optSeriesMarker(1).Value
   oCtrlSeries(lSeries).SeriesShapeColor = lblMarkerColor.BackColor
   oCtrlSeries(lSeries).SeriesShapeSize = updMarkerSize.Value

   oCtrlSeries(lSeries).MarkerBorder = (chkMarkerBackground.Value = vbChecked)
   oCtrlSeries(lSeries).MarkerBorderColor = lblMarkerBackColor.BackColor

   oCtrlSeries(lSeries).SeriesShape = Val(Mid(cboMarkerStyle.SelectedItem.Key, 2))

   If oCtrl.MultiScale Then
      oCtrlSeries(lSeries).ScaleMinX = txtXScaleMin.Text
      oCtrlSeries(lSeries).ScaleMaxX = txtXScaleMax.Text
      oCtrlSeries(lSeries).ScaleXReverse = (chkXScaleReverse.Value = vbChecked)
   End If

   oCtrlSeries(lSeries).Locked = (chkMoveable.Value = vbUnchecked)

End Sub


Private Sub ShowSeries(ByVal lSeries As Long)
   'Series - Line
   If Not oCtrlSeries(lSeries).ShowLine Then
      optSeriesLine(0).Value = True    'None
   Else
      optSeriesLine(1).Value = True    'Custom
   End If
   lblLineColor.BackColor = oCtrlSeries(lSeries).LineColor
   updLineSize.Value = oCtrlSeries(lSeries).LineSize

   SetupLineStyleCombo imgLineStyle, cboLineStyle, Picture1, lblLineColor.BackColor, updLineSize.Value
   cboLineStyle.ComboItems(CStr("Z" & oCtrlSeries(lSeries).LineStyle)).Selected = True

   'Series - Marker
   If Not oCtrlSeries(lSeries).ShowMarkers Then
      optSeriesMarker(0).Value = True     'None
   Else
      optSeriesMarker(1).Value = True     'Custom
   End If
   lblMarkerColor.BackColor = oCtrlSeries(lSeries).SeriesShapeColor
   updMarkerSize.Value = oCtrlSeries(lSeries).SeriesShapeSize

   If oCtrlSeries(lSeries).MarkerBorder Then
      chkMarkerBackground.Value = vbChecked
   Else
      chkMarkerBackground.Value = vbUnchecked
   End If
   lblMarkerBackColor.BackColor = oCtrlSeries(lSeries).MarkerBorderColor

   SetupMarkerStyleCombo imgMarkerStyle, cboMarkerStyle, Picture1, lblMarkerColor.BackColor, updMarkerSize.Value
   cboMarkerStyle.ComboItems(CStr("Z" & oCtrlSeries(lSeries).SeriesShape)).Selected = True

   If Not oCtrl.MultiScale Then
      fraSeriesMultiScale.Enabled = False
      txtXScaleMin.Enabled = False
      txtXScaleMax.Enabled = False
      chkXScaleReverse.Enabled = False
      lblXScaleMin.Enabled = False
      lblXScaleMax.Enabled = False
   Else
      fraSeriesMultiScale.Enabled = True
      txtXScaleMin.Text = oCtrlSeries(lSeries).ScaleMinX
      txtXScaleMax.Text = oCtrlSeries(lSeries).ScaleMaxX
      If oCtrlSeries(lSeries).ScaleXReverse Then
         chkXScaleReverse.Value = vbChecked
      Else
         chkXScaleReverse.Value = vbUnchecked
      End If
   End If

   If oCtrlSeries(lSeries).Locked Then
      chkMoveable.Value = vbUnchecked
   Else
      chkMoveable.Value = vbChecked
   End If
End Sub


Private Sub lstSeries_Click()
Dim l_thisSeries As Long

   l_thisSeries = lstSeries.ItemData(lstSeries.ListIndex)
   
   If l_thisSeries <> m_curSeries Then
      If m_curSeries > 0 Then
         StoreSeries m_curSeries
      End If
      
      ShowSeries l_thisSeries
      m_curSeries = l_thisSeries
   End If
End Sub


Private Sub SetupColourImageList(oImgCtrl As ImageList, oPicDraw As PictureBox)

   On Error GoTo err_handler
   
   
   'Picture1.BackColor = vbMagenta
   oPicDraw.DrawWidth = 1
   'oPicDraw.ForeColor = oTrendLine.Color 'vbBlack
   oPicDraw.AutoRedraw = True
   
   'oImgCtrl.MaskColor = oImgComboCtrl.BackColor
   'oPicDraw.BackColor = oImgCtrl.MaskColor 'vbMagenta

   oPicDraw.ScaleMode = vbPixels
   oPicDraw.Height = 14 * Screen.TwipsPerPixelY
   oPicDraw.BorderStyle = vbBSNone
   'ImageList1.MaskColor = vbMagenta
   
   oImgCtrl.ListImages.Clear
   
   'Colours
   oPicDraw.BackColor = vbBlack
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Black", oPicDraw.Image

   oPicDraw.BackColor = vbBlue
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Blue", oPicDraw.Image
   
   oPicDraw.BackColor = vbCyan
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Cyan", oPicDraw.Image
   
   oPicDraw.BackColor = vbGreen
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Green", oPicDraw.Image
   
   oPicDraw.BackColor = vbMagenta
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Magenta", oPicDraw.Image
   
   oPicDraw.BackColor = vbRed
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Red", oPicDraw.Image
   
   oPicDraw.BackColor = vbYellow
   oPicDraw.Cls
   oImgCtrl.ListImages.Add , "Yellow", oPicDraw.Image

exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupColourImageList()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
End Sub


Private Sub SetupColourCombo(oImgCtrl As ImageList, oImgComboCtrl As ImageCombo)

   On Error GoTo err_handler
   
   Set oImgComboCtrl.ImageList = Nothing
   
   Set oImgComboCtrl.ImageList = oImgCtrl
   oImgComboCtrl.Text = ""
   oImgComboCtrl.ComboItems.Clear
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbBlack), "", "Black", "Black"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbBlue), "", "Blue", "Blue"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbCyan), "", "Cyan", "Cyan"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbGreen), "", "Green", "Green"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbMagenta), "", "Magenta", "Magenta"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbRed), "", "Red", "Red"
   oImgComboCtrl.ComboItems.Add , CStr("Z" & vbYellow), "", "Yellow", "Yellow"
   
   
exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupColourCombo()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
End Sub


Private Sub SetupLineStyleCombo(oImgCtrl As ImageList, oImgComboCtrl As ImageCombo, oPicDraw As PictureBox, ByVal LineColor As Long, Optional ByVal LineSize As Long = 1)
'Dim hPen As Long, hPenOld As Long 'HPEN hpen, hpenOld;
''HBRUSH hbrush, hbrushOld;
'Dim hdc As Long
'Dim lVar As Long
'Dim ptOldPoint As POINTAPI
'Dim lError As Long
'Dim lbLogBrush As LOGBRUSH
Dim X1 As Long, Y1 As Long
Dim X2 As Long, Y2 As Long

   On Error GoTo err_handler
   
   Set oImgComboCtrl.ImageList = Nothing
   
   'Picture1.BackColor = vbMagenta
   oPicDraw.DrawWidth = LineSize  'updLineSize.Value '1
   'If cboLineColor.ComboItems.Count = 0 Then
      oPicDraw.ForeColor = LineColor 'oTrendLine.Color
   'Else
   '   oPicDraw.ForeColor = Val(Mid$(cboLineColor.SelectedItem.Key, 2)) 'oTrendLine.Color 'vbBlack
   'End If
   oPicDraw.AutoRedraw = True
   
   oImgCtrl.MaskColor = oImgComboCtrl.BackColor
   oPicDraw.BackColor = oImgCtrl.MaskColor 'vbMagenta

   oPicDraw.ScaleMode = vbPixels
   oPicDraw.Height = 14 * Screen.TwipsPerPixelY
   oPicDraw.BorderStyle = vbBSNone
   'ImageList1.MaskColor = vbMagenta
   
   oImgCtrl.ListImages.Clear
   

   X1 = oPicDraw.ScaleLeft
   Y1 = (oPicDraw.ScaleTop + oPicDraw.ScaleHeight) / 2
   X2 = oPicDraw.ScaleWidth
   Y2 = Y1
   
    
   
   'Line Styles
   With oPicDraw
      .Cls
      '.DrawStyle = vbDash
      'oPicDraw.Line (.ScaleLeft, (.ScaleTop + .ScaleHeight / 2))-(.ScaleWidth, (.ScaleTop + .ScaleHeight / 2))
      LineAPI oPicDraw, X1, Y1, X2, Y2, LineSize, LineColor, PS_DASH
      'oPicDraw.Refresh
      oImgCtrl.ListImages.Add , "Dash", Picture1.Image
   
      .Cls
      '.DrawStyle = vbDot
      'oPicDraw.Line (.ScaleLeft, (.ScaleTop + .ScaleHeight / 2))-(.ScaleWidth, (.ScaleTop + .ScaleHeight / 2))
      LineAPI oPicDraw, X1, Y1, X2, Y2, LineSize, LineColor, PS_DOT
      'oPicDraw.Refresh
      oImgCtrl.ListImages.Add , "Dot", Picture1.Image
   
      .Cls
      '.DrawStyle = vbDashDot
      'oPicDraw.Line (.ScaleLeft, (.ScaleTop + .ScaleHeight / 2))-(.ScaleWidth, (.ScaleTop + .ScaleHeight / 2))
      LineAPI oPicDraw, X1, Y1, X2, Y2, LineSize, LineColor, PS_DASHDOT
      oImgCtrl.ListImages.Add , "DashDot", .Image
   
      .Cls
      '.DrawStyle = vbDashDotDot
      'oPicDraw.Line (.ScaleLeft, (.ScaleTop + .ScaleHeight / 2))-(.ScaleWidth, (.ScaleTop + .ScaleHeight / 2))
      LineAPI oPicDraw, X1, Y1, X2, Y2, LineSize, LineColor, PS_DASHDOTDOT
      oImgCtrl.ListImages.Add , "DashDotDot", .Image
   
      .Cls
      '.DrawStyle = vbSolid
      'oPicDraw.Line (.ScaleLeft, (.ScaleTop + .ScaleHeight / 2))-(.ScaleWidth, (.ScaleTop + .ScaleHeight / 2))
      LineAPI oPicDraw, X1, Y1, X2, Y2, LineSize, LineColor, PS_SOLID
      oImgCtrl.ListImages.Add , "Solid", .Image
   End With
   
   Set oImgComboCtrl.ImageList = oImgCtrl
   
   oImgComboCtrl.Text = ""
'   cboLineStyle.ComboItems.Clear
   If oImgComboCtrl.ComboItems.Count = 0 Then
      oImgComboCtrl.ComboItems.Add , CStr("Z" & vbDash), "", "Dash"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & vbDot), "", "Dot"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & vbDashDot), "", "DashDot"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & vbDashDotDot), "", "DashDotDot"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & vbSolid), "", "Solid"
   Else
      oImgComboCtrl.ComboItems(CStr("Z" & vbDash)).Image = "Dash"
      oImgComboCtrl.ComboItems(CStr("Z" & vbDot)).Image = "Dot"
      oImgComboCtrl.ComboItems(CStr("Z" & vbDashDot)).Image = "DashDot"
      oImgComboCtrl.ComboItems(CStr("Z" & vbDashDotDot)).Image = "DashDotDot"
      oImgComboCtrl.ComboItems(CStr("Z" & vbSolid)).Image = "Solid"
   End If

exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupLineStyleCombo()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
Resume
End Sub


Private Sub SetupMarkerStyleCombo(oImgCtrl As ImageList, oImgComboCtrl As ImageCombo, oPicDraw As PictureBox, ByVal ShapeColor As Long, Optional ByVal ShapeSize As Long = 1)
Dim x1Cor As Double, y1Cor As Double, x2Cor As Double, y2Cor As Double, x3Cor As Double, y3Cor As Double
Dim iVar As Long
Dim X As Double, Y As Double
   
   On Error GoTo err_handler
   
   Set oImgComboCtrl.ImageList = Nothing
   
   'Picture1.BackColor = vbMagenta
   'oPicDraw.DrawWidth = LineSize  'updLineSize.Value '1
   'If cboLineColor.ComboItems.Count = 0 Then
   '   oPicDraw.ForeColor = LineColor 'oTrendLine.Color
   'Else
   '   oPicDraw.ForeColor = Val(Mid$(cboLineColor.SelectedItem.Key, 2)) 'oTrendLine.Color 'vbBlack
   'End If
   oPicDraw.AutoRedraw = True
   
   oImgCtrl.MaskColor = oImgComboCtrl.BackColor
   oPicDraw.BackColor = oImgCtrl.MaskColor 'vbMagenta

   oPicDraw.ScaleMode = vbPixels
   oPicDraw.Height = 14 * Screen.TwipsPerPixelY
   oPicDraw.BorderStyle = vbBSNone
   oPicDraw.DrawWidth = 1
   
   'ImageList1.MaskColor = vbMagenta
   
   oImgCtrl.ListImages.Clear
   
   X = ((oImgComboCtrl.Width - 240) / Screen.TwipsPerPixelY) \ 2
   'X = oPicDraw.ScaleWidth \ 2
   Y = oPicDraw.ScaleHeight \ 2
   
   'Marker Styles
   With oPicDraw
   
      'stCircle
      .Cls
      .FillColor = ShapeColor 'lColr
      .FillStyle = vbFSSolid
      oPicDraw.Circle (X, Y), ShapeSize, ShapeColor ' (sTwipsPerPixelX * ShapeSize), ShapeColor
      oImgCtrl.ListImages.Add , "Circle", Picture1.Image
   
      'stTube
      .Cls
      .FillColor = ShapeColor
      .FillStyle = vbFSTransparent
      oPicDraw.Circle (X, Y), ShapeSize, ShapeColor  '(sTwipsPerPixelX * ShapeSize), ShapeColor
      oImgCtrl.ListImages.Add , "Tube", Picture1.Image
      
      'stBox
      .Cls
      .FillStyle = vbFSSolid
      x1Cor = X - ShapeSize
      y1Cor = Y - ShapeSize
      x2Cor = X + ShapeSize
      y2Cor = Y + ShapeSize
'
      oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor, BF
      oImgCtrl.ListImages.Add , "Box", Picture1.Image
'
      'stDiamond
      .Cls
      For iVar = 1 To ShapeSize
         x1Cor = X - iVar
         y1Cor = Y - iVar
         x2Cor = X + iVar
         y2Cor = Y + iVar

         oPicDraw.Line (X, y1Cor)-(x1Cor, Y), ShapeColor
         oPicDraw.Line (x1Cor, Y)-(X, y2Cor), ShapeColor
         oPicDraw.Line (X, y2Cor)-(x2Cor, Y), ShapeColor
         oPicDraw.Line (x2Cor, Y)-(X, y1Cor), ShapeColor
      Next
      oPicDraw.Circle (X, Y), 1, ShapeColor
      oImgCtrl.ListImages.Add , "Diamond", Picture1.Image

      'stCross
      .Cls
      x1Cor = X - ShapeSize
      y1Cor = Y - ShapeSize
      x2Cor = X + ShapeSize '+ 1
      y2Cor = Y + ShapeSize '+ 1

      'oDrawWidth = Picture1.DrawWidth
      'Picture1.DrawWidth = 2
      oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
      oPicDraw.Line (x2Cor, y2Cor)-(x1Cor, y1Cor), ShapeColor
      oPicDraw.Line (x2Cor, y1Cor)-(x1Cor, y2Cor), ShapeColor
      oPicDraw.Line (x1Cor, y2Cor)-(x2Cor, y1Cor), ShapeColor
      oPicDraw.Line (X, y1Cor)-(X, y2Cor), ShapeColor
      oPicDraw.Line (X, y2Cor)-(X, y1Cor), ShapeColor
      oPicDraw.Line (x1Cor, Y)-(x2Cor, Y), ShapeColor
      oPicDraw.Line (x2Cor, Y)-(x1Cor, Y), ShapeColor
      'Picture1.DrawWidth = oDrawWidth
      oImgCtrl.ListImages.Add , "Cross", Picture1.Image

      'stTriangle
      .Cls
      For iVar = 1 To ShapeSize
         x1Cor = X
         y1Cor = Y - iVar

         x2Cor = X + iVar
         y2Cor = Y + iVar

         x3Cor = X - iVar
         y3Cor = Y + iVar

         oPicDraw.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), ShapeColor
         oPicDraw.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), ShapeColor
         oPicDraw.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), ShapeColor
      Next
      oImgCtrl.ListImages.Add , "Triangle", Picture1.Image
   
   
   End With
   
   Set oImgComboCtrl.ImageList = oImgCtrl
   
   oImgComboCtrl.Text = ""
   If oImgComboCtrl.ComboItems.Count = 0 Then
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stCircle), "", "Circle"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTube), "", "Tube"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stBox), "", "Box"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stDiamond), "", "Diamond"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stCross), "", "Cross"
      oImgComboCtrl.ComboItems.Add , CStr("Z" & stTriangle), "", "Triangle"
   Else
      oImgComboCtrl.ComboItems(CStr("Z" & stCircle)).Image = "Circle"
      oImgComboCtrl.ComboItems(CStr("Z" & stTube)).Image = "Tube"
      oImgComboCtrl.ComboItems(CStr("Z" & stBox)).Image = "Box"
      oImgComboCtrl.ComboItems(CStr("Z" & stDiamond)).Image = "Diamond"
      oImgComboCtrl.ComboItems(CStr("Z" & stCross)).Image = "Cross"
      oImgComboCtrl.ComboItems(CStr("Z" & stTriangle)).Image = "Triangle"
   End If

exit_sub:
   Exit Sub
   
err_handler:
   MsgBox "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & Err.Number & " from " & App.Title & "." & Me.Name & ".SetupMarkerStyleCombo()" & ": " & Err.Description, vbOKOnly, "Unexpected Error"
   Resume exit_sub
Resume
End Sub


Private Sub updLineSize_Change()
   SetupLineStyleCombo imgLineStyle, cboLineStyle, Picture1, lblLineColor.BackColor, updLineSize.Value
End Sub


Private Sub updMarkerSize_Change()
   SetupMarkerStyleCombo imgMarkerStyle, cboMarkerStyle, Picture1, lblMarkerColor.BackColor, updMarkerSize.Value
End Sub

