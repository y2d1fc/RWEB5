VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{C0C5FC26-E561-41DB-840E-9B7394D8D982}#4.3#0"; "PDSIGraphing.ocx"
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   11535
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14220
   LinkTopic       =   "Form1"
   ScaleHeight     =   11535
   ScaleWidth      =   14220
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Delete"
      BeginProperty Font 
         Name            =   "Comic Sans MS"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   12060
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   0
      Width           =   1245
   End
   Begin VB.PictureBox picPaste 
      Height          =   405
      Left            =   12690
      ScaleHeight     =   345
      ScaleWidth      =   285
      TabIndex        =   24
      Top             =   210
      Width           =   345
   End
   Begin VB.CommandButton cmdToClipboard 
      BackColor       =   &H00C0C0FF&
      Caption         =   "To Clipboard"
      BeginProperty Font 
         Name            =   "Comic Sans MS"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   10800
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   0
      Width           =   1245
   End
   Begin TrueDBGrid60.TDBGrid grdTimeDepth 
      Height          =   4935
      Left            =   8370
      OleObjectBlob   =   "Form1.frx":0000
      TabIndex        =   21
      Top             =   1860
      Visible         =   0   'False
      Width           =   5685
   End
   Begin TrueDBGrid60.TDBGrid grdHeader 
      Height          =   285
      Left            =   8370
      OleObjectBlob   =   "Form1.frx":43D6
      TabIndex        =   22
      Top             =   1635
      Visible         =   0   'False
      Width           =   5685
   End
   Begin VB.CommandButton cmdTimeDepth 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Time/Depth"
      BeginProperty Font 
         Name            =   "Comic Sans MS"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   9360
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   0
      Width           =   1425
   End
   Begin VB.CommandButton cmdSpider 
      Caption         =   "Spider"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   8580
      TabIndex        =   19
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmdDataChanged 
      Caption         =   "Changed"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   7800
      TabIndex        =   18
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmdLine 
      Caption         =   "Line"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   7260
      TabIndex        =   17
      Top             =   0
      Width           =   375
   End
   Begin VB.CommandButton cmdText 
      Caption         =   "Text"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   6660
      TabIndex        =   16
      Top             =   0
      Width           =   585
   End
   Begin VB.CommandButton cmdSeriesSel 
      Caption         =   "Ser Sel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   6060
      TabIndex        =   15
      Top             =   0
      Width           =   585
   End
   Begin VB.CommandButton cmdClearSelect 
      Caption         =   "Clr Sel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   5400
      TabIndex        =   14
      Top             =   0
      Width           =   645
   End
   Begin VB.CommandButton cmdExtendLine 
      Caption         =   "Xtnd Lin"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   4740
      TabIndex        =   13
      Top             =   0
      Width           =   645
   End
   Begin VB.CommandButton cmdClearTools 
      Caption         =   "Clr Tool"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   4080
      TabIndex        =   12
      Top             =   0
      Width           =   645
   End
   Begin VB.CommandButton cmdSelectPoint 
      Caption         =   "Sel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   3690
      TabIndex        =   11
      Top             =   0
      Width           =   375
   End
   Begin VB.CommandButton cmdRegression 
      Caption         =   "Lin"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   3300
      TabIndex        =   10
      Top             =   0
      Width           =   375
   End
   Begin VB.CommandButton cmdGroupSelect 
      Caption         =   "Grp"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   2910
      TabIndex        =   9
      Top             =   0
      Width           =   375
   End
   Begin VB.CommandButton cmdUnZoom 
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   2520
      TabIndex        =   8
      Top             =   0
      Width           =   375
   End
   Begin VB.CommandButton cmdNorthEast 
      Caption         =   "N/E"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   2010
      TabIndex        =   7
      Top             =   0
      Width           =   495
   End
   Begin PDSIGraphing.PDSIGraph graGamma 
      Height          =   4845
      Left            =   210
      TabIndex        =   6
      Top             =   630
      Width           =   2505
      _ExtentX        =   4419
      _ExtentY        =   8546
   End
   Begin VB.CommandButton cmdGradient 
      Caption         =   "Grad"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   1500
      TabIndex        =   5
      Top             =   0
      Width           =   495
   End
   Begin VB.CommandButton cmdOption 
      Caption         =   "Optn"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   990
      TabIndex        =   4
      Top             =   0
      Width           =   495
   End
   Begin VB.CommandButton cmdData 
      Caption         =   "Data"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   480
      TabIndex        =   2
      Top             =   0
      Width           =   495
   End
   Begin VB.CommandButton cmdZoom 
      Caption         =   "+"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   90
      TabIndex        =   1
      Top             =   0
      Width           =   375
   End
   Begin PDSIGraphing.PDSIGraph PDSIGraph1 
      Height          =   5355
      Left            =   2700
      TabIndex        =   3
      Top             =   450
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   9446
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   405
      Left            =   0
      TabIndex        =   0
      Top             =   11130
      Width           =   14220
      _ExtentX        =   25083
      _ExtentY        =   714
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Key             =   "pnlXCor"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Key             =   "pnlYCor"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private l_SngMinX As Double
Private l_SngMaxX As Double
Private l_SngMinY As Double
Private l_SngMaxY As Double


Private Sub cmdClearSelect_Click()
   
   'do while PDSIGraph1.s
   PDSIGraph1.UnselectAll
   PDSIGraph1.ClearTools
   PDSIGraph1.Refresh
End Sub

Private Sub cmdClearTools_Click()
   PDSIGraph1.ClearTools
End Sub

Private Sub cmdDataChanged_Click()
Dim oTextObj As CTextObj

   Set oTextObj = PDSIGraph1.TextObjects.Add("View changed due to Global Update of TVD (Example Well, Suite 1, Run 1a) " & Format$(Now, "dd-Mmm-yyyy Hh:nn:ss") & " by Operations")
   
   With oTextObj
      .BackColor = vbRed
      .Font.Color = vbWhite
      .Font.Bold = True
      .X = PDSIGraph1.XAxis.Min
      .Y = PDSIGraph1.YAxis.Min
      .Border = True
      .BorderColor = vbRed
      .Transparent = False
      .Visible = True
   End With
   PDSIGraph1.Refresh
End Sub

Private Sub cmdDelete_Click()
Dim oLine As CLineObj
Dim oTmpLine As CLineObj

   On Error Resume Next
   
   'remove a known line
   PDSIGraph1.LineObjects.Remove "L2"
   
   
   'Try and remove a selected line
   Set oLine = PDSIGraph1.LineObjects("xxGradxx")
   
   If Not (oLine Is Nothing) Then
      For Each oTmpLine In PDSIGraph1.LineObjects
         'is this the selected line - not completely accurate
         If (oTmpLine.PointA.X = oLine.PointA.X) And (oTmpLine.PointA.Y = oLine.PointA.Y) And (oTmpLine.Pointb.X = oLine.Pointb.X) And (oTmpLine.Pointb.Y = oLine.Pointb.Y) Then
            PDSIGraph1.LineObjects.Remove oTmpLine.Key 'use index if not known
            Exit For
         End If
      Next
      
      PDSIGraph1.LineObjects.Remove "xxGradxx"  'this is the overlay Red line
            
   End If
   
   PDSIGraph1.Refresh
  
End Sub

Private Sub cmdGradient_Click()
   PDSIGraph1.SelectGradientTool
End Sub


Private Sub cmdGroupSelect_Click()
   PDSIGraph1.SelectGroupSelectionTool
End Sub


Private Sub cmdLine_Click()
   PDSIGraph1.SelectLineTool_Horizontal
End Sub

Private Sub cmdNorthEast_Click()
Dim oSeries As PDSIGraphing.CSeries
Dim ptA As CSeriesPoint
Dim ptB As CSeriesPoint
Dim oLine As CLine

   PDSIGraph1.InitGraph
   
   With PDSIGraph1.GraphText
'      .Text = "Harry"
'      .Visible = True
'      .HAlign = hAlignRight
   End With
   
   With PDSIGraph1.ChartLabel
'      .Caption = "Hardy Har Har"
'      .Font.Size = 10
'      .Font.Bold = True
   End With
   
   Do While PDSIGraph1.Lines.Count > 0
      PDSIGraph1.Lines.Remove 1
   Loop
   
   'PDSIGraph1.GraphLegend.Visible = True
   'PDSIGraph1.GraphLegend.VAlign = vAlignBottom
   'PDSIGraph1.GraphLegend.HAlign = hAlignRight
   
   
   Set oSeries = PDSIGraph1.Series.Add("One", "")
   oSeries.DataLabelContents = dlXValue
   oSeries.ShowLine = True
   oSeries.LineSize = 1
   oSeries.LineColor = vbRed
   
   oSeries.ShowMarkers = True
   oSeries.SeriesShape = stCircle
   oSeries.SeriesShapeSize = 2
   oSeries.SeriesShapeColor = oSeries.LineColor
   
   'Easting,Northing
   oSeries.SeriesPoints.Add 754014.189, 9269870.625
   oSeries.SeriesPoints.Add 754014.1898, 9269870.624
   oSeries.SeriesPoints.Add 754014.2329, 9269870.588
   oSeries.SeriesPoints.Add 754014.2261, 9269870.556
   oSeries.SeriesPoints.Add 754014.2255, 9269870.506
   oSeries.SeriesPoints.Add 754014.301, 9269870.459
   oSeries.SeriesPoints.Add 754014.3149, 9269870.448
   oSeries.SeriesPoints.Add 754014.2296, 9269870.342
   oSeries.SeriesPoints.Add 754014.0934, 9269870.183
   oSeries.SeriesPoints.Add 754013.9568, 9269870.082
   oSeries.SeriesPoints.Add 754013.8364, 9269869.946
   oSeries.SeriesPoints.Add 754013.7547, 9269869.813
   oSeries.SeriesPoints.Add 754013.629, 9269869.698
   oSeries.SeriesPoints.Add 754013.4491, 9269869.524
   oSeries.SeriesPoints.Add 754013.2853, 9269869.335
   oSeries.SeriesPoints.Add 754013.1622, 9269869.209
   oSeries.SeriesPoints.Add 754013.0781, 9269869.138
   oSeries.SeriesPoints.Add 754012.9814, 9269869.09
   oSeries.SeriesPoints.Add 754012.8842, 9269869.083
   oSeries.SeriesPoints.Add 754012.8071, 9269869.093
   oSeries.SeriesPoints.Add 754012.8107, 9269869.133
   oSeries.SeriesPoints.Add 754012.9192, 9269869.16
   oSeries.SeriesPoints.Add 754012.988, 9269869.098
   oSeries.SeriesPoints.Add 754012.9805, 9269869.012
   oSeries.SeriesPoints.Add 754012.9767, 9269868.954
   oSeries.SeriesPoints.Add 754012.982, 9269868.882
   oSeries.SeriesPoints.Add 754013.0756, 9269868.786
   oSeries.SeriesPoints.Add 754013.1926, 9269868.648
   oSeries.SeriesPoints.Add 754013.1858, 9269868.503
   oSeries.SeriesPoints.Add 754013.1435, 9269868.348
   oSeries.SeriesPoints.Add 754013.103, 9269868.158
   oSeries.SeriesPoints.Add 754013.0734, 9269868.087
   oSeries.SeriesPoints.Add 754013.0411, 9269868.005
   
   
   Set oSeries = PDSIGraph1.Series.Add("Two", "")
   oSeries.DataLabelContents = dlXValue
   oSeries.ShowLine = True
   oSeries.LineSize = 1
   oSeries.LineColor = vbBlue
   
   oSeries.ShowMarkers = True
   oSeries.SeriesShape = stCircle
   oSeries.SeriesShapeSize = 2
   oSeries.SeriesShapeColor = oSeries.LineColor
   
oSeries.SeriesPoints.Add 638722.24, 462472.383
oSeries.SeriesPoints.Add 638722.2215, 462472.4357
oSeries.SeriesPoints.Add 638722.2114, 462472.4553
oSeries.SeriesPoints.Add 638722.1894, 462472.4111
oSeries.SeriesPoints.Add 638722.1034, 462472.378
oSeries.SeriesPoints.Add 638722.0529, 462472.3523
oSeries.SeriesPoints.Add 638722.0209, 462472.3239
oSeries.SeriesPoints.Add 638722.023, 462472.2806
oSeries.SeriesPoints.Add 638722.033, 462472.1985
oSeries.SeriesPoints.Add 638722.0089, 462472.1022
oSeries.SeriesPoints.Add 638721.9059, 462471.9319
oSeries.SeriesPoints.Add 638721.7499, 462471.6733
oSeries.SeriesPoints.Add 638721.3357, 462470.8424
oSeries.SeriesPoints.Add 638720.4429, 462468.7463
oSeries.SeriesPoints.Add 638719.022, 462465.0503
oSeries.SeriesPoints.Add 638717.0254, 462459.6154
oSeries.SeriesPoints.Add 638714.4616, 462452.9959
oSeries.SeriesPoints.Add 638711.2774, 462445.7106
oSeries.SeriesPoints.Add 638707.7541, 462438.297
oSeries.SeriesPoints.Add 638704.1017, 462430.9901
oSeries.SeriesPoints.Add 638700.3836, 462423.8103
oSeries.SeriesPoints.Add 638696.6157, 462416.7693
oSeries.SeriesPoints.Add 638692.735, 462409.7666
oSeries.SeriesPoints.Add 638688.8613, 462403.1181
oSeries.SeriesPoints.Add 638685.0944, 462397.1309
oSeries.SeriesPoints.Add 638681.374, 462391.6212
oSeries.SeriesPoints.Add 638677.5991, 462386.3711
oSeries.SeriesPoints.Add 638674.1764, 462381.857
oSeries.SeriesPoints.Add 638671.0514, 462377.8785
oSeries.SeriesPoints.Add 638668.3055, 462374.5228
oSeries.SeriesPoints.Add 638665.8013, 462371.6084
oSeries.SeriesPoints.Add 638663.3744, 462368.8421
oSeries.SeriesPoints.Add 638661.4476, 462366.6587
oSeries.SeriesPoints.Add 638660.0443, 462365.0792
oSeries.SeriesPoints.Add 638659.1461, 462364.0332
oSeries.SeriesPoints.Add 638658.485, 462363.3437
oSeries.SeriesPoints.Add 638656.1403, 462361.2721
oSeries.SeriesPoints.Add 638653.1487, 462358.8168
oSeries.SeriesPoints.Add 638648.8862, 462355.681
oSeries.SeriesPoints.Add 638643.1456, 462351.8256
oSeries.SeriesPoints.Add 638636.3885, 462346.7522
oSeries.SeriesPoints.Add 638625.9577, 462333.7308
oSeries.SeriesPoints.Add 638623.398, 462326.6963
oSeries.SeriesPoints.Add 638621.6807, 462319.5528
oSeries.SeriesPoints.Add 638619.8744, 462312.4866
oSeries.SeriesPoints.Add 638617.691, 462305.5711
oSeries.SeriesPoints.Add 638615.1522, 462298.6352
oSeries.SeriesPoints.Add 638612.4915, 462291.6642
oSeries.SeriesPoints.Add 638609.8784, 462284.9155
oSeries.SeriesPoints.Add 638607.4011, 462278.6351
oSeries.SeriesPoints.Add 638605.0291, 462272.4611
oSeries.SeriesPoints.Add 638602.8401, 462266.6298
oSeries.SeriesPoints.Add 638600.5177, 462261.0235
oSeries.SeriesPoints.Add 638597.3666, 462255.0024
oSeries.SeriesPoints.Add 638593.9544, 462248.4169
oSeries.SeriesPoints.Add 638591.1947, 462241.2142
oSeries.SeriesPoints.Add 638589.3666, 462233.6548
oSeries.SeriesPoints.Add 638588.3002, 462225.6982
oSeries.SeriesPoints.Add 638587.5417, 462217.7627
oSeries.SeriesPoints.Add 638586.6896, 462209.6046
oSeries.SeriesPoints.Add 638585.7129, 462201.0078
oSeries.SeriesPoints.Add 638584.554, 462192.0665
oSeries.SeriesPoints.Add 638583.1639, 462183.1657
oSeries.SeriesPoints.Add 638581.6153, 462174.1433
oSeries.SeriesPoints.Add 638580.1399, 462165.4026
oSeries.SeriesPoints.Add 638578.8037, 462157.1765
oSeries.SeriesPoints.Add 638577.7615, 462149.6956
oSeries.SeriesPoints.Add 638577.8766, 462143.0389
oSeries.SeriesPoints.Add 638579.812, 462137.2857
oSeries.SeriesPoints.Add 638582.8836, 462132.4867
oSeries.SeriesPoints.Add 638586.4935, 462128.8073
oSeries.SeriesPoints.Add 638591.0474, 462126.5025
oSeries.SeriesPoints.Add 638596.0862, 462126.0156
oSeries.SeriesPoints.Add 638601.4273, 462127.4164
oSeries.SeriesPoints.Add 638606.025, 462130.7786
oSeries.SeriesPoints.Add 638609.5302, 462135.7397
oSeries.SeriesPoints.Add 638613.2289, 462141.9736
oSeries.SeriesPoints.Add 638615.7102, 462145.3208
oSeries.SeriesPoints.Add 638618.5298, 462148.3306
oSeries.SeriesPoints.Add 638620.3, 462150.0013
oSeries.SeriesPoints.Add 638627.426, 462156.2867
oSeries.SeriesPoints.Add 638635.9619, 462163.9729
oSeries.SeriesPoints.Add 638645.2013, 462172.9297
oSeries.SeriesPoints.Add 638655.2884, 462183.1782
oSeries.SeriesPoints.Add 638666.2107, 462194.3223
oSeries.SeriesPoints.Add 638679.1319, 462207.2741
oSeries.SeriesPoints.Add 638693.1371, 462221.2123
oSeries.SeriesPoints.Add 638708.2287, 462237.2801
oSeries.SeriesPoints.Add 638723.1708, 462254.9498
oSeries.SeriesPoints.Add 638739.7183, 462274.8697
oSeries.SeriesPoints.Add 638756.2176, 462294.7698
oSeries.SeriesPoints.Add 638773.1738, 462315.7925
oSeries.SeriesPoints.Add 638790.6367, 462337.1371
oSeries.SeriesPoints.Add 638808.3261, 462358.7592
oSeries.SeriesPoints.Add 638821.8165, 462375.6904
oSeries.SeriesPoints.Add 638843.2954, 462403.1993
oSeries.SeriesPoints.Add 638868.1559, 462435.6863
oSeries.SeriesPoints.Add 638885.9048, 462459.0231
oSeries.SeriesPoints.Add 638903.6226, 462482.3867
oSeries.SeriesPoints.Add 638921.1123, 462505.8723
oSeries.SeriesPoints.Add 638938.4013, 462529.5208
oSeries.SeriesPoints.Add 638955.3057, 462552.7919
oSeries.SeriesPoints.Add 638972.155, 462575.7714
oSeries.SeriesPoints.Add 638989.9458, 462599.7618
oSeries.SeriesPoints.Add 639006.884, 462622.5858
oSeries.SeriesPoints.Add 639024.8216, 462646.5416
oSeries.SeriesPoints.Add 639042.7498, 462669.7716
oSeries.SeriesPoints.Add 639060.5271, 462692.2572
oSeries.SeriesPoints.Add 639078.6076, 462715.1347
oSeries.SeriesPoints.Add 639096.0835, 462737.4466
oSeries.SeriesPoints.Add 639114.4836, 462761.1722
oSeries.SeriesPoints.Add 639131.352, 462783.1793
oSeries.SeriesPoints.Add 639149.208, 462806.7422
oSeries.SeriesPoints.Add 639167.239, 462830.4413
oSeries.SeriesPoints.Add 639185.9012, 462854.5699
oSeries.SeriesPoints.Add 639215.3447, 462892.385


  PDSIGraph1.EnableTracking = False 'True ' False 'True
  PDSIGraph1.EnableTrackScanning = False 'True 'True
  
  PDSIGraph1.YAxis.Reverse = False 'True
  
'  PDSIGraph1.XAxis.Min = 1000
'  PDSIGraph1.XAxis.Max = 4600
'  PDSIGraph1.YAxis.Min = 2800
'  PDSIGraph1.YAxis.Max = 6200
'
'  'Zoom
'  PDSIGraph1.XAxis.Min = 1734
'  PDSIGraph1.XAxis.Max = 4038
'  PDSIGraph1.YAxis.Min = 3453
'  PDSIGraph1.YAxis.Max = 5694
'
'
'  PDSIGraph1.XAxis.Unit = 1000
'  PDSIGraph1.YAxis.Unit = 1000
'  PDSIGraph1.Refresh
  
  GetAxisMinMax
  ScaleSurveyGraphUnit
  PDSIGraph1.Refresh

End Sub

Private Sub cmdOption_Click()
   PDSIGraph1.ShowOptions
End Sub

Private Sub cmdRegression_Click()
   PDSIGraph1.SelectedPointRegression
End Sub

Private Sub cmdSelectPoint_Click()
   PDSIGraph1.SelectSelectionTool
End Sub

Private Sub cmdSeriesSel_Click()
PDSIGraph1.SelectSeriesSelectionTool
End Sub

Private Sub cmdSpider_Click()
Dim dOffX As Double
Dim dOffY As Double
Dim lSlotNo As Long
Dim sMinX As Double
Dim sMaxX As Double
Dim sMinY As Double
Dim sMaxY As Double
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint
   
   PDSIGraph1.InitGraph
   PDSIGraph1.AllowConfiguration = True

   lSlotNo = 23
   Set oSeries = PDSIGraph1.Series.Add("Slot #" & CStr(lSlotNo), "", CStr(lSlotNo)) 'rs.Fields("Slot_ID").Value)
   oSeries.SeriesShape = stCircle 'stTube
   oSeries.SeriesShapeColor = &HC0C0C0
   oSeries.SeriesShapeSize = 5
   oSeries.DataLabelHorizontalPos = hPositionRight
   oSeries.DataLabelVerticalPos = vPositionAbove
   oSeries.SpecialSeries = True
dOffX = 1.49352: dOffY = 1.58496
         Set oPoint = oSeries.SeriesPoints.Add(CSng(dOffX), CSng(dOffY))
         oSeries.ShowDataLabel = True
         oSeries.DataLabelContents = dlSeriesLabel

         Set oSeries = PDSIGraph1.Series.Add("Slotzzzzz", "") 'rs.Fields("Slot_Name").Value, "")
            oSeries.SeriesShape = stTube
            oSeries.SeriesShapeColor = vbBlack
         oSeries.SeriesShapeSize = 5
         oSeries.SpecialSeries = True
               
         Set oPoint = oSeries.SeriesPoints.Add(CSng(dOffX), CSng(dOffY))
            oSeries.ShowDataLabel = False

         If dOffX < sMinX Then
            sMinX = dOffX
         ElseIf dOffX > sMaxX Then
            sMaxX = dOffX
         End If
         
         If dOffY < sMinY Then
            sMinY = dOffY
         ElseIf dOffY > sMaxY Then
            sMaxY = dOffY
         End If

'Finished
   sMinX = ((sMinX \ 50) - 1) * 50
   sMaxX = ((sMaxX \ 50) + 1) * 50
   sMinY = ((sMinY \ 50) - 1) * 50
   sMaxY = ((sMaxY \ 50) + 1) * 50

   With PDSIGraph1.XAxis
      .Min = sMinX
      .Max = sMaxX
      .ShowMinorGridlines = True
      .Unit = 10
      .MinorUnit = 1
      .MinorAxisLineStyle = vbSolid
      .MinorAxisColor = &HFFC0C0 'vbBlue
      .AxisColor = vbBlue
      .AxisTickMark = tmOutside
   End With
   
   
   With PDSIGraph1.YAxis
      .Min = sMinY
      .Max = sMaxY
      .ShowMinorGridlines = True
      .Unit = 10
      .MinorUnit = 1
      .MinorAxisLineStyle = vbSolid
      .MinorAxisColor = &HFFC0C0 'vbBlue
      .AxisColor = vbBlue
      .AxisTickMark = tmOutside
   End With

PDSIGraph1.Refresh

End Sub

Private Sub cmdText_Click()
PDSIGraph1.SelectTextTool
End Sub


Private Sub AddToXArr(xArr As XArrayDB, v1, v2, v3, v4, v5, v6, v7)
   xArr.AppendRows 1
   xArr(xArr.UpperBound(1), 0) = v1
   xArr(xArr.UpperBound(1), 1) = v2
   xArr(xArr.UpperBound(1), 2) = v3
   xArr(xArr.UpperBound(1), 3) = v4
   xArr(xArr.UpperBound(1), 4) = v5
   xArr(xArr.UpperBound(1), 5) = v6
   xArr(xArr.UpperBound(1), 6) = v7
End Sub


Private Function AddFormationLine(sTxt As String, dblDepth As Double) As CLineObj
Dim oLineObj As CLineObj
Dim oPtA As CSeriesPoint
Dim oPtB As CSeriesPoint

   Set oPtA = New CSeriesPoint
   Set oPtB = New CSeriesPoint
   
   oPtA.X = 0.2
   oPtA.Y = dblDepth
   oPtB.X = 1
   oPtB.Y = dblDepth
   
   Set oLineObj = PDSIGraph1.LineObjects.Add(oPtA, oPtB, True, sTxt & ", " & Format$(dblDepth, "0"), "L" & Format$(PDSIGraph1.LineObjects.Count, "0"))
   oLineObj.Size = 2
   oLineObj.CaptionBorder = False
   oLineObj.CaptionTransparent = True

   Set AddFormationLine = oLineObj
End Function

Private Sub cmdTimeDepth_Click()
Dim sMinX As Double
Dim sMaxX As Double
Dim sMinY As Double
Dim sMaxY As Double
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint
Dim xArr As XArrayDB
Dim oLineObj As CLineObj


grdHeader.Visible = True
grdTimeDepth.Visible = True

grdHeader.Font.Size = 7
grdTimeDepth.Font.Size = 7

grdHeader.Columns(1).Width = grdTimeDepth.Columns(1).Width + grdTimeDepth.Columns(2).Width + grdTimeDepth.Columns(3).Width
grdHeader.Columns(2).Width = grdTimeDepth.Columns(4).Width + grdTimeDepth.Columns(5).Width + grdTimeDepth.Columns(6).Width

   Set xArr = New XArrayDB
   xArr.ReDim 0, 0, 0, 6
   xArr(0, 0) = "Tow Rig"
   xArr(0, 1) = 93
   xArr(0, 2) = 0.5
   xArr(0, 3) = 0.5
   xArr(0, 4) = 92
   xArr(0, 5) = 0.42
   xArr(0, 6) = 0.42
   
   AddToXArr xArr, "Pin rig, jack-up", 93, 1.5, 2, 92, 3.44, 3.85
   AddToXArr xArr, "Spud well", 151, 0.5, 2.5, 153, 0.13, 3.98
   AddToXArr xArr, "Wiper trip", 151, 2, 4.5, 153, 1.38, 5.35
   AddToXArr xArr, "Drill 26in hole", 680, 1, 5.5, 6.79, 0.92, 6.27
   AddToXArr xArr, "Wiper trip", 680, 2.5, 8, 682, 2.92, 9.19
   AddToXArr xArr, "Drill 17-1/2in hole", 2675, 7.5, 15.5, 2644, 10.04, 19.23
   AddToXArr xArr, "Wiper trip to shoe", 2675, 0.5, 16, 2644, 0.25, 19.48
   AddToXArr xArr, "   Pipe stuck", "", "", 16, 2644, 1.46, 20.94
   AddToXArr xArr, "   POOH, change BHA, RIH", "", "", 16, 2644, 1.83, 22.77
   AddToXArr xArr, "Set 13-3/8in csg", 2675, 3.5, 19.5, 2644, 3.21, 25.98
   AddToXArr xArr, "Drill 12-1/4in hole", 3450, 4.3, 23.8, 3857, 3.92, 29.9
   AddToXArr xArr, "   Work on stuck pipe", "", "", 23.8, 3857, 3.23, 33.13
   AddToXArr xArr, "   Wait for TDS repairs", "", "", 23.8, 3857, 1, 34.13
   AddToXArr xArr, "   RIH, plug back", "", "", 23.8, 3484, 1.81, 35.94
   AddToXArr xArr, "BOP tests", 5020, 8.7, 32.5, "", 13.81, 57.5
   AddToXArr xArr, "Wiper trip, run log, wiper trip", 5020, 3.5, 36, "", "", ""
   AddToXArr xArr, "Set 9-5/8in csg", 5020, 4, 40, "", "", ""
   AddToXArr xArr, "Drill 8.5in hole to TD", 6300, 18, 58, "", "", ""
   AddToXArr xArr, "Wiper trip, run logs", 6300, 6, 64, "", "", ""
   AddToXArr xArr, "Testing", 6300, 16, 80, "", "", ""
   AddToXArr xArr, "Plug and suspension", 6300, 3, 83, "", "", ""
   AddToXArr xArr, "Prepare rig for towing", 6300, 1, 84, "", "", ""
   
   
   Set grdTimeDepth.Array = xArr
   grdTimeDepth.ReBind
   
   
   
   PDSIGraph1.InitGraph
   PDSIGraph1.AllowConfiguration = True
   PDSIGraph1.AllowDragLines = True
   
   
   Set oLineObj = AddFormationLine("Top BH", 2437)
   Set oLineObj = AddFormationLine("Base BH", 2682)
   Set oLineObj = AddFormationLine("Top C", 3602)
   Set oLineObj = AddFormationLine("Top D", 3809)
   Set oLineObj = AddFormationLine("Top E", 4417)
   Set oLineObj = AddFormationLine("Top E1", 4553)
   Set oLineObj = AddFormationLine("Top E2", 4823)
   Set oLineObj = AddFormationLine("Top Bsmt", 4984)
   
   Set oLineObj = AddFormationLine("Target 1", 5315)
   Set oLineObj = AddFormationLine("Target 2", 5637)
   Set oLineObj = AddFormationLine("Target 3", 5872)
   Set oLineObj = AddFormationLine("Target 4", 5995)
   Set oLineObj = AddFormationLine("Target 5", 6233)
   Set oLineObj = AddFormationLine("TD", 6287)
   
   oLineObj.CaptionVertAlign = vAlignBottom
   oLineObj.CaptionOffsetY = (Screen.TwipsPerPixelY * 3) * -1
   oLineObj.TagLineColor = PDSIGraph1.ChartBackColor
   
   With PDSIGraph1.ChartLabel
      '.Visible = True
      .Caption = "Time / Depth"
      .Font.Size = 14
      .Font.FontName = "Comic Sans MS"
   End With
   
   With PDSIGraph1.YAxisLabel
      '.Visible = True
      .Caption = "Depth (m)"
      .Font.Size = 10
      .Font.FontName = "Comic Sans MS"
   End With
   
   With PDSIGraph1.XAxisLabel
      '.Visible = True
      .Caption = "Time (Days)"
      .Font.Size = 10
      .Font.FontName = "Comic Sans MS"
   End With
   
   With PDSIGraph1.GraphLegend
      .Visible = True
      .HAlign = hAlignRight
      .VAlign = vAlignTop
   End With
   
         'Actual
         Set oSeries = PDSIGraph1.Series.Add("Actual", "")
         With oSeries
            .SeriesShape = stTriangle
            .SeriesShapeColor = vbRed
            .SeriesShapeSize = 3
            .ShowMarkers = False
            .ShowLine = True
            .LineColor = vbRed
            .LineSize = 3
            
            .SpecialSeries = False
                  
            .ShowDataLabel = False
         End With
         
         
         With oSeries.SeriesPoints
            '    Time (Days), Depth (m)
            .Add CSng(0), CSng(0)
            .Add CSng(0.42), CSng(92)
            .Add CSng(3.85), CSng(92)
            .Add CSng(3.98), CSng(153)
            .Add CSng(5.35), CSng(153)
            .Add CSng(6.27), CSng(679)
            .Add CSng(9.19), CSng(682)
            .Add CSng(19.23), CSng(2644)
            .Add CSng(19.48), CSng(2644)
            .Add CSng(20.94), CSng(2644)
            .Add CSng(22.77), CSng(2644)
            .Add CSng(25.98), CSng(2644)
            .Add CSng(29.9), CSng(3857)
            .Add CSng(33.13), CSng(3857)
            .Add CSng(34.13), CSng(3857)
            .Add CSng(35.94), CSng(3484)
         End With
   
   Set oSeries = PDSIGraph1.Series.Add("Design", "")
   oSeries.SeriesShape = stPlus   'stTube
   oSeries.SeriesShapeColor = vbBlack '&HC0C0C0
   oSeries.SeriesShapeSize = 4
   oSeries.DataLabelHorizontalPos = hPositionRight
   oSeries.DataLabelVerticalPos = vPositionAbove
   oSeries.LineStyle = vbSolid
   oSeries.ShowLine = True
   oSeries.LineColor = vbBlue
   oSeries.LineSize = 2
   
   'oSeries.SpecialSeries = True
         
         With oSeries.SeriesPoints
            '    Time (Days), Depth (m)
            .Add CSng(0), CSng(0)
            .Add CSng(0.5), CSng(93)
            .Add CSng(2), CSng(93)
            .Add CSng(2.5), CSng(151)
            .Add CSng(4.5), CSng(151)
            .Add CSng(5.5), CSng(680)
            .Add CSng(8), CSng(680)
            .Add CSng(15.5), CSng(2675)
            .Add CSng(16), CSng(2675)
            .Add CSng(19.5), CSng(2675)
            .Add CSng(23.8), CSng(3450)
            .Add CSng(32.5), CSng(5020)
            .Add CSng(36), CSng(5020)
            .Add CSng(40), CSng(5020)
            .Add CSng(58), CSng(6300)
            .Add CSng(64), CSng(6300)
            .Add CSng(80), CSng(6300)
            .Add CSng(83), CSng(6300)
            .Add CSng(84), CSng(6300)
         End With
         
         oSeries.ShowDataLabel = False
         oSeries.DataLabelContents = dlSeriesLabel


'         If dOffX < sMinX Then
'            sMinX = dOffX
'         ElseIf dOffX > sMaxX Then
'            sMaxX = dOffX
'         End If
'
'         If dOffY < sMinY Then
'            sMinY = dOffY
'         ElseIf dOffY > sMaxY Then
'            sMaxY = dOffY
'         End If

'Finished
   sMinY = 0
   sMaxY = 6400
   sMinX = 0
   sMaxX = 90
   
'   sMinX = ((sMinX \ 50) - 1) * 50
'   sMaxX = ((sMaxX \ 50) + 1) * 50
'   sMinY = ((sMinY \ 50) - 1) * 50
'   sMaxY = ((sMaxY \ 50) + 1) * 50

   With PDSIGraph1.XAxis
      .Min = sMinX
      .Max = sMaxX
      .ShowMinorGridlines = True
      .Unit = 5 '10
      .MinorUnit = 1
      .MinorAxisLineStyle = vbSolid
      .MinorAxisColor = &HFFC0C0 'vbBlue
      .AxisColor = vbBlue
      .AxisTickMark = tmOutside
      .Decimals = 0
   End With
   
   
   With PDSIGraph1.YAxis
      .Min = sMinY
      .Max = sMaxY
      .ShowGridlines = False
      .ShowMinorGridlines = False 'True
      .Unit = 200
      .MinorUnit = 1
      .MinorAxisLineStyle = vbSolid
      .MinorAxisColor = &HFFC0C0 'vbBlue
      .AxisColor = vbBlue
      .AxisTickMark = tmOutside
      .Reverse = True
      .Decimals = 0
   End With

PDSIGraph1.Refresh
End Sub

Private Sub cmdToClipboard_Click()
   Set picPaste.Picture = LoadPicture("")
   Set picPaste.Picture = PDSIGraph1.GraphPicture
   PDSIGraph1.ClearGraphPicture
   PDSIGraph1.Refresh
   Clipboard.Clear
   Clipboard.SetData picPaste.Picture, vbCFBitmap
   Set picPaste.Picture = LoadPicture("")
End Sub

Private Sub cmdUnZoom_Click()
               GetAxisMinMax
               'ScaleSurveyGraphUnitWithAspect
               'ScaleSurveyGraphUnit
'               If bUnzoomedLockState = True Then
'                  chkLockAspect.Value = vbChecked
'                  ScaleSurveyGraphUnitWithAspect
'                  ScaleSurveyGraphUnit
'               Else
'                  chkLockAspect.Value = vbUnchecked
                  ScaleSurveyGraphUnit
'               End If
            
         PDSIGraph1.XAxis.MinorUnit = 0
         PDSIGraph1.YAxis.MinorUnit = 0
         PDSIGraph1.Refresh

End Sub

Private Sub cmdZoom_Click()
   PDSIGraph1.SelectZoomTool
End Sub


Private Sub Form_Load()
Dim oSeries As PDSIGraphing.CSeries
Dim ptA As CSeriesPoint
Dim ptB As CSeriesPoint
Dim oLine As CLine
Dim iVar As Long
Dim oPresSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint

   PDSIGraph1.Text_WellPath = "Example Well" & vbCr & "ST1"
   PDSIGraph1.Text_Suite = "Suite 1 / Run 2"
   PDSIGraph1.Text_ViewTitle = "Current View Name"
   PDSIGraph1.Text_Author = "Author: Operations"
   PDSIGraph1.Text_Created = "Created: 10-Aug-2004"
   PDSIGraph1.Text_Modified = "Modified: 12-Aug-2004"
   
   With PDSIGraph1.GraphText
      .TitleMask = tmWellName
      .Title = "Title" 'PDSIGraph1.Text_WellPath
      .TitleFont.Bold = True
      
      .SubTitleMask = tmSuite
      .SubTitle = "Sub Title" 'PDSIGraph1.Text_Suite
            
      .TextMask = tmView Or tmAuthor Or tmCreated Or tmModified
      .Text = "Text"
'      .Text = PDSIGraph1.Text_ViewTitle
'      .Text = .Text & vbCr & PDSIGraph1.Text_Author
'      .Text = .Text & vbCr & PDSIGraph1.Text_Created
'      .Text = .Text & vbCr & PDSIGraph1.Text_Modified
      
      .Visible = True
      .HAlign = hAlignRight
   End With
   
   With PDSIGraph1.ChartLabel
      .Caption = "Chart Label"
      .Font.Size = 10
      .Font.Bold = True
   End With
   
   With PDSIGraph1.XAxisLabel
      .Caption = "XAxis Label"
      .Font.Size = 10
      .Font.Bold = True
   End With
   
   With PDSIGraph1.YAxisLabel
      .Caption = "YAxis Label"
      .Font.Size = 10
      .Font.Bold = True
      .BackColor = vbGreen
      .BorderColor = vbBlue
      
   End With
   
   PDSIGraph1.GraphLegend.Visible = True
   PDSIGraph1.GraphLegend.VAlign = vAlignBottom
   PDSIGraph1.GraphLegend.HAlign = hAlignRight
   
   PDSIGraph1.AllowDragLines = True
   
   PDSIGraph1.AllowConfiguration = True
   PDSIGraph1.AllowDynamicSelection = True
   PDSIGraph1.EnableAddPeakMenu = True
   
'PDSIGraph1.SelectZoomTool
'PDSIGraph1.EnableTracking = True
'PDSIGraph1.EnableTrackScanning = True

'   PDSIGraph1.TipXLabel = "Pressure"
'   PDSIGraph1.TipYLabel = "Depth"
   
   Set oSeries = PDSIGraph1.Series.Add("One", "")
   oSeries.DataLabelContents = dlXValue
   
   'oSeries.SeriesShape = stLine
   'oSeries.SeriesShapeSize = 1
   oSeries.SeriesShape = stTube
   oSeries.SeriesShapeSize = 2
   oSeries.SeriesShapeColor = vbRed
   oSeries.ShowMarkers = True
   
   oSeries.ShowLine = False 'True
   oSeries.LineStyle = vbSolid 'vbDot
   oSeries.LineSize = 1
   oSeries.LineColor = vbGreen
   
   oSeries.Locked = False     'Moveable
   
   With oSeries
      .YLabel = "Depth TVDSS"
      .YDecimals = 1
      .YUOM = "ft"
   
      .XLabel = "Pressure"
      .XDecimals = 1
      .XUOM = "psi"
      
      .TipOrderXY = False
      
      .AllowLineStyle = False
   End With
   
'   oSeries.SeriesPoints.Add 50, 10, "Pt1"
'   oSeries.SeriesPoints.Add 55, 23, "Pt2"
'   oSeries.SeriesPoints.Add 45, 40, "Pt3"
'   oSeries.SeriesPoints.Add 55, 60, "Pt4"
'   oSeries.SeriesPoints.Add 25, 80, "Pt5"
'   oSeries.SeriesPoints.Add 45, 90, "Pt6"
   
'   For iVar = 1 To 500 Step 5
'      oSeries.SeriesPoints.Add CSng(iVar), CSng(iVar), "Pt" + Trim$(Format(iVar))
'   Next iVar
  
''''''''''''''''''''''''''''''''''''''''''''''''
'      oSeries.SeriesPoints.Add -0.349609456, 191.9994385
'      oSeries.SeriesPoints.Add -0.434302308, 281.9985673
'      oSeries.SeriesPoints.Add -0.121011131, 371.9970699
'      oSeries.SeriesPoints.Add 0.093396325, 461.996111
'      oSeries.SeriesPoints.Add 0.075401965, 506.995391
'      oSeries.SeriesPoints.Add 0.0208, 551.9941626
'      oSeries.SeriesPoints.Add -0.0585, 596.9924802
'      oSeries.SeriesPoints.Add -0.120723655, 641.9897463
'      oSeries.SeriesPoints.Add -0.165677744, 669.2673728
'      oSeries.SeriesPoints.Add 0.566045179, 761.5971851
'      oSeries.SeriesPoints.Add 4.042385652, 854.1135964
'      oSeries.SeriesPoints.Add 12.08610392, 949.9606578
'      oSeries.SeriesPoints.Add 24.9552559, 1041.250277
'      oSeries.SeriesPoints.Add 43.61244864, 1135.535666
'      oSeries.SeriesPoints.Add 66.96943271, 1229.101357
'      oSeries.SeriesPoints.Add 94.65671411, 1321.500407
'      oSeries.SeriesPoints.Add 126.253476, 1412.446944
'      oSeries.SeriesPoints.Add 161.1421052, 1502.16497
'      oSeries.SeriesPoints.Add 197.4369126, 1591.290057
'      oSeries.SeriesPoints.Add 233.5644052, 1680.285276
'      oSeries.SeriesPoints.Add 270.2400336, 1770.077711
'      oSeries.SeriesPoints.Add 306.9990754, 1858.725289
'      oSeries.SeriesPoints.Add 344.2246593, 1947.346157
'      oSeries.SeriesPoints.Add 381.5261009, 2036.216325
'      oSeries.SeriesPoints.Add 418.1589424, 2124.939738
'      oSeries.SeriesPoints.Add 454.201033, 2211.686735
'      oSeries.SeriesPoints.Add 492.6224738, 2299.674574
'      oSeries.SeriesPoints.Add 533.790802, 2386.602004
'      oSeries.SeriesPoints.Add 579.1778355, 2472.37217
'      oSeries.SeriesPoints.Add 627.9378068, 2555.089839
'      oSeries.SeriesPoints.Add 679.6578766, 2636.503903
'      oSeries.SeriesPoints.Add 733.3971161, 2716.044415
'      oSeries.SeriesPoints.Add 790.4521305, 2793.503555
'      oSeries.SeriesPoints.Add 851.9058288, 2867.783716
'      oSeries.SeriesPoints.Add 916.869233, 2939.15104
'      oSeries.SeriesPoints.Add 926.9487099, 2949.717174
'      oSeries.SeriesPoints.Add 944.3941717, 2967.603339


'oSeries.SeriesPoints.Add 0, 0
'oSeries.SeriesPoints.Add 0.107142861, 99.99994172
'oSeries.SeriesPoints.Add 0.107142863, 139.9998401
'oSeries.SeriesPoints.Add 0.232241249, 199.999766
'oSeries.SeriesPoints.Add 0.232241252, 229.999761
'oSeries.SeriesPoints.Add 0.139325661, 299.9996628
'oSeries.SeriesPoints.Add 0.13932566, 319.9995968
'oSeries.SeriesPoints.Add 0.217909552, 399.9991423
'oSeries.SeriesPoints.Add 0.217909548, 409.9990459
'oSeries.SeriesPoints.Add 0.474423147, 454.9986346
'oSeries.SeriesPoints.Add 0.396271676, 499.9983978
'oSeries.SeriesPoints.Add 0.824792204, 544.9980939
'oSeries.SeriesPoints.Add 0.364678727, 589.9972607
'oSeries.SeriesPoints.Add 0.26934342, 599.9970552
'oSeries.SeriesPoints.Add 0.269343417, 636.9961231
'oSeries.SeriesPoints.Add 0.576168706, 699.9926338
'oSeries.SeriesPoints.Add 0.602471327, 761.6145674
'oSeries.SeriesPoints.Add 1.716899556, 799.9725781
'oSeries.SeriesPoints.Add 1.716899558, 854.1714681
'oSeries.SeriesPoints.Add 3.717222634, 899.8432933
'oSeries.SeriesPoints.Add 3.717222636, 950.0750087
'oSeries.SeriesPoints.Add 4.036463534, 999.2275307
'oSeries.SeriesPoints.Add 4.036463527, 1041.359028
'oSeries.SeriesPoints.Add 2.989636728, 1097.668548
'oSeries.SeriesPoints.Add 2.9896367, 1135.613688
'oSeries.SeriesPoints.Add 2.446097993, 1195.079499
'oSeries.SeriesPoints.Add 2.446097976, 1229.254146
'oSeries.SeriesPoints.Add 1.374848911, 1291.573888
'oSeries.SeriesPoints.Add 1.374848875, 1322.169844
'oSeries.SeriesPoints.Add 0.368257892, 1387.608489
'oSeries.SeriesPoints.Add 0.36825792, 1414.627683
'oSeries.SeriesPoints.Add 0.316327954, 1483.641889
'oSeries.SeriesPoints.Add 0.316327973, 1507.091739
'oSeries.SeriesPoints.Add 0.289457143, 1579.744922
'oSeries.SeriesPoints.Add 0.289457119, 1599.603567
'oSeries.SeriesPoints.Add 0.292174208, 1675.940406
'oSeries.SeriesPoints.Add 0.292174126, 1692.010963
'oSeries.SeriesPoints.Add 0.243149521, 1772.19604
'oSeries.SeriesPoints.Add 0.243149411, 1785.397196
'oSeries.SeriesPoints.Add 0.971460706, 1868.634368
'oSeries.SeriesPoints.Add 0.971460766, 1878.038029
'oSeries.SeriesPoints.Add 1.912356922, 1965.618791
'oSeries.SeriesPoints.Add 1.912357087, 1971.413096
'oSeries.SeriesPoints.Add 0.316403545, 2063.030469
'oSeries.SeriesPoints.Add 0.316403062, 2065.446493
'oSeries.SeriesPoints.Add 0.777033601, 2159.256789
'oSeries.SeriesPoints.Add 2.259595106, 2160.565441
'oSeries.SeriesPoints.Add 2.259595575, 2251.518076
'oSeries.SeriesPoints.Add 0.833133973, 2258.621683
'oSeries.SeriesPoints.Add 0.833134076, 2346.233886
'oSeries.SeriesPoints.Add 2.200454961, 2357.144517
'oSeries.SeriesPoints.Add 2.200455033, 2441.482017
'oSeries.SeriesPoints.Add 0.168421719, 2456.107764
'oSeries.SeriesPoints.Add 0.168421789, 2537.83063
'oSeries.SeriesPoints.Add 0.530588447, 2555.26336
'oSeries.SeriesPoints.Add 0.530588446, 2633.19927
'oSeries.SeriesPoints.Add 2.65223879, 2654.503709
'oSeries.SeriesPoints.Add 2.652238764, 2729.25733
'oSeries.SeriesPoints.Add 0.541905056, 2754.096054
'oSeries.SeriesPoints.Add 0.541905057, 2825.026469
'oSeries.SeriesPoints.Add 2.466248258, 2853.861551
'oSeries.SeriesPoints.Add 2.466248291, 2921.143203
'oSeries.SeriesPoints.Add 0.00000453, 2953.791774
'oSeries.SeriesPoints.Add 0, 2998.776147
'oSeries.SeriesPoints.Add 0, 3018.769202
'oSeries.SeriesPoints.Add 4.000000003, 3053.743077
'oSeries.SeriesPoints.Add 3.999999999, 3153.366669
'oSeries.SeriesPoints.Add 3.999999999, 3252.163318
'oSeries.SeriesPoints.Add 4.000000003, 3345.138616
'oSeries.SeriesPoints.Add 0, 3349.653623
'oSeries.SeriesPoints.Add 0, 3446.411632
'oSeries.SeriesPoints.Add 0, 3543.169641
'oSeries.SeriesPoints.Add 0, 3608.100137
'oSeries.SeriesPoints.Add 0, 3639.927651
'oSeries.SeriesPoints.Add 0, 3736.68566
'oSeries.SeriesPoints.Add 0, 3833.443669
'oSeries.SeriesPoints.Add 0, 3930.201679
'oSeries.SeriesPoints.Add 0, 4026.959688
'oSeries.SeriesPoints.Add 0, 4123.717697
'oSeries.SeriesPoints.Add 0, 4220.475706
'oSeries.SeriesPoints.Add 0, 4317.233716
'oSeries.SeriesPoints.Add 0, 4413.991725
'oSeries.SeriesPoints.Add 0, 4510.749734
'oSeries.SeriesPoints.Add 0, 4544.100137
'oSeries.SeriesPoints.Add 0, 4607.507743
'oSeries.SeriesPoints.Add 0, 4704.265753
'oSeries.SeriesPoints.Add 0, 4752.100137
'oSeries.SeriesPoints.Add 0, 4801.023762
'oSeries.SeriesPoints.Add 0, 4897.781771
'oSeries.SeriesPoints.Add 0, 4994.539781
'oSeries.SeriesPoints.Add 0, 5091.29779
'oSeries.SeriesPoints.Add 0, 5188.055799
'oSeries.SeriesPoints.Add 0, 5195.100137
'oSeries.SeriesPoints.Add 0, 5284.813808
'oSeries.SeriesPoints.Add 0, 5381.571818
'oSeries.SeriesPoints.Add 0, 5417.100137
'oSeries.SeriesPoints.Add 0, 5478.329827
'oSeries.SeriesPoints.Add 0, 5575.087836
'oSeries.SeriesPoints.Add 0, 5671.845845
'oSeries.SeriesPoints.Add 0, 5768.603855
'oSeries.SeriesPoints.Add 0, 5865.361864
'oSeries.SeriesPoints.Add 0, 5962.119873
'oSeries.SeriesPoints.Add 0, 5965.100137
'oSeries.SeriesPoints.Add 0, 6058.877882
'oSeries.SeriesPoints.Add 0, 6155.635892
'oSeries.SeriesPoints.Add 0, 6225.849726
'oSeries.SeriesPoints.Add 3.999999981, 6252.454811
'oSeries.SeriesPoints.Add 3.999999976, 6318.100137
'oSeries.SeriesPoints.Add 4.000000069, 6350.337788
'oSeries.SeriesPoints.Add 3.999999993, 6449.275434
'oSeries.SeriesPoints.Add 4.000000006, 6548.785736
'oSeries.SeriesPoints.Add 4.000000024, 6627.100136
'oSeries.SeriesPoints.Add 3.999999897, 6648.383889
'oSeries.SeriesPoints.Add 4, 6747.584661
'oSeries.SeriesPoints.Add 4.000000004, 6845.904757
'oSeries.SeriesPoints.Add 3.999999999, 6942.865171
'oSeries.SeriesPoints.Add 3.999999996, 7037.99352
'oSeries.SeriesPoints.Add 4, 7130.82635
'oSeries.SeriesPoints.Add 4.000000005, 7220.911388
'oSeries.SeriesPoints.Add 3.999999994, 7307.809748
'oSeries.SeriesPoints.Add 4, 7391.098072
'oSeries.SeriesPoints.Add 4, 7470.370586
'oSeries.SeriesPoints.Add 4.000000023, 7481.100137
'oSeries.SeriesPoints.Add 4.000000001, 7545.241083
'oSeries.SeriesPoints.Add 3.999999994, 7615.344801
'oSeries.SeriesPoints.Add 4.000000009, 7680.340202
'oSeries.SeriesPoints.Add 3.999999991, 7739.910635
'oSeries.SeriesPoints.Add 4.000000007, 7793.765879
'oSeries.SeriesPoints.Add 3.999999995, 7841.643556
'oSeries.SeriesPoints.Add 4.000000007, 7882.100137
'oSeries.SeriesPoints.Add 3.999999898, 7883.310411
'oSeries.SeriesPoints.Add 3.999999996, 7918.563447
'oSeries.SeriesPoints.Add 3.999999997, 7937.100137
'oSeries.SeriesPoints.Add 4.000000007, 7947.230916
'oSeries.SeriesPoints.Add 3.999999999, 7969.173152
'oSeries.SeriesPoints.Add 4.000000001, 7984.283255
'oSeries.SeriesPoints.Add 4.000000006, 7992.48761
'oSeries.SeriesPoints.Add 4.000000004, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0, 7994.100234
'oSeries.SeriesPoints.Add 0.753216937, 7987.258283
'oSeries.SeriesPoints.Add 0.215422229, 7974.377453
'oSeries.SeriesPoints.Add -0.215422229, 7974.37664
'oSeries.SeriesPoints.Add 0.215422229, 7958.636276

'Problem Pressure data
oSeries.SeriesPoints.Add 1544.961, 876.6, 1 ', 876.6
oSeries.SeriesPoints.Add 1544.961, 717.82, 2 ', 876.9
oSeries.SeriesPoints.Add 1554.961, 722.03, 3 ', 883.48
oSeries.SeriesPoints.Add 3923.971, 1798.33, 4 ', 2127.7
oSeries.SeriesPoints.Add 3937.93, 1798.97, 5 ', 2135.45
oSeries.SeriesPoints.Add 3980.804, 1804.51, 6 ', 2161.73
oSeries.SeriesPoints.Add 3991.772, 1805.34, 7 ', 2167.15
oSeries.SeriesPoints.Add 4003.737, 1805.82, 8 ', 2173.63
oSeries.SeriesPoints.Add 4012.71, 1806.1, 9 ', 2177.8
oSeries.SeriesPoints.Add 4012.71, 1805.58, 10 ', 2178.44
oSeries.SeriesPoints.Add 4022.681, 1806.4, 11 ', 2183.2
oSeries.SeriesPoints.Add 4041.625, 1807.34, 12 ', 2194.63
oSeries.SeriesPoints.Add 4055.584, 1809.4, 13 ', 2203.53
oSeries.SeriesPoints.Add 4055.584, 1808.05, 14 ', 2202.19
oSeries.SeriesPoints.Add 4079.514, 1808.6, 15 ', 2215.32
oSeries.SeriesPoints.Add 4111.42, 1811.13, 16 ', 2233.2
oSeries.SeriesPoints.Add 4116.405, 1811.6, 17 ', 2223.76
oSeries.SeriesPoints.Add 4119.396, 1812.86, 18 ', 2236.81
oSeries.SeriesPoints.Add 4127.372, 1815.87, 19 ', 2240.3
oSeries.SeriesPoints.Add 4142.328, 1821.96, 20 ', 2249.14
oSeries.SeriesPoints.Add 4151.301, 1825.6, 21 ', 2252.89
oSeries.SeriesPoints.Add 4167.254, 1831.98, 22 ', 2260.7
oSeries.SeriesPoints.Add 4794.537, 2111.62, 23 ', 2576.83
oSeries.SeriesPoints.Add 4893.313, 2151.78, 24 ', 2640#
oSeries.SeriesPoints.Add 4902.294, 2152.39, 25 ', 2636.79
oSeries.SeriesPoints.Add 4905.287, 2153.35, 26 ', 2644.63
oSeries.SeriesPoints.Add 4908.281, 2155.33, 27 ', 2644.36
oSeries.SeriesPoints.Add 5947.01, 2591.57, 26 ', 3174.45
oSeries.SeriesPoints.Add 5950.008, 2591.38, 29 ', 3174.68
oSeries.SeriesPoints.Add 5953.007, 2594.51, 30 ', 3176.98
oSeries.SeriesPoints.Add 5957.004, 2596.11, 32 ', 3178.7
oSeries.SeriesPoints.Add 6143.919, 2674.46, 33 ', 3280.82
oSeries.SeriesPoints.Add 6158.914, 2680.84, 34 ', 3288.26

oSeries.MarkerBorder = True
oSeries.MarkerBorderColor = vbBlue

   Set oSeries = PDSIGraph1.Series.Add("Two", "")
   oSeries.SeriesShape = stCross
   oSeries.SeriesShapeSize = 2
   oSeries.SeriesShapeColor = vbMagenta
   oSeries.ShowMarkers = True
   oSeries.CanShift = True
   oSeries.ShiftDepth = 20
   oSeries.ShowLine = False 'True
   

oSeries.SeriesPoints.Add 1544.961, 876.6, 41
oSeries.SeriesPoints.Add 1544.961, 876.9, 42
oSeries.SeriesPoints.Add 1554.961, 883.48, 43
oSeries.SeriesPoints.Add 3923.971, 2127.7, 44
oSeries.SeriesPoints.Add 3937.93, 2135.45, 45
oSeries.SeriesPoints.Add 3980.804, 2161.73, 46
oSeries.SeriesPoints.Add 3991.772, 2167.15, 47
oSeries.SeriesPoints.Add 4003.737, 2173.63, 48
oSeries.SeriesPoints.Add 4012.71, 2177.8, 49
oSeries.SeriesPoints.Add 4012.71, 2178.44, 50
oSeries.SeriesPoints.Add 4022.681, 2183.2, 51
oSeries.SeriesPoints.Add 4041.625, 2194.63, 52
oSeries.SeriesPoints.Add 4055.584, 2203.53, 53
oSeries.SeriesPoints.Add 4055.584, 2202.19, 54
oSeries.SeriesPoints.Add 4079.514, 2215.32, 55
oSeries.SeriesPoints.Add 4111.42, 2233.2, 56
oSeries.SeriesPoints.Add 4116.405, 2223.76, 57
oSeries.SeriesPoints.Add 4119.396, 2236.81, 58
oSeries.SeriesPoints.Add 4127.372, 2240.3, 59
oSeries.SeriesPoints.Add 4142.328, 2249.14, 60
oSeries.SeriesPoints.Add 4151.301, 2252.89, 61
oSeries.SeriesPoints.Add 4167.254, 2260.7, 62
oSeries.SeriesPoints.Add 4794.537, 2576.83, 63
oSeries.SeriesPoints.Add 4893.313, 2640#, 64
oSeries.SeriesPoints.Add 4902.294, 2636.79, 65
oSeries.SeriesPoints.Add 4905.287, 2644.63, 66
oSeries.SeriesPoints.Add 4908.281, 2644.36, 67
oSeries.SeriesPoints.Add 5947.01, 3174.45, 68
oSeries.SeriesPoints.Add 5950.008, 3174.68, 69
oSeries.SeriesPoints.Add 5953.007, 3176.98, 70
oSeries.SeriesPoints.Add 5957.004, 3178.7, 71
oSeries.SeriesPoints.Add 6143.919, 3280.82, 72
oSeries.SeriesPoints.Add 6158.914, 3288.26, 73


   Set oSeries = PDSIGraph1.Series.Add("Three", "")
   oSeries.SeriesShape = stTube
   oSeries.SeriesShapeSize = 2
   oSeries.SeriesShapeColor = vbBlue
   oSeries.ShowMarkers = True
   oSeries.CanShift = True
   'oSeries.ShiftDepth = 20
   oSeries.ShowLine = False 'True
   

oSeries.SeriesPoints.Add 1193.51, 2158.7, "C1"
oSeries.SeriesPoints.Add 1216.58, 2140, "C2"
oSeries.SeriesPoints.Add 1221.68, 2163.7, "C3"
oSeries.SeriesPoints.Add 1230.65, 2168.5, "C4"
oSeries.SeriesPoints.Add 1233.68, 2169.4, "C5"

   Set oSeries = PDSIGraph1.Series.Add("Test 4", "")
   oSeries.SeriesShape = stCrossX
   oSeries.SeriesShapeSize = 4
   oSeries.SeriesShapeColor = &H800080 '&H80& 'vbMagenta
   oSeries.ShowMarkers = True
   oSeries.CanShift = True
   oSeries.ShiftDepth = 0
   oSeries.ShowLine = False 'True
   

oSeries.SeriesPoints.Add 1200, 2200, "T4-1"
oSeries.SeriesPoints.Add 1900, 2500, "T4-2"
oSeries.SeriesPoints.Add 1500, 2800, "T4-3"

Dim lXOffset As Double
Dim lShape As Long
Dim sKey As String
Dim lp As Long
Dim lColr As Long
Dim lpColr As Long

   lXOffset = 0
   lShape = 0
   lColr = 0
   lpColr = 0
   For lp = 1 To 50
      
      lXOffset = lXOffset + 65
      lShape = IIf(lShape < stCrossX, lShape + 1, 1)
      lpColr = lpColr + 1
      If lpColr > 14 Then lpColr = 0
      Select Case lpColr
         Case 0:  lColr = CLng(&H0&)     'Black
         Case 1:  lColr = CLng(&H80&)    'Maroon        'vbRed
         Case 2:  lColr = CLng(&H8000&)  'Green      'vbGreen
         Case 3:  lColr = CLng(&H8080&)  'Olive      'vbBlue
         Case 4:  lColr = CLng(&H800000) 'Navy       'vbMagenta
         Case 5:  lColr = CLng(&H800080) 'Purple     'vbCyan
         Case 6:  lColr = CLng(&H808000) 'Teal       'vbYellow
         
         Case 7:  lColr = CLng(&HFF&)    'Red
         Case 8:  lColr = CLng(&HFF00&)  'Lime
         Case 9:  lColr = CLng(&HFFFF&)  'Yellow
         Case 10: lColr = CLng(&HFF0000) 'Blue
         Case 11: lColr = CLng(&HFF00FF) 'Fuchsia
         Case 12: lColr = CLng(&HFFFF00) 'Aqua
         
         Case 13: lColr = CLng(&H808080) 'Grey
         Case 14: lColr = CLng(&HC0C0C0) 'Silver
     
      End Select
      
      sKey = "T" & Format(lp, "0")
      Set oSeries = PDSIGraph1.Series.Add(sKey & "  " & CStr(Hex(lColr)), "", sKey)
      oSeries.SeriesShape = lShape
      oSeries.SeriesShapeSize = 4 '3
      oSeries.SeriesShapeColor = lColr '&H800080 '&H80& 'vbMagenta
      oSeries.SeriesPoints.Add 1200 + lXOffset, 2200, sKey & "-1"
      oSeries.SeriesPoints.Add 1900 + lXOffset, 2500, sKey & "-2"
      oSeries.SeriesPoints.Add 1500 + lXOffset, 2800, sKey & "-3"
   Next
   
'   lXOffset = lXOffset + 65
'   lShape = IIf(lShape <= stCrossX, lShape + 1, 1)
'   Set oSeries = PDSIGraph1.Series.Add("T6", "")
'   oSeries.SeriesShape = lShape
'   oSeries.SeriesPoints.Add 1200 + lXOffset, 2200, "T6-1"
'   oSeries.SeriesPoints.Add 1900 + lXOffset, 2500, "T6-2"
'   oSeries.SeriesPoints.Add 1500 + lXOffset, 2800, "T6-3"

'ScaleSurveyGraph
ScalePressureGraph

ReadGradientInfo
'PDSIGraph1.XAxis.Min = 0
'PDSIGraph1.XAxis.Max = 20
''''''''''''''''''''''''''''''''''''''''''''''''

   
'   Set oSeries = PDSIGraph1.Series.Add("Two", "")
'   oSeries.DataLabelContents = dlXValue
'   oSeries.SeriesShape = stTube
'   oSeries.SeriesShapeSize = 2
'   oSeries.SeriesShapeColor = vbRed
'
'   oSeries.ShowMarkers = False
'   oSeries.SeriesPoints.Add 50, 10
'   oSeries.SeriesPoints.Add 55, 23
'   oSeries.SeriesPoints.Add 45, 40
'   oSeries.SeriesPoints.Add 55, 60
'   oSeries.SeriesPoints.Add 25, 80
'   oSeries.SeriesPoints.Add 45, 90

'   For iVar = 1 To 500 Step 5
'      oSeries.SeriesPoints.Add CSng(iVar), CSng(iVar)
'   Next iVar
   
   Set ptA = New CSeriesPoint
   Set ptB = New CSeriesPoint
   ptA.X = 15
   ptA.Y = 25
   ptB.X = 85
   ptB.Y = 25
   
   Set oLine = PDSIGraph1.Lines.Add("Arang Formation", vbMagenta, ptA, ptB)
   oLine.Label.Font.Color = oLine.Color
   oLine.Label.Caption = " Arang Formation "
   oLine.LabelHorizontalPos = hPositionAlignLeft '  hPositionRight
   oLine.LabelVerticalPos = vPositionOffsetAbove 'vPositionAbove
   oLine.TagLineVisible = True
   Set oLine = Nothing
   
'   Set ptA = New CSeriesPoint
'   Set ptB = New CSeriesPoint
   ptA.X = 15
   ptA.Y = 65
   ptB.X = 85
   ptB.Y = 65
   
   Set oLine = PDSIGraph1.Lines.Add("TD", vbMagenta, ptA, ptB)
   oLine.Label.Caption = " TD "
   'Set oLine.Label.Parent = oLine

   'oLine.Label.Font.Color = vbRed
   'oLine.Label.Font.Color = oLine.Color
   oLine.Label.Font.Color = vbInfoText
   'oLine.Label.BackColor = &HC0C0C0 'vbgrey
   oLine.Label.BackColor = vbInfoBackground
   oLine.LabelHorizontalPos = hPositionAlignLeft  'OffsetLeft '  hPositionRight
   oLine.LabelHorizontalPos = hPositionAlignRight
   oLine.LabelHorizontalPos = hPositionRight
   'oLine.LabelHorizontalPos = hPositionCenter
   oLine.LabelVerticalPos = vPositionOffsetAbove 'vPositionAbove
   oLine.LineStyle = vbDash
   
   oLine.TagLineVisible = True
   oLine.TagLineColor = &H808080
   
'   oLine.LabelHorizontalPos = hPositionNone 'hPositionRight
'   oLine.LabelVerticalPos = vPositionNone 'vPositionAbove
   
'  PDSIGraph1.EnableTracking = False 'True
  
'  PDSIGraph1.EnableTrackScanning = True 'True
  
  PDSIGraph1.YAxis.Reverse = True
  'PDSIGraph1.yAxis.Reverse = False
   
   graGamma.XAxisLabel.Visible = True 'False
   graGamma.YAxisLabel.Visible = False
   graGamma.ChartLabel.Visible = False
   
   graGamma.XAxis.Max = 200
   graGamma.XAxis.Unit = 200
   graGamma.XAxis.MinorUnit = 40
   graGamma.XAxis.MinorAxisLineStyle = vbSolid 'vbDot
   graGamma.XAxis.ShowMinorGridlines = True
   graGamma.XAxis.ShowGridlines = False
   graGamma.XAxis.MinorAxisColor = &HFFC0C0 'vbBlue
   
  
   'PDSIGraph2.NoRightMargin = True
   
   graGamma.MultiScale = True
   graGamma.NoRightMargin = True
   graGamma.AllowConfigurationSeries = True 'False 'True
   
   Set oSeries = graGamma.Series.Add("Series1", "")
   With oSeries
      .ShowLine = True
      .ShowMarkers = True
      .LineSize = 1
      .LineColor = vbRed
      .LineStyle = vbSolid
      .SeriesShapeColor = .LineColor
      .SeriesShapeSize = 2
      .SeriesShape = stTriangle
      
      
      .XLabel = .SeriesLabel
      .XDecimals = 2
      
      .YDecimals = 1
      .YLabel = "Depth TVDSS"
      .YUOM = "ft"
      .TipOrderXY = False
      
      With .SeriesPoints
'         .Add 30, 650
'         .Add 10, 1150
'         .Add 50, 1650
'         .Add 30, 2150
'         .Add 60, 2650
'         .Add 40, 3150
         .Add 30, 650
         .Add 30, 1150
         .Add 30, 1650
      End With
      
'      .ScaleMinX = 0
'      .ScaleMaxX = 200
      .ScaleMinX = 30
      .ScaleMaxX = 30
   End With
   
'   'Check marks
'   Set oSeries = graGamma.Series.Add("Pressure Check", "")
'   oSeries.SpecialSeries = True
'   oSeries.ScaleMinX = 0
'   oSeries.ScaleMaxX = 0
'   'If PDSIGraph1.Series.Count > 0 Then
'   If graGamma.Series.Count > 0 Then
'      'Set oPresSeries = PDSIGraph1.Series(1) ' "Pressure")
'      Set oPresSeries = graGamma.Series(1) ' "Pressure")
'
'      With oSeries
'         .SeriesShape = stTickYAxis
'         .SeriesShapeColor = oPresSeries.SeriesShapeColor
'         .SeriesShapeSize = oPresSeries.SeriesShapeSize ' + 1
'
'         For Each oPoint In oPresSeries.SeriesPoints
'            .SeriesPoints.Add oPoint.X, oPoint.y
'         Next
'      End With
'   End If
'
'   Set oSeries = graGamma.Series.Add("Series2", "")
'   With oSeries
'      .ShowLine = True
'      .ShowMarkers = True
'      .LineSize = 2
'      .LineColor = vbBlue
'      .LineStyle = vbDot
'      .SeriesShapeColor = .LineColor
'      .SeriesShapeSize = 2
'      .SeriesShape = stTriangle
'
'      With .SeriesPoints
'         .Add 30, 650
'         .Add 10, 1150
'         .Add 50, 1650
'         .Add 30, 2150
'         .Add 60, 2650
'         .Add 40, 3150
'      End With
'
'      .ScaleMinX = 0.5
'      .ScaleMaxX = 50.25
'   End With
'
'   Set oSeries = graGamma.Series.Add("Series3", "")
'   With oSeries
'      .ShowLine = True
'      .ShowMarkers = True
'      .LineSize = 2
'      .LineColor = vbMagenta
'      .LineStyle = vbDot
'      .SeriesShapeColor = .LineColor
'      .SeriesShapeSize = 2
'      .SeriesShape = stTriangle
'
'      With .SeriesPoints
'         .Add 30, 650
'         .Add 10, 1150
'         .Add 50, 1650
'         .Add 30, 2150
'         .Add 60, 2650
'         .Add 40, 3150
'      End With
'
'      .ScaleMinX = 5
'      .ScaleMaxX = 120
'      .ScaleXReverse = True
'   End With
   
   graGamma.YAxis.Reverse = True
   graGamma.YAxis.Min = PDSIGraph1.YAxis.Min
   graGamma.YAxis.Max = PDSIGraph1.YAxis.Max
   graGamma.YAxis.Unit = PDSIGraph1.YAxis.Unit
   graGamma.YAxis.MinorUnit = PDSIGraph1.YAxis.MinorUnit
   
   graGamma.GraphLegend.VAlign = vAlignBottom
   
   PDSIGraph1.AllowSync = True
   Set PDSIGraph1.SyncGraph = graGamma.MeReference
   
End Sub

Private Sub Form_Resize()
Dim sngGraphTop As Single
Dim sngGraphHeight As Single

   On Error GoTo err_handler
   
   If Not Me.WindowState = vbMinimized Then
      sngGraphTop = cmdZoom.Top + cmdZoom.Height
      sngGraphHeight = Me.ScaleHeight - (StatusBar1.Height) - sngGraphTop 'Screen.TwipsPerPixelY * 10
      graGamma.Move Me.ScaleLeft + Screen.TwipsPerPixelX * 5, sngGraphTop, graGamma.Width, sngGraphHeight
      
      'PDSIGraph1.Move Me.ScaleLeft + Screen.TwipsPerPixelX * 5, Me.ScaleTop + Screen.TwipsPerPixelY * 5, Me.ScaleWidth - Screen.TwipsPerPixelX * 10, Me.ScaleHeight - (StatusBar1.Height) - Screen.TwipsPerPixelY * 10
      PDSIGraph1.Move graGamma.Left + graGamma.Width + Screen.TwipsPerPixelX * 2, sngGraphTop, Me.ScaleWidth - (graGamma.Left + graGamma.Width + (Screen.TwipsPerPixelX * 2)) - (Screen.TwipsPerPixelX * 5), sngGraphHeight
   End If
   
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub graGamma_RightClick()
'graGamma.XAxis.Reverse = Not graGamma.XAxis.Reverse
'graGamma.Series(3).ScaleXReverse = Not graGamma.Series(3).ScaleXReverse
'graGamma.yAxis.Reverse = Not graGamma.yAxis.Reverse
'graGamma.Refresh
End Sub

Private Sub PDSIGraph1_ConfigurationChanged()
'   graGamma.ChartBackColor = PDSIGraph1.ChartBackColor
'   graGamma.Refresh
End Sub

Private Sub PDSIGraph1_RightClick()
'Debug.Print "RightClick"
   MsgBox "AddPeak"
   If Not (PDSIGraph1.TrackPoint Is Nothing) Then
'      Debug.Print PDSIGraph1.TrackPoint.X, PDSIGraph1.TrackPoint.y, PDSIGraph1.TrackPoint.Key
   End If
End Sub

Private Sub PDSIGraph1_Tracking(ByVal xCor As Double, ByVal yCor As Double)
   StatusBar1.Panels("pnlXCor").Text = xCor
   StatusBar1.Panels("pnlYCor").Text = yCor
   'DoEvents
End Sub

Private Sub PDSIGraph1_ZoomCancelled()
   PDSIGraph1.SelectZoomTool
'   Debug.Print "Cancel"
End Sub

Private Sub PDSIGraph1_ZoomScaleChanged()
   'PDSIGraph1.SelectZoomTool
'   With PDSIGraph1
'      PDSIGraph1.XAxis.Min = PDSIGraph1.ZoomXAxis.Min
'      PDSIGraph1.XAxis.Max = PDSIGraph1.ZoomXAxis.Max
'
'      PDSIGraph1.YAxis.Min = PDSIGraph1.ZoomYAxis.Min
'      PDSIGraph1.YAxis.Max = PDSIGraph1.ZoomYAxis.Max
'      PDSIGraph1.Refresh
'   End With


   With PDSIGraph1
      .XAxis.Min = .ZoomXAxis.Min
      .XAxis.Max = .ZoomXAxis.Max
      .XAxis.Unit = .ZoomXAxis.Unit
      .XAxis.MinorUnit = .ZoomXAxis.MinorUnit
      
      .YAxis.Min = .ZoomYAxis.Min
      .YAxis.Max = .ZoomYAxis.Max
      .YAxis.Unit = .ZoomYAxis.Unit
      .YAxis.MinorUnit = .ZoomYAxis.MinorUnit
      
      l_SngMinX = .XAxis.Min
      l_SngMaxX = .XAxis.Max
      l_SngMinY = .YAxis.Min
      l_SngMaxY = .YAxis.Max

'      chkLockAspect.Value = vbUnchecked
'
'      If lGraphType = 1 Or lGraphType = 2 Or lGraphType = 3 Then 'TVD,X/Y,North/East
'
'         If chkLockAspect.Value = vbChecked And (chkLockAspect.Enabled = True) Then
'            'Call ScaleSurveyGraph
'            '.Refresh
'            bAutoScale = True
'            Call ScaleSurveyGraphUnitWithAspect
'            Call ScaleSurveyGraphUnit
'            '.Refresh
'         End If
'      End If
      
      Call ScaleSurveyGraphUnit
      
      .Refresh
      
   End With
'   PDSIGraph1.SelectZoomTool

End Sub

Private Sub StatusBar1_DblClick()
   With PDSIGraph1
      .XAxis.Min = 0
      .XAxis.Max = 2953.404
      .XAxis.Unit = 500
      .XAxis.MinorUnit = 100
      
      .YAxis.Min = 0
      .YAxis.Max = 2130.143
      .YAxis.Unit = 500
      .YAxis.MinorUnit = 0
      
      .Refresh
      
   End With
End Sub

Private Sub StatusBar1_PanelClick(ByVal Panel As MSComctlLib.Panel)
Dim sngMinGas As Double
Dim sngMaxGas As Double
Dim dblIntervalTop As Double
Dim dblIntervalBottom As Double

      With PDSIGraph1
         .InitGraph
         .EnableTrackScanning = True
         .EnableTracking = True
         
         .Series.Add "Gas", "Trend"
         .Series(1).SeriesShape = stTube 'Line
         .Series(1).SeriesShapeSize = 1
         .Series(1).SeriesShapeColor = vbRed
      
'         .ChartLabel.Caption = "Interval Gas"
'         .YAxisLabel.Caption = "Depth ( " & oCU.Label("tblMLGasData", "LagDepthMD") & "MDRT)"
'         .XAxisLabel.Caption = "Total Gas (" & oCU.Label("tblMLGasData", "TotalGas") & ")"
      
            
      End With
   
   sngMinGas = 59
   sngMaxGas = 59
   dblIntervalTop = 4016
   dblIntervalBottom = 4016
   
   PDSIGraph1.Series(1).SeriesPoints.Add CSng(sngMinGas), CSng(sngMaxGas)
   
      PDSIGraph1.XAxis.Min = sngMinGas - 5
      PDSIGraph1.XAxis.Max = sngMaxGas + 10
      PDSIGraph1.XAxis.AxisColor = &H808080
      PDSIGraph1.XAxis.ShowMinorGridlines = False
      PDSIGraph1.XAxis.Unit = (sngMaxGas - sngMinGas) / 5
      
      PDSIGraph1.YAxis.Min = Format(dblIntervalTop, "0.00")
      PDSIGraph1.YAxis.Max = Format(dblIntervalBottom, "0.00")
      PDSIGraph1.YAxis.Reverse = True
      PDSIGraph1.YAxis.AxisColor = &H808080 'vbBlue
      PDSIGraph1.YAxis.Unit = (dblIntervalBottom - dblIntervalTop) / 5
End Sub

Private Sub cmdData_Click()
Dim oSeries As PDSIGraphing.CSeries
Dim ptA As CSeriesPoint
Dim ptB As CSeriesPoint
Dim oLine As CLine

   PDSIGraph1.InitGraph
   
   With PDSIGraph1.GraphText
'      .Text = "Harry"
'      .Visible = True
'      .HAlign = hAlignRight
   End With
   
   With PDSIGraph1.ChartLabel
'      .Caption = "Hardy Har Har"
'      .Font.Size = 10
'      .Font.Bold = True
   End With
   
   Do While PDSIGraph1.Lines.Count > 0
      PDSIGraph1.Lines.Remove 1
   Loop
   
   'PDSIGraph1.GraphLegend.Visible = True
   'PDSIGraph1.GraphLegend.VAlign = vAlignBottom
   'PDSIGraph1.GraphLegend.HAlign = hAlignRight
   
   
   Set oSeries = PDSIGraph1.Series.Add("One", "")
   oSeries.DataLabelContents = dlXValue
   oSeries.SeriesShape = stLine
   oSeries.SeriesShapeSize = 1
   oSeries.SeriesPoints.Add 1289.77, 2999.99, "Pt1"
   oSeries.SeriesPoints.Add 1943.027, 3637.076, "Pt2"
   oSeries.SeriesPoints.Add 2874.057, 4545.068, "Pt3"
   oSeries.SeriesPoints.Add 3093.482, 4759.069, "Pt4"
   oSeries.SeriesPoints.Add 3596.94, 5250.064, "Pt5"
   oSeries.SeriesPoints.Add 3808.167, 5456.064, "Pt6"
   oSeries.SeriesPoints.Add 4426.46, 6059.05, "Pt7"
  
   
   Set oSeries = PDSIGraph1.Series.Add("Two", "")
   oSeries.DataLabelContents = dlXValue
   oSeries.SeriesShape = stTube
   oSeries.SeriesShapeSize = 2
   oSeries.SeriesShapeColor = vbRed
   'oSeries.ShowMarkers = False
   oSeries.SeriesPoints.Add 1289.77, 2999.99, "Pt1"
   oSeries.SeriesPoints.Add 1943.027, 3637.076, "Pt2"
   oSeries.SeriesPoints.Add 2874.057, 4545.068, "Pt3"
   oSeries.SeriesPoints.Add 3093.482, 4759.069, "Pt4"
   oSeries.SeriesPoints.Add 3596.94, 5250.064, "Pt5"
   oSeries.SeriesPoints.Add 3808.167, 5456.064, "Pt6"
   oSeries.SeriesPoints.Add 4426.46, 6059.05, "Pt7"
  
   
  PDSIGraph1.EnableTracking = False 'True
  PDSIGraph1.EnableTrackScanning = True 'True
  
  PDSIGraph1.YAxis.Reverse = True
  
  PDSIGraph1.XAxis.Min = 1000
  PDSIGraph1.XAxis.Max = 4600
  PDSIGraph1.YAxis.Min = 2800
  PDSIGraph1.YAxis.Max = 6200
  
  'Zoom
  PDSIGraph1.XAxis.Min = 1734
  PDSIGraph1.XAxis.Max = 4038
  PDSIGraph1.YAxis.Min = 3453
  PDSIGraph1.YAxis.Max = 5694
  
  
  PDSIGraph1.XAxis.Unit = 1000
  PDSIGraph1.YAxis.Unit = 1000
  PDSIGraph1.Refresh
End Sub


Private Sub ScalePressureGraph()
Dim sMinX As Single, sMaxX As Single
Dim sMinY As Single, sMaxY As Single
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint
Dim sX As Single
Dim sY As Single

'   If Not bAutoScale Then
'      Exit Sub
'   End If
   
   sMinX = 99999
   sMinY = 99999

   For Each oSeries In PDSIGraph1.Series
      For Each oPoint In oSeries.SeriesPoints
         sX = oPoint.X
         sY = oPoint.Y
      
         If sX < sMinX And (sX <> 0) Then
            sMinX = sX
         End If
         If sX > sMaxX Then
            sMaxX = sX
         End If
         If sY < sMinY And (sY <> 0) Then
            sMinY = sY
         End If
         If sY > sMaxY Then
            sMaxY = sY
         End If
      Next
   Next
   
   If sMinX = 99999 Then
      sMinX = 0
   End If
   If sMinY = 99999 Then
      sMinY = 0
   End If
   
   sMinX = sMinX \ 100
   'sMinX = Int(sMinX / 1.005)
   sMinX = sMinX * 100
   'If sMaxX < sMinX Then sMaxX = sMinX
   sMaxX = (sMaxX \ 100) + 1
   'sMaxX = Int(sMaxX * 1.005)
   sMaxX = sMaxX * 100
   
   sMinY = sMinY \ 50 '100
   sMinY = Int(sMinY / 1.005)
   sMinY = sMinY * 50 '100
   'If sMaxX < sMinX Then sMaxX = sMinX
   sMaxY = (sMaxY \ 50) + 1 '100) + 1
   sMaxY = Int(sMaxY * 1.005)
   sMaxY = sMaxY * 50 '100
   
Dim iUnit As Integer
Dim sDiff As Single

   With PDSIGraph1.XAxis
      .Min = sMinX '1100
      .Max = sMaxX '1500 '1450
      If .Max <= .Min Then
         .Max = .Min + 10
      End If
      sDiff = .Max - .Min
      If (sDiff \ 10) < 8 Then
         iUnit = (sDiff \ 10)
         .Unit = 10
      ElseIf (sDiff \ 20) < 8 Then
         iUnit = (sDiff \ 20)
         .Unit = 20
      ElseIf (sDiff \ 50) < 8 Then
         iUnit = (sDiff \ 50)
         .Unit = 50
      ElseIf (sDiff \ 100) < 8 Then
         iUnit = (sDiff \ 100)
         .Unit = 100
      ElseIf (sDiff \ 200) < 8 Then
         iUnit = (sDiff \ 200)
         .Unit = 200
      ElseIf (sDiff \ 500) < 8 Then
         iUnit = (sDiff \ 500)
         .Unit = 500
      ElseIf (sDiff \ 1000) < 8 Then
         iUnit = (sDiff \ 1000)
         .Unit = 1000
      End If
      
'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 20
'      If iUnit = 1 Then
'         iUnit = (.Max - .min) \ 10
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .Unit = (.Max - .Min) \ iUnit   '200
      End If
      
      .MinorUnit = .Unit / 5
   End With
   
   
   With PDSIGraph1.YAxis
      .Min = sMinY '2600
      .Max = sMaxY '2850
      If .Max <= .Min Then
         .Max = .Min + 10
      End If
   
      sDiff = .Max - .Min
      If (sDiff \ 10) < 8 Then
         iUnit = (sDiff \ 10)
         .Unit = 10
      ElseIf (sDiff \ 20) < 8 Then
         iUnit = (sDiff \ 20)
         .Unit = 20
      ElseIf (sDiff \ 50) < 8 Then
         iUnit = (sDiff \ 50)
         .Unit = 50
      ElseIf (sDiff \ 100) < 8 Then
         iUnit = (sDiff \ 100)
         .Unit = 100
      ElseIf (sDiff \ 200) < 8 Then
         iUnit = (sDiff \ 200)
         .Unit = 200
      ElseIf (sDiff \ 500) < 8 Then
         iUnit = (sDiff \ 500)
         .Unit = 500
      ElseIf (sDiff \ 1000) < 8 Then
         iUnit = (sDiff \ 1000)
         .Unit = 1000
      End If

'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 10
'      If iUnit >= 100 Then
'         iUnit = (.Max - .min) \ 200
'      'ElseIf iUnit >= 100 Then
'      '   iUnit = (.Max - .min) \ 200
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      'ElseIf iUnit >= 20 Then
'      '   iUnit = (.Max - .min) \ 20
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .Unit = (.Max - .Min) \ iUnit   '200
      End If
      
      .MinorUnit = .Unit / 5
   End With
End Sub


Private Sub ScaleSurveyGraph()
Dim sMinX As Double, sMaxX As Double
Dim sMinY As Double, sMaxY As Double
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint
'Dim oInterpPoint As PDSIGraphing.CSeriesPoint
Dim sX As Double
Dim sY As Double

'   If Not bAutoScale Then
'      Exit Sub
'   End If
   
   sMinX = 99999999
   sMinY = 99999999

   sMaxX = -99999999
   sMaxY = -99999999
   
   For Each oSeries In PDSIGraph1.Series
      For Each oPoint In oSeries.SeriesPoints
         sX = oPoint.X
         sY = oPoint.Y
      
         If sX < sMinX Then 'And (sX <> 0) Then
            sMinX = sX
         End If
         If sX > sMaxX Then
            sMaxX = sX
         End If
         If sY < sMinY Then 'And (sY <> 0) Then
            sMinY = sY
         End If
         If sY > sMaxY Then
            sMaxY = sY
         End If
      Next
   Next
   
   If sMinX = 99999999 Then
      sMinX = 0
   End If
   If sMinY = 99999999 Then
      sMinY = 0
   End If
   
   If sMaxX = -99999999 Then
      sMaxX = 0
   End If
   If sMaxY = -99999999 Then
      sMaxY = 0
   End If
   
   If sMinX < 0 Then
      sMinX = Abs(sMinX) \ 100 + 1
      'sMinX = Int(sMinX / 1.005)
      sMinX = sMinX * 100
      sMinX = sMinX * -1
   Else
      sMinX = sMinX \ 100
      'sMinX = Int(sMinX / 1.005)
      sMinX = sMinX * 100
   End If
   'If sMaxX < sMinX Then sMaxX = sMinX
   sMaxX = (sMaxX \ 100) + 1
   'sMaxX = Int(sMaxX * 1.005)
   sMaxX = sMaxX * 100
   
   If sMinY < 0 Then
      If Abs(sMaxX) > 100000 Then
         sMinY = (Abs(sMinY) \ 50) + 1 '100) + 1
         sMinY = Int(sMinY * 1.0005)
         sMinY = sMinY * 50 '100
         sMinY = sMinY * -1
      Else
         sMinY = (Abs(sMinY) \ 50) + 1 '100) + 1
         sMinY = Int(sMinY * 1.005)
         sMinY = sMinY * 50 '100
         sMinY = sMinY * -1
      End If
   Else
      sMinY = sMinY \ 50 '100
      sMinY = Int(sMinY / 1.005)
      sMinY = sMinY * 50 '100
   End If
   
   'If sMaxX < sMinX Then sMaxX = sMinX
   If sMaxY < 0 Then
      If Abs(sMaxX) > 100000 Then
         sMaxY = (Abs(sMaxY) \ 50) - 1 '100) + 1
         sMaxY = Int(sMaxY / 1.0005)
         sMaxY = sMaxY * 50 '100
         sMaxY = sMaxY * -1
      Else
         sMaxY = (Abs(sMaxY) \ 50) - 1 '100) + 1
         sMaxY = Int(sMaxY / 1.005)
         sMaxY = sMaxY * 50 '100
         sMaxY = sMaxY * -1
      End If
   Else
      sMaxY = (sMaxY \ 50) + 1 '100) + 1
      sMaxY = Int(sMaxY * 1.005)
      sMaxY = sMaxY * 50 '100
   End If

   With PDSIGraph1.XAxis
      .Min = sMinX '1100
      .Max = sMaxX '1500 '1450
      If .Max <= .Min Then
         .Max = .Min + 10
      End If
   End With
   
   
   
   With PDSIGraph1.YAxis
      .Min = sMinY '2600
      .Max = sMaxY '2850
      If .Max <= .Min Then
         .Max = .Min + 10
      End If
   End With
   
   ScaleSurveyGraphUnit
End Sub


Private Sub ScaleSurveyGraphUnit()
Dim iUnit As Integer
Dim sDiff As Single
   
'   If Not bAutoScale Then
'      Exit Sub
'   End If
   
   With PDSIGraph1.XAxis
      sDiff = .Max - .Min
      If (sDiff \ 1) < 8 Then
         iUnit = (sDiff \ 1)
         .Unit = 1
      ElseIf (sDiff \ 2) < 8 Then
         iUnit = (sDiff \ 2)
         .Unit = 2
      ElseIf (sDiff \ 5) < 8 Then
         iUnit = (sDiff \ 5)
         .Unit = 5
      ElseIf (sDiff \ 10) < 8 Then
         iUnit = (sDiff \ 10)
         .Unit = 10
      ElseIf (sDiff \ 20) < 8 Then
         iUnit = (sDiff \ 20)
         .Unit = 20
      ElseIf (sDiff \ 50) < 8 Then
         iUnit = (sDiff \ 50)
         .Unit = 50
      ElseIf (sDiff \ 100) < 8 Then
         iUnit = (sDiff \ 100)
         .Unit = 100
      ElseIf (sDiff \ 200) < 8 Then
         iUnit = (sDiff \ 200)
         .Unit = 200
      ElseIf (sDiff \ 500) < 8 Then
         iUnit = (sDiff \ 500)
         .Unit = 500
      ElseIf (sDiff \ 1000) < 10 Then
         iUnit = (sDiff \ 1000)
         .Unit = 1000
      ElseIf (sDiff \ 2000) < 10 Then
         iUnit = (sDiff \ 2000)
         .Unit = 2000
      ElseIf (sDiff \ 5000) < 10 Then
         iUnit = (sDiff \ 5000)
         .Unit = 5000
      ElseIf (sDiff \ 10000) < 10 Then
         iUnit = (sDiff \ 10000)
         .Unit = 10000
      ElseIf (sDiff \ 20000) < 10 Then
         iUnit = (sDiff \ 20000)
         .Unit = 20000
      ElseIf (sDiff \ 50000) < 10 Then
         iUnit = (sDiff \ 50000)
         .Unit = 50000
      ElseIf (sDiff \ 100000) < 10 Then
         iUnit = (sDiff \ 100000)
         .Unit = 100000
      ElseIf (sDiff \ 200000) < 10 Then
         iUnit = (sDiff \ 200000)
         .Unit = 200000
      ElseIf (sDiff \ 500000) < 10 Then
         iUnit = (sDiff \ 500000)
         .Unit = 500000
      ElseIf (sDiff \ 1000000) < 10 Then
         iUnit = (sDiff \ 1000000)
         .Unit = 1000000
      ElseIf (sDiff \ 2000000) < 10 Then
         iUnit = (sDiff \ 2000000)
         .Unit = 2000000
      ElseIf (sDiff \ 5000000) < 10 Then
         iUnit = (sDiff \ 5000000)
         .Unit = 5000000
      End If
      
'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 20
'      If iUnit = 1 Then
'         iUnit = (.Max - .min) \ 10
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .Unit = (.Max - .Min) \ iUnit   '200
         'if
         '.Unit = 1
'         .ShowGridlines = False
'         .MinorUnit = .Unit / 5
      End If
      
      
   End With

   With PDSIGraph1.YAxis
      sDiff = .Max - .Min
      If (sDiff \ 1) < 8 Then
         iUnit = (sDiff \ 1)
         .Unit = 1
      ElseIf (sDiff \ 2) < 8 Then
         iUnit = (sDiff \ 2)
         .Unit = 2
      ElseIf (sDiff \ 5) < 8 Then
         iUnit = (sDiff \ 5)
         .Unit = 5
      ElseIf (sDiff \ 10) < 8 Then
         iUnit = (sDiff \ 10)
         .Unit = 10
      ElseIf (sDiff \ 20) < 8 Then
         iUnit = (sDiff \ 20)
         .Unit = 20
      ElseIf (sDiff \ 50) < 8 Then
         iUnit = (sDiff \ 50)
         .Unit = 50
      ElseIf (sDiff \ 100) < 8 Then
         iUnit = (sDiff \ 100)
         .Unit = 100
      ElseIf (sDiff \ 200) < 8 Then
         iUnit = (sDiff \ 200)
         .Unit = 200
      ElseIf (sDiff \ 500) < 8 Then
         iUnit = (sDiff \ 500)
         .Unit = 500
      ElseIf (sDiff \ 1000) < 10 Then
         iUnit = (sDiff \ 1000)
         .Unit = 1000
      ElseIf (sDiff \ 2000) < 10 Then
         iUnit = (sDiff \ 2000)
         .Unit = 2000
      ElseIf (sDiff \ 5000) < 10 Then
         iUnit = (sDiff \ 5000)
         .Unit = 5000
      ElseIf (sDiff \ 10000) < 10 Then
         iUnit = (sDiff \ 10000)
         .Unit = 10000
      ElseIf (sDiff \ 20000) < 10 Then
         iUnit = (sDiff \ 20000)
         .Unit = 20000
      ElseIf (sDiff \ 50000) < 10 Then
         iUnit = (sDiff \ 50000)
         .Unit = 50000
      ElseIf (sDiff \ 100000) < 10 Then
         iUnit = (sDiff \ 100000)
         .Unit = 100000
      ElseIf (sDiff \ 200000) < 10 Then
         iUnit = (sDiff \ 200000)
         .Unit = 200000
      ElseIf (sDiff \ 500000) < 10 Then
         iUnit = (sDiff \ 500000)
         .Unit = 500000
      ElseIf (sDiff \ 1000000) < 10 Then
         iUnit = (sDiff \ 1000000)
         .Unit = 1000000
      ElseIf (sDiff \ 2000000) < 10 Then
         iUnit = (sDiff \ 2000000)
         .Unit = 2000000
      ElseIf (sDiff \ 5000000) < 10 Then
         iUnit = (sDiff \ 5000000)
         .Unit = 5000000
      End If

'      .Unit = (.Max - .min) / 10
'      iUnit = (.Max - .min) \ 10
'      If iUnit >= 100 Then
'         iUnit = (.Max - .min) \ 200
'      'ElseIf iUnit >= 100 Then
'      '   iUnit = (.Max - .min) \ 200
'      ElseIf iUnit >= 50 Then
'         iUnit = (.Max - .min) \ 100
'      ElseIf iUnit >= 20 Then
'         iUnit = (.Max - .min) \ 50
'      'ElseIf iUnit >= 20 Then
'      '   iUnit = (.Max - .min) \ 20
'      End If
      If iUnit <= 0 Then
         iUnit = 1
         .Unit = (.Max - .Min) \ iUnit   '200
         '.Unit = 1
      End If
      
'      .MinorUnit = .Unit / 5
   End With

End Sub


Private Sub AddTrend(Y1, Y2, X1, X2)
Dim oPtA As PDSIGraphing.CSeriesPoint
Dim oPtB As PDSIGraphing.CSeriesPoint
Dim oTrend As PDSIGraphing.CTrend
         
   Set oPtA = New CSeriesPoint
   Set oPtB = New CSeriesPoint
   
   oPtA.X = X1 '1798.28
   oPtA.Y = Y1 '3920.7
   oPtB.X = X2 '1799.42
   oPtB.Y = Y2 '3947.64
   Set oTrend = PDSIGraph1.Trends.Add(oPtA, oPtB, True, "", "")
   PDSIGraph1.TrendLabelContents = tlGradient
End Sub


Private Sub ReadGradientInfo()
'Dim oPtA As PDSIGraphing.CSeriesPoint
'Dim oPtB As PDSIGraphing.CSeriesPoint
'Dim oTrend As PDSIGraphing.CTrend
'
'   Set oPtA = New CSeriesPoint
'   Set oPtB = New CSeriesPoint
'
'   oPtA.X = 1798.28
'   oPtA.Y = 3920.7
'   oPtB.X = 1799.42
'   oPtB.Y = 3947.64
'   Set oTrend = PDSIGraph1.Trends.Add(oPtA, oPtB, True, "", "")
   
   'AddTrend 3920.7, 1798.28, 3947.64, 1799.42
   'AddTrend 3920.7, 3947.64, 1798.28, 1799.42
   AddTrend 1373.14, 1383.14, 1560.96, 1561.96
End Sub



Private Sub GetAxisMinMax()
Dim sMinX As Double, sMaxX As Double
Dim sMinY As Double, sMaxY As Double
Dim oSeries As PDSIGraphing.CSeries
Dim oPoint As PDSIGraphing.CSeriesPoint
Dim oInterpPoint As PDSIGraphing.CSeriesPoint
Dim sX As Double
Dim sY As Double

'   If Not bAutoScale Then
'      Exit Sub
'   End If
   
   sMinX = 99999999
   sMinY = 99999999

   sMaxX = -99999999
   sMaxY = -99999999
   
   For Each oSeries In PDSIGraph1.Series
      For Each oPoint In oSeries.SeriesPoints
         sX = oPoint.X + oSeries.ShiftPressure
         sY = oPoint.Y + oSeries.ShiftDepth
      
         If sX < sMinX Then 'And (sX <> 0) Then
            sMinX = sX
         End If
         If sX > sMaxX Then
            sMaxX = sX
         End If
         If sY < sMinY Then 'And (sY <> 0) Then
            sMinY = sY
         End If
         If sY > sMaxY Then
            sMaxY = sY
         End If
      Next
   Next
   
   If sMinX = 99999999 Then
      sMinX = 0
   End If
   If sMinY = 99999999 Then
      sMinY = 0
   End If
   
   If sMaxX = -99999999 Then
      sMaxX = 0
   End If
   If sMaxY = -99999999 Then
      sMaxY = 0
   End If
   
'   If sMinX < 0 Then
'      sMinX = Abs(sMinX) \ 100 + 1
'      'sMinX = Int(sMinX / 1.005)
'      sMinX = sMinX * 100
'      sMinX = sMinX * -1
'   Else
'      sMinX = sMinX \ 100
'      'sMinX = Int(sMinX / 1.005)
'      sMinX = sMinX * 100
'   End If
'   'If sMaxX < sMinX Then sMaxX = sMinX
'   sMaxX = (sMaxX \ 100) + 1
'   'sMaxX = Int(sMaxX * 1.005)
'   sMaxX = sMaxX * 100
'
'   If sMinY < 0 Then
'      If Abs(sMaxX) > 100000 Then
'         sMinY = (Abs(sMinY) \ 50) + 1 '100) + 1
'         sMinY = Int(sMinY * 1.0005)
'         sMinY = sMinY * 50 '100
'         sMinY = sMinY * -1
'      Else
'         sMinY = (Abs(sMinY) \ 50) + 1 '100) + 1
'         sMinY = Int(sMinY * 1.005)
'         sMinY = sMinY * 50 '100
'         sMinY = sMinY * -1
'      End If
'   Else
'      sMinY = sMinY \ 50 '100
'      sMinY = Int(sMinY / 1.005)
'      sMinY = sMinY * 50 '100
'   End If
'
'   'If sMaxX < sMinX Then sMaxX = sMinX
'   If sMaxY < 0 Then
'      If Abs(sMaxX) > 100000 Then
'         sMaxY = (Abs(sMaxY) \ 50) - 1 '100) + 1
'         sMaxY = Int(sMaxY / 1.0005)
'         sMaxY = sMaxY * 50 '100
'         sMaxY = sMaxY * -1
'      Else
'         sMaxY = (Abs(sMaxY) \ 50) - 1 '100) + 1
'         sMaxY = Int(sMaxY / 1.005)
'         sMaxY = sMaxY * 50 '100
'         sMaxY = sMaxY * -1
'      End If
'   Else
'      sMaxY = (sMaxY \ 50) + 1 '100) + 1
'      sMaxY = Int(sMaxY * 1.005)
'      sMaxY = sMaxY * 50 '100
'   End If

   With PDSIGraph1.XAxis
      .Min = sMinX '1100
      .Max = sMaxX '1500 '1450
      If .Max <= .Min Then
         .Max = .Min + 10
      End If
   End With

   With PDSIGraph1.YAxis
      .Min = sMinY '2600
      .Max = sMaxY '2850
      If .Max <= .Min Then
         .Max = .Min + 10
      End If
   End With

   l_SngMinX = PDSIGraph1.XAxis.Min
   l_SngMaxX = PDSIGraph1.XAxis.Max
   l_SngMinY = PDSIGraph1.YAxis.Min
   l_SngMaxY = PDSIGraph1.YAxis.Max

'   ScaleSurveyGraphUnit
End Sub


'Private Sub ScaleSurveyGraphUnit()
'Dim iUnit As Integer
'Dim sDiff As Single
'
'   If Not bAutoScale Then
'      Exit Sub
'   End If
'
'   With PDSIGraph1.XAxis
'      sDiff = .Max - .Min
'      If (sDiff \ 1) < 8 Then
'         iUnit = (sDiff \ 1)
'         .Unit = 1
'      ElseIf (sDiff \ 2) < 8 Then
'         iUnit = (sDiff \ 2)
'         .Unit = 2
'      ElseIf (sDiff \ 5) < 8 Then
'         iUnit = (sDiff \ 5)
'         .Unit = 5
'      ElseIf (sDiff \ 10) < 8 Then
'         iUnit = (sDiff \ 10)
'         .Unit = 10
'      ElseIf (sDiff \ 20) < 8 Then
'         iUnit = (sDiff \ 20)
'         .Unit = 20
'      ElseIf (sDiff \ 50) < 8 Then
'         iUnit = (sDiff \ 50)
'         .Unit = 50
'      ElseIf (sDiff \ 100) < 8 Then
'         iUnit = (sDiff \ 100)
'         .Unit = 100
'      ElseIf (sDiff \ 200) < 8 Then
'         iUnit = (sDiff \ 200)
'         .Unit = 200
'      ElseIf (sDiff \ 500) < 8 Then
'         iUnit = (sDiff \ 500)
'         .Unit = 500
'      ElseIf (sDiff \ 1000) < 10 Then
'         iUnit = (sDiff \ 1000)
'         .Unit = 1000
'      ElseIf (sDiff \ 2000) < 10 Then
'         iUnit = (sDiff \ 2000)
'         .Unit = 2000
'      ElseIf (sDiff \ 5000) < 10 Then
'         iUnit = (sDiff \ 5000)
'         .Unit = 5000
'      ElseIf (sDiff \ 10000) < 10 Then
'         iUnit = (sDiff \ 10000)
'         .Unit = 10000
'      ElseIf (sDiff \ 20000) < 10 Then
'         iUnit = (sDiff \ 20000)
'         .Unit = 20000
'      ElseIf (sDiff \ 50000) < 10 Then
'         iUnit = (sDiff \ 50000)
'         .Unit = 50000
'      ElseIf (sDiff \ 100000) < 10 Then
'         iUnit = (sDiff \ 100000)
'         .Unit = 100000
'      ElseIf (sDiff \ 200000) < 10 Then
'         iUnit = (sDiff \ 200000)
'         .Unit = 200000
'      ElseIf (sDiff \ 500000) < 10 Then
'         iUnit = (sDiff \ 500000)
'         .Unit = 500000
'      End If
'
''      .Unit = (.Max - .min) / 10
''      iUnit = (.Max - .min) \ 20
''      If iUnit = 1 Then
''         iUnit = (.Max - .min) \ 10
''      ElseIf iUnit >= 50 Then
''         iUnit = (.Max - .min) \ 100
''      ElseIf iUnit >= 20 Then
''         iUnit = (.Max - .min) \ 50
''      End If
'      If iUnit <= 0 Then
'         iUnit = 1
'         .Unit = (.Max - .Min) \ iUnit   '200
'         'if
'         '.Unit = 1
''         .ShowGridlines = False
''         .MinorUnit = .Unit / 5
'      End If
'
'
'   End With
'
'   With PDSIGraph1.YAxis
'      sDiff = .Max - .Min
'      If (sDiff \ 1) < 8 Then
'         iUnit = (sDiff \ 1)
'         .Unit = 1
'      ElseIf (sDiff \ 2) < 8 Then
'         iUnit = (sDiff \ 2)
'         .Unit = 2
'      ElseIf (sDiff \ 5) < 8 Then
'         iUnit = (sDiff \ 5)
'         .Unit = 5
'      ElseIf (sDiff \ 10) < 8 Then
'         iUnit = (sDiff \ 10)
'         .Unit = 10
'      ElseIf (sDiff \ 20) < 8 Then
'         iUnit = (sDiff \ 20)
'         .Unit = 20
'      ElseIf (sDiff \ 50) < 8 Then
'         iUnit = (sDiff \ 50)
'         .Unit = 50
'      ElseIf (sDiff \ 100) < 8 Then
'         iUnit = (sDiff \ 100)
'         .Unit = 100
'      ElseIf (sDiff \ 200) < 8 Then
'         iUnit = (sDiff \ 200)
'         .Unit = 200
'      ElseIf (sDiff \ 500) < 8 Then
'         iUnit = (sDiff \ 500)
'         .Unit = 500
'      ElseIf (sDiff \ 1000) < 10 Then
'         iUnit = (sDiff \ 1000)
'         .Unit = 1000
'      ElseIf (sDiff \ 2000) < 10 Then
'         iUnit = (sDiff \ 2000)
'         .Unit = 2000
'      ElseIf (sDiff \ 5000) < 10 Then
'         iUnit = (sDiff \ 5000)
'         .Unit = 5000
'      ElseIf (sDiff \ 10000) < 10 Then
'         iUnit = (sDiff \ 10000)
'         .Unit = 10000
'      ElseIf (sDiff \ 20000) < 10 Then
'         iUnit = (sDiff \ 20000)
'         .Unit = 20000
'      ElseIf (sDiff \ 50000) < 10 Then
'         iUnit = (sDiff \ 50000)
'         .Unit = 50000
'      ElseIf (sDiff \ 100000) < 10 Then
'         iUnit = (sDiff \ 100000)
'         .Unit = 100000
'      ElseIf (sDiff \ 200000) < 10 Then
'         iUnit = (sDiff \ 200000)
'         .Unit = 200000
'      ElseIf (sDiff \ 500000) < 10 Then
'         iUnit = (sDiff \ 500000)
'         .Unit = 500000
'      End If
'
''      .Unit = (.Max - .min) / 10
''      iUnit = (.Max - .min) \ 10
''      If iUnit >= 100 Then
''         iUnit = (.Max - .min) \ 200
''      'ElseIf iUnit >= 100 Then
''      '   iUnit = (.Max - .min) \ 200
''      ElseIf iUnit >= 50 Then
''         iUnit = (.Max - .min) \ 100
''      ElseIf iUnit >= 20 Then
''         iUnit = (.Max - .min) \ 50
''      'ElseIf iUnit >= 20 Then
''      '   iUnit = (.Max - .min) \ 20
''      End If
'      If iUnit <= 0 Then
'         iUnit = 1
'         .Unit = (.Max - .Min) \ iUnit   '200
'         '.Unit = 1
'      End If
'
''      .MinorUnit = .Unit / 5
'   End With
'
'End Sub

