VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmGraph 
   AutoRedraw      =   -1  'True
   Caption         =   "Form1"
   ClientHeight    =   9240
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   13065
   Icon            =   "frmGraph.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9240
   ScaleWidth      =   13065
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   8865
      Width           =   13065
      _ExtentX        =   23045
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Key             =   "pnlX"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Key             =   "pnlY"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Key             =   "pnlGradient"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Key             =   "pnlMovePoint"
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CDlg 
      Left            =   450
      Top             =   7890
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox picGraph 
      AutoRedraw      =   -1  'True
      Height          =   6315
      Left            =   420
      ScaleHeight     =   6255
      ScaleWidth      =   8775
      TabIndex        =   0
      Top             =   180
      Width           =   8835
      Begin VB.Label lblTrend 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Trend"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   2
         Top             =   1620
         Visible         =   0   'False
         Width           =   420
      End
   End
   Begin VB.Menu mnuSettings 
      Caption         =   "Settings"
      Begin VB.Menu mnuSetLabel 
         Caption         =   "Labels"
         Begin VB.Menu mnuSetShowChartLabel 
            Caption         =   "Chart Label"
         End
         Begin VB.Menu mnuSetShowXAxisLabel 
            Caption         =   "X Axis Label"
         End
         Begin VB.Menu mnuSetShowYAxisLabel 
            Caption         =   "Y Axis Label"
         End
      End
      Begin VB.Menu mnuSetProperties 
         Caption         =   "Properties"
      End
      Begin VB.Menu mnuSettingsSep 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExport 
         Caption         =   "Export to Excel"
      End
      Begin VB.Menu mnuPrint 
         Caption         =   "Print"
      End
   End
   Begin VB.Menu mnuPlot 
      Caption         =   "Plot"
      Begin VB.Menu mnuPlotGradient 
         Caption         =   "Gradient"
      End
      Begin VB.Menu mnuPlotHorner 
         Caption         =   "Horner Plot"
      End
      Begin VB.Menu mnuPlotWireline 
         Caption         =   "Wireline Pressure"
      End
   End
   Begin VB.Menu mnuTools 
      Caption         =   "Tools"
      Begin VB.Menu mnuToolsGradient 
         Caption         =   "Gradient"
      End
      Begin VB.Menu mnuToolsAddPoint 
         Caption         =   "Add Point"
      End
      Begin VB.Menu mnuToolsSelectPoint 
         Caption         =   "Select Point"
      End
      Begin VB.Menu mnuToolsSep01 
         Caption         =   "-"
      End
      Begin VB.Menu mnuToolsZoom 
         Caption         =   "Zoom"
      End
   End
   Begin VB.Menu mnuTest 
      Caption         =   "Test"
      Begin VB.Menu mnuTestForm2 
         Caption         =   "Form2"
      End
      Begin VB.Menu mnuTestForm4 
         Caption         =   "Form4"
      End
   End
End
Attribute VB_Name = "frmGraph"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public WithEvents GraphSystem As CGraphSystem
Attribute GraphSystem.VB_VarHelpID = -1

Dim bInLegend As Boolean
Dim sng_XDiff As Single, sng_YDiff As Single
Dim bPickLine As Boolean
Dim bPickMoving As Boolean
Dim bPickMovingPointA As Boolean
Dim bPickMovingPointB As Boolean
Dim bMovingGraphText As Boolean
Dim bMovingGraphLegend As Boolean

Dim oMoveObject As Object
Dim bMovingObject As Boolean

'Dim iPickSeries As Integer
Dim iPickTrend As Integer
Dim sMoveStartX As Single, sMoveStartY As Single
Dim sMoveOldX As Single, sMoveOldY As Single

Dim sXFormat As String
Dim sYFormat As String

Dim sScaleXMin As Single
Dim sScaleYMin As Single
Dim sScaleXMax As Single
Dim sScaleYMax As Single

Dim sZoomX As Single
Dim sZoomY As Single

Dim bZooming As Boolean

Dim bZoomTool As Boolean
Dim bGradientTool As Boolean
Dim bDrawingGradient As Boolean

Dim sGradientX1 As Single, sGradientY1 As Single
Dim sGradientX2 As Single, sGradientY2 As Single

Dim sFactorX As Single
Dim sFactorY As Single

Dim sOffsetX As Single
Dim sOffsetY As Single
Dim sMarginRight As Single
Dim sMarginBottom As Single


Dim bPlotAvailable As Boolean

Dim objGraph As Object
Dim sTwipsPerPixelX As Single, sTwipsPerPixelY As Single


Private Sub Command1_Click()
   sScaleXMin = -99999
   sScaleYMin = -99999
   'Call Picture1_Resize
   ReDrawIt picGraph
End Sub


Private Sub Form_Initialize()
   
   sScaleXMin = -99999
   sScaleYMin = -99999
   
   
   'Set GraphSystem = New CGraphSystem
   
   bZoomTool = False
   bGradientTool = False


   'Call SetupGraphGradient
   'Call mnuPlotGradient_Click
   Call mnuPlotWireline_Click
   
   bPlotAvailable = True

End Sub


Private Sub Form_Load()
'   Me.Caption = App.Title & " - " & FindMyOS
   'Call BoxGradient(Picture1, 128, 64, 0, 1, 2, 2, False)
End Sub


Private Sub Form_Resize()
Dim lLeft As Long, lTop As Long, lWidth As Long, lHeight As Long

   If Me.WindowState = vbMinimized Then
      Exit Sub
   End If
   
   'Picture2.Top = Me.ScaleTop
   'Picture3.Left = Me.ScaleLeft

   lTop = 0 'Picture2.Top + Picture2.Height
   lHeight = Me.ScaleHeight '- Picture2.Height - (Screen.TwipsPerPixelY * 10)
   If StatusBar1.Visible Then
      lHeight = lHeight - StatusBar1.Height '- Screen.TwipsPerPixelY * 1
   End If
   lLeft = 0 'Picture3.Left + Picture3.Width
   lWidth = Me.ScaleWidth '- Picture3.Width - (Screen.TwipsPerPixelX * 10)
   
   'Picture2.Width = lWidth '+ (Screen.TwipsPerPixelX * 9)
   'Picture2.Left = lLeft
   
'On Error Resume Next
   'Picture3.Height = lHeight
   'Picture3.Top = lTop
   
   picGraph.Move lLeft, lTop, lWidth, lHeight
   
   If sScaleXMin = -99999 Then
'      Picture1.Scale (0, 0)-(350, 7000)
   Else
'      Picture1.Scale (sScaleXMin, sScaleYMin)-(sScaleXMax, sScaleYMax)
   End If
   ReDrawIt picGraph
   
End Sub


Private Sub GraphSystem_Redraw()
   ReDrawIt picGraph
End Sub

Private Sub lblTrend_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
   Call picGraph_MouseDown(Button, Shift, X + lblTrend(Index).Left, Y + lblTrend(Index).Top)
End Sub

Private Sub lblTrend_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
   Call picGraph_MouseMove(Button, Shift, X + lblTrend(Index).Left, Y + lblTrend(Index).Top)
End Sub

Private Sub lblTrend_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
   Call picGraph_MouseUp(Button, Shift, X + lblTrend(Index).Left, Y + lblTrend(Index).Top)
End Sub


Private Sub mnuExport_Click()
Dim varNum As Long

Dim objExcel As Excel.Application
Dim objWorkBook As Excel.Workbook
Dim objWorksheet As Excel.Worksheet
Dim objChart As Excel.Chart

'Start the excel COM and make it visible.
Set objExcel = GetObject("", "Excel.Application")
'Set objExcel = CreateObject("Excel.Application")

'Set objExcel = excel.Application ' Seems to cause a memory leak
    objExcel.Visible = True
    
'Start a workbook.
Set objWorkBook = objExcel.Workbooks.Add

'Turn off the alerts, otherwise user will have to confirm my actions.
    'objExcel.DisplayAlerts = False

'Depending on the users excel's settings, there could be many worksheet when starting a workbook.
'Ensure there is only one worksheet.
Do While objWorkBook.Worksheets.Count > 1
    Set objWorksheet = objWorkBook.Worksheets.Item(objWorkBook.Worksheets.Count)
    objWorksheet.Delete
Loop

'Set objWorksheet to the remaining worksheet.
Set objWorksheet = objWorkBook.ActiveSheet 'ActiveSheet

'Rename the sheet to Results.
    objWorksheet.Name = "Results"

'Headers
    objWorksheet.Cells(1, 1) = GraphSystem.ChartLabel.Caption
    objWorksheet.Cells(1, 1).Font.Bold = True
    'objWorksheet.Cells(2, 1) = "Experiment Name"
    'objWorksheet.Cells(2, 1).font.Bold = True
    'objWorksheet.Cells(2, 3) = "Trial Number"
    'objWorksheet.Cells(2, 3).font.Bold = True
    'objWorksheet.Cells(2, 5) = "Batch Number"
    'objWorksheet.Cells(2, 5).font.Bold = True
    'objWorksheet.Cells(3, 1) = " " & Now
    'objWorksheet.Cells(3, 1).font.Bold = True
    
'Results
    'objWorksheet.Cells(5, 1) = "Results"
    'objWorksheet.Cells(5, 1).font.Bold = True
    
'General info
    'objWorksheet.Cells(8, 2) = "Number of Samples:"
    'objWorksheet.Cells(9, 2) = "Sample Amount (ug):"
    'objWorksheet.Cells(10, 2) = " "
    'objWorksheet.Cells(11, 2) = "Mobile Phase:"
    'objWorksheet.Cells(12, 2) = "Wash Phase:"

'Data
    objWorksheet.Cells(14, 1) = "Data"
    objWorksheet.Cells(14, 1).Font.Bold = True
    objWorksheet.Cells(14, 3) = "Depth"
    objWorksheet.Cells(15, 3) = "(ft TVDSS)"
    objWorksheet.Cells(14, 4) = "Pressure"
    objWorksheet.Cells(15, 4) = "(psia)"

'Enter data
Dim oSeries As CSeries
Dim oPoint As CSeriesPoint
Dim iRow As Long

   iRow = 16
   For Each oSeries In GraphSystem.Series
      For Each oPoint In oSeries.SeriesPoints
         objWorksheet.Cells(iRow, 3) = oPoint.X
         objWorksheet.Cells(iRow, 4) = oPoint.Y
         iRow = iRow + 1
      Next
   Next

'Draw Chart with the data
    Set objChart = objWorkBook.Charts.Add(, objWorksheet)
    Set objChart = objWorkBook.ActiveChart
    DoEvents
    
    objChart.HasTitle = True
   objWorkBook.ActiveChart.HasTitle = True
    objWorkBook.ActiveChart.ChartType = xlXYScatter 'xlLineMarkers
    objWorkBook.ActiveChart.SetSourceData Source:=Sheets("Results").Range("C16:D29"), PlotBy:=xlColumns
    objWorkBook.ActiveChart.Location Where:=xlLocationAsObject, Name:="Results"
    With objWorkBook.ActiveChart 'ActiveChart
    
        .HasTitle = True
        .ChartTitle.Characters.Text = objWorksheet.Cells(1, 1) ' Title
'        .Axes(xlCategory, xlPrimary).HasTitle = True
'        .Axes(xlCategory, xlPrimary).AxisTitle.Characters.Text = "Sample" ' X-Axis
'        .Axes(xlValue, xlPrimary).HasTitle = True
'        .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = objWorksheet.Cells(14, 3) & " " & objWorksheet.Cells(15, 3)  ' Y-Axis
Dim oAxis As Excel.Axis
'oAxis.ReversePlotOrder=
      Set oAxis = .Axes(xlValue, xlPrimary)
      oAxis.HasTitle = GraphSystem.YAxisLabel.Visible
      oAxis.AxisTitle.Caption = GraphSystem.YAxisLabel.Caption
      oAxis.AxisTitle.Font.Bold = GraphSystem.YAxisLabel.Font.Bold
      oAxis.AxisTitle.Font.Italic = GraphSystem.YAxisLabel.Font.Italic
      oAxis.AxisTitle.Font.Color = GraphSystem.YAxisLabel.Font.Color
      oAxis.AxisTitle.Font.Name = GraphSystem.YAxisLabel.Font.FontName
      oAxis.AxisTitle.Font.Size = GraphSystem.YAxisLabel.Font.Size
      oAxis.AxisTitle.Font.Strikethrough = GraphSystem.YAxisLabel.Font.Strikethru
      oAxis.AxisTitle.Font.Underline = GraphSystem.YAxisLabel.Font.Underline
      
      oAxis.ReversePlotOrder = GraphSystem.YAxis.Reverse
      oAxis.MinimumScale = GraphSystem.YAxis.Min
      oAxis.MaximumScale = GraphSystem.YAxis.Max
      oAxis.MajorUnit = GraphSystem.YAxis.Unit
      oAxis.MinorUnit = GraphSystem.YAxis.MinorUnit
        
      Set oAxis = .Axes(xlCategory, xlPrimary)
      oAxis.HasTitle = GraphSystem.XAxisLabel.Visible
      oAxis.AxisTitle.Caption = GraphSystem.XAxisLabel.Caption
      oAxis.AxisTitle.Font.Bold = GraphSystem.XAxisLabel.Font.Bold
      oAxis.AxisTitle.Font.Italic = GraphSystem.XAxisLabel.Font.Italic
      oAxis.AxisTitle.Font.Color = GraphSystem.XAxisLabel.Font.Color
      oAxis.AxisTitle.Font.Name = GraphSystem.XAxisLabel.Font.FontName
      oAxis.AxisTitle.Font.Size = GraphSystem.XAxisLabel.Font.Size
      oAxis.AxisTitle.Font.Strikethrough = GraphSystem.XAxisLabel.Font.Strikethru
      oAxis.AxisTitle.Font.Underline = GraphSystem.XAxisLabel.Font.Underline
      
      oAxis.ReversePlotOrder = GraphSystem.XAxis.Reverse
      oAxis.MinimumScale = GraphSystem.XAxis.Min
      oAxis.MaximumScale = GraphSystem.XAxis.Max
      oAxis.MajorUnit = GraphSystem.XAxis.Unit
      oAxis.MinorUnit = GraphSystem.XAxis.MinorUnit
        
    End With
    objWorkBook.ActiveSheet.ChartObjects("Chart 1").Activate
    With objWorksheet.Shapes("Chart 1")
        .Left = 240.75
        .Top = 178.5
    End With



'Turn back on alerts so user will be notified to save on exit.
'    objExcel.DisplayAlerts = True

'Free up memory, otherwise there will be a memory leak.
Set objChart = Nothing
Set objWorksheet = Nothing
Set objWorkBook = Nothing
Set objExcel = Nothing
End Sub


Private Sub mnuPlotGradient_Click()
   SetupGraphGradient

   ReDrawIt picGraph
End Sub


Private Sub mnuPlotHorner_Click()
   SetupGraphHorner
   
   ReDrawIt picGraph
End Sub


Private Sub mnuPlotWireline_Click()
   SetupGraphWirelinePressure
   
   ReDrawIt picGraph
End Sub


Private Sub mnuSetFont_Click()
   CDlg.DialogTitle = "Chart Background"
   'CDlg.Color = ChartBackColor
   'CDlg.Flags = cdlCCFullOpen Or cdlCCRGBInit
   On Error Resume Next
   CDlg.ShowFont
   If Err.Number = 0 Then
   End If
   On Error GoTo 0
   GraphSystem.ChartLabel.Font.FontName = CDlg.FontName
   ReDrawIt picGraph

End Sub

Private Sub mnuPrint_Click()
   ReDrawIt Printer
'   Printer.NewPage
'   Printer.PaintPicture Picture1, 0, 0
'   Printer.EndDoc
'Printer.KillDoc
End Sub

Private Sub mnuSetProperties_Click()
  ' frmProperties.Show vbModal, Me
End Sub

Private Sub mnuSetShowChartLabel_Click()
   GraphSystem.ChartLabel.Visible = Not GraphSystem.ChartLabel.Visible
   mnuSetShowChartLabel.CHECKED = GraphSystem.ChartLabel.Visible
   ReDrawIt picGraph
End Sub


Private Sub mnuSetShowXAxisLabel_Click()
   GraphSystem.XAxisLabel.Visible = Not GraphSystem.XAxisLabel.Visible
   mnuSetShowXAxisLabel.CHECKED = GraphSystem.XAxisLabel.Visible
   ReDrawIt picGraph
End Sub


Private Sub mnuSetShowYAxisLabel_Click()
   GraphSystem.YAxisLabel.Visible = Not GraphSystem.YAxisLabel.Visible
   mnuSetShowYAxisLabel.CHECKED = GraphSystem.YAxisLabel.Visible
   ReDrawIt picGraph
End Sub


Private Sub mnuTestForm2_Click()
   Form2.Show
End Sub

Private Sub mnuTestForm4_Click()
   Form4.Show
End Sub


Private Sub mnuToolsAddPoint_Click()
Dim sng_X As Single
Dim sng_Y As Single

sng_X = Val(InputBox("Pressure"))
sng_Y = Val(InputBox("Depth"))

GraphSystem.Series(1).SeriesPoints.Add sng_X, sng_Y
End Sub

Private Sub mnuToolsGradient_Click()
   bGradientTool = True
   picGraph.MousePointer = vbCrosshair
End Sub


Private Sub mnuToolsZoom_Click()
   bZoomTool = True
End Sub



Private Sub picGraph_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim iFoundSeries As Integer
Dim iFoundTrend As Integer
Dim xCor As Single, yCor As Single
Dim X1 As Single, X2 As Single, X3 As Single, Y1 As Single, Y2 As Single, Y3 As Single
Dim sng_Dist As Single

Dim iVar As Integer
Dim bFound As Boolean
Dim iSeries As Integer
Dim iTrend As Integer
Dim sXArr(1) As Single, sYArr(1) As Single, sSlope As Single, sYSection As Single
Dim sng_Len As Single
Dim rVal As Long
Dim bVal As Boolean

Dim lbBrush As LOGBRUSH
Dim hbrush As Long, hbrushOld As Long
Dim hpen As Long, hpenOld As Long
Dim hROP As Long

   If bZoomTool Then
      'Label1.DragMode = 1
      sScaleXMin = X
      sScaleYMin = Y
      bZooming = True
   ElseIf bGradientTool Then
      sGradientX1 = X
      sGradientX2 = X
      sGradientY1 = Y
      sGradientY2 = Y
      bDrawingGradient = True
   Else
      If bPickLine Then
         
         bPickMovingPointA = False
         bPickMovingPointB = False
         StatusBar1.Panels("pnlMovePoint").Text = ""
         
         xCor = Format((X - sOffsetX) / sFactorX - sng_XDiff, sXFormat)
         yCor = Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
      
         X1 = GraphSystem.Trends(iPickTrend).PointA.X
         Y1 = GraphSystem.Trends(iPickTrend).PointA.Y
         
         sng_Len = Sqr(((xCor - X1) * (xCor - X1)) + ((yCor - Y1) * (yCor - Y1)))
         'Debug.Print sng_Len
         If sng_Len < 5 Then
            bPickMovingPointA = True
         
            sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
            sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
            StatusBar1.Panels("pnlMovePoint").Text = "MovePoint A"
         Else 'If sng_Len < 5 Then
            X1 = GraphSystem.Trends(iPickTrend).PointB.X
            Y1 = GraphSystem.Trends(iPickTrend).PointB.Y
            
            sng_Len = Sqr(((xCor - X1) * (xCor - X1)) + ((yCor - Y1) * (yCor - Y1)))
            'Debug.Print sng_Len
            If sng_Len < 5 Then
               bPickMovingPointB = True
            
               sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
               sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
               StatusBar1.Panels("pnlMovePoint").Text = "MovePoint B"
            End If 'If sng_Len < 5 Then
         End If 'If sng_Len < 5 Then
      End If 'If bPickLine Then
      
'Check for GraphLegend
'======================
If Button = vbLeftButton And (Not bMovingObject) Then
   If GraphSystem.GraphLegend.Visible Then
      If (X >= GraphSystem.GraphLegend.X) And (X <= GraphSystem.GraphLegend.X + GraphSystem.GraphLegend.Width) And (Y >= GraphSystem.GraphLegend.Y) And (Y <= GraphSystem.GraphLegend.Y + GraphSystem.GraphLegend.Height) Then
         bMovingObject = True
         Set oMoveObject = GraphSystem.GraphLegend
      End If
   End If
End If

'Check for GraphText
'====================
If Button = vbLeftButton And (Not bMovingObject) Then
   If GraphSystem.GraphText.Visible Then
      If (X >= GraphSystem.GraphText.X) And (X <= GraphSystem.GraphText.X + GraphSystem.GraphText.Width) And (Y >= GraphSystem.GraphText.Y) And (Y <= GraphSystem.GraphText.Y + GraphSystem.GraphText.Height) Then
         bMovingObject = True
         Set oMoveObject = GraphSystem.GraphText
      End If
   End If
End If


'Set up object for moving
'=========================
If bMovingObject = True Then
   sMoveStartX = X
   sMoveStartY = Y
   sMoveOldX = 0
   sMoveOldY = 0
   
   hROP = SetROP2(objGraph.hdc, R2_NOTXORPEN)
   
   hpen = CreatePen(PS_DOT, 1, vbBlack)
   lbBrush.lbStyle = BS_HOLLOW
   hbrush = CreateBrushIndirect(lbBrush)
   
   hpenOld = SelectObject(objGraph.hdc, hpen)
   hbrushOld = SelectObject(objGraph.hdc, hbrush)
   
   bVal = RoundRect(objGraph.hdc, oMoveObject.X / sTwipsPerPixelX, oMoveObject.Y / sTwipsPerPixelY, (oMoveObject.X + oMoveObject.Width) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.Height) / sTwipsPerPixelY, 10, 10)
   
   'Clean up
   SelectObject objGraph.hdc, hpenOld
   SelectObject objGraph.hdc, hbrushOld
   DeleteObject hpen
   DeleteObject hbrush
   
   hROP = SetROP2(objGraph.hdc, hROP)
   
   objGraph.Refresh
End If


     If (bPickMovingPointA = False) And (bPickMovingPointB = False) Then
      bFound = False
      xCor = Format((X - sOffsetX) / sFactorX - sng_XDiff, sXFormat)
      yCor = Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
      
      StatusBar1.Panels("pnlGradient").Text = ""
      
      For iTrend = 1 To GraphSystem.Trends.Count
         With GraphSystem.Trends(iTrend)
            'For iVar = 1 To .TrendPoints.Count - 1
               X1 = .PointA.X
               X2 = .PointB.X
               X3 = xCor
               Y1 = Format(.PointA.Y, sYFormat) '- sng_YDiff, sYFormat)
               Y2 = Format(.PointB.Y, sYFormat) ' - sng_YDiff, sYFormat)
               Y3 = yCor
               
               'sng_Dist = X1 * (Y3 - Y2) + X2 * (Y1 - Y3) + X3 * (Y2 - Y1)
               
               sng_Dist = PntOnLine(X1, Y1, X2, Y2, X3, Y3)
               If sng_Dist = 2 Then
                  bFound = True
                  iFoundTrend = iTrend
                  sXArr(0) = .PointA.X
                  sXArr(1) = .PointB.X
                  sYArr(0) = .PointA.Y
                  sYArr(1) = .PointB.Y
                  Exit For
               End If
            'Next iVar
         End With
      Next iTrend
      
      If bFound Then
         'Select Case sng_Dist
         '   Case 1
         '      StatusBar1.Panels("pnlGradient").Text = "Found above"
         '   Case 2
               LinRegsngArr sXArr, sYArr, sSlope, sYSection
               StatusBar1.Panels("pnlGradient").Text = "Found: " & (1 / sSlope)
               
Dim oTrend As CTrend
Dim oPointA As CSeriesPoint
Dim oPointB As CSeriesPoint
               Set oPointA = New CSeriesPoint
               oPointA.X = GraphSystem.Trends(iFoundTrend).PointA.X
               oPointA.Y = GraphSystem.Trends(iFoundTrend).PointA.Y '- sng_YDiff
               Set oPointB = New CSeriesPoint
               oPointB.X = GraphSystem.Trends(iFoundTrend).PointB.X
               oPointB.Y = GraphSystem.Trends(iFoundTrend).PointB.Y '- sng_YDiff
               
               Set oTrend = GraphSystem.Trends.Add(oPointA, oPointB, True, "", "xxGradxx")
               oTrend.Size = 2
               oTrend.Color = vbRed
              
               bPickLine = True
               iPickTrend = iFoundTrend
               
               sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
               sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
               
               ReDrawIt picGraph
         '   Case 3
         '      StatusBar1.Panels("pnlGradient").Text = "Found below"
         '   Case Else
         '      StatusBar1.Panels("pnlGradient").Text = "Found " & sng_Dist
         'End Select
      'Else
      '   StatusBar1.Panels("pnlGradient").Text = ""
      Else
         If bPickLine Then
            bPickLine = False
            bPickMoving = False
            bPickMovingPointA = False
            bPickMovingPointB = False
            iPickTrend = 0
            On Error Resume Next
            GraphSystem.Trends.Remove ("xxGradxx")
            On Error GoTo 0
            ReDrawIt picGraph
         End If
      End If
     End If
   End If


End Sub


Private Sub picGraph_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim iOldDrawMode As Integer
Dim iOldDrawStyle As Integer
Dim sMouseX As Single
Dim sMouseY As Single
Dim oTrend As CTrend
Dim sMoveOffX As Single
Dim sMoveOffY As Single

Dim lbBrush As LOGBRUSH
Dim hbrush As Long, hbrushOld As Long
Dim hpen As Long, hpenOld As Long
Dim hROP As Long

On Error GoTo 0
   StatusBar1.Panels("pnlX").Text = "X=" & Format((X - sOffsetX) / sFactorX, sXFormat)
   StatusBar1.Panels("pnlY").Text = "Y=" & Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
   
   If bZooming Then
      picGraph.ToolTipText = ""
      iOldDrawMode = picGraph.DrawMode
      iOldDrawStyle = picGraph.DrawStyle
      
      picGraph.DrawMode = vbNotXorPen
      picGraph.DrawStyle = vbDot
      
      'Clear old box
      If sZoomX <> -99999 Then
         picGraph.Line (sScaleXMin, sScaleYMin)-(sZoomX, sZoomY), vbRed, B
      End If
      
      'Draw new box
      sZoomX = X
      sZoomY = Y
      
      picGraph.Line (sScaleXMin, sScaleYMin)-(sZoomX, sZoomY), vbRed, B
      
      picGraph.DrawMode = iOldDrawMode
      picGraph.DrawStyle = iOldDrawStyle
   End If

   If bMovingObject Then
      hROP = SetROP2(objGraph.hdc, R2_NOTXORPEN)
      
      hpen = CreatePen(PS_DOT, 1, vbBlack)
      lbBrush.lbStyle = BS_HOLLOW
      hbrush = CreateBrushIndirect(lbBrush)
      
      hpenOld = SelectObject(objGraph.hdc, hpen)
      hbrushOld = SelectObject(objGraph.hdc, hbrush)
      
      'Erase old object
      RoundRect objGraph.hdc, (oMoveObject.X + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.Y + sMoveOldY) / sTwipsPerPixelY, (oMoveObject.X + oMoveObject.Width + sMoveOldX) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.Height + sMoveOldY) / sTwipsPerPixelY, 10, 10
      
      'Draw new object
      sMoveOffX = X - sMoveStartX
      sMoveOffY = Y - sMoveStartY
      sMoveOldX = sMoveOffX
      sMoveOldY = sMoveOffY
      
      RoundRect objGraph.hdc, (oMoveObject.X + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.Y + sMoveOffY) / sTwipsPerPixelY, (oMoveObject.X + oMoveObject.Width + sMoveOffX) / sTwipsPerPixelX, (oMoveObject.Y + oMoveObject.Height + sMoveOffY) / sTwipsPerPixelY, 10, 10
      
      'Clean up
      SelectObject objGraph.hdc, hpenOld
      SelectObject objGraph.hdc, hbrushOld
      DeleteObject hpen
      DeleteObject hbrush
      
      hROP = SetROP2(objGraph.hdc, hROP)
      
      objGraph.Refresh
      
      Exit Sub
   End If
   
   
   If bPickLine Then
      picGraph.ToolTipText = ""
      If Button = vbLeftButton Then
        'If bPickMovingPoint Then
        'Else
         bPickMoving = True
         
         iOldDrawMode = picGraph.DrawMode
         iOldDrawStyle = picGraph.DrawStyle
         
         Set oTrend = GraphSystem.Trends(iPickTrend)
         With oTrend
            DrawLine .PointA.X, .PointA.Y + sng_YDiff, .PointB.X, .PointB.Y + sng_YDiff, .Color, .Size
         End With
         
         picGraph.DrawMode = vbNotXorPen
         picGraph.DrawStyle = vbDot
                  
         'Erase old line
         Set oTrend = GraphSystem.Trends("xxGradxx")
         With oTrend
            DrawLine .PointA.X, .PointA.Y + sng_YDiff, .PointB.X, .PointB.Y + sng_YDiff, .Color, .Size
            DrawPoint .PointA.X, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
            DrawPoint .PointB.X, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
         End With
   
sMouseX = Format((X - sOffsetX) / sFactorX, sXFormat)
sMouseY = Format((Y - sOffsetY) / sFactorY, sYFormat) '- sng_YDiff, sYFormat)
         
     '    ASeries.SeriesPoints(1).x = Format((x - sOffsetX) / sFactorX, sXFormat)
'         ASeries.SeriesPoints(1).X = ASeries.SeriesPoints(1).X + sMouseX - sMoveStartX
'         ASeries.SeriesPoints(1).Y = ASeries.SeriesPoints(1).Y + sMouseY - sMoveStartY 'Format((y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
'     '    ASeries.SeriesPoints(2).x = Format((x - sOffsetX) / sFactorX, sXFormat)
'         ASeries.SeriesPoints(2).X = ASeries.SeriesPoints(2).X + sMouseX - sMoveStartX
'         ASeries.SeriesPoints(2).Y = ASeries.SeriesPoints(2).Y + sMouseY - sMoveStartY 'Format((y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
     
'         ASeries.TrendA.x = Format((x - sOffsetX) / sFactorX, sXFormat)
'         ASeries.TrendA.y = Format((y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
'         ASeries.TrendB.x = Format((x - sOffsetX) / sFactorX, sXFormat)
'         ASeries.TrendB.y = Format((y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)

'Debug.Print "TrendA.x:" & ASeries.TrendA.x & " X:" & sMouseX & " StartX:" & sMoveStartX & " TrendA.X:" & ASeries.TrendA.x
         With oTrend
            If bPickMovingPointA Then
               .PointA.X = .PointA.X + sMouseX - sMoveStartX
               .PointA.Y = .PointA.Y + sMouseY - sMoveStartY
            ElseIf bPickMovingPointB Then
               .PointB.X = .PointB.X + sMouseX - sMoveStartX
               .PointB.Y = .PointB.Y + sMouseY - sMoveStartY
            Else
               .PointA.X = .PointA.X + sMouseX - sMoveStartX
               .PointA.Y = .PointA.Y + sMouseY - sMoveStartY
               .PointB.X = .PointB.X + sMouseX - sMoveStartX
               .PointB.Y = .PointB.Y + sMouseY - sMoveStartY
            End If
         End With
         'ASeries.TrendA.y = ASeries.TrendA.y + Format((y - sOffsetY) / sFactorY, sYFormat) - Format((sMoveStartY - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
'         ASeries.TrendB.x = ASeries.TrendB.x + Format((x - sMoveStartX) / sFactorX, sXFormat)
         'ASeries.TrendB.y = ASeries.TrendB.y + Format((y - sOffsetY) / sFactorY, sYFormat) - Format((sMoveStartY - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
         'ReDrawIt
         'DrawLine ASeries.TrendA.x, ASeries.TrendA.y, ASeries.TrendB.x, ASeries.TrendB.y, ASeries.TrendlineColor, ASeries.TrendlineSize
         
         'Draw new line
         With oTrend
            DrawLine .PointA.X, .PointA.Y + sng_YDiff, .PointB.X, .PointB.Y + sng_YDiff, .Color, .Size
            DrawPoint .PointA.X, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
            DrawPoint .PointB.X, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
         End With
         sMoveStartX = sMouseX
         sMoveStartY = sMouseY
         
         'Restore drawing mode/style
         picGraph.DrawMode = iOldDrawMode
         picGraph.DrawStyle = iOldDrawStyle

     '    Picture1.CurrentX = (oTrend.PointA.X + 0.5 * (oTrend.PointB.X - oTrend.PointA.X)) * sFactorX + sOffsetX + (Screen.TwipsPerPixelX * 10)
     '    Picture1.CurrentY = (oTrend.PointA.Y + 0.5 * (oTrend.PointB.Y - oTrend.PointA.Y)) * sFactorY + sOffsetY - (lblTrend(0).Height / 2)
     '    lblTrend(0).Move Picture1.CurrentX, Picture1.CurrentY
         'lblTrend(0).Caption = "MidPoint"
        'End If
      End If
   End If

   If bDrawingGradient Then
      picGraph.ToolTipText = ""
      
      iOldDrawMode = picGraph.DrawMode
      iOldDrawStyle = picGraph.DrawStyle
      
      picGraph.DrawMode = vbNotXorPen
      picGraph.DrawStyle = vbDot
      
      'Clear old box
      'If sZoomX <> -99999 Then
         picGraph.Line (sGradientX1, sGradientY1)-(sGradientX2, sGradientY2), vbRed
      'End If
      
      'Draw new box
      sGradientX2 = X
      sGradientY2 = Y
      
      picGraph.Line (sGradientX1, sGradientY1)-(sGradientX2, sGradientY2), vbRed
      
   StatusBar1.Panels("pnlX").Text = "X=" & Format((X - sOffsetX) / sFactorX, sXFormat)
   StatusBar1.Panels("pnlY").Text = "Y=" & Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
      
Dim xArr() As Single, yArr() As Single
Dim sSlope As Single, sYSection As Single
ReDim xArr(1)
ReDim yArr(1)

   xArr(0) = (sGradientX1 - sOffsetX) / sFactorX - sng_XDiff
   yArr(0) = (sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
   xArr(1) = (sGradientX2 - sOffsetX) / sFactorX - sng_XDiff
   yArr(1) = (sGradientY2 - sOffsetY) / sFactorY - sng_YDiff
   
      LinRegsngArr xArr, yArr, sSlope, sYSection
            
      StatusBar1.Panels("pnlGradient").Text = "Slope=" & (1 / sSlope)
      
      picGraph.DrawMode = iOldDrawMode
      picGraph.DrawStyle = iOldDrawStyle
   End If


   'Just moving Around
   '===================
         
Dim oSeries As CSeries
Dim xCor As Single, yCor As Single
Dim X1 As Single, Y1 As Single
Dim sng_Len As Single
Dim bOverPoint As Boolean
Dim oPoint As CSeriesPoint

   bOverPoint = False
   
   If Not GraphSystem.XAxis.LogScale Then
      xCor = Format((X - sOffsetX) / sFactorX - sng_XDiff, sXFormat)
   Else
      xCor = X
      If X > 0 Then
         xCor = Log(xCor * 10) / Log(xCor)
      Else
         xCor = 0
      End If
      xCor = Format((xCor - sOffsetX) / sFactorX - sng_XDiff, sXFormat)
   End If
   
   If Not GraphSystem.YAxis.Reverse Then
      yCor = Format((objGraph.ScaleHeight - sMarginBottom - Y) / sFactorY - sng_YDiff, sYFormat)
   Else
      yCor = Format((Y - sOffsetY) / sFactorY - sng_YDiff, sYFormat)
   End If
   
   
   
               'If Not GraphSystem.XAxis.LogScale Then
               '   dstDevice.CurrentX = APoint.X * sFactorX + sOffsetX + (sTwipsPerPixelX * 7)
               'Else
               '   sng_Temp = APoint.X
               '   If sng_Temp > 0 Then
               '      sng_Temp = Log(sng_Temp * 10) / Log(10)
               '   Else
               '      sng_Temp = 0
               '   End If
               '   dstDevice.CurrentX = sng_Temp * sFactorX + sOffsetX + (sTwipsPerPixelX * 7)
               'End If
      
               'sng_Temp = APoint.Y + sng_YDiff
               'If Not GraphSystem.YAxis.Reverse Then
               '   sng_Temp = objGraph.ScaleHeight - sMarginBottom - (sng_Temp * sFactorY) '+ sOffsetY
               'Else
               '   sng_Temp = sng_Temp * sFactorY + sOffsetY
               'End If
   
'Debug.Print "-----"
'Debug.Print xCor & "," & yCor
   For Each oSeries In GraphSystem.Series
      For Each oPoint In oSeries.SeriesPoints

         X1 = oPoint.X
         Y1 = oPoint.Y

         sng_Len = Sqr(((xCor - X1) * (xCor - X1)) + ((yCor - Y1) * (yCor - Y1)))
'Debug.Print X1 & "," & Y1 & "," & sng_Len
'         'Debug.Print sng_Len
         If sng_Len < 10 Then
            bOverPoint = True
            picGraph.ToolTipText = "X=" & X1 & ",Y=" & Y1
            StatusBar1.Panels("pnlMovePoint").Text = picGraph.ToolTipText
            Exit For
         End If
         
      Next  'For Each oPoint In oSeries.SeriesPoints
      
      If bOverPoint Then Exit For
'            bPickMovingPointA = True
'
'            sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
'            sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
'            StatusBar1.Panels("pnlMovePoint").Text = "MovePoint A"
'         Else
'            X1 = Trends(iPickTrend).PointB.X
'            Y1 = Trends(iPickTrend).PointB.Y
'
'            sng_Len = Sqr(((xCor - X1) * (xCor - X1)) + ((yCor - Y1) * (yCor - Y1)))
'            'Debug.Print sng_Len
'            If sng_Len < 5 Then
'               sMoveStartX = Format((X - sOffsetX) / sFactorX, sXFormat)
'               sMoveStartY = Format((Y - sOffsetY) / sFactorY, sYFormat) ' - sng_YDiff, sYFormat)
'            End If
'         End If
'      End If
   Next  'For Each oSeries In Series
'Debug.Print "======"

   If Not bOverPoint Then
      picGraph.ToolTipText = ""
   End If
End Sub


Private Sub picGraph_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim oTrend As CTrend
Dim oPointA As CSeriesPoint
Dim oPointB As CSeriesPoint
Dim xArr() As Single, yArr() As Single
Dim sngSlope As Single, sngYSection As Single
Dim sSlope As String
Dim sMoveOffX As Single
Dim sMoveOffY As Single

   If bMovingObject = True Then
      If (TypeName(oMoveObject) = "CText") Or (TypeName(oMoveObject) = "CLegend") Then
         oMoveObject.HAlign = hAlignNone
         oMoveObject.VAlign = vAlignNone
      End If
      
      sMoveOffX = X - sMoveStartX
      sMoveOffY = Y - sMoveStartY
      
      oMoveObject.X = oMoveObject.X + sMoveOffX
      oMoveObject.Y = oMoveObject.Y + sMoveOffY
      
      bMovingObject = False
     
      If Not (oMoveObject Is Nothing) Then
         Set oMoveObject = Nothing
      End If
   End If

   If bPickMoving = True Then
      bPickLine = False
      bPickMoving = False
      bPickMovingPointA = False
      bPickMovingPointB = False
      On Error Resume Next
      Set oTrend = GraphSystem.Trends("xxGradxx")
      On Error GoTo 0
      
      If Not (oTrend Is Nothing) Then
         GraphSystem.Trends(iPickTrend).PointA.X = oTrend.PointA.X
         GraphSystem.Trends(iPickTrend).PointA.Y = oTrend.PointA.Y
         GraphSystem.Trends(iPickTrend).PointB.X = oTrend.PointB.X
         GraphSystem.Trends(iPickTrend).PointB.Y = oTrend.PointB.Y
         
         GraphSystem.Trends.Remove ("xxGradxx")
      End If
   End If

   sScaleXMax = X
   sScaleYMax = Y
'   On Error Resume Next
'   Picture1.Scale (sScaleXMin, sScaleYMin)-(sScaleXMax, sScaleYMax)
   
   If bZoomTool = True Then
      bZoomTool = False
      bZooming = False
   End If
   
   If bGradientTool = True Then
      
      ReDim xArr(1)
      ReDim yArr(1)
   
      xArr(0) = (sGradientX1 - sOffsetX) / sFactorX - sng_XDiff
      yArr(0) = (sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
      xArr(1) = (sGradientX2 - sOffsetX) / sFactorX - sng_XDiff
      yArr(1) = (sGradientY2 - sOffsetY) / sFactorY - sng_YDiff
   
      LinRegsngArr xArr, yArr, sngSlope, sngYSection
            
      If sngSlope <> 0 Then
         sSlope = Format((1 / sngSlope), "0.000")
      Else
         sSlope = Format(0, "0.000")
      End If
      
      Set oPointA = New CSeriesPoint
      oPointA.X = (sGradientX1 - sOffsetX) / sFactorX
      oPointA.Y = (sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
      
      Set oPointB = New CSeriesPoint
      oPointB.X = (sGradientX2 - sOffsetX) / sFactorX
      oPointB.Y = (sGradientY2 - sOffsetY) / sFactorY - sng_YDiff
      
      Set oTrend = GraphSystem.Trends.Add(oPointA, oPointB, True, sSlope, "")
      oTrend.Color = GraphSystem.DefaultTrend.Color 'vbMagenta
      oTrend.Size = GraphSystem.DefaultTrend.Size
      Set oTrend.Font = GraphSystem.DefaultTrend.Font
      
      'Set ASeries = Series.Add("", "")
      'DrawLine oTrend.PointA.X, oTrend.PointA.Y, oTrend.PointB.X, oTrend.PointB.Y, oTrend.Color, oTrend.Size
      
      Load lblTrend(GraphSystem.Trends.Count)
      lblTrend(GraphSystem.Trends.Count).Caption = sSlope
      'ASeries.SeriesPoints.Add (sGradientX1 - sOffsetX) / sFactorX, (sGradientY1 - sOffsetY) / sFactorY - sng_YDiff
      'ASeries.SeriesPoints.Add (sGradientX2 - sOffsetX) / sFactorX, (sGradientY2 - sOffsetY) / sFactorY - sng_YDiff
      'ASeries.ShowTrendline = True
      'ASeries.SeriesShapeSize = 1
      'ASeries.TrendlineColor = vbMagenta
      'Picture1.Line (sGradientX1, sGradientY1)-(sGradientX2, sGradientY2), vbRed
      bGradientTool = False
      bDrawingGradient = False
      picGraph.MousePointer = vbDefault
   End If
   
   ReDrawIt picGraph
End Sub


Public Sub ReDrawIt(ByVal dstDevice As Object)
Dim Font As LOGFONT
Dim prevFont As Long, hFont As Long, ret As Long
Dim hPrintDC As Long

Dim hbrush As Long, hbrushOld As Long
Dim hpen As Long, hpenOld As Long

Dim oFontSize As Single
Dim oFontBold As Boolean, oFontItalic As Boolean, oFontStrikethru As Boolean, oFontUnderline As Boolean
Dim oFontName As String
Dim iVar
Dim jVar As Long

Dim iOldDrawWidth As Integer
Dim iOldFillColor As Integer
Dim iOldFillStyle As Integer
Dim iOldDrawStyle As Integer

Dim ASeries As CSeries
Dim APoint As CSeriesPoint
Dim oTrend As CTrend

Dim xArr() As Single
Dim yArr() As Single
Dim sSlope As Single, sYSection As Single
Dim sDataLabel As String


bZooming = False
sZoomX = -99999
sZoomY = -99999

   Set objGraph = dstDevice
   
   If TypeName(dstDevice) = "Printer" Then 'Picture
      sTwipsPerPixelX = Printer.TwipsPerPixelX
      sTwipsPerPixelY = Printer.TwipsPerPixelY
   Else
      sTwipsPerPixelX = Screen.TwipsPerPixelX
      sTwipsPerPixelY = Screen.TwipsPerPixelY
   End If

   If TypeName(dstDevice) = "Printer" Then 'Picture
      'dstDevice.NewPage
      Printer.Orientation = vbPRORLandscape
      'Printer.PaperSize = 1
   Else
      On Error Resume Next
      dstDevice.Cls
      
      dstDevice.BackColor = GraphSystem.BackColor
      On Error GoTo 0
   End If
   
   'Call BoxGradient(Picture1, 128, 64, 0, 2, 1, 1, True)
   'Call BoxGradient(Picture1, 128, 64, 128, 0, 1, 1, True)
'Exit Sub
   'Picture2.Cls
   'Picture3.Cls
   
   'Picture2.ScaleLeft = Picture1.ScaleLeft
   'Picture2.ScaleWidth = Picture1.ScaleWidth
   'Picture3.ScaleTop = Picture1.ScaleTop
   'Picture3.ScaleHeight = Picture1.ScaleHeight

   oFontSize = dstDevice.FontSize
   oFontBold = dstDevice.FontBold
   oFontName = dstDevice.FontName
   oFontItalic = dstDevice.FontItalic
   oFontStrikethru = dstDevice.FontStrikethru
   oFontUnderline = dstDevice.FontUnderline
   
   If GraphSystem.XAxis.Decimals <= 0 Then
      sXFormat = "0"
   Else
      sXFormat = "0." & String(GraphSystem.XAxis.Decimals, "0")
   End If
   
   If GraphSystem.YAxis.Decimals <= 0 Then
      sYFormat = "0"
   Else
      sYFormat = "0." & String(GraphSystem.YAxis.Decimals, "0")
   End If
   
   'X - Axis
   With GraphSystem.XAxisLabel
      dstDevice.FontSize = .Font.Size
      dstDevice.FontBold = .Font.Bold
      dstDevice.FontName = .Font.FontName
      dstDevice.FontItalic = .Font.Italic
      dstDevice.FontStrikethru = .Font.Strikethru
      dstDevice.FontUnderline = .Font.Underline
      
      .Height = dstDevice.TextHeight(.Caption)
      .Wide = dstDevice.TextWidth(.Caption)
      .Leftx = (dstDevice.ScaleWidth - .Wide) / 2
      .Top = dstDevice.ScaleHeight - .Height - sTwipsPerPixelY * 5
   End With

   With GraphSystem.YAxisLabel
      dstDevice.FontSize = .Font.Size
      dstDevice.FontBold = .Font.Bold
      dstDevice.FontName = .Font.FontName
      dstDevice.FontItalic = .Font.Italic
      dstDevice.FontStrikethru = .Font.Strikethru
      dstDevice.FontUnderline = .Font.Underline
      
      .Height = dstDevice.TextWidth(.Caption) 'Picture1.TextHeight(.Label)
      .Wide = dstDevice.TextHeight(.Caption) 'Picture1.TextWidth(.Label)
      .Leftx = sTwipsPerPixelX * 5 '(Picture1.ScaleWidth - .Width) / 2
      '.Top = Picture1.ScaleHeight - .Height - sTwipsPerPixelY * 5
      If TypeName(dstDevice) = "Printer" Then
         .Top = ((dstDevice.ScaleHeight / 2) + (.Height / 2)) ' / 3
         '.Top = .Top / sTwipsPerPixelY
      Else
         .Top = (dstDevice.ScaleHeight / 2) + (.Height / 2)
      End If
   End With



   With GraphSystem.ChartLabel
      dstDevice.FontSize = .Font.Size
      dstDevice.FontBold = .Font.Bold
      dstDevice.FontName = .Font.FontName
      dstDevice.FontItalic = .Font.Italic
      dstDevice.FontStrikethru = .Font.Strikethru
      dstDevice.FontUnderline = .Font.Underline
      
      .Height = dstDevice.TextHeight(.Caption)
      .Wide = dstDevice.TextWidth(.Caption)
      .Leftx = (dstDevice.ScaleWidth - .Wide) / 2
      .Top = sTwipsPerPixelY * 5
   End With

   dstDevice.FontSize = oFontSize
   dstDevice.FontBold = oFontBold
   dstDevice.FontName = oFontName
   dstDevice.FontItalic = oFontItalic
   dstDevice.FontStrikethru = oFontStrikethru
   dstDevice.FontUnderline = oFontUnderline

   If GraphSystem.YAxisLabel.Visible Then
      sOffsetX = GraphSystem.YAxisLabel.Leftx + GraphSystem.YAxisLabel.Wide + (sTwipsPerPixelX * 5)
   Else
      sOffsetX = (sTwipsPerPixelX * 5) '10
   End If
   
   If GraphSystem.ChartLabel.Visible Then
      sOffsetY = GraphSystem.ChartLabel.Top + GraphSystem.ChartLabel.Height + (sTwipsPerPixelY * 5)
   Else
      sOffsetY = (sTwipsPerPixelX * 5)
   End If
   sMarginRight = sTwipsPerPixelX * 10
   
   'sMarginBottom = sTwipsPerPixelX * 10
   If GraphSystem.XAxisLabel.Visible Then
      sMarginBottom = GraphSystem.XAxisLabel.Height + dstDevice.TextHeight("1") + (sTwipsPerPixelY * 2) + (sTwipsPerPixelY * 5)
   Else
      sMarginBottom = dstDevice.TextHeight("1") + sTwipsPerPixelY * 2 + (sTwipsPerPixelY * 5)
   End If
   
   sOffsetX = sOffsetX + dstDevice.TextWidth(Format$(GraphSystem.YAxis.Max, sYFormat)) + sTwipsPerPixelX * 2
   
   sFactorX = (dstDevice.ScaleWidth - sOffsetX - sMarginRight) / (GraphSystem.XAxis.Max) ' - XAxis.Min)
   'sFactorX = 1
   'sFactorX = (Picture1.ScaleWidth - sOffsetX - sMarginRight) / (XAxis.Min)
   sFactorY = (dstDevice.ScaleHeight - sOffsetY - sMarginBottom) / (GraphSystem.YAxis.Max - GraphSystem.YAxis.Min)
   
   sng_YDiff = 0 - GraphSystem.YAxis.Min
   sng_XDiff = 0 - GraphSystem.XAxis.Min
   
   DrawBox GraphSystem.XAxis.Min, GraphSystem.YAxis.Min + sng_YDiff, GraphSystem.XAxis.Max, GraphSystem.YAxis.Max + sng_YDiff, GraphSystem.ChartBorderColor, GraphSystem.ChartBackColor  '&HCAFFFF
   
   
'   oFontSize = Picture1.FONTSIZE
'   oFondBold = Picture1.FontBold
'   oFontName = Picture1.FontName
   
   With GraphSystem.XAxisLabel
      If .Visible Then
         dstDevice.FontSize = .Font.Size
         dstDevice.FontBold = .Font.Bold
         dstDevice.FontItalic = .Font.Italic
         dstDevice.FontStrikethru = .Font.Strikethru
         dstDevice.FontUnderline = .Font.Underline
         dstDevice.FontName = .Font.FontName
         dstDevice.ForeColor = .Font.Color
         dstDevice.CurrentX = .Leftx
         dstDevice.CurrentY = .Top
         dstDevice.Print .Caption
      End If
   End With
'''''''''''''
'      Dim lf As LOGFONT
'      Dim result As Long
'      Dim hOldfont As Long
'      Dim hPrintDC As Long
'      Dim hFont As Long'
'
'      Printer.Print "Printer Object"
'      hPrintDC = Printer.hDC
'      OutString = "Hello World"
'
'      lf.lfEscapement = 1800
'      lf.lfHeight = (DESIREDFONTSIZE * -20) / Printer.TwipsPerPixelY
'      hFont = CreateFontIndirect(lf)
'      hOldfont = SelectObject(hPrintDC, hFont)
'      result = TextOut(hPrintDC, 1000, 1000, OutString, Len(OutString))
'      result = SelectObject(hPrintDC, hOldfont)
'      result = DeleteObject(hFont)
'
'      Printer.Print "xyz"
'      Printer.EndDoc
'''''''''''''
   With GraphSystem.YAxisLabel
      If .Visible Then
      
         dstDevice.ForeColor = .Font.Color
         
         'If TypeName(dstDevice) = "Printer" Then
            hPrintDC = dstDevice.hdc
         'Else
         '   hPrintDC = Picture1.hDC
         'End If
         
         Font.lfEscapement = 900    '90-degree rotation
         Font.lfFaceName = GraphSystem.YAxisLabel.Font.FontName & Chr$(0)  'Null character at end
         ' Windows expects the font size to be in pixels and to
         ' be negative if you are specifying the character height
         ' you want.
         Font.lfHeight = (GraphSystem.YAxisLabel.Font.Size * -20) / sTwipsPerPixelX
         'font.lfWidth = (FONTSIZE * -20) / sTwipsPerPixelX
         Font.lfWeight = IIf(GraphSystem.YAxisLabel.Font.Bold, 800, 400)   '800-Bold,400-Normal
         Font.lfItalic = IIf(GraphSystem.YAxisLabel.Font.Italic, 1, 0)
         Font.lfStrikeOut = IIf(GraphSystem.YAxisLabel.Font.Strikethru, 1, 0)
         Font.lfUnderline = IIf(GraphSystem.YAxisLabel.Font.Underline, 1, 0)
         
         hFont = CreateFontIndirect(Font)
         prevFont = SelectObject(hPrintDC, hFont)
         
         If TypeName(dstDevice) = "Printer" Then
         '   OutString = .Caption
            ret = TextOut(hPrintDC, (.Leftx / sTwipsPerPixelX), (.Top / sTwipsPerPixelY), .Caption, Len(.Caption))
         Else
            dstDevice.CurrentX = .Leftx
            dstDevice.CurrentY = .Top
            dstDevice.Print .Caption
         End If
         
         ' Clean up by restoring original font.
         ret = SelectObject(hPrintDC, prevFont)
         ret = DeleteObject(hFont)
      End If
   End With
   
   With GraphSystem.ChartLabel
      If .Visible Then
         dstDevice.FontSize = .Font.Size
         dstDevice.FontBold = .Font.Bold
         dstDevice.FontItalic = .Font.Italic
         dstDevice.FontStrikethru = .Font.Strikethru
         dstDevice.FontUnderline = .Font.Underline
         dstDevice.FontName = .Font.FontName
         dstDevice.ForeColor = .Font.Color
         dstDevice.CurrentX = .Leftx
         dstDevice.CurrentY = .Top
         dstDevice.Print .Caption
      End If
   End With
   
   dstDevice.FontSize = oFontSize
   dstDevice.FontBold = oFontBold
   dstDevice.FontName = oFontName
   dstDevice.FontItalic = oFontItalic
   dstDevice.FontStrikethru = oFontStrikethru
   dstDevice.FontUnderline = oFontUnderline
   
Dim ilogVar As Single
   
   iOldDrawStyle = dstDevice.DrawStyle
  
   'X - Axis
   dstDevice.DrawStyle = vbDot
   
   If GraphSystem.XAxis.MinorUnit > 0 Then
      For iVar = GraphSystem.XAxis.Min To GraphSystem.XAxis.Max + 1 Step GraphSystem.XAxis.MinorUnit
         On Error Resume Next
         If Not GraphSystem.XAxis.LogScale Then
            ilogVar = iVar
         Else
            ilogVar = Log(iVar * 10) / Log(10)
         End If
         On Error GoTo 0
         DrawLine ilogVar, GraphSystem.YAxis.Min + sng_YDiff, ilogVar, GraphSystem.YAxis.Max + sng_YDiff, GraphSystem.XAxis.MinorAxisColor
      Next
   End If
   
   'Y - Axis
   If GraphSystem.YAxis.MinorUnit > 0 Then
      For iVar = GraphSystem.YAxis.Min To GraphSystem.YAxis.Max + 1 Step GraphSystem.YAxis.MinorUnit
         DrawLine GraphSystem.XAxis.Min, iVar + sng_YDiff, GraphSystem.XAxis.Max, iVar + sng_YDiff, GraphSystem.YAxis.MinorAxisColor
      Next
   End If
   
   dstDevice.DrawStyle = iOldDrawStyle
   
   'X - Axis
   With GraphSystem.XAxis
      dstDevice.ForeColor = .Font.Color
      dstDevice.FontBold = .Font.Bold
      dstDevice.FontName = .Font.FontName
      dstDevice.FontItalic = .Font.Italic
      dstDevice.FontStrikethru = .Font.Strikethru
      dstDevice.FontUnderline = .Font.Underline
      dstDevice.FontSize = .Font.Size
   End With
   
   For iVar = GraphSystem.XAxis.Min To GraphSystem.XAxis.Max + 1 Step GraphSystem.XAxis.Unit
      On Error Resume Next
      If Not GraphSystem.XAxis.LogScale Then
         ilogVar = iVar
      Else
         ilogVar = Log(iVar * 10) / Log(10)
      End If
      On Error GoTo 0
      DrawLine ilogVar, GraphSystem.YAxis.Min + sng_YDiff, ilogVar, GraphSystem.YAxis.Max + sng_YDiff, GraphSystem.XAxis.AxisColor
      
      dstDevice.CurrentX = ilogVar * sFactorX - (dstDevice.TextWidth(Format$(iVar, sXFormat)) / 2) + sOffsetX '/ sFactorX
      dstDevice.CurrentY = dstDevice.ScaleHeight - sMarginBottom - dstDevice.TextHeight("1")
      If GraphSystem.XAxisLabel.Visible Then
         dstDevice.CurrentY = dstDevice.ScaleHeight - GraphSystem.XAxisLabel.Height - dstDevice.TextHeight("1") - (sTwipsPerPixelY * 5)
      Else
         dstDevice.CurrentY = dstDevice.ScaleHeight - dstDevice.TextHeight("1") - (sTwipsPerPixelY * 5)
      End If
      If Not (iVar = 0 And GraphSystem.XAxis.LogScale) Then
         dstDevice.Print Format$(iVar, sXFormat)
      End If
   Next
   

   'Y - Axis
   With GraphSystem.YAxis
      dstDevice.ForeColor = .Font.Color
      dstDevice.FontBold = .Font.Bold
      dstDevice.FontName = .Font.FontName
      dstDevice.FontItalic = .Font.Italic
      dstDevice.FontStrikethru = .Font.Strikethru
      dstDevice.FontUnderline = .Font.Underline
      dstDevice.FontSize = .Font.Size
   End With
   
   For iVar = GraphSystem.YAxis.Min To GraphSystem.YAxis.Max + 1 Step GraphSystem.YAxis.Unit
      DrawLine GraphSystem.XAxis.Min, iVar + sng_YDiff, GraphSystem.XAxis.Max, iVar + sng_YDiff, GraphSystem.YAxis.AxisColor
   
      If Not GraphSystem.YAxis.Reverse Then
         dstDevice.CurrentY = dstDevice.ScaleHeight - sMarginBottom - (iVar + sng_YDiff) * sFactorY - (dstDevice.TextHeight(Format$(iVar)) / 2)
      Else
         dstDevice.CurrentY = (iVar + sng_YDiff) * sFactorY - (dstDevice.TextHeight(Format$(iVar)) / 2) + sOffsetY
      End If
      dstDevice.CurrentX = sOffsetX - dstDevice.TextWidth(Format$(iVar, sYFormat)) - (sTwipsPerPixelX * 2)
      dstDevice.Print Format$(iVar, sYFormat)
   Next

   iOldFillColor = dstDevice.FillColor
   iOldFillStyle = dstDevice.FillStyle
   
   'Picture1.FillColor = vbRed
   'Picture1.FillStyle = vbFSSolid


   For Each ASeries In GraphSystem.Series
      
      iVar = 0
   
      ReDim xArr(0)
      ReDim yArr(0)
      'Scatter
      For Each APoint In ASeries.SeriesPoints
      
         If Not GraphSystem.XAxis.LogScale Then
            DrawPoint APoint.X, APoint.Y + sng_YDiff, ASeries.SeriesShapeSize, ASeries.SeriesShapeColor, ASeries.SeriesShape
         Else  'x = Log(x * 10) / Log(10)
            Dim sng_Temp As Single
            sng_Temp = APoint.X
            If sng_Temp > 0 Then
               sng_Temp = Log(sng_Temp * 10) / Log(10)
            Else
               sng_Temp = 0
            End If
            DrawPoint (sng_Temp), APoint.Y + sng_YDiff, ASeries.SeriesShapeSize, ASeries.SeriesShapeColor, ASeries.SeriesShape
         End If
         'DrawPoint APoint.x, APoint.y, ASeries.SeriesShapeSize, ASeries.SeriesShapeColor, ASeries.SeriesShape
   
         If ASeries.ShowDataLabel Then
            sDataLabel = ""
            If ASeries.DataLabelContents And dlSeriesLabel Then
               sDataLabel = ASeries.SeriesLabel
            End If
            If ASeries.DataLabelContents And dlXValue Then
               If sDataLabel <> "" Then
                  sDataLabel = sDataLabel & "," & Format(APoint.X, "0.0")
               Else
                  sDataLabel = Format(APoint.X, "0.0")
               End If
            End If
            If ASeries.DataLabelContents And dlyValue Then
               If sDataLabel <> "" Then
                  sDataLabel = sDataLabel & "," & Format(APoint.Y, "0.0")
               Else
                  sDataLabel = Format(APoint.Y, "0.0")
               End If
            End If
            
            If sDataLabel <> "" Then
               If Not GraphSystem.XAxis.LogScale Then
                  dstDevice.CurrentX = APoint.X * sFactorX + sOffsetX + (sTwipsPerPixelX * 7)
               Else
                  sng_Temp = APoint.X
                  If sng_Temp > 0 Then
                     sng_Temp = Log(sng_Temp * 10) / Log(10)
                  Else
                     sng_Temp = 0
                  End If
                  dstDevice.CurrentX = sng_Temp * sFactorX + sOffsetX + (sTwipsPerPixelX * 7)
               End If
      
               sng_Temp = APoint.Y + sng_YDiff
               If Not GraphSystem.YAxis.Reverse Then
                  'Picture1.CurrentY = Picture1.ScaleHeight - sMarginBottom - iVar * sFactorY - (Picture1.TextHeight(Format$(iVar)) / 2)
                  sng_Temp = dstDevice.ScaleHeight - sMarginBottom - (sng_Temp * sFactorY) '+ sOffsetY
               Else
                  sng_Temp = sng_Temp * sFactorY + sOffsetY
               End If
               
               'dstDevice.CurrentY = (APoint.Y + sng_YDiff) * sFactorY + sOffsetY - (dstDevice.TextHeight(sDataLabel) / 2) + (sTwipsPerPixelY * 7)
               dstDevice.CurrentY = sng_Temp - (dstDevice.TextHeight(sDataLabel) / 2) + (sTwipsPerPixelY * 7)
               dstDevice.FontName = ASeries.DataLabelFont.FontName
               dstDevice.ForeColor = ASeries.DataLabelFont.Color
               dstDevice.FontBold = ASeries.DataLabelFont.Bold
               dstDevice.FontItalic = ASeries.DataLabelFont.Italic
               dstDevice.FontStrikethru = ASeries.DataLabelFont.Strikethru
               dstDevice.FontUnderline = ASeries.DataLabelFont.Underline
               dstDevice.FontSize = ASeries.DataLabelFont.Size
               dstDevice.Print sDataLabel
            End If
         End If
      
         ReDim Preserve xArr(iVar)
         ReDim Preserve yArr(iVar)
      
         xArr(iVar) = APoint.X: yArr(iVar) = APoint.Y
      
         iVar = iVar + 1
      Next
      
      'Trend line
      If ASeries.ShowTrendline Then
'         DrawLine ASeries.SeriesPoints(1).X, ASeries.SeriesPoints(1).Y, ASeries.SeriesPoints(2).X, ASeries.SeriesPoints(2).Y, ASeries.TrendlineColor, ASeries.TrendlineSize
         LinRegsngArr xArr, yArr, sSlope, sYSection
         'LinRegsngArr yArr, xArr, sSlope, sYSection
         
Dim sng_MinX As Single, sng_MaxX As Single
Dim sng_MidX As Single, sng_MidY As Single

         For iVar = 1 To ASeries.SeriesPoints.Count
            If iVar <> 1 Then
               If ASeries.SeriesPoints(iVar).X > sng_MaxX Then
                  sng_MaxX = ASeries.SeriesPoints(iVar).X
               End If
               If ASeries.SeriesPoints(iVar).X < sng_MinX Then
                  sng_MinX = ASeries.SeriesPoints(iVar).X
               End If
            Else
               sng_MinX = ASeries.SeriesPoints(iVar).X
               sng_MaxX = ASeries.SeriesPoints(iVar).X
            End If
            'If iVar <> 1 Then
            '   If ASeries.SeriesPoints(iVar).Y > sng_MaxX Then
            '      sng_MaxX = ASeries.SeriesPoints(iVar).Y
            '   End If
            '   If ASeries.SeriesPoints(iVar).Y < sng_MinX Then
            '      sng_MinX = ASeries.SeriesPoints(iVar).Y
            '   End If
            'Else
            '   sng_MinX = ASeries.SeriesPoints(iVar).Y
            '   sng_MaxX = ASeries.SeriesPoints(iVar).Y
            'End If
         Next
         
         If Not GraphSystem.XAxis.LogScale Then
            ASeries.TrendA.X = sng_MinX
            ASeries.TrendA.Y = sng_MinX * sSlope + sYSection + sng_YDiff
            ASeries.TrendB.X = sng_MaxX
            ASeries.TrendB.Y = sng_MaxX * sSlope + sYSection + sng_YDiff
            'ASeries.TrendA.X = sng_MinX * sSlope + sYSection
            'ASeries.TrendA.Y = sng_MinX + sng_YDiff
            'ASeries.TrendB.X = sng_MaxX * sSlope + sYSection
            'ASeries.TrendB.Y = sng_MaxX + sng_YDiff
         Else
            ASeries.TrendA.X = Log(sng_MinX * 10) / Log(10)
            ASeries.TrendA.Y = sng_MinX * sSlope + sYSection + sng_YDiff
            ASeries.TrendB.X = Log(sng_MaxX * 10) / Log(10)
            ASeries.TrendB.Y = sng_MaxX * sSlope + sYSection + sng_YDiff
         End If
         
'         Dim sKey As String
'         sKey = ""
'         On Error Resume Next
'         sKey = ASeries.Key
'         On Error GoTo 0
'         If sKey <> "xxGradxx" Then
            DrawLine ASeries.TrendA.X, ASeries.TrendA.Y, ASeries.TrendB.X, ASeries.TrendB.Y, ASeries.TrendlineColor, ASeries.TrendlineSize
'         Else
'            Dim tmpDrawMode As Integer
'            Dim tmpDrawStyle As Integer
'            tmpDrawMode = Picture1.DrawMode
'            tmpDrawStyle = Picture1.DrawStyle
'            Picture1.DrawMode = vbNotXorPen
'            Picture1.DrawStyle = vbDot'
'
'            DrawLine ASeries.TrendA.x, ASeries.TrendA.y, ASeries.TrendB.x, ASeries.TrendB.y, ASeries.TrendlineColor, ASeries.TrendlineSize
'            Picture1.DrawMode = tmpDrawMode
'            Picture1.DrawStyle = tmpDrawStyle
'         End If
         
         'For iVar = 1 To ASeries.SeriesPoints.Count
         '   If Not XAxis.LogScale Then
         '      ASeries.TrendPoints(iVar).X = ASeries.SeriesPoints(iVar).X
         '      ASeries.TrendPoints(iVar).Y = ASeries.SeriesPoints(iVar).X * sSlope + sYSection + sng_YDiff
         '   Else
         '      ASeries.TrendPoints(iVar).X = Log(ASeries.SeriesPoints(iVar).X * 10) / Log(10)
         '      ASeries.TrendPoints(iVar).Y = ASeries.SeriesPoints(iVar).X * sSlope + sYSection + sng_YDiff
         '   End If
         'Next
         '
         'For iVar = 1 To ASeries.TrendPoints.Count - 1
         '   'If Not XAxis.LogScale Then
         '   '   DrawLine ASeries.SeriesPoints(iVar).X, ASeries.SeriesPoints(iVar).X * sSlope + sYSection + sng_YDiff, ASeries.SeriesPoints(iVar + 1).X, ASeries.SeriesPoints(iVar + 1).X * sSlope + sYSection + sng_YDiff, ASeries.TrendlineColor, ASeries.TrendlineSize
         '   '   'DrawLine ASeries.SeriesPoints(1).X, ASeries.SeriesPoints(1).X * sSlope + sYSection, ASeries.SeriesPoints(3).X, ASeries.SeriesPoints(3).X * sSlope + sYSection, ASeries.TrendlineColor, ASeries.TrendlineSize
         '   'Else
         '   '   DrawLine Log(ASeries.SeriesPoints(iVar).X * 10) / Log(10), ASeries.SeriesPoints(iVar).X * sSlope + sYSection + sng_YDiff, Log(ASeries.SeriesPoints(iVar + 1).X * 10) / Log(10), ASeries.SeriesPoints(iVar + 1).X * sSlope + sYSection + sng_YDiff, ASeries.TrendlineColor, ASeries.TrendlineSize
         '   'End If
         '   DrawLine ASeries.TrendPoints(iVar).X, ASeries.TrendPoints(iVar).Y, ASeries.TrendPoints(iVar + 1).X, ASeries.TrendPoints(iVar + 1).Y, ASeries.TrendlineColor, ASeries.TrendlineSize
         'Next
      End If
    
   Next
   
   
   For iVar = 1 To GraphSystem.Trends.Count 'for Each oTrend In Trends
      Set oTrend = GraphSystem.Trends(iVar)
      With oTrend
         If .Visible Then
            DrawLine .PointA.X, .PointA.Y + sng_YDiff, .PointB.X, .PointB.Y + sng_YDiff, .Color, .Size
            If oTrend.Key <> "xxGradxx" Then
               lblTrend(iVar).Visible = True
               
               sng_MidX = (.PointA.X + 0.5 * (.PointB.X - .PointA.X)) * sFactorX + sOffsetX + (sTwipsPerPixelX * 5)
               sng_MidY = (.PointA.Y + 0.5 * (.PointB.Y - .PointA.Y) + sng_YDiff) * sFactorY + sOffsetY - (lblTrend(0).Height / 2)
               If TypeName(dstDevice) = "Printer" Then
                  dstDevice.CurrentX = sng_MidX
                  dstDevice.CurrentY = sng_MidY
                  dstDevice.FontName = .Font.FontName
                  dstDevice.ForeColor = .Font.Color
                  dstDevice.FontBold = .Font.Bold
                  dstDevice.FontItalic = .Font.Italic
                  dstDevice.FontStrikethru = .Font.Strikethru
                  dstDevice.FontUnderline = .Font.Underline
                  dstDevice.FontSize = .Font.Size
                  dstDevice.Print lblTrend(iVar).Caption
                  'lblTrend(iVar).Move sng_MidX, sng_MidY '+ sOffsetY - sng_YDiff '- (lblTrend(0).Height / 2)
               Else
                  lblTrend(iVar).FontName = .Font.FontName
                  lblTrend(iVar).ForeColor = .Font.Color
                  lblTrend(iVar).FontBold = .Font.Bold
                  lblTrend(iVar).FontItalic = .Font.Italic
                  lblTrend(iVar).FontStrikethru = .Font.Strikethru
                  lblTrend(iVar).FontUnderline = .Font.Underline
                  lblTrend(iVar).FontSize = .Font.Size
                  lblTrend(iVar).Move sng_MidX, sng_MidY '+ sOffsetY - sng_YDiff '- (lblTrend(0).Height / 2)
               End If
            Else
               DrawPoint .PointA.X, .PointA.Y + sng_YDiff, .Size, .Color, stCircle
               DrawPoint .PointB.X, .PointB.Y + sng_YDiff, .Size, .Color, stCircle
            End If
         End If
         
      End With
   Next
   
   Call FindIntersections
   
   dstDevice.FillColor = iOldFillColor
   dstDevice.FillStyle = iOldFillStyle


   DrawGraphText

   DrawGraphLegend
   
'   Dim hnFont As Long, hoFont As Long
'   Dim sTxt As String
'   Dim rVal As Long
   'Stampo il testo dell'asse Y
'   hnFont = CreateFont(16, 0, 900, 900, FW_BOLD, False, False, False, OEM_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, DEFAULT_QUALITY, 34, "Arial")
'   hoFont = SelectObject(Form1.Picture1.hdc, hnFont)
'   sTxt = YAxisLabel.Label
'   'rVal = TextOut(Form1.Picture1.hdc, 200 - (Len(sTxt) * 4), 370, sTxt, Len(sTxt))
'   'rVal = TextOut(Form1.Picture1.hdc, 1, 250 + (Len(sTxt) * 4), sTxt, Len(sTxt))
'   rVal = TextOut(Form1.Picture1.hdc, 1, Picture1.ScaleHeight / sTwipsPerPixelY / 2, sTxt, Len(sTxt))

   If TypeName(dstDevice) = "Printer" Then 'Picture
      If MsgBox("Print Document", vbQuestion Or vbYesNo) = vbNo Then
         dstDevice.KillDoc
      Else
         dstDevice.EndDoc
      End If
   End If

End Sub


Private Sub DrawGraphLegend()
Dim hpen As Long, hpenOld As Long
Dim hbrush As Long, hbrushOld As Long

Dim sLineY As Single
Dim sPlotY As Single
Dim sLegendWidth As Single
Dim sng_Width As Single
Dim sng_Height As Single
Dim nLines As Long

Dim oFontName As String
Dim oFontSize As Long
Dim oFontBold As Boolean
Dim oFontItalic As Boolean
Dim oForeColor As Long
Dim oFontStrikethru As Boolean
Dim oFontUnderline As Boolean

Dim objSeries As CSeries

   'Legend
   '=======

   If Not GraphSystem.GraphLegend.Visible Then
      Exit Sub
   End If
   
   'Save current settings
   oFontName = objGraph.FontName
   oFontSize = objGraph.FontSize
   oFontBold = objGraph.FontBold
   oFontItalic = objGraph.FontItalic
   oForeColor = objGraph.ForeColor
   oFontStrikethru = objGraph.FontStrikethru
   oFontUnderline = objGraph.FontUnderline
   
   objGraph.FontName = GraphSystem.GraphLegend.Font.FontName
   objGraph.FontBold = GraphSystem.GraphLegend.Font.Bold
   objGraph.FontItalic = GraphSystem.GraphLegend.Font.Italic
   objGraph.FontStrikethru = GraphSystem.GraphLegend.Font.Strikethru
   objGraph.FontUnderline = GraphSystem.GraphLegend.Font.Underline
   objGraph.FontSize = GraphSystem.GraphLegend.Font.Size
   objGraph.ForeColor = GraphSystem.GraphLegend.Font.Color
   
   'Calculate Legend space
   '=======================
   
   sng_Height = 0
   sng_Width = 0
   nLines = 0
   
   For Each objSeries In GraphSystem.Series
      nLines = nLines + 1
      sng_Height = sng_Height + objGraph.TextHeight(objSeries.SeriesLabel)
      'sng_Height = sng_Height + (objGraph.TextHeight(objSeries.SeriesLabel) / 3)  'Spacing
      If sng_Width < objGraph.TextWidth(objSeries.SeriesLabel) Then
         sng_Width = objGraph.TextWidth(objSeries.SeriesLabel)
      End If
   Next
   
   For Each objSeries In GraphSystem.Series
      If objSeries.ShowTrendline Then
         nLines = nLines + 1
         sng_Height = sng_Height + objGraph.TextHeight(objSeries.TrendlineLabel)
         'sng_Height = sng_Height + (objGraph.TextHeight(objSeries.TrendlineLabel) / 3)  'Spacing
         If sng_Width < objGraph.TextWidth(objSeries.TrendlineLabel) Then
            sng_Width = objGraph.TextWidth(objSeries.TrendlineLabel)
         End If
      End If
   Next
      
   sng_Height = sng_Height + (nLines - 1) * (objGraph.TextHeight("TextHeight") / 3) 'Spacing
   
   sng_Width = sng_Width + (sTwipsPerPixelX * 30) + (sTwipsPerPixelX * 20)
   sng_Height = sng_Height + (sTwipsPerPixelY * 10)
   
   GraphSystem.GraphLegend.Width = sng_Width
   GraphSystem.GraphLegend.Height = sng_Height
   
   With GraphSystem.GraphLegend
      Select Case .HAlign
         Case hAlignNone
            .X = .X
         Case hAlignLeft
            .X = sOffsetX + (sTwipsPerPixelX * 5) '15)
         Case hAlignCenter
            '.X =  (sTwipsPerPixelX * 5)
            .X = sOffsetX + ((objGraph.ScaleWidth - sMarginRight - sOffsetX) - sng_Width) / 2 '(sTwipsPerPixelX * 5) - Label1.Width
         Case hAlignRight
            .X = objGraph.ScaleWidth - sMarginRight - sng_Width - (sTwipsPerPixelX * 5) '15)
         Case Else
            .X = sOffsetX + (sTwipsPerPixelX * 5) '15)
      End Select
      
      Select Case .VAlign
         Case vAlignNone
            .Y = .Y
         Case vAlignTop
            .Y = sOffsetY + (sTwipsPerPixelY * 5) '15)
         Case vAlignBottom
            .Y = objGraph.ScaleHeight - sMarginBottom - sng_Height - (sTwipsPerPixelY * 5) '15)
            If TypeName(objGraph) <> "Printer" Then
               .Y = .Y - StatusBar1.Height
            End If
         Case Else
            .Y = sOffsetY + (sTwipsPerPixelY * 5) '15)
      End Select
      
   End With
   
   'Draw Legend Frame
   '==================
   With GraphSystem.GraphLegend
      hpen = CreatePen(PS_SOLID, 1, GraphSystem.GraphLegend.BorderColor)
      hbrush = CreateSolidBrush(GraphSystem.GraphLegend.BackColor)
      hpenOld = SelectObject(objGraph.hdc, hpen)
      hbrushOld = SelectObject(objGraph.hdc, hbrush)
      
      If TypeName(objGraph) <> "Printer" Then
         RoundRect objGraph.hdc, .X / sTwipsPerPixelX, .Y / sTwipsPerPixelY, (.X / sTwipsPerPixelX) + (sng_Width / sTwipsPerPixelX), (.Y / sTwipsPerPixelY) + (sng_Height / sTwipsPerPixelY), 10, 10
      Else
         RoundRect objGraph.hdc, .X / sTwipsPerPixelX, .Y / sTwipsPerPixelY, (.X / sTwipsPerPixelX) + (sng_Width / sTwipsPerPixelX), (.Y / sTwipsPerPixelY) + (sng_Height / sTwipsPerPixelY), 20, 20
      End If
      
      'Clean up
      SelectObject objGraph.hdc, hpenOld
      SelectObject objGraph.hdc, hbrushOld
      DeleteObject hpen
      DeleteObject hbrush
   End With
   
   
   'Draw the legend
   '================
   With objGraph
      objGraph.CurrentY = GraphSystem.GraphLegend.Y + (sTwipsPerPixelX * 5)
      
      For Each objSeries In GraphSystem.Series
         objGraph.CurrentX = GraphSystem.GraphLegend.X + (sTwipsPerPixelX * 15)
         
         sLineY = objGraph.CurrentY
        
         bInLegend = True
         sPlotY = sLineY + (((objGraph.TextHeight(objSeries.SeriesLabel) / 2) \ sTwipsPerPixelY) + 0) * sTwipsPerPixelY
         DrawPoint objGraph.CurrentX, sPlotY, objSeries.SeriesShapeSize, objSeries.SeriesShapeColor, objSeries.SeriesShape
         bInLegend = False
         
         objGraph.CurrentX = GraphSystem.GraphLegend.X + (sTwipsPerPixelX * 30)
         objGraph.CurrentY = sLineY
         
         objGraph.Print objSeries.SeriesLabel
         .CurrentY = .CurrentY + (.TextHeight(objSeries.SeriesLabel) / 3)
      Next
      
      For Each objSeries In GraphSystem.Series
         If objSeries.ShowTrendline Then
            sLineY = .CurrentY
   
            .CurrentX = GraphSystem.GraphLegend.X + (sTwipsPerPixelX * 5)
           
            bInLegend = True
            sPlotY = sLineY + (((.TextHeight(objSeries.SeriesLabel) / 2) \ sTwipsPerPixelY) + 0) * sTwipsPerPixelY
            DrawLine .CurrentX, sPlotY, .CurrentX + (sTwipsPerPixelX * 20), sPlotY, objSeries.TrendlineColor, objSeries.TrendlineSize
            bInLegend = False
            
            .CurrentX = GraphSystem.GraphLegend.X + (sTwipsPerPixelX * 30)
            .CurrentY = sLineY
            
            objGraph.Print objSeries.TrendlineLabel
            .CurrentY = .CurrentY + (.TextHeight(objSeries.TrendlineLabel) / 3)
         End If
      Next
   End With
   
End Sub


Private Sub DrawGraphText()
Dim txtTitles() As String
Dim txtSubTitles() As String

Dim lWidth As Single
Dim lHeight As Single
Dim nLines As Integer
   
Dim oFontName As String
Dim oFontSize As Long
Dim oFontBold As Boolean
Dim oFontItalic As Boolean
Dim oForeColor As Long
Dim oFontStrikethru As Boolean
Dim oFontUnderline As Boolean
Dim iVar As Long
Dim jVar As Long

Dim hpen As Long, hpenOld As Long
Dim hbrush As Long, hbrushOld As Long

   
   'Graph Text
   '===========
   
   If Not GraphSystem.GraphText.Visible Then
      Exit Sub
   End If
   
   With GraphSystem.GraphText
      oFontName = objGraph.FontName
      oFontSize = objGraph.FontSize
      oFontBold = objGraph.FontBold
      oFontItalic = objGraph.FontItalic
      oForeColor = objGraph.ForeColor
      oFontStrikethru = objGraph.FontStrikethru
      oFontUnderline = objGraph.FontUnderline
      
'         Label1.Alignment = vbCenter
'         Label1.FontSize = .Font.Size
'         Label1.FontItalic = .Font.Italic
'         Label1.FontName = .Font.FontName
'         Label1.FontBold = .Font.Bold
'         Label1.FontStrikethru = .Font.Strikethru
'         Label1.FontUnderline = .Font.Underline
'         Label1.ForeColor = .Font.Color
'         Label1.Caption = GraphSystem.GraphText.Caption
'
'         Label1.Width = Label1.Width + (sTwipsPerPixelX * 20)
'
'         Select Case .HAlign
'            Case Left
'               .X = sOffsetX + (sTwipsPerPixelX * 15)
'            Case Center
'               '.X =  (sTwipsPerPixelX * 5)
'               .X = sOffsetX + ((dstDevice.ScaleWidth - sMarginRight - sOffsetX) - Label1.Width) / 2 '(sTwipsPerPixelX * 5) - Label1.Width
'            Case Right
'               .X = dstDevice.ScaleWidth - sMarginRight - (sTwipsPerPixelX * 15) - Label1.Width
'            Case Else
'               .X = sOffsetX + (sTwipsPerPixelX * 15)
'         End Select
'
'         Select Case .VAlign
'            Case Top
'               .Y = sOffsetY + (sTwipsPerPixelY * 15)
'            Case Bottom
'               .Y = dstDevice.ScaleHeight - sMarginBottom - Label1.Height - (sTwipsPerPixelY * 15)
'               If TypeName(dstDevice) <> "Printer" Then
'                  .Y = .Y - StatusBar1.Height
'               End If'
'
'            Case Else
'               .Y = sOffsetY + (sTwipsPerPixelY * 15)
'         End Select
'
'         Label1.Move .X, .Y
'         Shape1.Move Label1.Left, Label1.Top, Label1.Width, Label1.Height
'         Shape1.BackColor = .BackColor
      
      objGraph.CurrentX = .X
      objGraph.CurrentY = .Y
      
      lWidth = 0
      lHeight = 0
      
      objGraph.FontName = GraphSystem.GraphText.TitleFont.FontName
      objGraph.FontSize = GraphSystem.GraphText.TitleFont.Size
      objGraph.FontBold = GraphSystem.GraphText.TitleFont.Bold
      objGraph.FontItalic = GraphSystem.GraphText.TitleFont.Italic
      objGraph.ForeColor = GraphSystem.GraphText.TitleFont.Color
      objGraph.FontStrikethru = GraphSystem.GraphText.TitleFont.Strikethru
      objGraph.FontUnderline = GraphSystem.GraphText.TitleFont.Underline
      
      nLines = 0
      txtTitles = Split(GraphSystem.GraphText.Title, vbLf)
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            If lWidth < objGraph.TextWidth(txtSubTitles(jVar)) Then
               lWidth = objGraph.TextWidth(txtSubTitles(jVar))
            End If
            nLines = nLines + 1
         Next
      Next
      lHeight = lHeight + (nLines * objGraph.TextHeight("TextHeight"))
      
      objGraph.FontName = GraphSystem.GraphText.SubTitleFont.FontName
      objGraph.FontSize = GraphSystem.GraphText.SubTitleFont.Size
      objGraph.FontBold = GraphSystem.GraphText.SubTitleFont.Bold
      objGraph.FontItalic = GraphSystem.GraphText.SubTitleFont.Italic
      objGraph.ForeColor = GraphSystem.GraphText.SubTitleFont.Color
      objGraph.FontStrikethru = GraphSystem.GraphText.SubTitleFont.Strikethru
      objGraph.FontUnderline = GraphSystem.GraphText.SubTitleFont.Underline
      
      nLines = 0
      txtTitles = Split(GraphSystem.GraphText.SubTitle, vbLf)
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            If lWidth < objGraph.TextWidth(txtSubTitles(jVar)) Then
               lWidth = objGraph.TextWidth(txtSubTitles(jVar))
            End If
            nLines = nLines + 1
         Next
      Next
      lHeight = lHeight + (nLines * objGraph.TextHeight("TextHeight"))
      
      objGraph.FontName = GraphSystem.GraphText.TextFont.FontName
      objGraph.FontSize = GraphSystem.GraphText.TextFont.Size
      objGraph.FontBold = GraphSystem.GraphText.TextFont.Bold
      objGraph.FontItalic = GraphSystem.GraphText.TextFont.Italic
      objGraph.ForeColor = GraphSystem.GraphText.TextFont.Color
      objGraph.FontStrikethru = GraphSystem.GraphText.TextFont.Strikethru
      objGraph.FontUnderline = GraphSystem.GraphText.TextFont.Underline
      
      nLines = 0
      txtTitles = Split(GraphSystem.GraphText.Text, vbLf)
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            If lWidth < objGraph.TextWidth(txtSubTitles(jVar)) Then
               lWidth = objGraph.TextWidth(txtSubTitles(jVar))
            End If
            nLines = nLines + 1
         Next
      Next
      lHeight = lHeight + (nLines * objGraph.TextHeight("TextHeight")) + (sTwipsPerPixelY * 20)
      lWidth = lWidth + (sTwipsPerPixelX * 20)
      
      GraphSystem.GraphText.Width = lWidth
      GraphSystem.GraphText.Height = lHeight
   
      
      Select Case .HAlign
         Case hAlignNone
            .X = .X
         Case hAlignLeft
            .X = sOffsetX + (sTwipsPerPixelX * 5) '15)
         Case hAlignCenter
            '.X =  (sTwipsPerPixelX * 5)
            .X = sOffsetX + ((objGraph.ScaleWidth - sMarginRight - sOffsetX) - lWidth) / 2 '(sTwipsPerPixelX * 5) - Label1.Width
         Case hAlignRight
            .X = objGraph.ScaleWidth - sMarginRight - lWidth - (sTwipsPerPixelX * 5) '15)
         Case Else
            .X = sOffsetX + (sTwipsPerPixelX * 5) '15)
      End Select
      
      Select Case .VAlign
         Case vAlignNone
            .Y = .Y
         Case vAlignTop
            .Y = sOffsetY + (sTwipsPerPixelY * 5) '15)
         Case vAlignBottom
            .Y = objGraph.ScaleHeight - sMarginBottom - lHeight - (sTwipsPerPixelY * 5) '15)
            If TypeName(objGraph) <> "Printer" Then
               .Y = .Y - StatusBar1.Height
            End If
         Case Else
            .Y = sOffsetY + (sTwipsPerPixelY * 5) '15)
      End Select
            
      'Draw Text Frame
      hpen = CreatePen(PS_SOLID, 1, .BorderColor)
      hbrush = CreateSolidBrush(.BackColor)
      hpenOld = SelectObject(objGraph.hdc, hpen)
      hbrushOld = SelectObject(objGraph.hdc, hbrush)
      
      If TypeName(objGraph) <> "Printer" Then
         RoundRect objGraph.hdc, .X / sTwipsPerPixelX, .Y / sTwipsPerPixelY, (.X / sTwipsPerPixelX) + (lWidth / sTwipsPerPixelX), (.Y / sTwipsPerPixelY) + (lHeight / sTwipsPerPixelY), 10, 10
      Else
         RoundRect objGraph.hdc, .X / sTwipsPerPixelX, .Y / sTwipsPerPixelY, (.X / sTwipsPerPixelX) + (lWidth / sTwipsPerPixelX), (.Y / sTwipsPerPixelY) + (lHeight / sTwipsPerPixelY), 20, 20
      End If
      
      'Clean up
      SelectObject objGraph.hdc, hpenOld
      SelectObject objGraph.hdc, hbrushOld
      DeleteObject hpen
      DeleteObject hbrush
      
      objGraph.CurrentY = .Y + (sTwipsPerPixelY * 10)
      
      objGraph.FontName = GraphSystem.GraphText.TitleFont.FontName
      objGraph.FontSize = GraphSystem.GraphText.TitleFont.Size
      objGraph.FontBold = GraphSystem.GraphText.TitleFont.Bold
      objGraph.FontItalic = GraphSystem.GraphText.TitleFont.Italic
      objGraph.ForeColor = GraphSystem.GraphText.TitleFont.Color
      objGraph.FontStrikethru = GraphSystem.GraphText.TitleFont.Strikethru
      objGraph.FontUnderline = GraphSystem.GraphText.TitleFont.Underline
      
      txtTitles = Split(GraphSystem.GraphText.Title, vbLf)
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            objGraph.CurrentX = .X + (lWidth - objGraph.TextWidth(txtSubTitles(jVar))) / 2
            objGraph.Print txtSubTitles(jVar)
         Next
      Next
      
      objGraph.FontName = GraphSystem.GraphText.SubTitleFont.FontName
      objGraph.FontSize = GraphSystem.GraphText.SubTitleFont.Size
      objGraph.FontBold = GraphSystem.GraphText.SubTitleFont.Bold
      objGraph.FontItalic = GraphSystem.GraphText.SubTitleFont.Italic
      objGraph.ForeColor = GraphSystem.GraphText.SubTitleFont.Color
      objGraph.FontStrikethru = GraphSystem.GraphText.SubTitleFont.Strikethru
      objGraph.FontUnderline = GraphSystem.GraphText.SubTitleFont.Underline
      
      txtTitles = Split(GraphSystem.GraphText.SubTitle, vbLf)
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            objGraph.CurrentX = .X + (lWidth - objGraph.TextWidth(txtSubTitles(jVar))) / 2
            objGraph.Print txtSubTitles(jVar)
         Next
      Next
      
      objGraph.FontName = GraphSystem.GraphText.TextFont.FontName
      objGraph.FontSize = GraphSystem.GraphText.TextFont.Size
      objGraph.FontBold = GraphSystem.GraphText.TextFont.Bold
      objGraph.FontItalic = GraphSystem.GraphText.TextFont.Italic
      objGraph.ForeColor = GraphSystem.GraphText.TextFont.Color
      objGraph.FontStrikethru = GraphSystem.GraphText.TextFont.Strikethru
      objGraph.FontUnderline = GraphSystem.GraphText.TextFont.Underline
      
      txtTitles = Split(GraphSystem.GraphText.Text, vbLf)
      For iVar = 0 To UBound(txtTitles)
         txtSubTitles = Split(txtTitles(iVar), vbCr)
         For jVar = 0 To UBound(txtSubTitles)
            objGraph.CurrentX = .X + (lWidth - objGraph.TextWidth(txtSubTitles(jVar))) / 2
            objGraph.Print txtSubTitles(jVar)
         Next
      Next
      
      'Restore previous settings
      objGraph.FontName = oFontName
      objGraph.FontSize = oFontSize
      objGraph.FontBold = oFontBold
      objGraph.FontItalic = oFontItalic
      objGraph.ForeColor = oForeColor
      objGraph.FontStrikethru = oFontStrikethru
      objGraph.FontUnderline = oFontUnderline
   
   End With
End Sub


Sub DrawLine(ByVal srcX As Single, ByVal srcY As Single, ByVal dstX As Single, ByVal dstY, Optional ByVal colr = vbBlack, Optional ByVal LineWidth = 1)
Dim iOldDrawWidth As Integer
Dim oOldGrapObj As Object

   If LineWidth < 1 Then LineWidth = 1
   If LineWidth > 10 Then LineWidth = 10
   
'   If bInLegend Then
'      Set oOldGrapObj = objGraph
'      Set objGraph = picLegend
'   End If
   
   iOldDrawWidth = objGraph.DrawWidth
   objGraph.DrawWidth = LineWidth
   
   If Not bInLegend Then
      srcX = srcX * sFactorX + sOffsetX
      dstX = dstX * sFactorX + sOffsetX
      
      If Not GraphSystem.YAxis.Reverse Then
         srcY = objGraph.ScaleHeight - sMarginBottom - (srcY * sFactorY)
         dstY = objGraph.ScaleHeight - sMarginBottom - (dstY * sFactorY)
      Else
         srcY = srcY * sFactorY + sOffsetY
         dstY = dstY * sFactorY + sOffsetY
      End If
   End If
   
   objGraph.Line (srcX, srcY)-(dstX, dstY), colr
   
   objGraph.DrawWidth = iOldDrawWidth

'   If bInLegend Then
'      Set objGraph = picLegend
'   End If
End Sub


Sub DrawPoint(ByVal X As Single, ByVal Y As Single, ByVal lRad As Long, ByVal lColr As Long, ByVal iShape As ShapeType)
Dim x1Cor As Single, y1Cor As Single, x2Cor As Single, y2Cor As Single, x3Cor As Single, y3Cor As Single
Dim oFillColr As Long
Dim oFillStyle As Integer
Dim oDrawWidth As Integer
Dim oOldGraphObj As Object
Dim iVar
   
   If Not bInLegend Then
      X = X * sFactorX + sOffsetX
      
      If Not GraphSystem.YAxis.Reverse Then
         'Picture1.CurrentY = Picture1.ScaleHeight - sMarginBottom - iVar * sFactorY - (Picture1.TextHeight(Format$(iVar)) / 2)
         Y = objGraph.ScaleHeight - sMarginBottom - (Y * sFactorY) '+ sOffsetY
      Else
         Y = Y * sFactorY + sOffsetY
      End If
   End If
   
'   If bInLegend Then
'      Set oOldGraphObj = objGraph
'      Set objGraph = picLegend
'   End If
   
   oFillColr = objGraph.FillColor
   oFillStyle = objGraph.FillStyle
   
   Select Case iShape
      Case 1   'Circle
         objGraph.FillColor = lColr
         objGraph.FillStyle = vbFSSolid
         objGraph.Circle (X, Y), (sTwipsPerPixelX * lRad), lColr
   
      Case 2   'Box
   
         x1Cor = X - (sTwipsPerPixelX * lRad)
         y1Cor = Y - (sTwipsPerPixelY * lRad)
         x2Cor = X + (sTwipsPerPixelX * lRad)
         y2Cor = Y + (sTwipsPerPixelY * lRad)
         
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr, BF
   
      Case 3   'Diamond
         For iVar = 1 To lRad
            x1Cor = X - (sTwipsPerPixelX * iVar)
            y1Cor = Y - (sTwipsPerPixelY * iVar)
            x2Cor = X + (sTwipsPerPixelX * iVar)
            y2Cor = Y + (sTwipsPerPixelY * iVar)
            
            objGraph.Line (X, y1Cor)-(x1Cor, Y), lColr
            objGraph.Line (x1Cor, Y)-(X, y2Cor), lColr
            objGraph.Line (X, y2Cor)-(x2Cor, Y), lColr
            objGraph.Line (x2Cor, Y)-(X, y1Cor), lColr
         Next
         objGraph.Circle (X, Y), 1, lColr
   
      Case 4   'Cross
         x1Cor = X - (sTwipsPerPixelX * lRad)
         y1Cor = Y - (sTwipsPerPixelY * lRad)
         x2Cor = X + (sTwipsPerPixelX * lRad)
         y2Cor = Y + (sTwipsPerPixelY * lRad)
         
         'oDrawWidth = Picture1.DrawWidth
         'Picture1.DrawWidth = 2
         objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
         objGraph.Line (x2Cor, y1Cor)-(x1Cor, y2Cor), lColr
         objGraph.Line (X, y1Cor)-(X, y2Cor), lColr
         objGraph.Line (x1Cor, Y)-(x2Cor, Y), lColr
         'Picture1.DrawWidth = oDrawWidth
   
      Case 5   'Triangle
         For iVar = 1 To lRad
            x1Cor = X
            y1Cor = Y - (sTwipsPerPixelY * iVar)
            
            x2Cor = X + (sTwipsPerPixelX * iVar)
            y2Cor = Y + (sTwipsPerPixelY * iVar)
            
            x3Cor = X - (sTwipsPerPixelX * iVar)
            y3Cor = Y + (sTwipsPerPixelY * iVar)
            
            objGraph.Line (x1Cor, y1Cor)-(x2Cor, y2Cor), lColr
            objGraph.Line (x2Cor, y2Cor)-(x3Cor, y3Cor), lColr
            objGraph.Line (x3Cor, y3Cor)-(x1Cor, y1Cor), lColr
         Next
   End Select
   
   objGraph.FillColor = oFillColr
   objGraph.FillStyle = oFillStyle
   
'   If bInLegend Then
'      Set objGraph = oOldGraphObj
'   End If

End Sub


Sub DrawBox(ByVal srcX As Single, ByVal srcY As Single, ByVal dstX As Single, ByVal dstY As Single, ByVal colrLin As Long, ByVal colrFill As Long)
Dim iOldFC As Integer
Dim iOldFS As Integer

   iOldFC = objGraph.FillColor
   iOldFS = objGraph.FillStyle
   
   'Picture1.FillColor = colrFill
   objGraph.FillStyle = vbFSSolid
   
   srcX = srcX * sFactorX + sOffsetX
   dstX = dstX * sFactorX + sOffsetX
   
   If Not GraphSystem.YAxis.Reverse Then
      srcY = objGraph.ScaleHeight - sMarginBottom - (srcY * sFactorY)
      dstY = objGraph.ScaleHeight - sMarginBottom - (dstY * sFactorY)
   Else
      srcY = srcY * sFactorY + sOffsetY
      dstY = dstY * sFactorY + sOffsetY
   End If
   
   objGraph.Line (srcX, srcY)-(dstX, dstY), colrFill, BF
   objGraph.FillStyle = vbFSTransparent
   objGraph.Line (srcX, srcY)-(dstX, dstY), colrLin, B

   objGraph.FillColor = iOldFC
   objGraph.FillStyle = iOldFS

End Sub


Public Sub SetupGraphGradient()
Dim ASeries As CSeries
'Dim APoint As CSeriesPoint

   If Not (GraphSystem Is Nothing) Then
      Set GraphSystem = Nothing
   End If

   Set GraphSystem = New CGraphSystem
   
   GraphSystem.ChartLabel.Visible = True
   GraphSystem.XAxisLabel.Visible = True
   GraphSystem.YAxisLabel.Visible = True
   
   mnuSetShowChartLabel.CHECKED = GraphSystem.ChartLabel.Visible
   mnuSetShowXAxisLabel.CHECKED = GraphSystem.XAxisLabel.Visible
   mnuSetShowYAxisLabel.CHECKED = GraphSystem.YAxisLabel.Visible
   
   GraphSystem.BackColor = vbButtonFace
   GraphSystem.ChartBackColor = &HCAFFFF

   With GraphSystem.XAxis
      .Min = 0: .Max = 350: .Unit = 50: .Reverse = False: .Decimals = 1: .LogScale = False
      .MinorUnit = 0
   End With
   With GraphSystem.YAxis
      .Min = 0: .Max = 7000: .Unit = 1000: .Reverse = True: .Decimals = 0: .LogScale = False
      .MinorUnit = 0
   End With
   

   'X - Axis
   With GraphSystem.XAxisLabel
      '.ShowLabel = True
      .Caption = "Temperature (°F)"
      .Font.FontName = "Arial"
      .Font.Size = 10
      .Font.Bold = True
      .Font.Italic = False
   End With

   With GraphSystem.YAxisLabel
      '.ShowLabel = False
      .Caption = "Depth (ft MDRT)"
      .Font.FontName = "Arial"
      .Font.Size = 10
      .Font.Bold = True
      .Font.Italic = False
   End With

   With GraphSystem.ChartLabel
      '.ShowLabel = True
      .Font.FontName = "Arial"
      .Font.Size = 12
      .Font.Bold = True
      .Font.Italic = False
      .Caption = UCase("KERISI - 3   GEOTHERMAL GRADIENT PLOT")
   End With

   If Not (GraphSystem.Series Is Nothing) Then
      Set GraphSystem.Series = Nothing
   End If
   
   Set GraphSystem.Series = New CSeriesCol
   
   'Series 1
   Set ASeries = GraphSystem.Series.Add("Horner", "Linear (Horner)")
   ASeries.SeriesPoints.Add 65, 303
   ASeries.SeriesPoints.Add 270.5, 6099
'   ASeries.ShowTrendline = True
'   ASeries.TrendlineColor = vbBlack
'   ASeries.TrendlineSize = 2
   ASeries.SeriesShape = 3
   ASeries.SeriesShapeColor = &HC00000  'vbBlue '&HC00000

   'Series 2
   Set ASeries = GraphSystem.Series.Add("Shell Method", "Linear (Shell Method)")
   ASeries.SeriesPoints.Add 65, 303
   ASeries.SeriesPoints.Add 0, 6099
'   ASeries.ShowTrendline = True
'   ASeries.TrendlineColor = &H8000& 'vbGreen
'   ASeries.TrendlineSize = 2
   ASeries.SeriesShape = 4
   ASeries.SeriesShapeColor = &H8000& 'vbGreen
   ASeries.SeriesShapeSize = 3

   'Series 3
   Set ASeries = GraphSystem.Series.Add("Horner Modified", "Linear (Horner Modified)")
   ASeries.SeriesPoints.Add 65, 303
   ASeries.SeriesPoints.Add 294.4, 6099
'   ASeries.ShowTrendline = True
'   ASeries.TrendlineColor = &HC00000 'vbBlue
'   ASeries.TrendlineSize = 2
   ASeries.SeriesShape = 5
   ASeries.SeriesShapeColor = &HC0& 'vbRed
   
   With GraphSystem.GraphText
      .Text = "Geothermal Gradient Plot" & vbCr _
         & "KERISI -3" & vbCr _
         & "Wireline Logging Suite 1" & vbCr _
         & "Tx = 6.67h" & vbCr _
         & "t = Time Since Circ Stopped (Hrs)" & vbCr _
         & "Geothermal Gradient  = 3.55°F/ft(100)" & vbCr _
         & "Ambient Sea Floor Temp = 65.0 (°F)" & vbCr _
         & "Total Depth = 6164.0 (ft MDRT)" & vbCr _
         & "Rig RTE = 65.0 (ft), WD =303. (ft)"

      .TextFont.Size = 12
      .TextFont.Italic = True
      .TextFont.Bold = False
      .TextFont.FontName = "Arial"
      .TextFont.Color = vbGreen
      '.BackColor = vbYellow
      .Visible = True
   End With
   
   
End Sub


Public Sub SetupGraphHorner()
Dim ASeries As CSeries
'Dim APoint As CSeriesPoint

   If Not (GraphSystem Is Nothing) Then
      Set GraphSystem = Nothing
   End If

   Set GraphSystem = New CGraphSystem
   
   GraphSystem.ChartLabel.Visible = True
   GraphSystem.XAxisLabel.Visible = True
   GraphSystem.YAxisLabel.Visible = True
   
   mnuSetShowChartLabel.CHECKED = GraphSystem.ChartLabel.Visible
   mnuSetShowXAxisLabel.CHECKED = GraphSystem.XAxisLabel.Visible
   mnuSetShowYAxisLabel.CHECKED = GraphSystem.YAxisLabel.Visible
   
   GraphSystem.BackColor = vbButtonFace
   GraphSystem.ChartBackColor = &HCAFFFF

   With GraphSystem.XAxis
      .Min = 0: .Max = 1: .Unit = 0.1: .Reverse = False: .Decimals = 1: .LogScale = True
      .MinorUnit = 0
   End With
   With GraphSystem.YAxis
      .Min = 0: .Max = 350: .Unit = 50: .Reverse = False: .Decimals = 0: .LogScale = False
      .MinorUnit = 0
   End With
   
   'X - Axis
   With GraphSystem.XAxisLabel
      '.ShowLabel = True
      .Caption = "t/tx+t"
      .Font.FontName = "Arial"
      .Font.Size = 10
      .Font.Bold = True
      .Font.Italic = False
   End With

   With GraphSystem.YAxisLabel
      '.ShowLabel = False
      .Caption = "Temperature (°F)"
      .Font.FontName = "Arial"
      .Font.Size = 10
      .Font.Bold = True
      .Font.Italic = False
   End With

   With GraphSystem.ChartLabel
      '.ShowLabel = True
      .Font.FontName = "Arial"
      .Font.Size = 12
      .Font.Bold = True
      .Font.Italic = False
      .Caption = UCase("KERISI - 3 -  WIRELINE HORNER PLOT")
   End With

   If Not (GraphSystem.Series Is Nothing) Then
      Set GraphSystem.Series = Nothing
   End If
   Set GraphSystem.Series = New CSeriesCol
   
   'Series 1
   Set ASeries = GraphSystem.Series.Add("Series 1", "Trendline 1")
'   ASeries.SeriesPoints.Add 0.682276, 226
'   ASeries.SeriesPoints.Add 0.854186, 255
'   ASeries.SeriesPoints.Add 0.898157, 256
   
   ASeries.SeriesPoints.Add 0.2307692, 113.45
   ASeries.SeriesPoints.Add 0.4339623, 118.814
   
   ASeries.ShowTrendline = True
   ASeries.TrendlineColor = &HC00000  'vbBlue
   ASeries.TrendlineSize = 2
   ASeries.SeriesShape = 1 'Circle
   ASeries.SeriesShapeColor = vbRed 'HC00000  'vbBlue '&HC00000

   With GraphSystem.GraphText
      .Text = "Horner Temperature Plot" & vbCr _
      & "KERISI -3" & vbCr _
      & "Wireline Logging Suite 1" & vbCr _
      & "Tx = 6.67 h" & vbCr _
      & "t = Time Since Circ Stopped (Hrs)" & vbCr _
      & "Extrapolated BHT  = 270.53 (°F)" & vbCr _
      & "Ambient Sea Floor Temp = 65.0 (°F)" & vbCr _
      & "Total Depth = 6164.0 (ft MDRT)" & vbCr _
      & "Rig RTE = 65.0 (ft), WD = 303. (ft)"

      .TextFont.Size = 10
      .TextFont.Italic = False
      .TextFont.Bold = False
      .TextFont.FontName = "Arial"
      .TextFont.Color = vbBlack
      .BackColor = vbWhite
      .Visible = True
   End With
   

End Sub


Sub SetupGraphWirelinePressure()
Dim ASeries As CSeries
'Dim APoint As CSeriesPoint

   If Not (GraphSystem Is Nothing) Then
      Set GraphSystem = Nothing
   End If

   Set GraphSystem = New CGraphSystem
   
   GraphSystem.ChartLabel.Visible = True
   GraphSystem.XAxisLabel.Visible = True
   GraphSystem.YAxisLabel.Visible = True
   
   mnuSetShowChartLabel.CHECKED = GraphSystem.ChartLabel.Visible
   mnuSetShowXAxisLabel.CHECKED = GraphSystem.XAxisLabel.Visible
   mnuSetShowYAxisLabel.CHECKED = GraphSystem.YAxisLabel.Visible
   
   With GraphSystem.DefaultTrend
      .Color = vbMagenta
      .Size = 2
      With .Font
         .Bold = False
         .Italic = False
         .FontName = "Arial"
         .Size = 8
         .Color = vbRed
      End With
   End With

   GraphSystem.BackColor = vbButtonFace
   GraphSystem.ChartBackColor = vbWhite

   With GraphSystem.XAxis
      .Min = 0: .Max = 1800: .Unit = 200: .Reverse = False: .Decimals = 0: .LogScale = False
      .MinorUnit = 40
      .Font.Bold = False
      .Font.Italic = True
      .Font.FontName = "Arial"
      .Font.Size = 8
      .Font.Color = vbRed
      .AxisColor = vbBlack
      .MinorAxisColor = &HFFC0C0
   End With
   With GraphSystem.YAxis
      .Min = 1300: .Max = 1600: .Unit = 50: .Reverse = True: .Decimals = 0: .LogScale = False
      .MinorUnit = 10
      .AxisColor = vbBlack
      .MinorAxisColor = &HFFC0C0
   End With
   

   'X - Axis
   With GraphSystem.XAxisLabel
      '.ShowLabel = True
      .Caption = "Pressure (psia)"
      .Font.FontName = "Arial"
      .Font.Size = 8
      .Font.Bold = True
      .Font.Italic = False
      .Font.Color = vbBlue
   End With

   With GraphSystem.YAxisLabel
      '.ShowLabel = False
      .Caption = "Depth (ft TVDSS)"
      .Font.FontName = "Arial"
      .Font.Size = 8
      .Font.Bold = True
      .Font.Italic = False
   End With

   With GraphSystem.ChartLabel
      '.ShowLabel = True
      .Font.FontName = "Arial"
      .Font.Size = 12
      .Font.Bold = True
      .Font.Italic = False
      .Caption = UCase("Example Well  - 1 -  WIRELINE PRESSURE DATA")
   End With

   If Not (GraphSystem.Series Is Nothing) Then
      Set GraphSystem.Series = Nothing
   End If
   
   Set GraphSystem.Series = New CSeriesCol
   Set GraphSystem.Trends = New CTrendCol
   
   'Water
   Set ASeries = GraphSystem.Series.Add("Horner", "Linear (Horner)")
   ASeries.SeriesPoints.Add 1500, 1509.18635170604
   ASeries.SeriesPoints.Add 1510, 1525.5905511811
   ASeries.SeriesPoints.Add 1520, 1541.99475065617
   
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
   
'   ASeries.ShowTrendline = True
'   ASeries.TrendlineColor = vbBlue
'   ASeries.TrendlineSize = 1
   ASeries.SeriesShape = stDiamond
   ASeries.SeriesShapeColor = &HC00000  'vbBlue '&HC00000

   'Oil
   Set ASeries = GraphSystem.Series.Add("Shell Method", "Linear (Shell Method)")
   ASeries.SeriesPoints.Add 1400, 1345.14435695538
   ASeries.SeriesPoints.Add 1402, 1361.54855643045
   ASeries.SeriesPoints.Add 1450, 1377.95275590551
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.ShowTrendline = True
'   ASeries.TrendlineColor = &H8000& 'vbGreen
'   ASeries.TrendlineSize = 1
   ASeries.SeriesShape = stTriangle
   ASeries.SeriesShapeColor = &H8000& 'vbGreen
   ASeries.SeriesShapeSize = 3

   'Hydrostatic
   Set ASeries = GraphSystem.Series.Add("Horner Modified", "Linear (Horner Modified)")
   ASeries.SeriesPoints.Add 1500, 1345.144357
   ASeries.SeriesPoints.Add 1502, 1361.548556
   ASeries.SeriesPoints.Add 1600, 1377.952756
   ASeries.SeriesPoints.Add 1610, 1509.186352
   ASeries.SeriesPoints.Add 1620, 1525.590551
   ASeries.SeriesPoints.Add 1650, 1541.994751
   ASeries.SeriesPoints.Add 1680, 1558.39895
   ASeries.SeriesPoints.Add 1700, 1574.80315
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.TrendPoints.Add 0, 0
'   ASeries.ShowTrendline = True
'   ASeries.TrendlineColor = vbMagenta '&HC00000 'vbBlue
'   ASeries.TrendlineSize = 1
   ASeries.SeriesShape = stCross
   ASeries.SeriesShapeColor = vbMagenta '&HC0& 'vbRed
   
   'Picture1.BackColor = vbWhite

   GraphSystem.GraphText.Title = ""
   GraphSystem.GraphText.SubTitle = ""
   GraphSystem.GraphText.Text = ""
   GraphSystem.GraphText.Visible = False
  
End Sub


Public Sub FindIntersections()
Dim sng_r As Single
Dim sng_s As Single
Dim ptA As CSeriesPoint
Dim ptB As CSeriesPoint
Dim ptC As CSeriesPoint
Dim ptD As CSeriesPoint
Dim ptIntersect As CSeriesPoint
Dim sng_rDiv As Single

Dim nTrends As Integer
Dim iTrend As Integer
Dim jTrend As Integer

   nTrends = GraphSystem.Trends.Count
   
   For iTrend = 1 To nTrends
      For jTrend = 1 To nTrends
         
         If iTrend = jTrend Then
            Exit For
         End If
         
         Set ptA = GraphSystem.Trends(iTrend).PointA
         Set ptB = GraphSystem.Trends(iTrend).PointB
         Set ptC = GraphSystem.Trends(jTrend).PointA
         Set ptD = GraphSystem.Trends(jTrend).PointB
         
         sng_r = (ptA.Y - ptC.Y) * (ptD.X - ptC.X) - (ptA.X - ptC.X) * (ptD.Y - ptC.Y)
         sng_rDiv = (ptB.X - ptA.X) * (ptD.Y - ptC.Y) - (ptB.Y - ptA.Y) * (ptD.X - ptC.X)
         If sng_rDiv <> 0 Then
            sng_r = sng_r / sng_rDiv
         Else
            sng_r = 0
         End If
      
         sng_s = (ptA.Y - ptC.Y) * (ptB.X - ptA.X) - (ptA.X - ptC.X) * (ptB.Y - ptA.Y)
         If sng_rDiv <> 0 Then
            sng_s = sng_s / sng_rDiv
         Else
            sng_s = 0
         End If
      
      If sng_rDiv <> 0 Then
         If sng_r >= 0 And sng_r <= 1 Then
            If sng_s >= 0 And sng_s <= 1 Then
               Set ptIntersect = New CSeriesPoint
               ptIntersect.X = ptA.X + sng_r * (ptB.X - ptA.X)
               ptIntersect.Y = ptA.Y + sng_r * (ptB.Y - ptA.Y)
               'DrawPoint ptIntersect.X, ptIntersect.Y + sng_YDiff, 4, vbRed, stCircle
   Dim xCor As Single
   Dim yCor As Single
   
   xCor = ptIntersect.X * sFactorX + sOffsetX
   
   If Not GraphSystem.YAxis.Reverse Then
      'Picture1.CurrentY = Picture1.ScaleHeight - sMarginBottom - iVar * sFactorY - (Picture1.TextHeight(Format$(iVar)) / 2)
      yCor = objGraph.ScaleHeight - sMarginBottom - (ptIntersect.Y * sFactorY) '+ sOffsetY
   Else
      yCor = (ptIntersect.Y + sng_YDiff) * sFactorY + sOffsetY
   End If
   
   'oFillColr = Picture1.FillColor
   'oFillStyle = Picture1.FillStyle
   
         'Picture1.FillColor = lColr
         'Picture1.FillStyle = vbFSSolid
         objGraph.Circle (xCor, yCor), (sTwipsPerPixelX * 4), vbRed
   
               
            End If
         End If
      End If
      Next jTrend
   Next iTrend


End Sub

